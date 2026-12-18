import { realpathSync, statSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { basename, extname, join, posix, resolve, win32 } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  LEGACY_BINARY_FORMATS,
  SUPPORTED_FORMATS,
  normalizePathKey,
} from './formats.mjs';

export { LEGACY_BINARY_FORMATS, SUPPORTED_FORMATS };

/**
 * 携带 HTTP 状态码与可选错误码的业务异常。
 */
export class HttpError extends Error {
  /**
   * @param {number} status HTTP 状态码
   * @param {string} message 中文错误描述
   * @param {string} [code] 机器可读错误码
   */
  constructor(status, message, code = 'ERROR') {
    super(message);
    this.name = 'HttpError';
    this.status = status;
    this.code = code;
  }
}

const WINDOWS_EXTENDED_LOCAL_RE = /^(?:\\\\\?\\|\/\/\?\/)([a-zA-Z]:[\\/].*)$/;
const WINDOWS_UNC_OR_DEVICE_RE = /^(?:\\\\|\/\/)/;
const POSIX_SENSITIVE_SYSTEM_ROOTS = ['/etc', '/proc', '/sys'];

/**
 * 规范化剥离合法的 Windows 本地扩展长路径前缀（例如 `\\?\C:\foo` -> `C:\foo`）。
 * 不会剥离 `\\?\UNC\...` 或设备路径。
 * @param {string} input
 * @returns {string}
 */
export function stripExtendedLocalPrefix(input) {
  if (typeof input !== 'string') return input;
  const match = WINDOWS_EXTENDED_LOCAL_RE.exec(input);
  return match ? match[1] : input;
}

/**
 * 判断路径是否为 Windows UNC 网络路径或设备命名空间路径（如 `\\host\share`、`//host/share`、`\\?\UNC\...`）。
 * 调用前会先识别合法的 `\\?\C:\...` 本地长路径前缀并放行。
 * @param {string} input
 * @returns {boolean}
 */
export function isUncPath(input) {
  if (typeof input !== 'string') return false;
  const stripped = stripExtendedLocalPrefix(input);
  return WINDOWS_UNC_OR_DEVICE_RE.test(stripped);
}

/**
 * 判断规范化后的本地路径是否为明确的绝对路径（拒绝相对路径与缺少盘符的 Windows 驱动器相对路径）。
 * @param {string} localPath
 * @param {NodeJS.Platform} [platform]
 * @returns {boolean}
 */
function isAbsoluteLocalPath(localPath, platform = process.platform) {
  if (platform === 'win32') {
    return /^[a-zA-Z]:[\\/]/.test(localPath);
  }
  return posix.isAbsolute(localPath);
}

/**
 * 将原始输入路径（Windows 绝对路径、file:// URI、~/ 路径等）解析为规范化本地绝对路径。
 * 拒绝 UNC 网络路径、非绝对相对路径与空字节，并剥离合法的 `\\?\C:\...` 扩展前缀。
 * @param {unknown} rawInput
 * @returns {string}
 */
export function parseInputPath(rawInput) {
  if (typeof rawInput !== 'string') {
    throw new HttpError(400, '文件路径参数必须为字符串', 'INVALID_PATH');
  }

  if (rawInput.includes('\0')) {
    throw new HttpError(400, '文件路径包含非法空字节', 'NULL_BYTE_PATH');
  }

  const trimmed = rawInput.trim();
  if (!trimmed) {
    throw new HttpError(400, '文件路径不能为空', 'EMPTY_PATH');
  }

  let localPath = trimmed;

  if (/^file:\/\//i.test(trimmed)) {
    let parsedUrl;
    try {
      parsedUrl = new URL(trimmed);
    } catch {
      throw new HttpError(400, '无效的 file:// 文件路径 URI', 'INVALID_FILE_URI');
    }

    if (parsedUrl.hostname && parsedUrl.hostname.toLowerCase() !== 'localhost') {
      throw new HttpError(400, '不允许访问远程 UNC 网络文件路径', 'UNC_PATH_NOT_ALLOWED');
    }

    try {
      localPath = fileURLToPath(parsedUrl);
    } catch {
      throw new HttpError(400, '无效的 file:// 文件路径 URI', 'INVALID_FILE_URI');
    }
  } else if (trimmed === '~' || trimmed.startsWith('~/') || trimmed.startsWith('~\\')) {
    localPath = join(homedir(), trimmed.slice(1));
  }

  if (localPath.includes('\0')) {
    throw new HttpError(400, '文件路径包含非法空字节', 'NULL_BYTE_PATH');
  }

  localPath = stripExtendedLocalPrefix(localPath);

  if (isUncPath(localPath)) {
    throw new HttpError(400, '不允许访问网络 UNC 路径或设备路径', 'UNC_PATH_NOT_ALLOWED');
  }

  if (!isAbsoluteLocalPath(localPath)) {
    throw new HttpError(400, '文件路径必须为绝对路径', 'RELATIVE_PATH_NOT_ALLOWED');
  }

  return stripExtendedLocalPrefix(resolve(localPath));
}

/**
 * 尝试将工作区 URI 或本地路径条目转换为规范化本地目录路径，无效条目返回 null。
 * @param {unknown} entry
 * @returns {string | null}
 */
export function parseWorkspaceRoot(entry) {
  if (typeof entry !== 'string') return null;
  const trimmed = entry.trim();
  if (!trimmed || trimmed.includes('\0')) return null;

  try {
    return parseInputPath(trimmed);
  } catch {
    return null;
  }
}

/**
 * 检查路径是否命中受保护的 .system_generated/logs 或 .system_generated/messages 目录。
 * @param {string} targetPath
 * @returns {boolean}
 */
export function isForbiddenSystemPath(targetPath) {
  const normalized = targetPath.replace(/\\/g, '/');
  return /(^|\/)\.system_generated\/(logs|messages)(\/|$)/i.test(normalized);
}

/**
 * 判断 targetPath 是否位于 rootPath 之内（支持 Windows 大小写不敏感、扩展长路径前缀与盘符根目录如 D:\）。
 * @param {string} targetPath
 * @param {string} rootPath
 * @param {NodeJS.Platform} [platform]
 * @returns {boolean}
 */
export function isPathWithinRoot(targetPath, rootPath, platform = process.platform) {
  const pathApi = platform === 'win32' ? win32 : posix;
  let target = pathApi.resolve(stripExtendedLocalPrefix(targetPath));
  let root = pathApi.resolve(stripExtendedLocalPrefix(rootPath));

  target = normalizePathKey(target, platform);
  root = normalizePathKey(root, platform);

  const prefix = root.endsWith(pathApi.sep) ? root : `${root}${pathApi.sep}`;
  return target === root || target.startsWith(prefix);
}

/**
 * 判断路径是否为不应作为工作区白名单或扫描根的文件系统根目录或敏感 OS 系统目录。
 * @param {string} targetPath
 * @param {NodeJS.Platform} [platform]
 * @returns {boolean}
 */
export function isDisallowedRootPath(targetPath, platform = process.platform) {
  if (!targetPath || typeof targetPath !== 'string') return true;
  if (isUncPath(targetPath)) return true;

  const pathApi = platform === 'win32' ? win32 : posix;
  const resolved = pathApi.resolve(stripExtendedLocalPrefix(targetPath));

  // 拒绝盘符根（如 C:\）或 POSIX 根目录（/）
  if (pathApi.parse(resolved).root === resolved) {
    return true;
  }

  if (platform === 'win32') {
    const winRoots = new Set(['C:\\Windows']);
    if (process.env.SystemRoot) winRoots.add(process.env.SystemRoot);
    if (process.env.WINDIR) winRoots.add(process.env.WINDIR);
    for (const sysRoot of winRoots) {
      if (isPathWithinRoot(resolved, sysRoot, 'win32')) {
        return true;
      }
    }
  } else {
    for (const sysRoot of POSIX_SENSITIVE_SYSTEM_ROOTS) {
      if (isPathWithinRoot(resolved, sysRoot, platform)) {
        return true;
      }
    }
  }

  return false;
}

/**
 * 去重并追加根目录（若目录存在则同时包含 realpathSync 结果）。
 * @param {Set<string>} set
 * @param {string | null | undefined} candidate
 * @param {{ rejectDisallowedRoot?: boolean }} [options]
 */
function addRootCandidate(set, candidate, { rejectDisallowedRoot = true } = {}) {
  if (!candidate || typeof candidate !== 'string') return;
  const parsed = parseWorkspaceRoot(candidate);
  if (!parsed) return;
  if (isForbiddenSystemPath(parsed)) return;
  if (rejectDisallowedRoot && isDisallowedRootPath(parsed)) return;

  let real = null;
  try {
    real = stripExtendedLocalPrefix(realpathSync(parsed));
  } catch {
    // 根目录可能尚未创建或不可访问，保留解析后的绝对路径即可
  }

  if (real) {
    if (isForbiddenSystemPath(real)) return;
    if (rejectDisallowedRoot && isDisallowedRootPath(real)) return;
    set.add(parsed);
    set.add(real);
  } else {
    set.add(parsed);
  }
}

/**
 * 构建工作区根目录列表与全局允许根目录白名单。
 * @param {string[] | string} [workspaceUris]
 * @param {string[]} [extraAllowedRoots]
 * @returns {{ workspaceRoots: string[], allowedRoots: string[] }}
 */
export function resolveRootSets(workspaceUris = [], extraAllowedRoots = []) {
  const workspaceSet = new Set();
  const uriList = Array.isArray(workspaceUris)
    ? workspaceUris
    : typeof workspaceUris === 'string'
      ? [workspaceUris]
      : [];

  for (const uri of uriList) {
    addRootCandidate(workspaceSet, uri, { rejectDisallowedRoot: true });
  }
  addRootCandidate(workspaceSet, process.env.WORKSPACE_ROOT, { rejectDisallowedRoot: true });

  const allowedSet = new Set(workspaceSet);
  addRootCandidate(allowedSet, homedir(), { rejectDisallowedRoot: false });
  addRootCandidate(allowedSet, tmpdir(), { rejectDisallowedRoot: false });
  addRootCandidate(allowedSet, process.cwd(), { rejectDisallowedRoot: false });
  addRootCandidate(allowedSet, process.env.ANTIGRAVITY_EXECUTABLE_DATA_DIR, {
    rejectDisallowedRoot: false,
  });

  if (Array.isArray(extraAllowedRoots)) {
    for (const root of extraAllowedRoots) {
      addRootCandidate(allowedSet, root, { rejectDisallowedRoot: false });
    }
  }

  return {
    workspaceRoots: Array.from(workspaceSet),
    allowedRoots: Array.from(allowedSet),
  };
}

/**
 * 判断路径是否位于允许的根目录列表中。
 * @param {string} targetPath
 * @param {string[]} roots
 * @param {NodeJS.Platform} [platform]
 * @returns {boolean}
 */
export function isWithinAnyRoot(targetPath, roots, platform = process.platform) {
  return roots.some((root) => isPathWithinRoot(targetPath, root, platform));
}

/**
 * 在匹配的工作区根目录中选择层级最深（最长前缀）的一个。
 * @param {string} targetPath
 * @param {string[]} workspaceRoots
 * @param {NodeJS.Platform} [platform]
 * @returns {string | null}
 */
export function findDeepestWorkspaceRoot(targetPath, workspaceRoots, platform = process.platform) {
  let best = null;
  for (const root of workspaceRoots) {
    if (isPathWithinRoot(targetPath, root, platform)) {
      if (!best || root.length > best.length) {
        best = root;
      }
    }
  }
  return best;
}

/**
 * 根据文件扩展名校验并返回格式分类。
 * @param {string} filePath
 * @returns {{ ext: string, kind: 'ppt' | 'word' | 'excel' | 'html' | 'pdf' | 'mp4' | 'audio' | 'image' }}
 */
export function classifyFormat(filePath) {
  const ext = extname(filePath).toLowerCase();
  const kind = SUPPORTED_FORMATS.get(ext);
  if (kind) {
    return { ext, kind };
  }

  const legacy = LEGACY_BINARY_FORMATS.get(ext);
  if (legacy) {
    throw new HttpError(415, legacy.message, legacy.code);
  }

  throw new HttpError(
    415,
    `不支持的文件格式（${ext || '无扩展名'}），目前仅支持 .pptx、.docx、.xlsx、.xls、.csv、.tsv、.pdf、.mp4、.webm、.mp3、.wav、.m4a、.ogg、.flac、.jpg、.jpeg、.png、.webp、.gif、.svg、.bmp、.ico、.avif、.html 和 .htm 文件。`,
    'UNSUPPORTED_FORMAT',
  );
}

/**
 * 对待预览文件执行完整的路径解析、白名单检查、symlink 逃逸防护与格式校验。
 * @param {unknown} rawFile
 * @param {object} [options]
 * @param {string[] | string} [options.workspaceUris]
 * @param {string[]} [options.extraAllowedRoots]
 * @param {string[] | null} [options.allowedRootsOverride] 仅用于测试覆盖默认白名单
 * @returns {{
 *   path: string,
 *   requestedPath: string,
 *   name: string,
 *   ext: string,
 *   kind: 'ppt' | 'word' | 'excel' | 'html' | 'pdf' | 'mp4' | 'audio' | 'image',
 *   size: number,
 *   mtimeMs: number,
 *   workspaceRoot: string | null,
 *   workspaceRoots: string[],
 * }}
 */
export function validateFilePath(rawFile, options = {}) {
  const {
    workspaceUris = [],
    extraAllowedRoots = [],
    allowedRootsOverride = null,
  } = options;

  const resolved = parseInputPath(rawFile);

  if (isForbiddenSystemPath(resolved)) {
    throw new HttpError(403, '禁止访问受保护的系统生成日志或消息目录', 'FORBIDDEN_SYSTEM_PATH');
  }

  const { workspaceRoots, allowedRoots } = resolveRootSets(workspaceUris, extraAllowedRoots);
  const effectiveAllowedRoots = Array.isArray(allowedRootsOverride)
    ? allowedRootsOverride.map((r) => resolve(stripExtendedLocalPrefix(r)))
    : allowedRoots;

  if (!isWithinAnyRoot(resolved, effectiveAllowedRoots)) {
    throw new HttpError(403, '文件路径不在允许的工作区或本地目录白名单范围内', 'OUTSIDE_ALLOWED_ROOTS');
  }

  // 先检查扩展名（便于直接反馈 .doc/.ppt/未知格式的 415 提示）
  classifyFormat(resolved);

  let realPath;
  try {
    realPath = stripExtendedLocalPrefix(realpathSync(resolved));
  } catch (err) {
    if (err && (err.code === 'ENOENT' || err.code === 'ENOTDIR')) {
      throw new HttpError(404, '目标文件不存在', 'FILE_NOT_FOUND');
    }
    throw new HttpError(403, `无法读取目标文件路径: ${err?.message || '未知错误'}`, 'STAT_ERROR');
  }

  if (isForbiddenSystemPath(realPath)) {
    throw new HttpError(403, '禁止访问受保护的系统生成日志或消息目录', 'FORBIDDEN_SYSTEM_PATH');
  }

  if (!isWithinAnyRoot(realPath, effectiveAllowedRoots)) {
    throw new HttpError(403, '符号链接指向路径超出允许的根目录边界', 'SYMLINK_ESCAPE');
  }

  const { ext, kind } = classifyFormat(realPath);

  let stat;
  try {
    stat = statSync(realPath);
  } catch (err) {
    throw new HttpError(404, `无法获取文件信息: ${err?.message || '未知错误'}`, 'STAT_ERROR');
  }

  if (!stat.isFile()) {
    throw new HttpError(400, '目标路径不是普通文件', 'NOT_A_FILE');
  }

  const workspaceRoot = findDeepestWorkspaceRoot(realPath, workspaceRoots);

  return {
    path: realPath,
    requestedPath: resolved,
    name: basename(realPath),
    ext,
    kind,
    size: stat.size,
    mtimeMs: stat.mtimeMs,
    workspaceRoot,
    workspaceRoots,
  };
}
