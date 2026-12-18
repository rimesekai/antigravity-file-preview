import { randomBytes } from 'node:crypto';
import { createReadStream, realpathSync, statSync } from 'node:fs';
import { createServer } from 'node:http';
import { basename, dirname, extname, relative, resolve, sep } from 'node:path';
import {
  RANGE_MOUNT_CONFIGS,
  STATIC_MIME_TYPES,
  SVG_CSP_HEADER,
} from './formats.mjs';
import {
  HttpError,
  findDeepestWorkspaceRoot,
  isForbiddenSystemPath,
  isPathWithinRoot,
  stripExtendedLocalPrefix,
} from './pathSecurity.mjs';

export { STATIC_MIME_TYPES as MIME_TYPES };

const MAX_ACTIVE_MOUNTS = 32;

const RANGE_PREFIX_RE = /^\/([pvai])\//;
const RANGE_ROUTE_RE = /^\/([pvai])\/([0-9a-f]{48})\/([^/]+)$/;
const HTML_MOUNT_ROUTE_RE = /^\/m\/([0-9a-f]{48})\/(.+)$/;

const SENSITIVE_DOT_SEGMENTS = new Set(['.git', '.env', '.ssh', '.npmrc', '.aws']);
const SENSITIVE_KEY_EXTS = new Set(['.pem', '.key']);

/** @type {Map<string, { mountRoot: string, entryRelPath: string, createdAt: number }>} */
const mounts = new Map();

/**
 * 按前缀分组的四类 Range / 媒体挂载表（p/v/a/i）。
 * @type {Map<string, Map<string, { filePath: string, fileName: string, size: number, contentType?: string, createdAt: number }>>}
 */
const rangeMountStores = new Map(
  Object.keys(RANGE_MOUNT_CONFIGS).map((prefix) => [prefix, new Map()]),
);

const RANGE_CORS_HEADERS = Object.freeze({
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET, HEAD, OPTIONS',
  'Access-Control-Allow-Headers': 'Range, Content-Type, If-None-Match, If-Modified-Since',
  'Access-Control-Expose-Headers': 'Accept-Ranges, Content-Encoding, Content-Length, Content-Range',
});

/** @type {import('node:http').Server | null} */
let httpServer = null;
/** @type {Promise<number> | null} */
let listeningPromise = null;
let serverPort = 0;
let serverEpoch = 0;

/**
 * 写入或刷新 LRU Map 条目并按上限淘汰最旧键。
 * @template K, V
 * @param {Map<K, V>} map
 * @param {K} key
 * @param {V} val
 * @param {number} [limit]
 */
function setLruEntry(map, key, val, limit = MAX_ACTIVE_MOUNTS) {
  if (map.has(key)) {
    map.delete(key);
  }
  map.set(key, val);
  while (map.size > limit) {
    const oldestKey = map.keys().next().value;
    if (oldestKey === undefined) break;
    map.delete(oldestKey);
  }
}

function sendText(res, status, text, extraHeaders = {}) {
  res.writeHead(status, {
    ...extraHeaders,
    'Content-Type': 'text/plain; charset=utf-8',
    'X-Content-Type-Options': 'nosniff',
    'Cache-Control': 'no-store',
  });
  res.end(text);
}

/**
 * 统一文件流响应工具：
 * - HEAD 与空文件 200 直接返回响应头，不打开文件描述符；
 * - 等待 ReadStream 成功 open 后再发送响应头，避免错误分支成为死代码；
 * - 绑定 res close / req aborted 立即销毁流，防止客户端断开或拖动进度条导致 FD 泄漏。
 * @param {import('node:http').IncomingMessage} req
 * @param {import('node:http').ServerResponse} res
 * @param {string} filePath
 * @param {{
 *   status?: number,
 *   headers: Record<string, string | number>,
 *   errorHeaders?: Record<string, string>,
 *   start?: number,
 *   end?: number,
 *   totalSize: number,
 * }} options
 */
function streamFileResponse(req, res, filePath, options) {
  const {
    status = 200,
    headers,
    errorHeaders = {},
    start,
    end,
    totalSize,
  } = options;

  if (req.method === 'HEAD' || (status === 200 && totalSize === 0)) {
    res.writeHead(status, headers);
    res.end();
    return;
  }

  const streamOpts =
    typeof start === 'number' && typeof end === 'number'
      ? { start, end }
      : { start: 0, end: totalSize - 1 };

  const stream = createReadStream(filePath, streamOpts);

  const destroyStream = () => {
    if (!stream.destroyed) {
      stream.destroy();
    }
  };

  const cleanupListeners = () => {
    res.off('close', destroyStream);
    req.off('aborted', destroyStream);
  };

  res.on('close', destroyStream);
  req.on('aborted', destroyStream);
  stream.once('close', cleanupListeners);

  stream.once('open', () => {
    if (res.writableEnded || res.destroyed) {
      destroyStream();
      return;
    }
    res.writeHead(status, headers);
    stream.pipe(res);
  });

  stream.on('error', (err) => {
    cleanupListeners();
    if (!res.headersSent) {
      if (err && (err.code === 'ENOENT' || err.code === 'ENOTDIR')) {
        sendText(res, 404, 'Not Found', errorHeaders);
      } else {
        sendText(res, 500, 'Internal Server Error', errorHeaders);
      }
    } else if (!res.destroyed) {
      res.destroy();
    }
  });
}

/**
 * 解析单个 HTTP Range 请求头（支持 bytes=start-end / bytes=start- / bytes=-suffix）。
 * @param {string} rangeHeader
 * @param {number} totalSize
 * @returns {{ ok: true, start: number, end: number } | { ok: false }}
 */
function parseByteRange(rangeHeader, totalSize) {
  if (totalSize <= 0) {
    return { ok: false };
  }
  const match = /^bytes=(\d*)-(\d*)$/i.exec(rangeHeader.trim());
  if (!match) {
    return { ok: false };
  }
  const startStr = match[1];
  const endStr = match[2];
  if (!startStr && !endStr) {
    return { ok: false };
  }

  let start;
  let end;
  if (!startStr) {
    const suffixLength = Number(endStr);
    if (!Number.isSafeInteger(suffixLength) || suffixLength <= 0) {
      return { ok: false };
    }
    start = Math.max(0, totalSize - suffixLength);
    end = totalSize - 1;
  } else {
    start = Number(startStr);
    if (!Number.isSafeInteger(start) || start < 0 || start >= totalSize) {
      return { ok: false };
    }
    if (!endStr) {
      end = totalSize - 1;
    } else {
      end = Number(endStr);
      if (!Number.isSafeInteger(end) || end < start) {
        return { ok: false };
      }
      if (end >= totalSize) {
        end = totalSize - 1;
      }
    }
  }

  return { ok: true, start, end };
}

/**
 * 处理独立端口 HTTP Range 流式预览请求：OPTIONS/GET/HEAD /<prefix>/<mountId>/<fileName>
 * @param {import('node:http').IncomingMessage} req
 * @param {import('node:http').ServerResponse} res
 * @param {string} rawPathname
 * @param {'p' | 'v' | 'a' | 'i'} prefix
 */
function handleRangeMountRequest(req, res, rawPathname, prefix) {
  if (req.method === 'OPTIONS') {
    res.writeHead(204, {
      ...RANGE_CORS_HEADERS,
      'Cache-Control': 'no-store',
    });
    res.end();
    return;
  }

  if (req.method !== 'GET' && req.method !== 'HEAD') {
    sendText(res, 405, 'Method Not Allowed', RANGE_CORS_HEADERS);
    return;
  }

  const config = RANGE_MOUNT_CONFIGS[prefix];
  const mountMap = rangeMountStores.get(prefix);
  const match = RANGE_ROUTE_RE.exec(rawPathname);
  if (!config || !mountMap || !match || match[1] !== prefix) {
    sendText(res, 404, 'Not Found', RANGE_CORS_HEADERS);
    return;
  }

  const mountId = match[2];
  const rawFileName = match[3];

  let decodedName;
  try {
    decodedName = decodeURIComponent(rawFileName);
  } catch {
    sendText(res, 400, 'Bad Request', RANGE_CORS_HEADERS);
    return;
  }

  const mount = mountMap.get(mountId);
  if (!mount || decodedName !== mount.fileName) {
    sendText(res, 404, 'Mount Not Found', RANGE_CORS_HEADERS);
    return;
  }

  // 刷新 LRU 位置
  setLruEntry(mountMap, mountId, mount);

  // TOCTOU 防护：每次读取前重新核验真实路径未被替换且未命中受保护系统目录
  let currentRealPath;
  try {
    currentRealPath = stripExtendedLocalPrefix(realpathSync(mount.filePath));
  } catch (err) {
    if (err && (err.code === 'ENOENT' || err.code === 'ENOTDIR')) {
      sendText(res, 404, 'Not Found', RANGE_CORS_HEADERS);
      return;
    }
    sendText(res, 403, 'Forbidden', RANGE_CORS_HEADERS);
    return;
  }

  if (currentRealPath !== mount.filePath || isForbiddenSystemPath(currentRealPath)) {
    sendText(res, 403, 'Forbidden', RANGE_CORS_HEADERS);
    return;
  }

  let stat;
  try {
    stat = statSync(currentRealPath);
  } catch {
    sendText(res, 404, 'Not Found', RANGE_CORS_HEADERS);
    return;
  }

  if (!stat.isFile()) {
    sendText(res, 404, 'Not Found', RANGE_CORS_HEADERS);
    return;
  }

  const totalSize = stat.size;
  const resolvedContentType = mount.contentType || config.defaultContentType;
  const mimeExtraHeaders = config.extraHeadersByMime?.[resolvedContentType] || {};
  const baseHeaders = {
    ...RANGE_CORS_HEADERS,
    'Accept-Ranges': 'bytes',
    'Content-Type': resolvedContentType,
    'Content-Disposition': 'inline',
    'X-Content-Type-Options': 'nosniff',
    'Cache-Control': 'no-store',
    ...mimeExtraHeaders,
  };

  const rangeHeader = req.headers.range;
  if (typeof rangeHeader === 'string' && rangeHeader.trim() !== '') {
    const parsed = parseByteRange(rangeHeader, totalSize);
    if (!parsed.ok) {
      res.writeHead(416, {
        ...RANGE_CORS_HEADERS,
        'Content-Range': `bytes */${totalSize}`,
        'Content-Type': 'text/plain; charset=utf-8',
        'X-Content-Type-Options': 'nosniff',
        'Cache-Control': 'no-store',
      });
      res.end('Range Not Satisfiable');
      return;
    }

    const { start, end } = parsed;
    const contentLength = end - start + 1;
    streamFileResponse(req, res, currentRealPath, {
      status: 206,
      headers: {
        ...baseHeaders,
        'Content-Range': `bytes ${start}-${end}/${totalSize}`,
        'Content-Length': contentLength,
      },
      errorHeaders: RANGE_CORS_HEADERS,
      start,
      end,
      totalSize,
    });
    return;
  }

  streamFileResponse(req, res, currentRealPath, {
    status: 200,
    headers: {
      ...baseHeaders,
      'Content-Length': totalSize,
    },
    errorHeaders: RANGE_CORS_HEADERS,
    totalSize,
  });
}

/**
 * 判断路径段是否命中敏感隐藏目录/文件（.git/.env/.ssh/.npmrc/.aws）或私钥扩展名（.pem/.key）。
 * @param {string} segment
 * @returns {boolean}
 */
function isSensitiveSubresourceSegment(segment) {
  const lower = segment.toLowerCase();
  if (SENSITIVE_DOT_SEGMENTS.has(lower) || lower.startsWith('.env.')) {
    return true;
  }
  if (SENSITIVE_KEY_EXTS.has(extname(lower))) {
    return true;
  }
  return false;
}

/**
 * 解码并校验挂载路径中的相对段，阻止 .. 穿越与空字节。
 * @param {string} rawRelPath
 * @returns {string[] | 'BAD_ENCODING' | null}
 */
function parseSafeSegments(rawRelPath) {
  if (!rawRelPath) return null;
  const parts = rawRelPath.split('/');
  const decodedParts = [];

  for (const part of parts) {
    if (!part) return null;
    let decoded;
    try {
      decoded = decodeURIComponent(part);
    } catch {
      return 'BAD_ENCODING';
    }
    if (!decoded || decoded.includes('\0') || decoded.includes('\\') || decoded.includes('/')) {
      return null;
    }
    if (decoded === '..' || decoded === '.') {
      return null;
    }
    decodedParts.push(decoded);
  }

  return decodedParts;
}

/**
 * 处理独立端口 HTML 静态预览与四类 Range 流式预览请求。
 * @param {import('node:http').IncomingMessage} req
 * @param {import('node:http').ServerResponse} res
 */
function handlePreviewRequest(req, res) {
  const rawPathname = (req.url || '/').split('?')[0].split('#')[0];

  const rangePrefixMatch = RANGE_PREFIX_RE.exec(rawPathname);
  if (rangePrefixMatch) {
    handleRangeMountRequest(
      req,
      res,
      rawPathname,
      /** @type {'p' | 'v' | 'a' | 'i'} */ (rangePrefixMatch[1]),
    );
    return;
  }

  if (req.method !== 'GET' && req.method !== 'HEAD') {
    sendText(res, 405, 'Method Not Allowed');
    return;
  }

  const match = HTML_MOUNT_ROUTE_RE.exec(rawPathname);
  if (!match) {
    sendText(res, 404, 'Not Found');
    return;
  }

  const mountId = match[1];
  const rawRelPath = match[2];

  const mount = mounts.get(mountId);
  if (!mount) {
    sendText(res, 404, 'Mount Not Found');
    return;
  }

  // 刷新 LRU 位置
  setLruEntry(mounts, mountId, mount);

  const segments = parseSafeSegments(rawRelPath);
  if (segments === 'BAD_ENCODING') {
    sendText(res, 400, 'Bad Request');
    return;
  }
  if (!segments || segments.some(isSensitiveSubresourceSegment)) {
    sendText(res, 403, 'Forbidden');
    return;
  }

  const candidate = resolve(mount.mountRoot, ...segments);
  if (!isPathWithinRoot(candidate, mount.mountRoot) || isForbiddenSystemPath(candidate)) {
    sendText(res, 403, 'Forbidden');
    return;
  }

  let realCandidate;
  try {
    realCandidate = stripExtendedLocalPrefix(realpathSync(candidate));
  } catch (err) {
    if (err && (err.code === 'ENOENT' || err.code === 'ENOTDIR')) {
      sendText(res, 404, 'Not Found');
      return;
    }
    sendText(res, 403, 'Forbidden');
    return;
  }

  if (!isPathWithinRoot(realCandidate, mount.mountRoot) || isForbiddenSystemPath(realCandidate)) {
    sendText(res, 403, 'Forbidden');
    return;
  }

  const realRelSegments = relative(mount.mountRoot, realCandidate).split(sep).filter(Boolean);
  if (realRelSegments.some(isSensitiveSubresourceSegment)) {
    sendText(res, 403, 'Forbidden');
    return;
  }

  let stat;
  try {
    stat = statSync(realCandidate);
  } catch {
    sendText(res, 404, 'Not Found');
    return;
  }

  if (!stat.isFile()) {
    sendText(res, 404, 'Not Found');
    return;
  }

  const ext = extname(realCandidate).toLowerCase();
  const contentType = STATIC_MIME_TYPES[ext] || 'application/octet-stream';

  streamFileResponse(req, res, realCandidate, {
    status: 200,
    headers: {
      'Content-Type': contentType,
      'Content-Length': stat.size,
      'X-Content-Type-Options': 'nosniff',
      'Referrer-Policy': 'no-referrer',
      'Cache-Control': 'no-store',
      ...(contentType === 'image/svg+xml' ? { 'Content-Security-Policy': SVG_CSP_HEADER } : {}),
    },
    totalSize: stat.size,
  });
}

/**
 * 按需懒启动 127.0.0.1:0 原生静态 HTTP 服务（通过启动代次防止与并发关闭产生孤儿监听端口）。
 * @returns {Promise<number>}
 */
export async function ensureHtmlServerStarted() {
  if (httpServer && serverPort > 0) {
    return serverPort;
  }
  if (listeningPromise) {
    return listeningPromise;
  }

  const myEpoch = serverEpoch;
  listeningPromise = new Promise((resolvePromise, rejectPromise) => {
    const server = createServer(handlePreviewRequest);
    server.once('error', (err) => {
      if (myEpoch === serverEpoch) {
        listeningPromise = null;
      }
      rejectPromise(err);
    });
    server.listen(0, '127.0.0.1', () => {
      if (myEpoch !== serverEpoch) {
        server.closeIdleConnections?.();
        server.close();
        rejectPromise(new Error('HTML 预览服务在启动期间已关闭'));
        return;
      }

      const addr = server.address();
      if (!addr || typeof addr === 'string') {
        listeningPromise = null;
        server.closeIdleConnections?.();
        server.close();
        rejectPromise(new Error('无法获取 HTML 预览服务监听端口'));
        return;
      }

      httpServer = server;
      serverPort = addr.port;
      resolvePromise(serverPort);
    });
  });

  return listeningPromise;
}

/**
 * 将合法的本地 .html/.htm 文件注册为独立跨源预览挂载点。
 * 若文件位于工作区根目录内，以该工作区根目录为 mountRoot，否则限定在其所在目录。
 * @param {string} resolvedFilePath 已通过安全校验的真实文件路径
 * @param {string[]} [allowedWorkspaceRoots]
 * @returns {Promise<{ url: string, mountId: string, entryRelPath: string, mountRoot: string }>}
 */
export async function mountHtmlTarget(resolvedFilePath, allowedWorkspaceRoots = []) {
  const realFilePath = stripExtendedLocalPrefix(realpathSync(resolvedFilePath));
  if (isForbiddenSystemPath(realFilePath)) {
    throw new HttpError(403, '禁止访问受保护的系统生成日志或消息目录', 'FORBIDDEN_SYSTEM_PATH');
  }

  const ext = extname(realFilePath).toLowerCase();
  if (ext !== '.html' && ext !== '.htm') {
    throw new HttpError(415, '仅支持挂载 .html 或 .htm 文件', 'INVALID_HTML_TARGET');
  }

  const stat = statSync(realFilePath);
  if (!stat.isFile()) {
    throw new HttpError(400, '目标路径不是普通文件', 'NOT_A_FILE');
  }

  const normalizedWorkspaceRoots = [];
  for (const root of allowedWorkspaceRoots) {
    try {
      normalizedWorkspaceRoots.push(stripExtendedLocalPrefix(realpathSync(root)));
    } catch {
      // 忽略不存在的候选工作区路径
    }
  }

  const matchedRoot = findDeepestWorkspaceRoot(realFilePath, normalizedWorkspaceRoots);
  const mountRoot = matchedRoot || dirname(realFilePath);

  const relPathNative = relative(mountRoot, realFilePath);
  if (!relPathNative || relPathNative.startsWith('..')) {
    throw new HttpError(403, '入口文件不在挂载根目录内', 'MOUNT_BOUNDARY_ERROR');
  }

  const entrySegments = relPathNative.split(sep).filter(Boolean);
  const entryRelPath = entrySegments.join('/');
  const encodedEntry = entrySegments.map((seg) => encodeURIComponent(seg)).join('/');

  const port = await ensureHtmlServerStarted();
  const mountId = randomBytes(24).toString('hex');

  setLruEntry(mounts, mountId, {
    mountRoot,
    entryRelPath,
    createdAt: Date.now(),
  });

  return {
    url: `http://127.0.0.1:${port}/m/${mountId}/${encodedEntry}`,
    mountId,
    entryRelPath,
    mountRoot,
  };
}

/**
 * 将本地媒体/PDF 文件注册到独立端口 Range 流式挂载表。
 * @param {string} resolvedFilePath
 * @param {'p' | 'v' | 'a' | 'i'} prefix
 * @returns {Promise<{ url: string, mountId: string, fileName: string, size: number }>}
 */
async function mountRangeTarget(resolvedFilePath, prefix) {
  const config = RANGE_MOUNT_CONFIGS[prefix];
  const mountMap = rangeMountStores.get(prefix);
  if (!config || !mountMap) {
    throw new HttpError(500, '未知的流式挂载类型', 'UNKNOWN_MOUNT_PREFIX');
  }

  const realFilePath = stripExtendedLocalPrefix(realpathSync(resolvedFilePath));
  if (isForbiddenSystemPath(realFilePath)) {
    throw new HttpError(403, '禁止访问受保护的系统生成日志或消息目录', 'FORBIDDEN_SYSTEM_PATH');
  }

  const ext = extname(realFilePath).toLowerCase();
  if (!config.allowedExts.includes(ext)) {
    throw new HttpError(415, config.invalidMessage, config.invalidCode);
  }

  const stat = statSync(realFilePath);
  if (!stat.isFile()) {
    throw new HttpError(400, '目标路径不是普通文件', 'NOT_A_FILE');
  }

  const port = await ensureHtmlServerStarted();
  const mountId = randomBytes(24).toString('hex');
  const fileName = basename(realFilePath);
  const contentType = STATIC_MIME_TYPES[ext] || config.defaultContentType;

  setLruEntry(mountMap, mountId, {
    filePath: realFilePath,
    fileName,
    size: stat.size,
    contentType,
    createdAt: Date.now(),
  });

  return {
    url: `http://127.0.0.1:${port}/${config.prefix}/${mountId}/${encodeURIComponent(fileName)}`,
    mountId,
    fileName,
    size: stat.size,
  };
}

/**
 * 将合法的本地 .pdf 文件注册为独立端口 HTTP Range 流式预览挂载点。
 * @param {string} resolvedFilePath 已通过安全校验的真实文件路径
 * @returns {Promise<{ url: string, mountId: string, fileName: string, size: number }>}
 */
export async function mountPdfTarget(resolvedFilePath) {
  return mountRangeTarget(resolvedFilePath, 'p');
}

/**
 * 将合法的本地 .mp4 / .webm 文件注册为独立端口 HTTP Range 流式播放挂载点。
 * @param {string} resolvedFilePath 已通过安全校验的真实文件路径
 * @returns {Promise<{ url: string, mountId: string, fileName: string, size: number }>}
 */
export async function mountVideoTarget(resolvedFilePath) {
  return mountRangeTarget(resolvedFilePath, 'v');
}

/**
 * 将合法的本地音频文件（.mp3 / .wav / .m4a / .ogg / .flac）注册为独立端口 HTTP Range 流式播放挂载点。
 * @param {string} resolvedFilePath 已通过安全校验的真实文件路径
 * @returns {Promise<{ url: string, mountId: string, fileName: string, size: number }>}
 */
export async function mountAudioTarget(resolvedFilePath) {
  return mountRangeTarget(resolvedFilePath, 'a');
}

/**
 * 将合法的本地图片文件（.jpg / .jpeg / .png / .webp / .gif / .svg / .bmp / .ico / .avif）注册为独立端口静态预览挂载点。
 * @param {string} resolvedFilePath 已通过安全校验的真实文件路径
 * @returns {Promise<{ url: string, mountId: string, fileName: string, size: number }>}
 */
export async function mountImageTarget(resolvedFilePath) {
  return mountRangeTarget(resolvedFilePath, 'i');
}

/**
 * 获取当前活跃挂载数量（供测试与监控使用）。
 * @returns {number}
 */
export function getActiveMountCount() {
  return mounts.size;
}

/**
 * 获取当前活跃 PDF 挂载数量（供测试与监控使用）。
 * @returns {number}
 */
export function getActivePdfMountCount() {
  return rangeMountStores.get('p').size;
}

/**
 * 获取当前活跃视频挂载数量（供测试与监控使用）。
 * @returns {number}
 */
export function getActiveVideoMountCount() {
  return rangeMountStores.get('v').size;
}

/**
 * 获取当前活跃音频挂载数量（供测试与监控使用）。
 * @returns {number}
 */
export function getActiveAudioMountCount() {
  return rangeMountStores.get('a').size;
}

/**
 * 获取当前活跃图片挂载数量（供测试与监控使用）。
 * @returns {number}
 */
export function getActiveImageMountCount() {
  return rangeMountStores.get('i').size;
}

/**
 * 关闭独立 HTML/PDF/Video/Audio/Image 静态预览服务并清理所有挂载点。
 * @returns {Promise<void>}
 */
export async function closeHtmlServer() {
  serverEpoch += 1;
  mounts.clear();
  for (const store of rangeMountStores.values()) {
    store.clear();
  }
  listeningPromise = null;
  serverPort = 0;

  if (!httpServer) {
    return;
  }

  const server = httpServer;
  httpServer = null;
  server.closeIdleConnections?.();

  await new Promise((resolveClose) => {
    server.close(() => resolveClose());
  });
}
