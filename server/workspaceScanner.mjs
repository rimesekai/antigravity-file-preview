import { readdirSync, realpathSync, statSync } from 'node:fs';
import { dirname, extname, join, relative, sep } from 'node:path';
import { SUPPORTED_FORMATS, normalizePathKey } from './formats.mjs';
import {
  isDisallowedRootPath,
  isForbiddenSystemPath,
  parseWorkspaceRoot,
  stripExtendedLocalPrefix,
} from './pathSecurity.mjs';

/**
 * 跳过扫描的非隐藏目录名（小写比对）。
 * 注：所有以 `.` 开头的隐藏目录（如 `.git`、`.svn`、`.venv`、`.next`、`.system_generated`）
 * 均已在目录遍历时通过 `!entry.name.startsWith('.')` 统一过滤，此处无需重复列举。
 */
const SKIP_DIRS = new Set([
  'node_modules',
  'venv',
  'dist',
  'build',
  '__pycache__',
  'coverage',
  '_work',
  '_tmp',
  '_temp',
  '_cache',
  '_build',
  '_out',
  '_output',
]);

const DEFAULT_MAX_DEPTH = 5;
const MIN_MAX_DEPTH = 1;
const MAX_MAX_DEPTH = 8;

const DEFAULT_LIMIT = 200;
const MIN_LIMIT = 1;
const MAX_LIMIT = 500;

const HARD_COLLECT_CAP = 2000;
const MAX_DIRS_VISITED = 2500;
const MAX_SCAN_MS = 2000;

/**
 * 将数值参数规范化为闭区间 [min, max] 内的整数，非法值回退至 fallback。
 * @param {unknown} value
 * @param {number} fallback
 * @param {number} min
 * @param {number} max
 * @returns {number}
 */
function clampInt(value, fallback, min, max) {
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    return fallback;
  }
  return Math.min(max, Math.max(min, Math.floor(value)));
}

/**
 * 判断文件名是否为 Office 临时锁文件或系统隐藏元数据文件（如 ~$*.docx、.~lock.*、._*）。
 * @param {string} name
 * @returns {boolean}
 */
function isIgnoredTempFile(name) {
  return name.startsWith('~$') || name.startsWith('.~') || name.startsWith('._');
}

/**
 * 按文档类型基于各类型队头最新项排序进行 round-robin 轮转抽取（内部假定 items 已按 mtimeMs 降序排列）。
 * 无论 limit 是否小于类型总数，均可避免单一类型（如大量图片）霸榜挤占其他文档类型。
 * @template {{ kind: string, mtimeMs: number }} T
 * @param {T[]} sortedItems
 * @param {number} limit
 * @returns {T[]}
 */
function selectByKindQuota(sortedItems, limit) {
  if (limit <= 0) return [];
  if (sortedItems.length <= limit) return sortedItems;

  const byKind = new Map();
  for (const item of sortedItems) {
    let list = byKind.get(item.kind);
    if (!list) {
      list = [];
      byKind.set(item.kind, list);
    }
    list.push(item);
  }

  const buckets = Array.from(byKind.values()).map((items) => ({ items, index: 0 }));
  const selected = [];

  while (selected.length < limit) {
    const active = buckets.filter((b) => b.index < b.items.length);
    if (active.length === 0) break;
    active.sort((a, b) => b.items[b.index].mtimeMs - a.items[a.index].mtimeMs);
    for (const bucket of active) {
      if (selected.length >= limit) break;
      selected.push(bucket.items[bucket.index++]);
    }
  }

  return selected;
}

/**
 * 当候选文件数超过 limit 时，同时按工作区根目录与文档类型分配保底配额，
 * 避免单个多文件文件夹或大量图片把其他工作区文件夹和 PDF/Word/PPT 挤出返回列表。
 * @template {{ kind: string, mtimeMs: number, workspaceRoot: string }} T
 * @param {T[]} sortedResults 已按 mtimeMs 降序排列的候选文件列表
 * @param {number} limit
 * @returns {T[]}
 */
function selectBalancedResults(sortedResults, limit) {
  if (limit <= 0) return [];
  if (sortedResults.length <= limit) return sortedResults;

  const byRoot = new Map();
  for (const item of sortedResults) {
    const rootKey = normalizePathKey(item.workspaceRoot);
    let list = byRoot.get(rootKey);
    if (!list) {
      list = [];
      byRoot.set(rootKey, list);
    }
    list.push(item);
  }

  let selected;
  if (byRoot.size <= 1) {
    selected = selectByKindQuota(sortedResults, limit);
  } else {
    const rootQuota = Math.floor(limit / byRoot.size);
    if (rootQuota <= 0) {
      // 根目录数量超过 limit 时，按各根目录队头最新项轮转各取 1 项，防止单目录霸榜
      const rootBuckets = Array.from(byRoot.values()).map((items) => ({ items, index: 0 }));
      rootBuckets.sort((a, b) => b.items[0].mtimeMs - a.items[0].mtimeMs);
      selected = [];
      for (const bucket of rootBuckets) {
        if (selected.length >= limit) break;
        selected.push(bucket.items[bucket.index++]);
      }
    } else {
      const pickedSet = new Set();
      selected = [];
      for (const rootItems of byRoot.values()) {
        for (const item of selectByKindQuota(rootItems, rootQuota)) {
          pickedSet.add(item);
          selected.push(item);
        }
      }

      if (selected.length < limit) {
        const remaining = sortedResults.filter((item) => !pickedSet.has(item));
        selected.push(...selectByKindQuota(remaining, limit - selected.length));
      }
    }
  }

  selected.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return selected;
}

/**
 * 递归扫描工作区中的可预览文件。
 * @param {string[] | string} [workspaceUris]
 * @param {object} [options]
 * @param {string} [options.currentFile] 当前打开的文件路径或 URI，在无可用根目录时回退扫描其所在目录
 * @param {number} [options.maxDepth] 最大递归深度（默认 5，钳制范围 [1, 8]）
 * @param {number} [options.limit] 返回条数上限（默认 200，钳制范围 [1, 500]）
 * @returns {Array<{
 *   path: string,
 *   name: string,
 *   ext: string,
 *   kind: 'ppt' | 'word' | 'excel' | 'html' | 'pdf' | 'mp4' | 'audio' | 'image',
 *   size: number,
 *   mtimeMs: number,
 *   relPath: string,
 *   workspaceRoot: string,
 * }>}
 */
export function scanWorkspaceFiles(workspaceUris = [], options = {}) {
  const maxDepth = clampInt(options.maxDepth, DEFAULT_MAX_DEPTH, MIN_MAX_DEPTH, MAX_MAX_DEPTH);
  const limit = clampInt(options.limit, DEFAULT_LIMIT, MIN_LIMIT, MAX_LIMIT);

  const rawList = Array.isArray(workspaceUris)
    ? workspaceUris
    : typeof workspaceUris === 'string'
      ? [workspaceUris]
      : [];

  const uniqueRoots = [];
  const seenRootKeys = new Set();

  function tryAddRoot(candidate) {
    if (!candidate || typeof candidate !== 'string') return false;
    const parsed = parseWorkspaceRoot(candidate);
    if (!parsed) return false;
    if (isForbiddenSystemPath(parsed) || isDisallowedRootPath(parsed)) return false;

    let realRoot;
    try {
      realRoot = stripExtendedLocalPrefix(realpathSync(parsed));
      const stat = statSync(realRoot);
      if (!stat.isDirectory()) return false;
    } catch {
      return false;
    }

    if (isForbiddenSystemPath(realRoot) || isDisallowedRootPath(realRoot)) return false;

    const key = normalizePathKey(realRoot);
    if (seenRootKeys.has(key)) return true;
    seenRootKeys.add(key);
    uniqueRoots.push(realRoot);
    return true;
  }

  for (const item of rawList) {
    tryAddRoot(item);
  }

  // 当传入的 workspaceUris 为空或没有有效目录时，自动回退到 process.env.WORKSPACE_ROOT
  if (uniqueRoots.length === 0 && process.env.WORKSPACE_ROOT) {
    tryAddRoot(process.env.WORKSPACE_ROOT);
  }

  // 如果同时传入了 options.currentFile，在无可用根目录时支持回退扫描 dirname(options.currentFile)
  if (uniqueRoots.length === 0 && options.currentFile && typeof options.currentFile === 'string') {
    const parsedFile = parseWorkspaceRoot(options.currentFile);
    if (parsedFile) {
      let candidateDir = dirname(parsedFile);
      try {
        const stat = statSync(parsedFile);
        if (stat.isDirectory()) {
          candidateDir = parsedFile;
        }
      } catch {
        // 若目标路径不是已存在文件或 stat 失败，仍尝试以其父目录作为候选
      }
      tryAddRoot(candidateDir);
    }
  }

  const results = [];
  const seenFiles = new Set();
  const visitedDirs = new Set();
  const rootStates = [];
  const scanStartMs = Date.now();

  const isTimeExpired = () => Date.now() - scanStartMs >= MAX_SCAN_MS;

  function enqueueDirectory(state, currentDir, depth) {
    if (visitedDirs.size >= MAX_DIRS_VISITED) return;
    if (isForbiddenSystemPath(currentDir)) return;
    const dirKey = normalizePathKey(currentDir);
    if (visitedDirs.has(dirKey)) return;
    visitedDirs.add(dirKey);
    state.queue.push({ currentDir, depth });
  }

  for (const rootDir of uniqueRoots) {
    const state = {
      rootDir,
      queue: [],
      head: 0,
      collected: 0,
    };
    enqueueDirectory(state, rootDir, 0);
    rootStates.push(state);
  }

  // 第一阶段：为每个工作区根目录预留均等扫描配额，防止前序大目录提前吃光 HARD_COLLECT_CAP
  if (rootStates.length > 0) {
    const perRootBudget = Math.max(1, Math.floor(HARD_COLLECT_CAP / rootStates.length));
    for (const state of rootStates) {
      while (
        state.head < state.queue.length &&
        state.collected < perRootBudget &&
        results.length < HARD_COLLECT_CAP &&
        !isTimeExpired()
      ) {
        const { currentDir, depth } = state.queue[state.head++];
        scanDirectory(state, currentDir, depth, perRootBudget);
      }
    }
  }

  // 第二阶段：若仍有剩余总采集额度，按根目录轮转广度扫描剩余目录
  while (results.length < HARD_COLLECT_CAP && !isTimeExpired()) {
    let progressed = false;
    for (const state of rootStates) {
      if (results.length >= HARD_COLLECT_CAP || isTimeExpired()) break;
      if (state.head < state.queue.length) {
        const { currentDir, depth } = state.queue[state.head++];
        scanDirectory(state, currentDir, depth, HARD_COLLECT_CAP);
        progressed = true;
      }
    }
    if (!progressed) break;
  }

  results.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return selectBalancedResults(results, limit);

  /**
   * 广度优先扫描单个目录：先收录本层文件再将未超深的子目录入队，避免深层大量素材阻塞上层文档发现。
   * @param {{ rootDir: string, queue: Array<{ currentDir: string, depth: number }>, head: number, collected: number }} state
   * @param {string} currentDir
   * @param {number} depth
   * @param {number} collectCap 当前阶段允许该根目录累计采集的上限
   */
  function scanDirectory(state, currentDir, depth, collectCap) {
    if (isTimeExpired()) return;

    let entries;
    try {
      entries = readdirSync(currentDir, { withFileTypes: true });
    } catch {
      return;
    }

    const subDirs = [];
    let inspected = 0;

    for (const entry of entries) {
      if (state.collected >= collectCap || results.length >= HARD_COLLECT_CAP) break;
      if ((inspected & 63) === 0 && isTimeExpired()) break;
      inspected += 1;

      const fullPath = join(currentDir, entry.name);

      // Dirent.isDirectory()/isFile() 对符号链接均返回 false，因此无需逐文件重复 realpathSync
      if (entry.isDirectory()) {
        if (depth < maxDepth && !entry.name.startsWith('.') && !SKIP_DIRS.has(entry.name.toLowerCase())) {
          subDirs.push(fullPath);
        }
        continue;
      }

      if (!entry.isFile()) continue;
      if (isIgnoredTempFile(entry.name)) continue;

      const ext = extname(entry.name).toLowerCase();
      const kind = SUPPORTED_FORMATS.get(ext);
      if (!kind) continue;

      if (isForbiddenSystemPath(fullPath)) continue;

      let stat;
      try {
        stat = statSync(fullPath);
        if (!stat.isFile()) continue;
      } catch {
        continue;
      }

      const fileKey = normalizePathKey(fullPath);
      if (seenFiles.has(fileKey)) continue;
      seenFiles.add(fileKey);

      state.collected += 1;
      results.push({
        path: fullPath,
        name: entry.name,
        ext,
        kind,
        size: stat.size,
        mtimeMs: stat.mtimeMs,
        relPath: relative(state.rootDir, fullPath).split(sep).join('/'),
        workspaceRoot: state.rootDir,
      });
    }

    for (const subDir of subDirs) {
      enqueueDirectory(state, subDir, depth + 1);
    }
  }
}
