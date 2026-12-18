/**
 * 打包用于 GitHub Release 与 AGY Market 分发的自包含压缩包 `dist/file-preview.tar.gz`
 * 及对应的 SHA-256 校验文件 `dist/file-preview.tar.gz.sha256`。
 * 仅包含插件运行时文件，不包含 `package.json`、源码、测试及 `node_modules`。
 */
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const rootDir = resolve(__dirname, '..');
const outDir = join(rootDir, 'dist');
const tarName = 'file-preview.tar.gz';
const tarPath = join(outDir, tarName);
const shaPath = join(outDir, `${tarName}.sha256`);

const runtimeEntries = [
  'plugin.json',
  'agy-market.json',
  'assets',
  'rules',
  'skills',
  'sidecars',
  'dist',
  'README.md',
  'README.en.md',
  'LICENSE',
];

for (const entry of runtimeEntries) {
  const srcPath = join(rootDir, entry);
  if (!existsSync(srcPath)) {
    console.error(`[pack:release] 缺少必需文件或目录: ${srcPath}，请先运行 npm run build。`);
    process.exit(1);
  }
}

/**
 * 解析当前平台的 tar 可执行文件路径：
 * Windows 下优先使用 System32 内置 bsdtar，避免命中 Git/MSYS GNU tar 将盘符解析为远程主机。
 * @returns {string}
 */
function resolveTarExecutable() {
  if (process.platform === 'win32' && process.env.SystemRoot) {
    const systemTar = join(process.env.SystemRoot, 'System32', 'tar.exe');
    if (existsSync(systemTar)) {
      return systemTar;
    }
  }
  return 'tar';
}

const stageDir = mkdtempSync(join(tmpdir(), 'file-preview-pack-'));

try {
  for (const entry of runtimeEntries) {
    cpSync(join(rootDir, entry), join(stageDir, entry), {
      recursive: true,
      dereference: true,
      filter: (src) => !src.endsWith('.tar.gz') && !src.endsWith('.sha256') && !src.endsWith('.DS_Store'),
    });
  }

  mkdirSync(outDir, { recursive: true });
  rmSync(tarPath, { force: true });
  execFileSync(resolveTarExecutable(), ['-C', stageDir, '-czf', tarPath, ...runtimeEntries], {
    stdio: 'inherit',
  });

  const buf = readFileSync(tarPath);
  const sha256 = createHash('sha256').update(buf).digest('hex');
  writeFileSync(shaPath, `${sha256}  ${tarName}\n`, 'utf8');

  console.log(`[pack:release] 已生成 ${tarPath} (${buf.length} bytes, sha256=${sha256})`);
} finally {
  rmSync(stageDir, { recursive: true, force: true });
}
