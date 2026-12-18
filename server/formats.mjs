/**
 * 服务端格式清单、大小上限、静态 MIME 与流式挂载配置的单一事实源。
 */

export const SUPPORTED_FORMATS = new Map([
  ['.pptx', 'ppt'],
  ['.docx', 'word'],
  ['.xlsx', 'excel'],
  ['.xls', 'excel'],
  ['.csv', 'excel'],
  ['.tsv', 'excel'],
  ['.pdf', 'pdf'],
  ['.mp4', 'mp4'],
  ['.webm', 'mp4'],
  ['.mp3', 'audio'],
  ['.wav', 'audio'],
  ['.m4a', 'audio'],
  ['.ogg', 'audio'],
  ['.flac', 'audio'],
  ['.jpg', 'image'],
  ['.jpeg', 'image'],
  ['.png', 'image'],
  ['.webp', 'image'],
  ['.gif', 'image'],
  ['.svg', 'image'],
  ['.bmp', 'image'],
  ['.ico', 'image'],
  ['.avif', 'image'],
  ['.html', 'html'],
  ['.htm', 'html'],
]);

export const LEGACY_BINARY_FORMATS = new Map([
  [
    '.ppt',
    {
      code: 'UNSUPPORTED_LEGACY_PPT',
      message: '暂不支持旧版二进制 .ppt 格式，请在 PowerPoint 或 WPS 中将其另存为 .pptx 后再预览。',
    },
  ],
  [
    '.doc',
    {
      code: 'UNSUPPORTED_LEGACY_DOC',
      message: '暂不支持旧版二进制 .doc 格式，请在 Word 或 WPS 中将其另存为 .docx 后再预览。',
    },
  ],
]);

/** 60 MB：Excel/PPT/Word 等需一次性载入渲染进程内存解析的格式上限 */
export const PARSE_MAX_FILE_SIZE_BYTES = 60 * 1024 * 1024;
/** 80 MB：其余由 /api/fs/read 直接读取的文件上限 */
export const RAW_MAX_FILE_SIZE_BYTES = 80 * 1024 * 1024;

/** 独立端口流式/静态挂载格式的分级体积上限 */
export const STREAM_MAX_FILE_SIZE_BYTES = Object.freeze({
  pdf: 1024 * 1024 * 1024, // 1 GB
  video: 4 * 1024 * 1024 * 1024, // 4 GB
  audio: 1024 * 1024 * 1024, // 1 GB
  image: 256 * 1024 * 1024, // 256 MB
});

/** SVG 预览沙箱 CSP 响应头，禁止内联脚本与外链请求 */
export const SVG_CSP_HEADER = "default-src 'none'; style-src 'unsafe-inline'; img-src data:";

/** 静态与流式预览服务使用的 MIME 映射表 */
export const STATIC_MIME_TYPES = Object.freeze({
  '.html': 'text/html; charset=utf-8',
  '.htm': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.map': 'application/json; charset=utf-8',
  '.txt': 'text/plain; charset=utf-8',
  '.xml': 'application/xml; charset=utf-8',
  '.csv': 'text/csv; charset=utf-8',
  '.pdf': 'application/pdf',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
  '.ico': 'image/x-icon',
  '.avif': 'image/avif',
  '.mp4': 'video/mp4',
  '.webm': 'video/webm',
  '.mp3': 'audio/mpeg',
  '.wav': 'audio/wav',
  '.m4a': 'audio/mp4',
  '.ogg': 'audio/ogg',
  '.flac': 'audio/flac',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.wasm': 'application/wasm',
});

/** 独立端口四类 Range / 媒体挂载配置（按路由前缀索引） */
export const RANGE_MOUNT_CONFIGS = Object.freeze({
  p: Object.freeze({
    prefix: 'p',
    apiPath: '/api/pdf/mount',
    kind: 'pdf',
    allowedExts: Object.freeze(['.pdf']),
    defaultContentType: 'application/pdf',
    maxBytes: STREAM_MAX_FILE_SIZE_BYTES.pdf,
    invalidCode: 'INVALID_PDF_TARGET',
    invalidMessage: '仅支持挂载 .pdf 文件',
    apiInvalidCode: 'NOT_PDF_FILE',
    apiInvalidMessage: '仅支持将 .pdf 文件挂载到流式预览服务',
    tooLargeMessage: 'PDF 文件体积超过 1GB 预览上限',
    extraHeadersByMime: Object.freeze({}),
  }),
  v: Object.freeze({
    prefix: 'v',
    apiPath: '/api/video/mount',
    kind: 'mp4',
    allowedExts: Object.freeze(['.mp4', '.webm']),
    defaultContentType: 'video/mp4',
    maxBytes: STREAM_MAX_FILE_SIZE_BYTES.video,
    invalidCode: 'INVALID_VIDEO_TARGET',
    invalidMessage: '仅支持挂载 .mp4 或 .webm 视频文件',
    apiInvalidCode: 'NOT_VIDEO_FILE',
    apiInvalidMessage: '仅支持将 .mp4 或 .webm 视频挂载到流式播放服务',
    tooLargeMessage: '视频文件体积超过 4GB 预览上限',
    extraHeadersByMime: Object.freeze({}),
  }),
  a: Object.freeze({
    prefix: 'a',
    apiPath: '/api/audio/mount',
    kind: 'audio',
    allowedExts: Object.freeze(['.mp3', '.wav', '.m4a', '.ogg', '.flac']),
    defaultContentType: 'audio/mpeg',
    maxBytes: STREAM_MAX_FILE_SIZE_BYTES.audio,
    invalidCode: 'INVALID_AUDIO_TARGET',
    invalidMessage: '仅支持挂载 .mp3、.wav、.m4a、.ogg 或 .flac 音频文件',
    apiInvalidCode: 'NOT_AUDIO_FILE',
    apiInvalidMessage: '仅支持将 .mp3、.wav、.m4a、.ogg 或 .flac 音频挂载到流式播放服务',
    tooLargeMessage: '音频文件体积超过 1GB 预览上限',
    extraHeadersByMime: Object.freeze({}),
  }),
  i: Object.freeze({
    prefix: 'i',
    apiPath: '/api/image/mount',
    kind: 'image',
    allowedExts: Object.freeze([
      '.jpg',
      '.jpeg',
      '.png',
      '.webp',
      '.gif',
      '.svg',
      '.bmp',
      '.ico',
      '.avif',
    ]),
    defaultContentType: 'application/octet-stream',
    maxBytes: STREAM_MAX_FILE_SIZE_BYTES.image,
    invalidCode: 'INVALID_IMAGE_TARGET',
    invalidMessage: '仅支持挂载 .jpg、.jpeg、.png、.webp、.gif、.svg、.bmp、.ico 或 .avif 图片文件',
    apiInvalidCode: 'NOT_IMAGE_FILE',
    apiInvalidMessage: '仅支持将 .jpg、.jpeg、.png、.webp、.gif、.svg、.bmp、.ico 或 .avif 图片挂载到预览服务',
    tooLargeMessage: '图片文件体积超过 256MB 预览上限',
    extraHeadersByMime: Object.freeze({
      'image/svg+xml': Object.freeze({
        'Content-Security-Policy': SVG_CSP_HEADER,
      }),
    }),
  }),
});

/**
 * 依据运行平台生成用于去重与比对的路径键（Windows 大小写不敏感）。
 * @param {string} p
 * @param {NodeJS.Platform} [platform]
 * @returns {string}
 */
export function normalizePathKey(p, platform = process.platform) {
  return platform === 'win32' ? p.toLowerCase() : p;
}
