# PROJECT_HANDOFF — Antigravity File Preview (`file-preview`)

> 最后更新：2026-12-26 14:06 | 更新者：Antigravity

---

## 1. 项目概述与背景

**Antigravity File Preview**（插件 ID：`file-preview`，GitHub 仓库：`rimesekai/antigravity-file-preview`）是一款面向 Antigravity 桌面端侧边栏（Aux Pane）的本地高保真文件预览 Sidecar 插件。

项目旨在解决 Antigravity 侧边栏原生缺少富媒体与办公文档预览能力的痛点，在一个零运行时 `node_modules` 依赖的自包含插件包内，统一支持 **25 种本地文件扩展名**（PPT / Word / Excel / CSV / PDF / MP4 / WebM / 音频 5 格式 / 图片 9 格式 / HTML），兼顾大文件 HTTP `206` Range 流式加载、安全边界隔离、自动热刷新、高保真排版还原与中英双语界面。

---

## 2. 硬性约束 (Constraints)

- **单一扩展名与格式事实源**：所有支持格式、MIME、分级体积上限与 Range 挂载配置统一以 `server/formats.mjs` 为准，并必须与 `sidecars/viewer/sidecar.json`、`rules/AGENTS.md`、`skills/file-preview/SKILL.md` 保持 100% 同步（已由 `tests/server.test.mjs` 元数据守卫强制校验）。 `[2026-12-26 14:06 · Antigravity]`
- **版本号单一来源与清单同步**：根目录 `package.json` 与 `plugin.json` 的 `version` 必须完全一致（单元测试守卫校验），`dist/server.mjs` 在构建期由 `scripts/build-server.mjs` 注入 `__PLUGIN_VERSION__`。 `[2026-12-26 14:06 · Antigravity]`
- **官方 `plugin.json` 15 字段白名单与自包含分发**：`plugin.json` 不得引入非白名单顶层键（如 `category`），`suggestedPrompts` 保持 ≤ 3 条、`description` 控制在 400 字符以内；市场扩展元数据独立存放于 `agy-market.json`。运行时不得依赖 `node_modules/`，所有构建产物输出至 `dist/`，Release 资产仅包含运行时文件（由 `scripts/pack-release.mjs` 产出 `dist/file-preview.tar.gz` + `.sha256`）。 `[2026-12-26 14:06 · Antigravity]`
- **Sidecar `plugin://` 协议经典脚本加载约束**：Antigravity Sidecar WebView 对 ES Module `<script type="module">` 存在兼容性限制，`vite.config.ts` 中的 `sidecarClassicHtmlPlugin` 必须将前端产物打包为单文件 IIFE (`dist/app.js`) + `dist/styles.css`，并在 `index.html` 中按 `/styles.css` → `/preload.js` → `/app.js` 经典方式引入。 `[2026-12-26 14:06 · Antigravity]`
- **严守本地路径与跨源安全边界**：
  - 后端拒绝空字节、相对路径、UNC 网络/设备路径、符号链接/目录联接逃逸、危险系统根/盘符根白名单，以及 `.system_generated/logs` 与 `.system_generated/messages`。
  - HTML/PDF/音视频/图片独立本地端口（`127.0.0.1:0`）与 Sidecar 主控台严格跨源隔离；`/m/` 拒绝 `.env`、`.git`、`.ssh`、`.npmrc` 与私钥文件并附加 `Referrer-Policy: no-referrer`；SVG 响应必须携带严格沙箱 `Content-Security-Policy`；PDF 渲染必须向 `pdfjs-dist` 传入 `isEvalSupported: false`（缓解 CVE-2024-4367）。 `[2026-12-26 14:06 · Antigravity]`
- **Agent 规则与侧边栏链接规范**：`rules/AGENTS.md` 与 `skills/file-preview/SKILL.md` 中的侧边栏链接必须固定携带 `?auto_open=false`（`[File Preview](sidecar://file-preview/viewer/?auto_open=false)`），避免对话每次输出时强行弹开用户侧边栏。 `[2026-12-26 14:06 · Antigravity]`
- **CSS 与交互回归红线**：`src/styles/liquid-glass.css` 严禁对数值使用 `light-dark()`（会触发 IACVT 导致毛玻璃 `backdrop-filter` 失效）；`AppearancePopover` 必须使用 `popover="manual"` 避免二次点击闪开。 `[2026-12-26 14:06 · Antigravity]`
- **README 链接规范**：`README.md` 与 `README.en.md` 禁止包含本机 `file:///` 路径，所有 `./` 相对路径必须指向仓库内真实存在的文件（测试守卫校验）。 `[2026-12-26 14:06 · Antigravity]`

---

## 3. 技术栈与运行环境

| 维度 | 选型 / 版本 | 说明 |
| --- | --- | --- |
| 运行时 | Node.js `>= 20`（CI 使用 Node `22`，ESM `"type": "module"`） | 服务端与脚本均使用原生 Node API，无 Express 等重型框架 |
| 语言与构建 | TypeScript `^5.7.0` + Vite `^6.0.0` + esbuild `^0.25.0` | 前端 `vite build` 打成单文件 IIFE，服务端 `esbuild` 打成单文件 `dist/server.mjs`（`sidecar_sdk` 标记为 external） |
| 测试框架 | Node 内置 `node:test` + `node:assert` | 零外部测试依赖，`tests/server.test.mjs` 覆盖服务端、渲染器工具与文档守卫 |
| 核心渲染依赖 | `@aiden0z/pptx-renderer ^1.4.0`、`docx-preview ^0.4.1`、`pdfjs-dist 3.11.174`、`xlsx`（SheetJS CDN `0.20.3`） | 通过 `package.json` `overrides` 锁定 `xlsx 0.20.3` 并令 `@aiden0z/pptx-renderer` 复用同一 `pdfjs-dist` |
| 宿主集成 | Antigravity Sidecar SDK (`sidecar_sdk`) | 运行期由宿主注入 `sidecar_sdk` 与 `/preload.js` |
| 平台支持 | Windows (`win32`) / macOS (`darwin`) / Linux (`linux`) | Windows PowerShell 下需用 `npm.cmd` / `npx.cmd`；安装依赖不要传 `--omit=optional`（`esbuild`/`rollup` 原生二进制在 `optionalDependencies` 中） |

---

## 4. 架构与目录结构

```text
Antigravity-better-sidebar/
├── plugin.json                   # Antigravity 官方插件清单（15 字段白名单）
├── agy-market.json               # AGY Market 社区市场扩展元数据
├── package.json / tsconfig.json / vite.config.ts
├── index.html                    # 前端 HTML 模板
├── rules/AGENTS.md               # 注入给 Agent 的侧边栏预览规则
├── skills/file-preview/SKILL.md  # Agent Skill 使用指南
├── sidecars/viewer/
│   ├── sidecar.json              # Sidecar Aux Pane 视图声明与 25 种扩展名关联
│   └── run.mjs                   # 极简启动器，加载 ../../dist/server.mjs 并处理 SIGINT/SIGTERM
├── server/
│   ├── index.mjs                 # SidecarApp 主入口与 HTTP 路由注册
│   ├── formats.mjs               # 格式清单、体积上限、MIME 与 Range 挂载配置的单一事实源
│   ├── pathSecurity.mjs          # 路径解析、白名单校验、UNC/符号链接/敏感目录防护
│   ├── htmlServer.mjs            # 按需启动的独立本地端口 (127.0.0.1:0) 静态与 Range 206 流式服务
│   └── workspaceScanner.mjs      # 多工作区根目录均衡 BFS 扫描器与中间目录过滤
├── src/
│   ├── main.ts                   # 前端主控（文件切换、状态机、自动刷新轮询、AbortController）
│   ├── components/               # Toolbar / WorkspaceBrowser / AppearancePopover / SelectionToolbar
│   ├── renderers/                # ppt / word / excel / pdf / video / audio / image / html 8 个渲染器 + renderers.css
│   ├── services/                 # sidecarClient（API/事件封装）、themeSync、liquidGlass
│   ├── styles/                   # tokens.css、liquid-glass.css、src/styles.css
│   ├── types/                    # preview.ts、sidecar.d.ts
│   └── utils/                    # docxPaginator / docxPageFields / docxCjkLayout / docxDomUtils /
│                                 # dragPanner / wheelPager / fitWidthLayout / imageLayout /
│                                 # pptConfig / fileMeta / i18n / icons / clipboard / rendererCommon / uiHelpers
├── scripts/
│   ├── build-server.mjs          # esbuild 打包 dist/server.mjs 并复制 dist/pdf.worker.js
│   ├── install-local.mjs         # 部署运行时产物至 ~/.gemini/config/plugins/file-preview/
│   └── pack-release.mjs          # 生成自包含 dist/file-preview.tar.gz 与 .sha256
├── tests/server.test.mjs         # 21 套件 78 项单测、集成测试与元数据/样式/Word 回归守卫
├── dist/                         # 预构建运行时产物（直接提交至仓库，支持克隆即装）
├── assets/                       # logo.svg 与中英文 README 截图
├── examples/                     # file-preview-showcase.pptx 示例课件
└── .github/                      # CI 工作流 (ubuntu + windows, Node 22) 与 Issue/PR 模板
```

### 关键 API 与数据流
- **Sidecar 主服务 (`server/index.mjs`)**：
  - 静态页面路由：`/`、`/index.html`、`/app.js`、`/pdf.worker.js`、`/styles.css`、`/assets/logo.svg`（实例级 `mtimeMs+size` 缓存）。
  - JSON/二进制 API：`GET /api/health`、`POST /api/fs/stat`、`POST /api/fs/read`（解析类 60MB / 普通文本 80MB）、`POST /api/fs/list`、`POST /api/fs/reveal`。
  - 跨源独立端口挂载 API：`POST /api/html/mount` (`/m/`), `POST /api/pdf/mount` (`/p/`, 1GB), `POST /api/video/mount` (`/v/`, 4GB), `POST /api/audio/mount` (`/a/`, 1GB), `POST /api/image/mount` (`/i/`, 256MB)，LRU 最多 32 个挂载条目。
- **双通道读取模型**：
  - **内存解析类**（`.pptx`/`.docx`/`.xlsx`/`.xls`/`.csv`/`.tsv`/HTML 源码）：经 `POST /api/fs/read` 读入前端内存后渲染。
  - **大文件流式/直出类**（`.pdf`/视频/音频/图片/HTML 渲染页）：按需拉起独立本地子端口 `127.0.0.1:0`，通过 HTTP `206 Partial Content` 分片直出，绕过 Sidecar 单次响应 20MB 内存与传输限制。

---

## 5. 快速启动与验证

无需外部 `.env` 环境变量（服务端仅可选读取宿主注入的 `WORKSPACE_ROOT` 作为工作区扫描回退根）。

### Windows PowerShell（推荐命令）
```powershell
# 安装依赖（保留 optionalDependencies）
npm.cmd install --registry=https://registry.npmmirror.com

# 全量校验：TypeScript 类型检查 + 单元测试 + 前后端构建
npx.cmd tsc --noEmit
npm.cmd test
npm.cmd run build

# 打包 AGY Market / GitHub Release 自包含压缩包与 SHA-256
npm.cmd run pack:release

# 部署到本机 Antigravity 全局插件目录 (~/.gemini/config/plugins/file-preview/)
npm.cmd run install:local
```

### macOS / Linux
```bash
npm install
npx tsc --noEmit
npm test
npm run build
npm run pack:release
node scripts/install-local.mjs
```

### GitHub Release 发布约定
- 标签格式：`vX.Y.Z`（如 `v1.0.0`）。
- Release 必须附带 `dist/file-preview.tar.gz` 与 `dist/file-preview.tar.gz.sha256` 两个资产（由 `agy-market.json` 的 `releaseAsset: "file-preview.tar.gz"` 约定）。

---

## 6. 当前进度与半成品现场 (Progress & Half-done State)

- **项目整体状态**：**已达到 `v1.0.0` 正式稳定收官态**，无任何半成品文件、未接通逻辑或遗留 `TODO`/`FIXME`。 `[2026-12-26 14:06 · Antigravity]`
- **已验证通过的核心能力**：
  - 全 8 大类 25 种扩展名的高保真渲染、原地自动刷新（保留页码/工作表/缩放/滚动/搜索高亮）与自动错误恢复。 `[2026-12-26 14:06 · Antigravity]`
  - Word (`.docx`) 深度排版引擎：无预渲染分页符几何自动分页、中文字符/行单位缩进、`keepNext` 与图注粘连、大表格行内块级切分、跨页重复 `tblHeader`、本地化中文字体行高校准、页面底色保留、`PAGE`/`NUMPAGES`/`SECTIONPAGES` 动态页码域与制表位重算。 `[2026-12-26 14:06 · Antigravity]`
  - 安全与性能加固（`v0.5.8` 全仓深度审计）：路径穿越/UNC/TOCTOU/敏感文件拦截、Range 流式 FD 及时销毁、`AbortController` 防竞态、PDF 双缓冲 Canvas 零泄漏回收、Excel 总单元格预算防宽表爆炸、Liquid Glass 五层滤镜与物理动效。 `[2026-12-26 14:06 · Antigravity]`
  - 自动化守卫：`npx tsc --noEmit` 零报错、`npm test`（21 个套件共 78 项测试）100% 通过、GitHub Actions CI（Ubuntu + Windows, Node 22）配置完整。 `[2026-12-26 14:06 · Antigravity]`
- **未完成 / 半成品项**：无。 `[2026-12-26 14:06 · Antigravity]`

---

## 7. 关键决策与已否决方案 (Decisions & Rejected Approaches)

### 核心架构决策
- **独立本地端口 (`127.0.0.1:0`) 承载 HTML 与大文件 Range 流式传输**：同时解决两大问题——一是让 HTML 预览与 Sidecar 主控台严格跨源隔离并完整加载相对资源；二是让 >20MB PDF/视频/音频走 HTTP `206` 分片直出，避免 Sidecar RPC/桥接通道大包 OOM。 `[2026-12-26 14:06 · Antigravity]`
- **预构建产物 `dist/` 直接入库**：让用户在克隆仓库后无需安装 `node_modules` 或配置编译环境，一条 `node scripts/install-local.mjs` 即可完成离线部署。 `[2026-12-26 14:06 · Antigravity]`
- **默认直接选字 + 空白处拖拽平移 (`dragPanner`)**：不设易误触的“选字模式/抓手模式”切换按钮；放大状态下悬停文字自动切回选字光标放行左键划选，空白处左键或任意位置中键拖拽平移，兼顾阅读与复制效率。 `[2026-12-26 14:06 · Antigravity]`
- **Windows 下 Release 打包强制优先调用 `System32\tar.exe` (`bsdtar`)**：避免命中 Git/MSYS GNU `tar` 将 `C:\...` 盘符误解析为远程主机地址。 `[2026-12-26 14:06 · Antigravity]`

### 已否决方案 (Rejected Approaches)
- **~~使用浏览器原生 PDF `<iframe>` 预览 PDF~~**：在 Antigravity Electron 侧边栏容器下原生 PDF iframe 无法正常展示，已于早期版本彻底移除，改用 `pdfjs-dist` Canvas + 透明文本层 + 本地 HTTP Range 流式加载。 `[2026-12-26 14:06 · Antigravity]`
- **~~在浏览器端硬解析旧版二进制 `.ppt` / `.doc`~~**：OLE2 复合二进制格式在浏览器端解析复杂度高且还原度极差，已明确在 `server/formats.mjs` 返回 `415` 友好中文提示，引导用户另存为 `.pptx` / `.docx`。 `[2026-12-26 14:06 · Antigravity]`
- **~~仅依赖 `docx-preview` 默认行高与 `<w:lastRenderedPageBreak/>` 分页~~**：`python-docx`/Pandoc/WPS 生成的文档常缺预渲染分页符，且 CSS 无单位行距与 Word 单倍行框存在 `1.3x` 基准偏差；已改为自研 `docxPaginator` + `docxCjkLayout` + `docxPageFields` 三段式后处理管道。 `[2026-12-26 14:06 · Antigravity]`
- **~~对 `liquid-glass.css` 中的数值 Token 使用 `light-dark()`~~**：CSS Color 5 `light-dark()` 仅支持 `<color>` 值，用于数字会触发 IACVT 导致整条 `backdrop-filter` 失效；已改用主题类/自定义属性分支，并由单元测试永久守卫。 `[2026-12-26 14:06 · Antigravity]`
- **~~在 `AppearancePopover` 中使用 `popover="auto"`~~**：点击触发按钮关闭面板时会先被浏览器 light-dismiss 关闭，随后 `click` 事件再次打开造成“二次点击闪开”；已改用 `popover="manual"` + 自管外部点击/ESC 关闭。 `[2026-12-26 14:06 · Antigravity]`
- **~~依赖 `package.json` 源码归档直接分发给 AGY Market~~**：会触发 `ERR_UNBUNDLED_NPM_DEPS`；已改用 `scripts/pack-release.mjs` 单独打包不含 `package.json` 与 `node_modules` 的自包含 `file-preview.tar.gz`。 `[2026-12-26 14:06 · Antigravity]`

---

## 8. 后续待办与接手建议 (Next Steps for Next Agent)

- **接手先跑守卫**：任何改动前先执行 `npx tsc --noEmit && npm test`，修改任何源码后务必同步 `npm run build` 更新 `dist/`，再运行 `npm run pack:release` 与 `npm run install:local` 验证离线运行时包。 `[2026-12-26 14:06 · Antigravity]`
- **已知上游边界与潜在演进方向**：
  1. **上游依赖安全追踪**：`@aiden0z/pptx-renderer` 处理 `.pptx` 嵌套 PDF 时沿用其默认 `getDocument` 参数；`pdfjs-dist` 停留在 `3.11.174` 以保证与 `@aiden0z/pptx-renderer` 的兼容性（通过 `package.json` `overrides` 锁定），若未来升级 `pdfjs-dist` v4+ 需同步验证 PPT 渲染器兼容性及 `dist/pdf.worker.js` 路径（v4 改为 `.mjs`）。 `[2026-12-26 14:06 · Antigravity]`
  2. **扩展新格式的标准清单**：若需新增格式（如 `.md`、`.epub`、`.psd` 等），按以下顺序一次配齐即可通过全部守卫测试：`server/formats.mjs` → `sidecars/viewer/sidecar.json` → `src/types/preview.ts` → `src/renderers/` + `src/main.ts` → `src/utils/fileMeta.ts` / `i18n.ts` → `rules/AGENTS.md` & `skills/file-preview/SKILL.md` → `tests/server.test.mjs`。 `[2026-12-26 14:06 · Antigravity]`
  3. **多平台宿主兼容**：若 Antigravity 未来升级 Sidecar SDK（如变更 `preload.js` API、Aux Pane 注入方式或 `plugin.json` 字段规范），优先核查 `sidecars/viewer/run.mjs`、`src/services/sidecarClient.ts`、`vite.config.ts` 与 `plugin.json`。 `[2026-12-26 14:06 · Antigravity]`
