import {
  DOCX_SECTION_END_CLASS_PREFIX,
  getPageSections,
  resolveSectionIndexStep,
  xmlAttr,
  xmlChildElements,
  xmlFirstChild,
  xmlLocalName,
  type XmlElementLike,
} from './docxDomUtils';

export const DOCX_KEEP_NEXT_CLASS = 'fp-docx-keep-next';
export const DOCX_KEEP_LINES_CLASS = 'fp-docx-keep-lines';
export const DOCX_TBL_HEADER_CLASS = 'fp-docx-tbl-header';
export const DOCX_TR_CANT_SPLIT_CLASS = 'fp-docx-tr-cant-split';
export const DOCX_CONTINUED_PARA_CLASS = 'fp-docx-continued-para';

const DEFAULT_PT_TO_PX = 96 / 72;
const WORD_AUTO_LINE_HEIGHT_RATIO = 1.3;
const SECTION_OVERFLOW_TOLERANCE_PX = 6;
const RENDERED_BREAK_OVERFLOW_RATIO = 1.28;
const FIT_TOLERANCE_PX = 1;
const MIN_SPLIT_HEIGHT_PX = 36;
const INTRA_ROW_MIN_TALL_ROW_PX = 180;
const INTRA_ROW_TALL_PAGE_RATIO = 0.35;
const MAX_TABLE_SPLIT_DEPTH = 4;
const MAX_KEEP_NEXT_GROUP_SIZE = 3;
const MEDIA_READY_TIMEOUT_MS = 1500;
const INDIVISIBLE_SELECTOR = 'img, svg, canvas, table, video, audio, iframe, object, embed';
const MEDIA_ONLY_SELECTOR = 'img, svg, canvas';
const UNITLESS_LINE_HEIGHT_VALUE_RE = /^\d+(?:\.\d+)?$/;
const STYLE_UNITLESS_LINE_HEIGHT_RE = /(line-height\s*:\s*)(\d+(?:\.\d+)?)(\s*(?:;|(?=\})))/gi;
const DOC_DEFAULT_P_LINE_HEIGHT_RE = /\.docx\s+p\s*\{[^}]*?line-height\s*:\s*(\d+(?:\.\d+)?)\s*(?:;|(?=\}))/i;
const CJK_CHAR_RE = /[\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uac00-\ud7af]/;
const LEGACY_CJK_FONT_RE =
  /simsun|nsimsun|simhei|kaiti|fangsong|stheiti|stsong|stkaiti|stfangsong|stzhongsong|stxihei|stxingkai|stxinwei|stliti|lisu|youyuan|mingliu|pmingliu|dfkai|fz(?:song|shusong|xiaobiaosong|fangsong|kaiti|heiti)|宋体|新宋体|黑体|楷体|仿宋|华文(?:宋体|仿宋|楷体|黑体|细黑|中宋|行楷|新魏|隶书)|隶书|幼圆|标楷体|细明体|新细明体|方正(?:书宋|小标宋|仿宋|楷体|黑体|宋|黑)/i;
const CJK_FONT_RE =
  /cjk|yahei|pingfang|noto\s*(?:sans|serif|mono).*?(?:sc|tc|jp|kr|cjk)|source\s*han|dengxian|yu\s*gothic|yu\s*mincho|meiryo|ms\s*(?:mincho|gothic)|malgun|batang|hiragino|微软雅黑|微软正黑体|等线|苹方|思源黑体|思源宋体|冬青黑体/i;
const LINE_HEIGHT_NORMALIZED_ATTR = 'data-fp-lh-normalized';

export interface DocxPaginationSectionMeta {
  sectProps: any;
}

export interface DocxPaginationMeta {
  hasLastRenderedPageBreak: boolean;
  evenAndOddHeaders: boolean;
  sectionMetas: DocxPaginationSectionMeta[];
}

export interface HeaderFooterTemplatePair {
  header: HTMLElement | null;
  footer: HTMLElement | null;
}

export interface DocxHeaderFooterTemplates {
  first?: HeaderFooterTemplatePair;
  even?: HeaderFooterTemplatePair;
  default?: HeaderFooterTemplatePair;
}

export interface BlockBoxMetrics {
  height: number;
  marginTop: number;
  marginBottom: number;
}

export interface DocxPaginationMeasurer {
  getSectionMinHeightPx(section: HTMLElement): number;
  getSectionHeightPx(section: HTMLElement): number;
  getMaxArticleHeightPx(section: HTMLElement, pageMinHeightPx: number): number;
  getArticleColumnCount(article: HTMLElement): number;
  measureBlock(block: HTMLElement, section: HTMLElement): BlockBoxMetrics;
  splitParagraph(
    para: HTMLElement,
    availableHeightPx: number,
    section: HTMLElement,
    allowEmptyPageSplit: boolean,
  ): { head: HTMLElement; tail: HTMLElement } | null;
  splitTable(
    table: HTMLElement,
    availableHeightPx: number,
    section: HTMLElement,
    isPageEmpty: boolean,
    maxArticleHeightPx?: number,
  ): { head: HTMLElement; tail: HTMLElement } | null;
}

export interface PaginateDocxOptions {
  renderHeaderFooterTemplates?: (sectProps: any) => Promise<DocxHeaderFooterTemplates | null>;
  measurer?: DocxPaginationMeasurer;
  isCancelled?: () => boolean;
}

function appendClassName(node: { className?: string }, cls: string): void {
  const existing = (node.className ?? '').trim();
  if (!existing) {
    node.className = cls;
    return;
  }
  const parts = existing.split(/\s+/);
  if (!parts.includes(cls)) {
    node.className = `${existing} ${cls}`;
  }
}

function resolveStyleKeepFlags(
  styleName: string | undefined,
  styleMap: Map<string, any>,
  defaultParaStyleId: string | undefined,
): { keepNext?: boolean; keepLines?: boolean } {
  let keepNext: boolean | undefined;
  let keepLines: boolean | undefined;
  const seen = new Set<string>();

  const walk = (startId?: string) => {
    let curr = startId;
    while (curr && !seen.has(curr)) {
      seen.add(curr);
      const st = styleMap.get(curr);
      if (!st) break;
      const pProps = st.paragraphProps;
      if (pProps) {
        if (keepNext === undefined && typeof pProps.keepNext === 'boolean') {
          keepNext = pProps.keepNext;
        }
        if (keepLines === undefined && typeof pProps.keepLines === 'boolean') {
          keepLines = pProps.keepLines;
        }
      }
      if (keepNext !== undefined && keepLines !== undefined) return;
      curr = st.basedOn;
    }
  };

  if (styleName) {
    walk(styleName);
  }
  if (defaultParaStyleId && !seen.has(defaultParaStyleId)) {
    walk(defaultParaStyleId);
  }
  return { keepNext, keepLines };
}

interface XmlTrRowFlags {
  cantSplit: boolean;
  tblHeader: boolean;
}

interface CollectedXmlTables {
  mainTables: XmlTrRowFlags[][];
  txbxTables: XmlTrRowFlags[][];
}

function isXmlTrPrFlagEnabled(prop: XmlElementLike): boolean {
  const val = xmlAttr(prop, ['w:val', 'val']);
  const lowered = val?.trim().toLowerCase();
  return lowered !== '0' && lowered !== 'false' && lowered !== 'off';
}

function parseXmlTrFlags(trEl: XmlElementLike): XmlTrRowFlags {
  let cantSplit = false;
  let tblHeader = false;
  for (const ch of xmlChildElements(trEl, 'trPr')) {
    for (const prop of xmlChildElements(ch)) {
      const propName = xmlLocalName(prop);
      if (propName === 'cantSplit') {
        cantSplit = isXmlTrPrFlagEnabled(prop);
      } else if (propName === 'tblHeader') {
        tblHeader = isXmlTrPrFlagEnabled(prop);
      }
    }
  }
  return { cantSplit, tblHeader };
}

function shouldSkipXmlNode(name: string): boolean {
  return name === 'del' || name === 'moveFrom' || name.endsWith('PrChange');
}

function collectXmlTableRowFlags(doc: any): CollectedXmlTables {
  const mainTables: XmlTrRowFlags[][] = [];
  const txbxTables: XmlTrRowFlags[][] = [];

  const rootEl = doc?.documentPart?._xmlDocument?.firstElementChild as XmlElementLike | undefined;
  if (!rootEl) return { mainTables, txbxTables };

  const xmlBody = xmlFirstChild(rootEl, 'body');
  if (!xmlBody) return { mainTables, txbxTables };

  const collectDirectRowsOfTable = (
    container: XmlElementLike,
    rowsOut: XmlTrRowFlags[],
    rowElsOut: XmlElementLike[],
  ): void => {
    for (const ch of xmlChildElements(container)) {
      const name = xmlLocalName(ch);
      if (shouldSkipXmlNode(name)) continue;
      if (name === 'AlternateContent') {
        // 与 docx-preview 一致：仅走 Fallback 分支
        const fallback = xmlFirstChild(ch, 'Fallback');
        if (fallback) collectDirectRowsOfTable(fallback, rowsOut, rowElsOut);
        continue;
      }
      if (name === 'tr') {
        rowsOut.push(parseXmlTrFlags(ch));
        rowElsOut.push(ch);
        continue;
      }
      if (name === 'sdt') {
        const sdtContent = xmlFirstChild(ch, 'sdtContent');
        if (sdtContent) collectDirectRowsOfTable(sdtContent, rowsOut, rowElsOut);
        continue;
      }
      if (name === 'ins' || name === 'customXml') {
        collectDirectRowsOfTable(ch, rowsOut, rowElsOut);
      }
    }
  };

  const walkXml = (el: XmlElementLike, inTextBox: boolean): void => {
    for (const ch of xmlChildElements(el)) {
      const name = xmlLocalName(ch);
      if (shouldSkipXmlNode(name)) continue;
      if (name === 'AlternateContent') {
        const fallback = xmlFirstChild(ch, 'Fallback');
        if (fallback) walkXml(fallback, inTextBox);
        continue;
      }
      if (name === 'txbxContent') {
        walkXml(ch, true);
        continue;
      }
      if (name === 'tbl') {
        const rowFlags: XmlTrRowFlags[] = [];
        const rowEls: XmlElementLike[] = [];
        collectDirectRowsOfTable(ch, rowFlags, rowEls);
        (inTextBox ? txbxTables : mainTables).push(rowFlags);
        // 按文档前序继续扫描各单元格内可能嵌套的表格
        for (const trEl of rowEls) {
          walkXml(trEl, inTextBox);
        }
        continue;
      }
      walkXml(ch, inTextBox);
    }
  };

  walkXml(xmlBody, false);
  return { mainTables, txbxTables };
}

function applyXmlRowFlagsToTables(
  astTables: Array<Array<Record<string, any>>>,
  xmlTables: XmlTrRowFlags[][],
): void {
  if (astTables.length === 0 || xmlTables.length === 0) return;

  if (astTables.length === xmlTables.length) {
    for (let t = 0; t < astTables.length; t += 1) {
      const astRows = astTables[t];
      const xmlRows = xmlTables[t];
      if (astRows.length !== xmlRows.length) continue;
      for (let r = 0; r < astRows.length; r += 1) {
        if (xmlRows[r].cantSplit) {
          appendClassName(astRows[r], DOCX_TR_CANT_SPLIT_CLASS);
        }
        if (xmlRows[r].tblHeader) {
          appendClassName(astRows[r], DOCX_TBL_HEADER_CLASS);
        }
      }
    }
    return;
  }

  // 若表数量出现偶发失配，按顺序贪心匹配行数一致的表，防止单表异常拖垮整篇文档
  let xmlCursor = 0;
  for (const astRows of astTables) {
    for (let j = xmlCursor; j < xmlTables.length; j += 1) {
      if (xmlTables[j].length === astRows.length) {
        for (let r = 0; r < astRows.length; r += 1) {
          if (xmlTables[j][r].cantSplit) {
            appendClassName(astRows[r], DOCX_TR_CANT_SPLIT_CLASS);
          }
          if (xmlTables[j][r].tblHeader) {
            appendClassName(astRows[r], DOCX_TBL_HEADER_CLASS);
          }
        }
        xmlCursor = j + 1;
        break;
      }
    }
  }
}

/**
 * 在 docx-preview parseAsync 之后、preprocessDocxPageFields 之前采集分页所需的文档元数据：
 * 1. 检测文档正文是否包含 Word 预渲染分页符 (<w:lastRenderedPageBreak/>)；
 * 2. 将段落 keepNext / keepLines（含样式继承链）与表格行 tblHeader / cantSplit 转为 DOM 标记类名；
 * 3. 按分节顺序采集每个分节的 sectProps 及奇偶页配置。
 */
export function collectDocxPaginationMeta(doc: any): DocxPaginationMeta {
  const sectionMetas: DocxPaginationSectionMeta[] = [];
  const evenAndOddHeaders = Boolean(doc?.settingsPart?.settings?.evenAndOddHeaders);
  let hasLastRenderedPageBreak = false;

  if (!doc || typeof doc !== 'object') {
    return { hasLastRenderedPageBreak, evenAndOddHeaders, sectionMetas };
  }

  const styleMap = new Map<string, any>();
  let defaultParaStyleId: string | undefined;
  const styles = doc.stylesPart?.styles;
  if (Array.isArray(styles)) {
    for (const st of styles) {
      if (!st?.id) continue;
      styleMap.set(st.id, st);
      if (st.isDefault && (st.target === 'p' || st.target == null) && !defaultParaStyleId) {
        defaultParaStyleId = st.id;
      }
    }
  }

  const astMainTables: Array<Array<Record<string, any>>> = [];
  const astTxbxTables: Array<Array<Record<string, any>>> = [];
  const visited = new WeakSet<object>();
  const walkBody = (node: unknown, inTable = false, inTextBox = false): void => {
    if (!node || typeof node !== 'object' || visited.has(node)) return;
    visited.add(node);

    if (Array.isArray(node)) {
      for (const item of node) walkBody(item, inTable, inTextBox);
      return;
    }

    const rec = node as Record<string, any>;
    const nextInTextBox = inTextBox || rec.type === 'vmlElement';
    if (rec.type === 'break' && rec.break === 'lastRenderedPageBreak' && !inTable) {
      hasLastRenderedPageBreak = true;
    } else if (rec.type === 'paragraph') {
      const inherited = resolveStyleKeepFlags(rec.styleName, styleMap, defaultParaStyleId);
      const keepNext = typeof rec.keepNext === 'boolean' ? rec.keepNext : Boolean(inherited.keepNext);
      const keepLines = typeof rec.keepLines === 'boolean' ? rec.keepLines : Boolean(inherited.keepLines);
      if (keepNext) {
        appendClassName(rec, DOCX_KEEP_NEXT_CLASS);
      }
      if (keepLines) {
        appendClassName(rec, DOCX_KEEP_LINES_CLASS);
      }
    } else if (rec.type === 'table' && Array.isArray(rec.children)) {
      const directRows = rec.children.filter(
        (ch: any) => ch && typeof ch === 'object' && ch.type === 'row',
      ) as Array<Record<string, any>>;
      (nextInTextBox ? astTxbxTables : astMainTables).push(directRows);
    } else if (rec.type === 'row') {
      if (rec.isHeader === true) {
        appendClassName(rec, DOCX_TBL_HEADER_CLASS);
      }
    }

    if (Array.isArray(rec.children)) {
      const nextInTable = inTable || rec.type === 'table';
      for (const child of rec.children) walkBody(child, nextInTable, nextInTextBox);
    }
  };

  const body = doc.documentPart?.body;
  if (body) {
    walkBody(body);
    const { mainTables, txbxTables } = collectXmlTableRowFlags(doc);
    applyXmlRowFlagsToTables(astMainTables, mainTables);
    if (astTxbxTables.length === txbxTables.length) {
      applyXmlRowFlagsToTables(astTxbxTables, txbxTables);
    }
    if (Array.isArray(body.children)) {
      for (const child of body.children) {
        if (child?.type === 'paragraph' && child.sectionProps) {
          sectionMetas.push({ sectProps: child.sectionProps });
        }
      }
    }
    if (body.props) {
      sectionMetas.push({ sectProps: body.props });
    }
  }

  return {
    hasLastRenderedPageBreak,
    evenAndOddHeaders,
    sectionMetas,
  };
}

function hasMediaDescendant(el: HTMLElement): boolean {
  if (typeof el.querySelector === 'function') {
    return Boolean(el.querySelector(MEDIA_ONLY_SELECTOR));
  }
  return false;
}

function hasIndivisibleDescendant(el: HTMLElement): boolean {
  if (typeof el.querySelector === 'function') {
    return Boolean(el.querySelector(INDIVISIBLE_SELECTOR));
  }
  return false;
}

function isImageOnlyParagraph(el: HTMLElement): boolean {
  if (el.tagName?.toUpperCase() !== 'P') return false;
  if (!hasMediaDescendant(el)) return false;
  const text = (el.textContent ?? '').replace(/[\s\u00a0\u200B\uFEFF]/g, '');
  return text.length === 0;
}

function isShortCaptionLikeParagraph(
  el: HTMLElement,
  metric: BlockBoxMetrics,
  maxArticleHeightPx: number,
): boolean {
  if (el.tagName?.toUpperCase() !== 'P') return false;
  if (hasIndivisibleDescendant(el)) return false;
  return metric.height <= Math.min(120, maxArticleHeightPx * 0.18);
}

function normalizeVmlColor(raw: string | null): string | null {
  if (!raw) return null;
  const trimmed = raw.trim();
  if (!trimmed || trimmed.toLowerCase() === 'auto' || trimmed.toLowerCase() === 'none') {
    return null;
  }
  if (/^[0-9a-fA-F]{6}$/.test(trimmed)) {
    return `#${trimmed}`;
  }
  return trimmed;
}

/**
 * 修正并补全 docx-preview 解析 <w:background> 时的页面背景色：
 * 1. 当 <w:background w:color="auto"/> 时，docx-preview 会错误将其映射为 'black'，此处清理以保持白纸底色；
 * 2. 若 <w:background> 仅通过子元素 <v:background fillcolor="..."/> 指定底色，则补齐到 body.cssStyle['background-color']。
 */
export function sanitizeDocxPageBackground(doc: any): void {
  const body = doc?.documentPart?.body;
  if (!body || typeof body !== 'object') return;

  const rootEl = doc?.documentPart?._xmlDocument?.firstElementChild as XmlElementLike | undefined;
  if (!rootEl) return;

  const bgEl = xmlFirstChild(rootEl, 'background');
  if (!bgEl) return;

  if (!body.cssStyle || typeof body.cssStyle !== 'object') {
    body.cssStyle = {};
  }

  const wColor = xmlAttr(bgEl, ['w:color', 'color']);
  if (wColor?.trim().toLowerCase() === 'auto' && body.cssStyle['background-color'] === 'black') {
    delete body.cssStyle['background-color'];
  }

  if (!body.cssStyle['background-color']) {
    for (const child of xmlChildElements(bgEl, 'background')) {
      const fillColor = normalizeVmlColor(xmlAttr(child, ['fillcolor']));
      if (fillColor) {
        body.cssStyle['background-color'] = fillColor;
        break;
      }
    }
  }
}

function batchMeasureFontNormalRatios(
  stageEl: HTMLElement,
  fontFamilies: Iterable<string>,
  cache: Map<string, number>,
): void {
  if (typeof document === 'undefined' || typeof document.createElement !== 'function') {
    return;
  }
  const missing: string[] = [];
  for (const ff of fontFamilies) {
    if (ff && !cache.has(ff)) {
      missing.push(ff);
    }
  }
  if (missing.length === 0) return;

  const container = document.createElement('div');
  container.style.position = 'absolute';
  container.style.visibility = 'hidden';
  container.style.pointerEvents = 'none';
  container.style.left = '-99999px';
  container.style.top = '0';

  const probes: Array<{ fontFamily: string; el: HTMLElement }> = [];
  for (const fontFamily of missing) {
    const probe = document.createElement('span');
    probe.style.display = 'inline-block';
    probe.style.fontFamily = fontFamily;
    probe.style.fontSize = '100px';
    probe.style.lineHeight = 'normal';
    probe.textContent = 'Ag';
    container.appendChild(probe);
    probes.push({ fontFamily, el: probe });
  }

  stageEl.appendChild(container);
  try {
    for (const { fontFamily, el } of probes) {
      const h = el.getBoundingClientRect?.().height ?? 0;
      if (Number.isFinite(h) && h >= 50) {
        cache.set(fontFamily, h / 100);
      }
    }
  } finally {
    container.remove();
  }
}

/**
 * 判断将主 span 的 fontSize / fontFamily 同步到 <p> 是否会污染继承文本：
 * 若 <p> 存在直接非空文本节点，或存在未声明显式 inline fontSize / fontFamily 的非空文本子节点，
 * 则禁止同步对应属性，防止混合字号段落把普通正文放大成大号强调词。
 */
function analyzeParagraphFontSyncSafety(p: HTMLElement): {
  canSyncFontSize: boolean;
  canSyncFontFamily: boolean;
} {
  let hasNonEmptyText = false;
  let canSyncFontSize = true;
  let canSyncFontFamily = true;

  const walk = (node: Node, hasSizeAncestor: boolean, hasFamilyAncestor: boolean): void => {
    if (!canSyncFontSize && !canSyncFontFamily) return;
    if (node.nodeType === 3) {
      if ((node.nodeValue ?? '').trim().length > 0) {
        hasNonEmptyText = true;
        if (!hasSizeAncestor) canSyncFontSize = false;
        if (!hasFamilyAncestor) canSyncFontFamily = false;
      }
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as HTMLElement;
    const tag = el.tagName?.toUpperCase();
    if (tag === 'STYLE' || tag === 'SCRIPT' || tag === 'NOSCRIPT' || tag === 'MATH' || tag === 'SVG') {
      return;
    }

    const nextSize = hasSizeAncestor || Boolean(el.style?.fontSize?.trim());
    const nextFamily = hasFamilyAncestor || Boolean(el.style?.fontFamily?.trim());
    const childNodes = el.childNodes;
    if (!childNodes) return;
    for (let i = 0; i < childNodes.length; i += 1) {
      walk(childNodes[i], nextSize, nextFamily);
      if (!canSyncFontSize && !canSyncFontFamily) return;
    }
  };

  const childNodes = p.childNodes;
  if (childNodes) {
    for (let i = 0; i < childNodes.length; i += 1) {
      walk(childNodes[i], false, false);
      if (!canSyncFontSize && !canSyncFontFamily) break;
    }
  }

  if (!hasNonEmptyText) {
    return { canSyncFontSize: false, canSyncFontFamily: false };
  }
  return { canSyncFontSize, canSyncFontFamily };
}

function getParagraphDominantFont(p: HTMLElement): { fontSizePx: number; fontFamily: string } | null {
  if (typeof p.querySelectorAll !== 'function') return null;
  const spans = Array.from(p.querySelectorAll<HTMLElement>('span'));
  let maxAnyFs = 0;
  let maxAnyFont = '';
  let maxMainFs = 0;
  let maxMainFont = '';

  for (const sp of spans) {
    const txt = sp.textContent ?? '';
    if (txt.length === 0) continue;
    const scs = getSafeComputedStyle(sp);
    if (!scs) continue;
    const sfs = Number.parseFloat(scs.fontSize);
    if (!Number.isFinite(sfs) || sfs <= 0) continue;
    if (sfs > maxAnyFs) {
      maxAnyFs = sfs;
      maxAnyFont = scs.fontFamily;
    }
    const vAlign = scs.verticalAlign;
    const isScript = vAlign === 'super' || vAlign === 'sub' || Boolean(sp.closest?.('sup, sub'));
    if (!isScript && sfs > maxMainFs) {
      maxMainFs = sfs;
      maxMainFont = scs.fontFamily;
    }
  }

  if (maxMainFs > 0) {
    return { fontSizePx: maxMainFs, fontFamily: maxMainFont };
  }
  if (maxAnyFs > 0) {
    return { fontSizePx: maxAnyFs, fontFamily: maxAnyFont };
  }
  return null;
}

function hasNamedDocxStyleClass(p: HTMLElement): boolean {
  const classes = p.classList ? Array.from(p.classList) : (p.className ?? '').split(/\s+/);
  return classes.some((cls) => cls.startsWith('docx_') && cls !== 'docx');
}

/**
 * 修正 docx-preview 将 Word <w:spacing w:lineRule="auto"/> 直接映射为 CSS 无单位 line-height 造成的行高偏差：
 * - 非浏览器测试环境回退使用 1.3 倍系数保持兼容性；
 * - 在真实浏览器 DOM 中先采集段落原始样式快照与默认段落行高，修正 <p> 继承宿主 13px 字号导致的 strut 撑高，
 *   再结合字体自身 normal 行高与 CJK 排版系数校准实际行距，同时对未显式设行距的表格单元格回退单倍行距。
 */
export function normalizeDocxAutoLineHeight(stageEl: HTMLElement): void {
  if (typeof stageEl?.querySelectorAll !== 'function') return;

  const styles = Array.from(stageEl.querySelectorAll<HTMLElement>('style'));
  const paragraphs = Array.from(stageEl.querySelectorAll<HTMLElement>('p'));
  const hasRealDomLayout =
    typeof document !== 'undefined' &&
    typeof document.createElement === 'function' &&
    typeof getComputedStyle === 'function';

  let docDefaultParaLineHeight: number | null = null;
  if (hasRealDomLayout) {
    for (const styleEl of styles) {
      if (styleEl.getAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR) === '1') continue;
      const m = DOC_DEFAULT_P_LINE_HEIGHT_RE.exec(styleEl.textContent ?? '');
      if (m) {
        const parsed = Number.parseFloat(m[1]);
        if (Number.isFinite(parsed) && parsed > 0) {
          docDefaultParaLineHeight = parsed;
        }
      }
    }
  }

  const snapshots = hasRealDomLayout
    ? paragraphs.map((p) => {
        const pcs = getSafeComputedStyle(p);
        return {
          p,
          inlineLh: p.style?.lineHeight?.trim() ?? '',
          fsBefore: pcs ? Number.parseFloat(pcs.fontSize) : Number.NaN,
          lhBefore: pcs?.lineHeight ?? '',
        };
      })
    : [];

  for (const styleEl of styles) {
    if (styleEl.getAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR) === '1') continue;
    const cssText = styleEl.textContent ?? '';
    if (cssText) {
      const updated = cssText.replace(
        STYLE_UNITLESS_LINE_HEIGHT_RE,
        (full, prefix: string, numStr: string, suffix: string) => {
          const val = Number.parseFloat(numStr);
          if (!Number.isFinite(val) || val <= 0) return full;
          return `${prefix}${Number((val * WORD_AUTO_LINE_HEIGHT_RATIO).toFixed(3))}${suffix}`;
        },
      );
      if (updated !== cssText) {
        styleEl.textContent = updated;
      }
    }
    styleEl.setAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR, '1');
  }

  if (!hasRealDomLayout) {
    for (const p of paragraphs) {
      if (p.getAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR) === '1') continue;
      if (typeof p.closest === 'function' && p.closest('header, footer')) {
        p.setAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR, '1');
        continue;
      }

      const rawLineHeight = p.style?.lineHeight?.trim() ?? '';
      if (isImageOnlyParagraph(p)) {
        if (!rawLineHeight) {
          p.style.lineHeight = '1.2';
        }
        p.setAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR, '1');
        continue;
      }

      if (UNITLESS_LINE_HEIGHT_VALUE_RE.test(rawLineHeight)) {
        const val = Number.parseFloat(rawLineHeight);
        if (Number.isFinite(val) && val > 0) {
          p.style.lineHeight = `${Number((val * WORD_AUTO_LINE_HEIGHT_RATIO).toFixed(3))}`;
        }
      }
      p.setAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR, '1');
    }
    return;
  }

  // 真实浏览器路径分 3 阶段执行：阶段 1 批量读 -> 阶段 2 单容器批量 probe -> 阶段 3 批量写，彻底消除 O(N) 回流
  interface RealDomLineHeightPlan {
    p: HTMLElement;
    rawLineHeight: string;
    isHeaderFooter: boolean;
    isImageOnly: boolean;
    domInfo: { fontSizePx: number; fontFamily: string } | null;
    syncSafety: { canSyncFontSize: boolean; canSyncFontFamily: boolean };
    rawFactor: number | null;
    text: string;
  }

  const plans: RealDomLineHeightPlan[] = [];
  const uniqueFontFamilies = new Set<string>();

  for (let i = 0; i < paragraphs.length; i += 1) {
    const p = paragraphs[i];
    if (p.getAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR) === '1') continue;

    if (typeof p.closest === 'function' && p.closest('header, footer')) {
      plans.push({
        p,
        rawLineHeight: '',
        isHeaderFooter: true,
        isImageOnly: false,
        domInfo: null,
        syncSafety: { canSyncFontSize: false, canSyncFontFamily: false },
        rawFactor: null,
        text: '',
      });
      continue;
    }

    const rawLineHeight = p.style?.lineHeight?.trim() ?? '';
    if (isImageOnlyParagraph(p)) {
      plans.push({
        p,
        rawLineHeight,
        isHeaderFooter: false,
        isImageOnly: true,
        domInfo: null,
        syncSafety: { canSyncFontSize: false, canSyncFontFamily: false },
        rawFactor: null,
        text: '',
      });
      continue;
    }

    const snap = snapshots[i];
    const pcsAfter = getSafeComputedStyle(p);
    const lhAfter = pcsAfter?.lineHeight ?? '';
    const domInfo = getParagraphDominantFont(p);
    const syncSafety = domInfo
      ? analyzeParagraphFontSyncSafety(p)
      : { canSyncFontSize: false, canSyncFontFamily: false };

    if (domInfo?.fontFamily) {
      uniqueFontFamilies.add(domInfo.fontFamily);
    }

    let rawFactor: number | null = null;
    if (UNITLESS_LINE_HEIGHT_VALUE_RE.test(snap.inlineLh)) {
      rawFactor = Number.parseFloat(snap.inlineLh);
    } else if (
      lhAfter !== snap.lhBefore &&
      snap.lhBefore !== 'normal' &&
      snap.lhBefore.endsWith('px') &&
      Number.isFinite(snap.fsBefore) &&
      snap.fsBefore > 0
    ) {
      const computedFactor = Number.parseFloat(snap.lhBefore) / snap.fsBefore;
      const inTableCell = typeof p.closest === 'function' && Boolean(p.closest('td, th'));
      const matchesDocDefault =
        docDefaultParaLineHeight !== null &&
        Math.abs(computedFactor - docDefaultParaLineHeight) < 0.02;
      if (inTableCell && matchesDocDefault && !hasNamedDocxStyleClass(p)) {
        rawFactor = 1.0;
      } else {
        rawFactor = computedFactor;
      }
    }

    plans.push({
      p,
      rawLineHeight,
      isHeaderFooter: false,
      isImageOnly: false,
      domInfo,
      syncSafety,
      rawFactor,
      text: (p.textContent ?? '').trim(),
    });
  }

  // 阶段 2（批量 probe）：所有唯一 fontFamily 放进单个临时容器一次性测量
  const fontRatioCache = new Map<string, number>();
  batchMeasureFontNormalRatios(stageEl, uniqueFontFamilies, fontRatioCache);

  // 阶段 3（批量写）：统一写入段落样式与归一化标记
  for (const plan of plans) {
    const { p, rawLineHeight, isHeaderFooter, isImageOnly, domInfo, syncSafety, rawFactor, text } = plan;

    if (isHeaderFooter) {
      p.setAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR, '1');
      continue;
    }

    if (isImageOnly) {
      if (!rawLineHeight) {
        p.style.lineHeight = '1.2';
      }
      p.setAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR, '1');
      continue;
    }

    if (domInfo) {
      if (!p.style?.fontSize && syncSafety.canSyncFontSize) {
        p.style.fontSize = `${domInfo.fontSizePx}px`;
      }
      if (!p.style?.fontFamily && domInfo.fontFamily && syncSafety.canSyncFontFamily) {
        p.style.fontFamily = domInfo.fontFamily;
      }
    }

    const normalRatio = domInfo?.fontFamily ? fontRatioCache.get(domInfo.fontFamily) ?? null : null;
    if (rawFactor !== null && rawFactor > 0 && domInfo && normalRatio !== null) {
      let targetSingle = normalRatio;
      if (LEGACY_CJK_FONT_RE.test(domInfo.fontFamily)) {
        targetSingle = Math.max(normalRatio, WORD_AUTO_LINE_HEIGHT_RATIO);
      } else if (CJK_FONT_RE.test(domInfo.fontFamily) || CJK_CHAR_RE.test(text)) {
        targetSingle = normalRatio * WORD_AUTO_LINE_HEIGHT_RATIO;
      }
      p.style.lineHeight = `${Number((rawFactor * targetSingle).toFixed(3))}`;
      p.setAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR, '1');
      continue;
    }

    if (UNITLESS_LINE_HEIGHT_VALUE_RE.test(rawLineHeight)) {
      const val = Number.parseFloat(rawLineHeight);
      if (Number.isFinite(val) && val > 0) {
        p.style.lineHeight = `${Number((val * WORD_AUTO_LINE_HEIGHT_RATIO).toFixed(3))}`;
      }
    }
    p.setAttribute?.(LINE_HEIGHT_NORMALIZED_ATTR, '1');
  }
}

/**
 * 等待舞台内所有图片完成加载与解码（带超时兜底），确保分页测量时图像占据真实几何高度。
 */
export async function waitForDocxMediaReady(
  stageEl: HTMLElement,
  timeoutMs = MEDIA_READY_TIMEOUT_MS,
): Promise<void> {
  if (typeof stageEl?.querySelectorAll !== 'function') return;
  const imgs = Array.from(stageEl.querySelectorAll<HTMLImageElement>('img'));
  if (imgs.length === 0) return;

  const cleanups: Array<() => void> = [];
  const tasks: Promise<void>[] = [];

  for (const img of imgs) {
    if (!img.complete) {
      tasks.push(
        new Promise<void>((resolve) => {
          const done = () => {
            img.removeEventListener('load', done);
            img.removeEventListener('error', done);
            if (img.naturalWidth > 0 && typeof img.decode === 'function') {
              img.decode().then(resolve, resolve);
            } else {
              resolve();
            }
          };
          img.addEventListener('load', done, { once: true });
          img.addEventListener('error', done, { once: true });
          cleanups.push(() => {
            img.removeEventListener('load', done);
            img.removeEventListener('error', done);
          });
        }),
      );
    } else if (img.naturalWidth > 0 && typeof img.decode === 'function') {
      tasks.push(img.decode().catch(() => {}));
    }
  }

  if (tasks.length === 0) return;

  let timer: ReturnType<typeof setTimeout> | null = null;
  try {
    await Promise.race([
      Promise.allSettled(tasks),
      new Promise<void>((resolve) => {
        timer = setTimeout(resolve, timeoutMs);
      }),
    ]);
  } finally {
    if (timer !== null) clearTimeout(timer);
    for (const fn of cleanups) fn();
  }
}

export function parseCssLengthToPx(
  raw: string | null | undefined,
  ptToPx = DEFAULT_PT_TO_PX,
): number | null {
  if (!raw || typeof raw !== 'string') return null;
  const trimmed = raw.trim().toLowerCase();
  if (!trimmed || trimmed === 'auto' || trimmed === 'none') return null;
  const match = /^(-?\d+(?:\.\d+)?)(px|pt|in|cm|mm|pc)?$/.exec(trimmed);
  if (!match) return null;
  const num = Number.parseFloat(match[1]);
  if (!Number.isFinite(num)) return null;
  const unit = match[2] ?? 'px';
  switch (unit) {
    case 'px':
      return num;
    case 'pt':
      return num * ptToPx;
    case 'pc':
      return num * 12 * ptToPx;
    case 'in':
      return num * 72 * ptToPx;
    case 'cm':
      return (num / 2.54) * 72 * ptToPx;
    case 'mm':
      return (num / 25.4) * 72 * ptToPx;
    default:
      return null;
  }
}

function collapseMargins(mb: number, mt: number): number {
  if (mb >= 0 && mt >= 0) return Math.max(mb, mt);
  if (mb < 0 && mt < 0) return Math.min(mb, mt);
  return mb + mt;
}

function getDirectChildrenByTag(parent: HTMLElement, tagUpper: string): HTMLElement[] {
  const result: HTMLElement[] = [];
  for (const child of Array.from(parent.children)) {
    if (child.tagName?.toUpperCase() === tagUpper) {
      result.push(child as HTMLElement);
    }
  }
  return result;
}

function getSafeComputedStyle(el: HTMLElement): CSSStyleDeclaration | null {
  if (typeof getComputedStyle !== 'function') return null;
  try {
    return getComputedStyle(el);
  } catch {
    return null;
  }
}

function readNumericStylePx(
  el: HTMLElement,
  cs: CSSStyleDeclaration | null,
  prop: 'marginTop' | 'marginBottom' | 'paddingTop' | 'paddingBottom' | 'borderTopWidth' | 'borderBottomWidth' | 'minHeight',
): number {
  const fromCs = cs ? parseCssLengthToPx(cs[prop]) : null;
  if (fromCs !== null) return fromCs;
  const fromInline = el.style ? parseCssLengthToPx(el.style[prop]) : null;
  return fromInline ?? 0;
}

function moveSectionEndClasses(fromEl: HTMLElement, toEl: HTMLElement): void {
  const toMove: string[] = [];
  if (fromEl.classList) {
    for (const cls of Array.from(fromEl.classList)) {
      if (cls.startsWith(DOCX_SECTION_END_CLASS_PREFIX)) {
        toMove.push(cls);
      }
    }
    for (const cls of toMove) {
      fromEl.classList.remove(cls);
      toEl.classList.add(cls);
    }
    return;
  }

  const parts = (fromEl.className ?? '').split(/\s+/).filter(Boolean);
  const kept: string[] = [];
  for (const cls of parts) {
    if (cls.startsWith(DOCX_SECTION_END_CLASS_PREFIX)) {
      toMove.push(cls);
    } else {
      kept.push(cls);
    }
  }
  if (toMove.length > 0) {
    fromEl.className = kept.join(' ');
    const targetParts = new Set((toEl.className ?? '').split(/\s+/).filter(Boolean));
    for (const cls of toMove) targetParts.add(cls);
    toEl.className = Array.from(targetParts).join(' ');
  }
}

function stripDuplicateIds(root: HTMLElement): void {
  root.removeAttribute?.('id');
  if (typeof root.querySelectorAll === 'function') {
    for (const el of root.querySelectorAll('[id]')) {
      el.removeAttribute('id');
    }
  }
}

function hasClass(el: HTMLElement, cls: string): boolean {
  if (el.classList && typeof el.classList.contains === 'function') {
    return el.classList.contains(cls);
  }
  return (el.className ?? '').split(/\s+/).includes(cls);
}

function addClass(el: HTMLElement, cls: string): void {
  if (el.classList && typeof el.classList.add === 'function') {
    el.classList.add(cls);
    return;
  }
  const parts = new Set((el.className ?? '').split(/\s+/).filter(Boolean));
  parts.add(cls);
  el.className = Array.from(parts).join(' ');
}

/**
 * 二分查找满足 height(unit) <= availableHeightPx 的最大切分单元索引（范围 [1, totalUnits - 1]）。
 * 若连第 1 个单元都超出可用高度，则返回 0。
 */
export function findBestSplitUnitIndex(
  totalUnits: number,
  availableHeightPx: number,
  measureBottomAtUnit: (unitIdx: number) => number,
): number {
  if (totalUnits < 2) return 0;
  let lo = 1;
  let hi = totalUnits - 1;
  let best = 0;

  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const bottom = measureBottomAtUnit(mid);
    if (bottom <= availableHeightPx + FIT_TOLERANCE_PX) {
      best = mid;
      lo = mid + 1;
    } else {
      hi = mid - 1;
    }
  }
  return best;
}

/**
 * 对切分后的段落首尾片段统一应用分页样式规则：
 * - 首段清除段后距、并在两端对齐时补充 text-align-last: justify；
 * - 续段归零首行缩进与段前距、标记 fp-docx-continued-para；
 * - 将分节结束标记类（fp-sect-end-*）迁移至末片段。
 */
export function applyParagraphSplitPostProcess(
  pHead: HTMLElement,
  pTail: HTMLElement,
  isJustified: boolean,
): void {
  pHead.style.marginBottom = '0px';
  if (isJustified) {
    pHead.style.textAlignLast = 'justify';
  }
  pTail.style.textIndent = '0px';
  pTail.style.marginTop = '0px';
  addClass(pTail, DOCX_CONTINUED_PARA_CLASS);
  moveSectionEndClasses(pHead, pTail);
}

/**
 * 计算表格中每一行之后的切分是否安全（不截断任何跨行合并 rowSpan > 1 的单元格）。
 */
export function computeSafeTableSplitBoundaries(rows: HTMLElement[]): boolean[] {
  const safeAfter = new Array<boolean>(rows.length).fill(true);
  let maxSpanEnd = -1;
  for (let r = 0; r < rows.length; r += 1) {
    const cells = Array.from(rows[r].children).filter((el) => {
      const tag = el.tagName?.toUpperCase();
      return tag === 'TD' || tag === 'TH';
    }) as HTMLElement[];
    for (const cell of cells) {
      const rawAttr = typeof cell.getAttribute === 'function' ? cell.getAttribute('rowspan') : null;
      const spanProp = (cell as HTMLTableCellElement).rowSpan;
      const span =
        typeof spanProp === 'number' && Number.isFinite(spanProp)
          ? spanProp
          : Number.parseInt(rawAttr ?? '1', 10);
      if (Number.isFinite(span) && span > 1) {
        maxSpanEnd = Math.max(maxSpanEnd, r + span - 1);
      }
    }
    safeAfter[r] = r >= maxSpanEnd;
  }
  return safeAfter;
}

interface ParagraphSplitUnit {
  kind: 'text' | 'atomic';
  node: Node;
  cumStart: number;
  cumEnd: number;
}

function collectParagraphSplitUnits(para: HTMLElement): {
  units: ParagraphSplitUnit[];
  totalUnits: number;
} {
  const units: ParagraphSplitUnit[] = [];
  let cursor = 0;

  const walk = (node: Node): void => {
    if (node.nodeType === 3) {
      const len = node.nodeValue?.length ?? 0;
      if (len > 0) {
        units.push({ kind: 'text', node, cumStart: cursor, cumEnd: cursor + len });
        cursor += len;
      }
      return;
    }
    if (node.nodeType !== 1) return;
    const el = node as Element;
    const tag = el.tagName?.toUpperCase();
    if (tag === 'STYLE' || tag === 'SCRIPT' || tag === 'NOSCRIPT') return;
    if (tag === 'MATH') {
      units.push({ kind: 'atomic', node: el, cumStart: cursor, cumEnd: cursor + 1 });
      cursor += 1;
      return;
    }
    for (const child of Array.from(el.childNodes)) {
      walk(child);
    }
  };

  for (const child of Array.from(para.childNodes)) {
    walk(child);
  }
  return { units, totalUnits: cursor };
}

function setRangeBoundaryAtUnit(
  range: Range,
  units: ParagraphSplitUnit[],
  unitIdx: number,
  edge: 'start' | 'end',
): void {
  // unitIdx 为逻辑位置 [0..totalUnits]，locate 找到其所在单元及内部偏移
  for (let i = 0; i < units.length; i += 1) {
    const u = units[i];
    if (edge === 'start' && unitIdx === u.cumEnd && i + 1 < units.length) {
      continue;
    }
    if (unitIdx <= u.cumEnd) {
      if (u.kind === 'text') {
        const localOffset = Math.max(0, Math.min(u.cumEnd - u.cumStart, unitIdx - u.cumStart));
        if (edge === 'end') {
          range.setEnd(u.node, localOffset);
        } else {
          range.setStart(u.node, localOffset);
        }
      } else if (unitIdx <= u.cumStart) {
        if (edge === 'end') range.setEndBefore(u.node);
        else range.setStartBefore(u.node);
      } else {
        if (edge === 'end') range.setEndAfter(u.node);
        else range.setStartAfter(u.node);
      }
      return;
    }
  }
  const last = units[units.length - 1];
  if (!last) return;
  if (last.kind === 'text') {
    const len = last.node.nodeValue?.length ?? 0;
    if (edge === 'end') range.setEnd(last.node, len);
    else range.setStart(last.node, len);
  } else {
    if (edge === 'end') range.setEndAfter(last.node);
    else range.setStartAfter(last.node);
  }
}

const VISIBLE_NON_SPACE_RE = /[^\s\u00a0\u200B\uFEFF]/;

function adjustUnitForSurrogatePair(units: ParagraphSplitUnit[], unitIdx: number): number {
  for (const u of units) {
    if (unitIdx <= u.cumStart) break;
    if (unitIdx < u.cumEnd) {
      if (u.kind === 'text') {
        const localOffset = unitIdx - u.cumStart;
        const text = u.node.nodeValue ?? '';
        if (localOffset > 0) {
          const prevCode = text.charCodeAt(localOffset - 1);
          if (prevCode >= 0xd800 && prevCode <= 0xdbff) {
            return unitIdx - 1;
          }
        }
      }
      break;
    }
  }
  return unitIdx;
}

function hasVisibleContentInUnits(
  units: ParagraphSplitUnit[],
  startUnit: number,
  endUnit: number,
): boolean {
  if (endUnit <= startUnit) return false;
  for (const u of units) {
    if (u.cumEnd <= startUnit) continue;
    if (u.cumStart >= endUnit) break;
    if (u.kind === 'atomic') return true;
    const text = u.node.nodeValue ?? '';
    const sliceStart = Math.max(0, startUnit - u.cumStart);
    const sliceEnd = Math.min(text.length, endUnit - u.cumStart);
    if (sliceEnd > sliceStart && VISIBLE_NON_SPACE_RE.test(text.slice(sliceStart, sliceEnd))) {
      return true;
    }
  }
  return false;
}

function resolveTableHeaderRowCount(rows: HTMLElement[], safeAfter: boolean[]): number {
  let headerCount = 0;
  while (headerCount < rows.length && hasClass(rows[headerCount], DOCX_TBL_HEADER_CLASS)) {
    headerCount += 1;
  }
  if (headerCount >= rows.length) {
    return 0;
  }
  if (headerCount > 0 && !safeAfter[headerCount - 1]) {
    while (headerCount < rows.length && !safeAfter[headerCount - 1]) {
      headerCount += 1;
    }
    if (headerCount >= rows.length) return 0;
  }
  return headerCount;
}

function ensureTableColgroupForSplit(table: HTMLElement, rows: HTMLElement[]): HTMLElement | null {
  if (typeof document === 'undefined' || typeof document.createElement !== 'function') {
    return null;
  }
  // 选取首条所有可见单元格 colSpan === 1 的参考行快照渲染列宽，避免跨列合并误差
  for (const row of rows) {
    const cells = getRowCellElements(row).filter((c) => !isElementHidden(c));
    if (cells.length === 0) continue;
    const widths: number[] = [];
    let valid = true;
    for (const cell of cells) {
      const colSpan = (cell as HTMLTableCellElement).colSpan;
      if (typeof colSpan === 'number' && colSpan > 1) {
        valid = false;
        break;
      }
      const rawColSpan = cell.getAttribute?.('colspan');
      if (rawColSpan && Number.parseInt(rawColSpan, 10) > 1) {
        valid = false;
        break;
      }
      const w = cell.getBoundingClientRect?.().width ?? 0;
      if (!Number.isFinite(w) || w <= 0) {
        valid = false;
        break;
      }
      widths.push(w);
    }
    if (!valid || widths.length === 0) continue;

    const colgroup = document.createElement('colgroup');
    for (const w of widths) {
      const col = document.createElement('col');
      col.style.width = `${w.toFixed(2)}px`;
      colgroup.appendChild(col);
    }
    table.insertBefore(colgroup, table.firstChild ?? null);
    return colgroup;
  }
  return null;
}

interface DirectTableStructure {
  colgroup: HTMLElement | null;
  usesSectionContainers: boolean;
  allRows: HTMLElement[];
  rowBodyParentTag: 'TBODY' | 'TABLE';
}

function getDirectTableStructure(table: HTMLElement): DirectTableStructure {
  let colgroup: HTMLElement | null = null;
  let usesSectionContainers = false;
  const allRows: HTMLElement[] = [];
  let rowBodyParentTag: 'TBODY' | 'TABLE' = 'TABLE';

  for (const child of Array.from(table.children)) {
    const tag = child.tagName?.toUpperCase();
    if (tag === 'COLGROUP') {
      colgroup = child as HTMLElement;
    } else if (tag === 'TR') {
      allRows.push(child as HTMLElement);
    } else if (tag === 'THEAD' || tag === 'TBODY' || tag === 'TFOOT') {
      usesSectionContainers = true;
      if (tag === 'TBODY') rowBodyParentTag = 'TBODY';
      for (const row of Array.from(child.children)) {
        if (row.tagName?.toUpperCase() === 'TR') {
          allRows.push(row as HTMLElement);
        }
      }
    }
  }

  return { colgroup, usesSectionContainers, allRows, rowBodyParentTag };
}

interface CellBlockPartition {
  cell: HTMLElement;
  headBlocks: HTMLElement[];
  tailBlocks: HTMLElement[];
  usedContentEnd: number;
  lastMarginBottom: number;
  availableInsideCell: number;
}

function getRowCellElements(row: HTMLElement): HTMLElement[] {
  return Array.from(row.children).filter((el) => {
    const tag = el.tagName?.toUpperCase();
    return tag === 'TD' || tag === 'TH';
  }) as HTMLElement[];
}

function isElementHidden(el: HTMLElement): boolean {
  if (el.style?.display === 'none') return true;
  const cs = getSafeComputedStyle(el);
  return cs?.display === 'none';
}

function hasVerticalWritingMode(el: HTMLElement): boolean {
  const inlineMode = el.style?.writingMode;
  if (inlineMode && inlineMode.includes('vertical')) return true;
  const cs = getSafeComputedStyle(el);
  return Boolean(cs?.writingMode && cs.writingMode.includes('vertical'));
}

function clearExplicitBoxHeight(el: HTMLElement): void {
  if (!el.style) return;
  el.style.height = '';
  el.style.minHeight = '';
}

function partitionCellBlocks(
  cell: HTMLElement,
  availableInsideCell: number,
  section: HTMLElement,
  allowEmptySplit: boolean,
  maxPageHeightPx: number,
  measurer: DocxPaginationMeasurer,
  splitNestedTable: (
    nestedTable: HTMLElement,
    avail: number,
    allowEmpty: boolean,
  ) => { head: HTMLElement; tail: HTMLElement } | null,
  recursionDepth: number,
): CellBlockPartition {
  const children = Array.from(cell.children) as HTMLElement[];
  if (children.length === 0) {
    return {
      cell,
      headBlocks: [],
      tailBlocks: [],
      usedContentEnd: 0,
      lastMarginBottom: 0,
      availableInsideCell,
    };
  }
  if (availableInsideCell <= 0 && !allowEmptySplit) {
    return {
      cell,
      headBlocks: [],
      tailBlocks: children,
      usedContentEnd: 0,
      lastMarginBottom: 0,
      availableInsideCell,
    };
  }

  const metrics = children.map((el) => measurer.measureBlock(el, section));
  const headBlocks: HTMLElement[] = [];
  let tailBlocks: HTMLElement[] = [];
  let usedContentEnd = 0;
  let lastMarginBottom = 0;
  const effectiveMaxPage = maxPageHeightPx > 0 ? maxPageHeightPx : Math.max(availableInsideCell, 1);

  for (let idx = 0; idx < children.length; idx += 1) {
    const block = children[idx];
    const m = metrics[idx];

    if (headBlocks.length > 0 || !allowEmptySplit) {
      const groupEnd = computeKeepNextGroupEnd(children, metrics, idx, effectiveMaxPage);
      if (groupEnd > idx) {
        const onCurrentEnd = measureGroupHeight(
          children,
          metrics,
          idx,
          groupEnd,
          usedContentEnd,
          lastMarginBottom,
        );
        if (onCurrentEnd > availableInsideCell + FIT_TOLERANCE_PX) {
          const onFreshEnd = measureGroupHeight(children, metrics, idx, groupEnd, 0, 0);
          if (onFreshEnd <= effectiveMaxPage + FIT_TOLERANCE_PX) {
            tailBlocks = children.slice(idx);
            break;
          }
        }
      }
    }

    const topGap = headBlocks.length > 0 ? collapseMargins(lastMarginBottom, m.marginTop) : m.marginTop;
    const nextEnd = usedContentEnd + topGap + m.height;
    if (nextEnd <= availableInsideCell + FIT_TOLERANCE_PX) {
      headBlocks.push(block);
      usedContentEnd = nextEnd;
      lastMarginBottom = m.marginBottom;
      continue;
    }

    const availableForBlock = availableInsideCell - (usedContentEnd + topGap);
    const tag = block.tagName?.toUpperCase();
    const allowEmptyBlockSplit = allowEmptySplit && headBlocks.length === 0;
    let splitResult: { head: HTMLElement; tail: HTMLElement } | null = null;

    if (availableForBlock > 0 || allowEmptyBlockSplit) {
      if (tag === 'P') {
        splitResult = measurer.splitParagraph(block, availableForBlock, section, allowEmptyBlockSplit);
      } else if (tag === 'TABLE' && recursionDepth < MAX_TABLE_SPLIT_DEPTH) {
        splitResult = splitNestedTable(block, availableForBlock, allowEmptyBlockSplit);
      }
    }

    if (splitResult) {
      const headMetrics = measurer.measureBlock(splitResult.head, section);
      headBlocks.push(splitResult.head);
      usedContentEnd += topGap + headMetrics.height;
      lastMarginBottom = headMetrics.marginBottom;
      tailBlocks = [splitResult.tail, ...children.slice(idx + 1)];
      break;
    }

    if (allowEmptyBlockSplit) {
      headBlocks.push(block);
      usedContentEnd = nextEnd;
      lastMarginBottom = m.marginBottom;
      tailBlocks = children.slice(idx + 1);
      break;
    }

    tailBlocks = children.slice(idx);
    break;
  }

  return {
    cell,
    headBlocks,
    tailBlocks,
    usedContentEnd,
    lastMarginBottom,
    availableInsideCell,
  };
}

function splitTableRow(
  row: HTMLElement,
  rowAvailablePx: number,
  section: HTMLElement,
  allowEmptyRowSplit: boolean,
  maxArticleHeightPx: number | undefined,
  measurer: DocxPaginationMeasurer,
  splitNestedTable: (
    nestedTable: HTMLElement,
    avail: number,
    allowEmpty: boolean,
  ) => { head: HTMLElement; tail: HTMLElement } | null,
  recursionDepth: number,
): { rowHead: HTMLElement; rowTail: HTMLElement } | null {
  const allCells = getRowCellElements(row);
  if (allCells.length === 0) return null;

  // 1. 前置只读校验：全部完成后才允许修改任何列的 DOM，杜绝中途返回 null 留下半破坏 DOM
  const visibleCells: Array<{
    cell: HTMLElement;
    availableInsideCell: number;
    estimatedHeight: number;
  }> = [];
  const visibleSet = new Set<HTMLElement>();

  for (const cell of allCells) {
    if (isElementHidden(cell)) continue;
    if (hasVerticalWritingMode(cell)) return null;
    visibleSet.add(cell);

    const cs = getSafeComputedStyle(cell);
    const topChrome =
      readNumericStylePx(cell, cs, 'borderTopWidth') + readNumericStylePx(cell, cs, 'paddingTop');
    const bottomChrome =
      readNumericStylePx(cell, cs, 'borderBottomWidth') + readNumericStylePx(cell, cs, 'paddingBottom');
    const availableInsideCell = rowAvailablePx - topChrome - bottomChrome;
    const rawOffsetH = cell.offsetHeight ?? 0;
    const estimatedHeight =
      rawOffsetH > 0
        ? rawOffsetH
        : (Array.from(cell.children) as HTMLElement[]).reduce(
            (sum, blk) => sum + measurer.measureBlock(blk, section).height,
            0,
          );
    visibleCells.push({ cell, availableInsideCell, estimatedHeight });
  }

  if (visibleCells.length === 0) return null;

  const maxPageHeight = maxArticleHeightPx && maxArticleHeightPx > 0 ? maxArticleHeightPx : rowAvailablePx;
  const partitions = new Map<HTMLElement, CellBlockPartition>();

  // 多列且非空页拆分时，优先处理超高主导列：若主导列放不下任何块，直接整行下移不撕裂左侧短标签列
  const processingOrder =
    visibleCells.length > 1
      ? [...visibleCells].sort((a, b) => b.estimatedHeight - a.estimatedHeight)
      : visibleCells;

  let anyHead = false;
  let anyTail = false;

  for (let i = 0; i < processingOrder.length; i += 1) {
    const { cell, availableInsideCell, estimatedHeight } = processingOrder[i];
    const part = partitionCellBlocks(
      cell,
      availableInsideCell,
      section,
      allowEmptyRowSplit,
      maxPageHeight,
      measurer,
      splitNestedTable,
      recursionDepth,
    );
    if (
      visibleCells.length > 1 &&
      !allowEmptyRowSplit &&
      i === 0 &&
      estimatedHeight > availableInsideCell + FIT_TOLERANCE_PX &&
      part.headBlocks.length === 0
    ) {
      return null;
    }
    partitions.set(cell, part);
    if (part.headBlocks.length > 0) anyHead = true;
    if (part.tailBlocks.length > 0) anyTail = true;
  }

  if (!anyHead || !anyTail) {
    return null;
  }

  const rowHead = row;
  const rowTail = row.cloneNode(false) as HTMLElement;
  stripDuplicateIds(rowTail);
  clearExplicitBoxHeight(rowHead);
  clearExplicitBoxHeight(rowTail);

  for (const cell of allCells) {
    if (!visibleSet.has(cell)) {
      const clonedHidden = cell.cloneNode(true) as HTMLElement;
      stripDuplicateIds(clonedHidden);
      rowTail.appendChild(clonedHidden);
      continue;
    }

    const part = partitions.get(cell)!;
    clearExplicitBoxHeight(cell);
    const cellTail = cell.cloneNode(false) as HTMLElement;
    stripDuplicateIds(cellTail);
    clearExplicitBoxHeight(cellTail);

    if (
      part.headBlocks.length > 0 &&
      part.tailBlocks.length > 0 &&
      part.usedContentEnd + part.lastMarginBottom > part.availableInsideCell + FIT_TOLERANCE_PX
    ) {
      const lastHead = part.headBlocks[part.headBlocks.length - 1];
      const clamped = Math.max(0, Math.floor(part.availableInsideCell - part.usedContentEnd));
      lastHead.style.marginBottom = `${clamped}px`;
    }

    for (const blk of part.tailBlocks) {
      cellTail.appendChild(blk);
    }
    rowTail.appendChild(cellTail);
  }

  return { rowHead, rowTail };
}

function canSplitRowInternally(
  rows: HTMLElement[],
  rowIdx: number,
  safeAfter: boolean[],
  rowHeightPx: number,
  availableHeightPx: number,
  isPageEmpty: boolean,
  bestSplitRow: number,
): { eligible: boolean; visibleCells: HTMLElement[]; hasMultiBlockCell: boolean; hasAnyBlock: boolean } {
  const empty = { eligible: false, visibleCells: [], hasMultiBlockCell: false, hasAnyBlock: false };
  const row = rows[rowIdx];
  if (!row) return empty;
  if (!safeAfter[rowIdx] || (rowIdx > 0 && !safeAfter[rowIdx - 1])) {
    return empty;
  }

  const allowCantSplitOverride =
    isPageEmpty && bestSplitRow < 0 && rowHeightPx > availableHeightPx + FIT_TOLERANCE_PX;
  if (hasClass(row, DOCX_TR_CANT_SPLIT_CLASS) && !allowCantSplitOverride) {
    return empty;
  }

  const visibleCells = getRowCellElements(row).filter((c) => !isElementHidden(c));
  if (visibleCells.length === 0) return empty;

  let hasAnyBlock = false;
  let hasMultiBlockCell = false;
  for (const cell of visibleCells) {
    if (hasVerticalWritingMode(cell)) return empty;
    const count = cell.children.length;
    if (count >= 1) hasAnyBlock = true;
    if (count >= 2) hasMultiBlockCell = true;
  }

  return { eligible: hasAnyBlock, visibleCells, hasMultiBlockCell, hasAnyBlock };
}

function splitTableInternal(
  table: HTMLElement,
  availableHeightPx: number,
  section: HTMLElement,
  isPageEmpty: boolean,
  maxArticleHeightPx: number | undefined,
  measurer: DocxPaginationMeasurer,
  recursionDepth: number,
): { head: HTMLElement; tail: HTMLElement } | null {
  const structure = getDirectTableStructure(table);
  const rows = structure.allRows;
  if (rows.length === 0) return null;

  const safeAfter = computeSafeTableSplitBoundaries(rows);
  const headerCount = resolveTableHeaderRowCount(rows, safeAfter);

  const tableRect = table.getBoundingClientRect();
  const tableOffsetHeight = table.offsetHeight || tableRect.height;
  const cssScale = tableOffsetHeight > 0 && tableRect.height > 0 ? tableRect.height / tableOffsetHeight : 1;

  if (headerCount > 0 && !isPageEmpty) {
    const headerBottomPx = (rows[headerCount - 1].getBoundingClientRect().bottom - tableRect.top) / cssScale;
    if (headerBottomPx > availableHeightPx + FIT_TOLERANCE_PX) {
      return null;
    }
  }

  let bestSplitRow = -1;
  for (let r = headerCount; r < rows.length - 1; r += 1) {
    if (!safeAfter[r]) continue;
    const rowRect = rows[r].getBoundingClientRect();
    const rowBottomPx = (rowRect.bottom - tableRect.top) / cssScale;
    if (rowBottomPx <= availableHeightPx + FIT_TOLERANCE_PX) {
      bestSplitRow = r;
    } else {
      break;
    }
  }

  let tailRows: HTMLElement[] | null = null;
  const targetRowIdx = bestSplitRow >= 0 ? bestSplitRow + 1 : headerCount;
  const targetRow = rows[targetRowIdx];

  if (targetRow) {
    const targetRect = targetRow.getBoundingClientRect();
    const targetTopRelPx = (targetRect.top - tableRect.top) / cssScale;
    const targetHeightPx = targetRect.height / cssScale;
    const rowAvailablePx = availableHeightPx - targetTopRelPx;
    const rowCheck = canSplitRowInternally(
      rows,
      targetRowIdx,
      safeAfter,
      targetHeightPx,
      availableHeightPx,
      isPageEmpty,
      bestSplitRow,
    );

    const tallRowThreshold = Math.max(
      INTRA_ROW_MIN_TALL_ROW_PX,
      (maxArticleHeightPx ?? 0) * INTRA_ROW_TALL_PAGE_RATIO,
    );
    const exceedsFullPage = Boolean(
      maxArticleHeightPx && targetHeightPx > maxArticleHeightPx + FIT_TOLERANCE_PX,
    );
    const isEmptyPageOverflow = isPageEmpty && bestSplitRow < 0;
    const isSingleColTallRow =
      rowCheck.visibleCells.length === 1 &&
      targetHeightPx >= tallRowThreshold &&
      (rowCheck.hasMultiBlockCell || exceedsFullPage);

    const shouldSplitRow =
      rowCheck.eligible &&
      (isEmptyPageOverflow ||
        (rowAvailablePx >= MIN_SPLIT_HEIGHT_PX && (exceedsFullPage || isSingleColTallRow)));

    if (shouldSplitRow) {
      const splitRowRes = splitTableRow(
        targetRow,
        rowAvailablePx,
        section,
        isEmptyPageOverflow,
        maxArticleHeightPx,
        measurer,
        (nestedTbl, avail, allowEmpty) =>
          splitTableInternal(
            nestedTbl,
            avail,
            section,
            allowEmpty,
            maxArticleHeightPx,
            measurer,
            recursionDepth + 1,
          ),
        recursionDepth,
      );
      if (splitRowRes) {
        tailRows = [splitRowRes.rowTail, ...rows.slice(targetRowIdx + 1)];
      }
    }
  }

  if (!tailRows) {
    if (rows.length <= 1) return null;
    if (bestSplitRow < 0) {
      if (!isPageEmpty) return null;
      for (let r = headerCount; r < rows.length - 1; r += 1) {
        if (safeAfter[r]) {
          bestSplitRow = r;
          break;
        }
      }
      if (bestSplitRow < 0) return null;
    }
    tailRows = rows.slice(bestSplitRow + 1);
  }

  const tableHead = table;
  const activeColgroup = structure.colgroup ?? ensureTableColgroupForSplit(tableHead, rows);
  const tableTail = table.cloneNode(false) as HTMLElement;
  stripDuplicateIds(tableTail);
  clearExplicitBoxHeight(tableHead);
  clearExplicitBoxHeight(tableTail);

  if (activeColgroup) {
    tableTail.appendChild(activeColgroup.cloneNode(true));
  }

  const clonedHeaderRows: HTMLElement[] = [];
  for (let h = 0; h < headerCount; h += 1) {
    const clonedRow = rows[h].cloneNode(true) as HTMLElement;
    stripDuplicateIds(clonedRow);
    clonedHeaderRows.push(clonedRow);
  }

  if (structure.usesSectionContainers) {
    if (clonedHeaderRows.length > 0 && typeof document !== 'undefined') {
      const thead = document.createElement('thead');
      for (const hr of clonedHeaderRows) thead.appendChild(hr);
      tableTail.appendChild(thead);
    }
    const bodyContainer =
      structure.rowBodyParentTag === 'TBODY' && typeof document !== 'undefined'
        ? document.createElement('tbody')
        : tableTail;
    if (clonedHeaderRows.length > 0 && typeof document === 'undefined') {
      for (const hr of clonedHeaderRows) bodyContainer.appendChild(hr);
    }
    for (const tr of tailRows) {
      bodyContainer.appendChild(tr);
    }
    if (bodyContainer !== tableTail) {
      tableTail.appendChild(bodyContainer);
    }
  } else {
    for (const hr of clonedHeaderRows) tableTail.appendChild(hr);
    for (const tr of tailRows) tableTail.appendChild(tr);
  }

  tableHead.style.marginBottom = '0px';
  tableTail.style.marginTop = '0px';
  moveSectionEndClasses(tableHead, tableTail);

  tableHead.parentNode?.insertBefore(tableTail, tableHead.nextSibling);
  return { head: tableHead, tail: tableTail };
}

function createDefaultDomMeasurer(): DocxPaginationMeasurer {
  const measurer: DocxPaginationMeasurer = {
    getSectionMinHeightPx(section) {
      const cs = getSafeComputedStyle(section);
      const fromCs = cs ? parseCssLengthToPx(cs.minHeight) : null;
      if (fromCs !== null && fromCs > 0) return fromCs;
      const fromStyle = parseCssLengthToPx(section.style?.minHeight);
      return fromStyle ?? 0;
    },

    getSectionHeightPx(section) {
      return section.offsetHeight ?? 0;
    },

    getMaxArticleHeightPx(section, pageMinHeightPx) {
      const cs = getSafeComputedStyle(section);
      const borderTop = readNumericStylePx(section, cs, 'borderTopWidth');
      const borderBottom = readNumericStylePx(section, cs, 'borderBottomWidth');
      const padTop = readNumericStylePx(section, cs, 'paddingTop');
      const padBottom = readNumericStylePx(section, cs, 'paddingBottom');

      let chromeHeight = 0;
      for (const tag of ['HEADER', 'FOOTER'] as const) {
        const els = getDirectChildrenByTag(section, tag);
        for (const el of els) {
          const elCs = getSafeComputedStyle(el);
          const mt = readNumericStylePx(el, elCs, 'marginTop');
          const mb = readNumericStylePx(el, elCs, 'marginBottom');
          chromeHeight += Math.max(0, (el.offsetHeight ?? 0) + mt + mb);
        }
      }

      return pageMinHeightPx - borderTop - borderBottom - padTop - padBottom - chromeHeight;
    },

    getArticleColumnCount(article) {
      const cs = getSafeComputedStyle(article);
      const raw = cs?.columnCount || article.style?.columnCount;
      if (!raw || raw === 'auto') return 1;
      const parsed = Number.parseInt(raw, 10);
      return Number.isFinite(parsed) && parsed > 1 ? parsed : 1;
    },

    measureBlock(block) {
      const cs = getSafeComputedStyle(block);
      return {
        height: block.offsetHeight ?? 0,
        marginTop: readNumericStylePx(block, cs, 'marginTop'),
        marginBottom: readNumericStylePx(block, cs, 'marginBottom'),
      };
    },

    splitParagraph(para, availableHeightPx, _section, allowEmptyPageSplit) {
      if (typeof document === 'undefined' || typeof document.createRange !== 'function') {
        return null;
      }
      if (hasClass(para, DOCX_KEEP_LINES_CLASS)) return null;
      if (hasIndivisibleDescendant(para)) {
        return null;
      }

      const cs = getSafeComputedStyle(para);
      const fontSizePx = parseCssLengthToPx(cs?.fontSize) ?? 14;
      const rawLineHeight = cs?.lineHeight;
      const parsedLineHeight =
        rawLineHeight && rawLineHeight !== 'normal' ? parseCssLengthToPx(rawLineHeight) : null;
      const lineHeightPx =
        parsedLineHeight && parsedLineHeight > 0 ? parsedLineHeight : fontSizePx * 1.35;
      const minKeepHeightPx = Math.max(MIN_SPLIT_HEIGHT_PX, lineHeightPx * 1.8);

      if (!allowEmptyPageSplit && availableHeightPx < minKeepHeightPx) {
        return null;
      }

      const { units, totalUnits } = collectParagraphSplitUnits(para);
      if (totalUnits < 2) return null;

      const paraRect = para.getBoundingClientRect();
      const paraOffsetHeight = para.offsetHeight || paraRect.height;
      const cssScale = paraOffsetHeight > 0 && paraRect.height > 0 ? paraRect.height / paraOffsetHeight : 1;
      const paddingBottom = readNumericStylePx(para, cs, 'paddingBottom');
      const borderBottom = readNumericStylePx(para, cs, 'borderBottomWidth');
      const halfLeadingBottom = Math.max(0, (lineHeightPx - fontSizePx) / 2);
      const effectiveAvailable = availableHeightPx - paddingBottom - borderBottom - halfLeadingBottom;

      if (effectiveAvailable <= 0) {
        return null;
      }
      if (!allowEmptyPageSplit && effectiveAvailable < lineHeightPx * 0.9) {
        return null;
      }

      const probeRange = document.createRange();
      const measureBottomAtUnit = (unitIdx: number): number => {
        probeRange.setStart(para, 0);
        setRangeBoundaryAtUnit(probeRange, units, unitIdx, 'end');
        const rects = probeRange.getClientRects?.();
        if (rects && rects.length === 0) return 0;
        const rect = probeRange.getBoundingClientRect();
        if (rect.width === 0 && rect.height === 0 && rect.top === 0 && rect.bottom === 0) {
          return 0;
        }
        return Math.max(0, (rect.bottom - paraRect.top) / cssScale);
      };

      let bestUnit = findBestSplitUnitIndex(totalUnits, effectiveAvailable, measureBottomAtUnit);
      bestUnit = adjustUnitForSurrogatePair(units, bestUnit);
      if (bestUnit <= 0 || bestUnit >= totalUnits) {
        return null;
      }

      const headBottom = measureBottomAtUnit(bestUnit);
      if (!allowEmptyPageSplit && headBottom < minKeepHeightPx * 0.9) {
        return null;
      }

      // 轻量扫描头部与尾部可见内容，避免切出空白首段/续段，同时消除 cloneContents 深克隆开销
      if (!hasVisibleContentInUnits(units, 0, bestUnit)) {
        return null;
      }
      if (!hasVisibleContentInUnits(units, bestUnit, totalUnits)) {
        return null;
      }

      const tailRange = document.createRange();
      setRangeBoundaryAtUnit(tailRange, units, bestUnit, 'start');
      tailRange.setEnd(para, para.childNodes.length);
      const tailRect = tailRange.getBoundingClientRect();
      const tailHeightPx = tailRect.height / cssScale;
      if (!allowEmptyPageSplit && tailHeightPx > 0 && tailHeightPx < lineHeightPx * 0.4) {
        return null;
      }

      const tailFrag = tailRange.extractContents();
      const pHead = para;
      const pTail = para.cloneNode(false) as HTMLElement;
      stripDuplicateIds(pTail);
      pTail.appendChild(tailFrag);

      const isJustified = (cs?.textAlign || para.style?.textAlign) === 'justify';
      applyParagraphSplitPostProcess(pHead, pTail, isJustified);

      pHead.parentNode?.insertBefore(pTail, pHead.nextSibling);
      return { head: pHead, tail: pTail };
    },

    splitTable(table, availableHeightPx, section, isPageEmpty, maxArticleHeightPx) {
      return splitTableInternal(
        table,
        availableHeightPx,
        section,
        isPageEmpty,
        maxArticleHeightPx,
        measurer,
        0,
      );
    },
  };
  return measurer;
}

interface ArticlePagePlan {
  templateArticle: HTMLElement;
  blocks: HTMLElement[];
}

interface SectionPagePlan {
  articles: ArticlePagePlan[];
  usedContentEnd: number;
  lastMarginBottom: number;
  maxHeightPx: number;
}

function isSplittableLongTextParagraph(el: HTMLElement, metric: BlockBoxMetrics): boolean {
  if (el.tagName?.toUpperCase() !== 'P') return false;
  if (hasClass(el, DOCX_KEEP_LINES_CLASS)) return false;
  if (hasIndivisibleDescendant(el)) return false;
  return metric.height > MIN_SPLIT_HEIGHT_PX * 2;
}

function estimateTableKeepPrefixHeight(table: HTMLElement, totalTableHeight: number): number {
  const structure = getDirectTableStructure(table);
  const rows = structure.allRows;
  if (rows.length <= 1) return totalTableHeight;

  const safeAfter = computeSafeTableSplitBoundaries(rows);
  const headerCount = resolveTableHeaderRowCount(rows, safeAfter);

  let firstSafeIdx = -1;
  for (let r = headerCount; r < rows.length - 1; r += 1) {
    if (safeAfter[r]) {
      firstSafeIdx = r;
      break;
    }
  }
  if (firstSafeIdx < 0) return totalTableHeight;

  const tableRect = table.getBoundingClientRect?.();
  const rowRect = rows[firstSafeIdx].getBoundingClientRect?.();
  const tableOffsetHeight = table.offsetHeight || tableRect?.height || 0;
  const cssScale =
    tableOffsetHeight > 0 && tableRect && tableRect.height > 0
      ? tableRect.height / tableOffsetHeight
      : 1;

  if (tableRect && rowRect && rowRect.bottom > tableRect.top) {
    const prefixH = (rowRect.bottom - tableRect.top) / cssScale;
    if (!hasClass(rows[firstSafeIdx], DOCX_TR_CANT_SPLIT_CLASS) && prefixH > MIN_SPLIT_HEIGHT_PX * 2) {
      const headerRect = headerCount > 0 ? rows[headerCount - 1].getBoundingClientRect?.() : null;
      const headerBottom =
        headerRect && headerRect.bottom > tableRect.top
          ? (headerRect.bottom - tableRect.top) / cssScale
          : 0;
      return Math.min(totalTableHeight, prefixH, headerBottom + Math.max(MIN_SPLIT_HEIGHT_PX, 64));
    }
    return Math.min(totalTableHeight, prefixH);
  }

  return totalTableHeight;
}

function measureGroupHeight(
  queue: HTMLElement[],
  metrics: BlockBoxMetrics[],
  startIdx: number,
  endIdx: number,
  initialUsedEnd: number,
  initialLastMarginBottom: number,
): number {
  let usedEnd = initialUsedEnd;
  let lastMb = initialLastMarginBottom;
  for (let i = startIdx; i <= endIdx; i += 1) {
    const m = metrics[i];
    const gap = i === startIdx && initialUsedEnd === 0 && initialLastMarginBottom === 0
      ? m.marginTop
      : collapseMargins(lastMb, m.marginTop);
    let effectiveHeight = m.height;
    if (i === endIdx) {
      if (isSplittableLongTextParagraph(queue[i], m)) {
        effectiveHeight = Math.min(m.height, Math.max(MIN_SPLIT_HEIGHT_PX, 64));
      } else if (queue[i].tagName?.toUpperCase() === 'TABLE') {
        effectiveHeight = estimateTableKeepPrefixHeight(queue[i], m.height);
      }
    }
    usedEnd += gap + effectiveHeight;
    lastMb = m.marginBottom;
  }
  return usedEnd;
}

function computeKeepNextGroupEnd(
  queue: HTMLElement[],
  metrics: BlockBoxMetrics[],
  idx: number,
  maxArticleHeightPx: number,
): number {
  const first = queue[idx];
  if (first.tagName?.toUpperCase() !== 'P') {
    return idx;
  }

  const hasExplicitKeepNext = hasClass(first, DOCX_KEEP_NEXT_CLASS);
  const hasImplicitImageCaptionKeep =
    idx + 1 < queue.length &&
    isImageOnlyParagraph(first) &&
    isShortCaptionLikeParagraph(queue[idx + 1], metrics[idx + 1], maxArticleHeightPx);

  if (!hasExplicitKeepNext && !hasImplicitImageCaptionKeep) {
    return idx;
  }

  let endIdx = idx;
  while (
    endIdx + 1 < queue.length &&
    endIdx - idx + 1 < MAX_KEEP_NEXT_GROUP_SIZE
  ) {
    const curr = queue[endIdx];
    const currExplicit =
      curr.tagName?.toUpperCase() === 'P' && hasClass(curr, DOCX_KEEP_NEXT_CLASS);
    const currImplicitImgCap =
      isImageOnlyParagraph(curr) &&
      isShortCaptionLikeParagraph(queue[endIdx + 1], metrics[endIdx + 1], maxArticleHeightPx);
    if (!currExplicit && !currImplicitImgCap) {
      break;
    }
    endIdx += 1;
  }
  return endIdx;
}

function clampTrailingMarginOnPage(page: SectionPagePlan): void {
  if (page.usedContentEnd + page.lastMarginBottom <= page.maxHeightPx + FIT_TOLERANCE_PX) return;
  const lastArticle = page.articles[page.articles.length - 1];
  const lastBlock = lastArticle?.blocks[lastArticle.blocks.length - 1];
  if (!lastBlock) return;
  const clamped = Math.max(0, Math.floor(page.maxHeightPx - page.usedContentEnd));
  lastBlock.style.marginBottom = `${clamped}px`;
}

function planSingleSectionPages(
  origSection: HTMLElement,
  articles: HTMLElement[],
  maxArticleHeightPx: number,
  measurer: DocxPaginationMeasurer,
): SectionPagePlan[] {
  const pages: SectionPagePlan[] = [];
  let currentPage: SectionPagePlan = {
    articles: [],
    usedContentEnd: 0,
    lastMarginBottom: 0,
    maxHeightPx: maxArticleHeightPx,
  };
  let usedContentEnd = 0;
  let lastMarginBottom = 0;
  let hasContentOnPage = false;

  const startNewPage = () => {
    currentPage.usedContentEnd = usedContentEnd;
    currentPage.lastMarginBottom = lastMarginBottom;
    pages.push(currentPage);
    currentPage = {
      articles: [],
      usedContentEnd: 0,
      lastMarginBottom: 0,
      maxHeightPx: maxArticleHeightPx,
    };
    usedContentEnd = 0;
    lastMarginBottom = 0;
    hasContentOnPage = false;
  };

  const ensureCurrentArticle = (templateArticle: HTMLElement): ArticlePagePlan => {
    const existing = currentPage.articles[currentPage.articles.length - 1];
    if (existing && existing.templateArticle === templateArticle) {
      return existing;
    }
    const created: ArticlePagePlan = { templateArticle, blocks: [] };
    currentPage.articles.push(created);
    return created;
  };

  for (const article of articles) {
    const colCount = measurer.getArticleColumnCount(article);
    const children = Array.from(article.children) as HTMLElement[];

    // 多栏 <article> 作为不可内部拆分的整体流单元处理，避免破坏多栏布局
    if (colCount > 1) {
      const m = measurer.measureBlock(article, origSection);
      const topGap = hasContentOnPage ? collapseMargins(lastMarginBottom, m.marginTop) : m.marginTop;
      const nextEnd = usedContentEnd + topGap + m.height;
      if (hasContentOnPage && nextEnd > maxArticleHeightPx + FIT_TOLERANCE_PX) {
        startNewPage();
      }
      const freshGap = hasContentOnPage ? collapseMargins(lastMarginBottom, m.marginTop) : m.marginTop;
      currentPage.articles.push({ templateArticle: article, blocks: children });
      usedContentEnd += freshGap + m.height;
      lastMarginBottom = m.marginBottom;
      hasContentOnPage = true;
      continue;
    }

    if (children.length === 0) continue;

    const queue = [...children];
    const metrics = queue.map((el) => measurer.measureBlock(el, origSection));
    let idx = 0;

    while (idx < queue.length) {
      const block = queue[idx];
      const m = metrics[idx];

      // keepNext 标题保护：若当前页非空且整组放不下当前页但可放入整张新页，整体移至下一页
      if (hasContentOnPage) {
        const groupEnd = computeKeepNextGroupEnd(queue, metrics, idx, maxArticleHeightPx);
        if (groupEnd > idx) {
          const onCurrentEnd = measureGroupHeight(
            queue,
            metrics,
            idx,
            groupEnd,
            usedContentEnd,
            lastMarginBottom,
          );
          if (onCurrentEnd > maxArticleHeightPx + FIT_TOLERANCE_PX) {
            const onFreshEnd = measureGroupHeight(queue, metrics, idx, groupEnd, 0, 0);
            if (onFreshEnd <= maxArticleHeightPx + FIT_TOLERANCE_PX) {
              startNewPage();
              continue;
            }
          }
        }
      }

      const topGap = hasContentOnPage ? collapseMargins(lastMarginBottom, m.marginTop) : m.marginTop;
      const nextEnd = usedContentEnd + topGap + m.height;

      if (nextEnd <= maxArticleHeightPx + FIT_TOLERANCE_PX) {
        ensureCurrentArticle(article).blocks.push(block);
        usedContentEnd = nextEnd;
        lastMarginBottom = m.marginBottom;
        hasContentOnPage = true;
        idx += 1;
        continue;
      }

      // 当前块溢出当前页剩余空间：尝试按段落行或表格行切分
      const availableForBlock = maxArticleHeightPx - (usedContentEnd + topGap);
      const tag = block.tagName?.toUpperCase();
      let splitResult: { head: HTMLElement; tail: HTMLElement } | null = null;

      if (tag === 'P') {
        splitResult = measurer.splitParagraph(block, availableForBlock, origSection, !hasContentOnPage);
      } else if (tag === 'TABLE') {
        splitResult = measurer.splitTable(
          block,
          availableForBlock,
          origSection,
          !hasContentOnPage,
          maxArticleHeightPx,
        );
      }

      if (splitResult) {
        const headMetrics = measurer.measureBlock(splitResult.head, origSection);
        const tailMetrics = measurer.measureBlock(splitResult.tail, origSection);

        ensureCurrentArticle(article).blocks.push(splitResult.head);
        usedContentEnd += topGap + headMetrics.height;
        lastMarginBottom = headMetrics.marginBottom;
        hasContentOnPage = true;

        queue[idx] = splitResult.head;
        metrics[idx] = headMetrics;
        queue.splice(idx + 1, 0, splitResult.tail);
        metrics.splice(idx + 1, 0, tailMetrics);

        startNewPage();
        idx += 1;
        continue;
      }

      // 不可切分或剩余空间不足：若当前页已有内容，推进至下一页重排；否则强制放置以保证单调收敛
      if (hasContentOnPage) {
        startNewPage();
        continue;
      }

      ensureCurrentArticle(article).blocks.push(block);
      usedContentEnd = nextEnd;
      lastMarginBottom = m.marginBottom;
      hasContentOnPage = true;
      idx += 1;
    }
  }

  if (hasContentOnPage || pages.length === 0) {
    currentPage.usedContentEnd = usedContentEnd;
    currentPage.lastMarginBottom = lastMarginBottom;
    pages.push(currentPage);
  }

  return pages;
}

function buildSectionPagePlanFromEntries(
  entries: Array<{ templateArticle: HTMLElement; block: HTMLElement; metric: BlockBoxMetrics }>,
  maxHeightPx: number,
): SectionPagePlan {
  const articles: ArticlePagePlan[] = [];
  let usedContentEnd = 0;
  let lastMarginBottom = 0;

  for (let i = 0; i < entries.length; i += 1) {
    const { templateArticle, block, metric } = entries[i];
    const lastArt = articles[articles.length - 1];
    if (lastArt && lastArt.templateArticle === templateArticle) {
      lastArt.blocks.push(block);
    } else {
      articles.push({ templateArticle, blocks: [block] });
    }
    const gap = i === 0 ? metric.marginTop : collapseMargins(lastMarginBottom, metric.marginTop);
    usedContentEnd += gap + metric.height;
    lastMarginBottom = metric.marginBottom;
  }

  return { articles, usedContentEnd, lastMarginBottom, maxHeightPx };
}

/**
 * 若分节包含脚注列表（<ol>），在末页高度预算中扣减脚注高度；
 * 若末页正文 + 脚注超出可用高度，将末页溢出的块顺延至新末页，防止脚注被挤出页底。
 */
function applyNotesBudgetToPlannedPages(
  plannedPages: SectionPagePlan[],
  notesHeightPx: number,
  maxArticleHeightPx: number,
  origSection: HTMLElement,
  measurer: DocxPaginationMeasurer,
): void {
  if (notesHeightPx <= 0 || plannedPages.length === 0) return;

  const lastPage = plannedPages[plannedPages.length - 1];
  const lastPageBudget = Math.max(0, maxArticleHeightPx - notesHeightPx);
  if (lastPage.usedContentEnd + notesHeightPx <= maxArticleHeightPx + FIT_TOLERANCE_PX) {
    lastPage.maxHeightPx = lastPageBudget;
    return;
  }

  // 收集末页全部单栏块；若含多栏整体 article 则保持原状仅收紧预算
  const entries: Array<{ templateArticle: HTMLElement; block: HTMLElement; metric: BlockBoxMetrics }> = [];
  for (const art of lastPage.articles) {
    if (measurer.getArticleColumnCount(art.templateArticle) > 1) {
      lastPage.maxHeightPx = lastPageBudget;
      return;
    }
    for (const blk of art.blocks) {
      entries.push({
        templateArticle: art.templateArticle,
        block: blk,
        metric: measurer.measureBlock(blk, origSection),
      });
    }
  }

  if (entries.length <= 1 || lastPageBudget < MIN_SPLIT_HEIGHT_PX) {
    lastPage.maxHeightPx = lastPageBudget;
    return;
  }

  let used = 0;
  let lastMb = 0;
  let splitIdx = 0;
  for (let i = 0; i < entries.length; i += 1) {
    const m = entries[i].metric;
    const gap = i === 0 ? m.marginTop : collapseMargins(lastMb, m.marginTop);
    if (used + gap + m.height <= lastPageBudget + FIT_TOLERANCE_PX) {
      used += gap + m.height;
      lastMb = m.marginBottom;
      splitIdx = i + 1;
    } else {
      break;
    }
  }

  if (splitIdx === 0) {
    splitIdx = 1;
  }
  if (splitIdx >= entries.length) {
    lastPage.maxHeightPx = lastPageBudget;
    return;
  }

  const stayPage = buildSectionPagePlanFromEntries(entries.slice(0, splitIdx), maxArticleHeightPx);
  const overflowPage = buildSectionPagePlanFromEntries(entries.slice(splitIdx), lastPageBudget);
  plannedPages.splice(plannedPages.length - 1, 1, stayPage, overflowPage);
}

function selectHeaderFooterPair(
  templates: DocxHeaderFooterTemplates | null,
  evenAndOddHeaders: boolean,
  globalPageIndex: number,
  origHeader: HTMLElement | null,
  origFooter: HTMLElement | null,
): { header: HTMLElement | null; footer: HTMLElement | null } {
  if (templates) {
    const pair =
      evenAndOddHeaders && globalPageIndex % 2 === 1
        ? (templates.even ?? templates.default)
        : templates.default;
    if (pair) {
      return {
        header: pair.header ? (pair.header.cloneNode(true) as HTMLElement) : null,
        footer: pair.footer ? (pair.footer.cloneNode(true) as HTMLElement) : null,
      };
    }
  }
  return {
    header: origHeader ? (origHeader.cloneNode(true) as HTMLElement) : null,
    footer: origFooter ? (origFooter.cloneNode(true) as HTMLElement) : null,
  };
}

function replaceSectionHeaderFooterInPlace(
  section: HTMLElement,
  pair: { header: HTMLElement | null; footer: HTMLElement | null },
): void {
  for (const oldHeader of getDirectChildrenByTag(section, 'HEADER')) {
    oldHeader.remove();
  }
  for (const oldFooter of getDirectChildrenByTag(section, 'FOOTER')) {
    oldFooter.remove();
  }
  if (pair.header) {
    stripDuplicateIds(pair.header);
    section.insertBefore(pair.header, section.firstChild ?? null);
  }
  if (pair.footer) {
    stripDuplicateIds(pair.footer);
    section.appendChild(pair.footer);
  }
}

/**
 * 检测 stageEl 中实际渲染高度超出单页纸张高度的 <section.docx>，
 * 对无预渲染分页符或严重溢出的分节执行块级/段落级/表格级几何自动分页。
 */
export async function paginateOverflowDocxSections(
  stageEl: HTMLElement,
  meta: DocxPaginationMeta,
  options?: PaginateDocxOptions,
): Promise<void> {
  const sections = getPageSections(stageEl);
  if (sections.length === 0) return;

  const measurer = options?.measurer ?? createDefaultDomMeasurer();
  const maxSectIdx = Math.max(0, meta.sectionMetas.length - 1);
  const templateCache = new Map<number, DocxHeaderFooterTemplates | null>();

  const getTemplatesForSection = async (
    sectIdx: number,
    sectProps: any,
  ): Promise<DocxHeaderFooterTemplates | null> => {
    if (options?.isCancelled?.()) return null;
    if (templateCache.has(sectIdx)) {
      return templateCache.get(sectIdx) ?? null;
    }
    if (!options?.renderHeaderFooterTemplates || !sectProps) {
      templateCache.set(sectIdx, null);
      return null;
    }
    try {
      const tpl = await options.renderHeaderFooterTemplates(sectProps);
      if (options?.isCancelled?.()) return null;
      templateCache.set(sectIdx, tpl);
      return tpl;
    } catch {
      templateCache.set(sectIdx, null);
      return null;
    }
  };

  let currentSectIdx = 0;
  let globalPageIndex = 0;
  const seenSectionFirstPage = new Set<number>();

  for (let sIdx = 0; sIdx < sections.length; sIdx += 1) {
    if (options?.isCancelled?.()) return;

    const origSection = sections[sIdx];
    const step = resolveSectionIndexStep(origSection, sIdx, currentSectIdx, maxSectIdx);
    const sectIdx = step.sectIdx;
    currentSectIdx = step.nextSectIdx;
    const sectProps = meta.sectionMetas[sectIdx]?.sectProps;
    const isFirstPageOfSection = !seenSectionFirstPage.has(sectIdx);
    seenSectionFirstPage.add(sectIdx);

    const hasParityShift =
      meta.evenAndOddHeaders &&
      globalPageIndex % 2 !== sIdx % 2 &&
      !(sectProps?.titlePage && isFirstPageOfSection);

    const origHeaders = getDirectChildrenByTag(origSection, 'HEADER');
    const origFooters = getDirectChildrenByTag(origSection, 'FOOTER');
    const origHeader = origHeaders[0] ?? null;
    const origFooter = origFooters[origFooters.length - 1] ?? null;

    const refreshParityIfNeeded = async (): Promise<void> => {
      if (!hasParityShift) return;
      const templates = await getTemplatesForSection(sectIdx, sectProps);
      if (options?.isCancelled?.()) return;
      if (templates) {
        const pair = selectHeaderFooterPair(
          templates,
          meta.evenAndOddHeaders,
          globalPageIndex,
          origHeader,
          origFooter,
        );
        replaceSectionHeaderFooterInPlace(origSection, pair);
      }
    };

    const pageMinHeightPx = measurer.getSectionMinHeightPx(origSection);
    const sectionHeightPx = measurer.getSectionHeightPx(origSection);

    const overflowThreshold = meta.hasLastRenderedPageBreak
      ? pageMinHeightPx * RENDERED_BREAK_OVERFLOW_RATIO
      : pageMinHeightPx + SECTION_OVERFLOW_TOLERANCE_PX;

    if (pageMinHeightPx <= 0 || sectionHeightPx <= overflowThreshold) {
      await refreshParityIfNeeded();
      if (options?.isCancelled?.()) return;
      globalPageIndex += 1;
      continue;
    }

    const articles = getDirectChildrenByTag(origSection, 'ARTICLE');
    if (articles.length === 0) {
      await refreshParityIfNeeded();
      if (options?.isCancelled?.()) return;
      globalPageIndex += 1;
      continue;
    }

    // 仅存在单一多栏 <article> 时跳过内部拆页，避免破坏多栏流
    if (articles.length === 1 && measurer.getArticleColumnCount(articles[0]) > 1) {
      await refreshParityIfNeeded();
      if (options?.isCancelled?.()) return;
      globalPageIndex += 1;
      continue;
    }

    const maxArticleHeightPx = measurer.getMaxArticleHeightPx(origSection, pageMinHeightPx);
    if (maxArticleHeightPx <= 0) {
      await refreshParityIfNeeded();
      if (options?.isCancelled?.()) return;
      globalPageIndex += 1;
      continue;
    }

    const origNotes = getDirectChildrenByTag(origSection, 'OL');
    let notesHeightPx = 0;
    for (const noteList of origNotes) {
      const nm = measurer.measureBlock(noteList, origSection);
      notesHeightPx += Math.max(0, nm.height + nm.marginTop + nm.marginBottom);
    }

    const plannedPages = planSingleSectionPages(origSection, articles, maxArticleHeightPx, measurer);
    if (notesHeightPx > 0) {
      applyNotesBudgetToPlannedPages(
        plannedPages,
        notesHeightPx,
        maxArticleHeightPx,
        origSection,
        measurer,
      );
    }

    if (plannedPages.length <= 1) {
      await refreshParityIfNeeded();
      if (options?.isCancelled?.()) return;
      globalPageIndex += 1;
      continue;
    }

    const needsSpecialTemplates = Boolean(sectProps?.titlePage || meta.evenAndOddHeaders);
    const templates = needsSpecialTemplates
      ? await getTemplatesForSection(sectIdx, sectProps)
      : null;
    if (options?.isCancelled?.()) return;

    // 仅在确认拆页后才收紧各页尾块 marginBottom，放弃拆页时绝不篡改原 DOM
    for (const pagePlan of plannedPages) {
      clampTrailingMarginOnPage(pagePlan);
    }

    const newSectionElements: HTMLElement[] = [];

    for (let localIdx = 0; localIdx < plannedPages.length; localIdx += 1) {
      const pagePlan = plannedPages[localIdx];
      const pageSection = origSection.cloneNode(false) as HTMLElement;
      stripDuplicateIds(pageSection);

      let pageHeader: HTMLElement | null;
      let pageFooter: HTMLElement | null;

      if (localIdx === 0 && !hasParityShift) {
        pageHeader = origHeader ? (origHeader.cloneNode(true) as HTMLElement) : null;
        pageFooter = origFooter ? (origFooter.cloneNode(true) as HTMLElement) : null;
      } else {
        const pair = selectHeaderFooterPair(
          templates,
          meta.evenAndOddHeaders,
          globalPageIndex,
          origHeader,
          origFooter,
        );
        pageHeader = pair.header;
        pageFooter = pair.footer;
      }

      if (pageHeader) {
        stripDuplicateIds(pageHeader);
        pageSection.appendChild(pageHeader);
      }

      for (const artPlan of pagePlan.articles) {
        const artEl = artPlan.templateArticle.cloneNode(false) as HTMLElement;
        stripDuplicateIds(artEl);
        for (const blk of artPlan.blocks) {
          artEl.appendChild(blk);
        }
        pageSection.appendChild(artEl);
      }

      if (localIdx === plannedPages.length - 1) {
        for (const noteList of origNotes) {
          pageSection.appendChild(noteList);
        }
      }

      if (pageFooter) {
        stripDuplicateIds(pageFooter);
        pageSection.appendChild(pageFooter);
      }

      newSectionElements.push(pageSection);
      globalPageIndex += 1;
    }

    const parentNode = origSection.parentNode;
    if (parentNode) {
      for (const newSec of newSectionElements) {
        parentNode.insertBefore(newSec, origSection);
      }
      origSection.remove();
    }
  }
}
