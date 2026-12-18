export const DOCX_SECTION_END_CLASS_PREFIX = 'fp-sect-end-';

const DEFAULT_PT_TO_PX = 96 / 72;
const DEFAULT_PX_TO_PT = 72 / 96;

const ptToPxCache = new WeakMap<HTMLElement, number>();

export interface XmlAttrLike {
  localName?: string;
  name?: string;
  value: string;
}

export interface XmlElementLike {
  localName?: string;
  tagName?: string;
  nodeType?: number;
  childNodes?: ArrayLike<any>;
  children?: ArrayLike<any>;
  attributes?: ArrayLike<XmlAttrLike>;
  getAttribute?: (name: string) => string | null;
}

/**
 * 提取 XML 元素去掉命名空间前缀后的 localName。
 */
export function xmlLocalName(
  node: { localName?: string; tagName?: string } | null | undefined,
): string {
  if (!node) return '';
  if (node.localName) return node.localName;
  const tag = node.tagName ?? '';
  const idx = tag.indexOf(':');
  return idx >= 0 ? tag.slice(idx + 1) : tag;
}

/**
 * 读取 XML 元素的直接子元素列表（兼容真实 DOM 的 children 与轻量 Mock 的 childNodes）。
 */
export function xmlChildElements(
  elem: XmlElementLike | null | undefined,
  localName?: string,
): XmlElementLike[] {
  const result: XmlElementLike[] = [];
  if (!elem) return result;
  const source = elem.children ?? elem.childNodes;
  if (!source) return result;

  for (let i = 0; i < source.length; i += 1) {
    const child = source[i];
    if (!child || typeof child !== 'object') continue;
    // Node.ELEMENT_NODE === 1；测试 mock 允许省略 nodeType
    if (child.nodeType !== undefined && child.nodeType !== 1) continue;
    const name = xmlLocalName(child);
    if (!name) continue;
    if (localName === undefined || name === localName) {
      result.push(child as XmlElementLike);
    }
  }
  return result;
}

/**
 * 查找首个匹配 localName 的 XML 直接子元素。
 */
export function xmlFirstChild(
  elem: XmlElementLike | null | undefined,
  localName: string,
): XmlElementLike | null {
  if (!elem) return null;
  const source = elem.children ?? elem.childNodes;
  if (!source) return null;

  for (let i = 0; i < source.length; i += 1) {
    const child = source[i];
    if (!child || typeof child !== 'object') continue;
    if (child.nodeType !== undefined && child.nodeType !== 1) continue;
    if (xmlLocalName(child) === localName) {
      return child as XmlElementLike;
    }
  }
  return null;
}

/**
 * 读取 XML 元素属性值，支持传单个属性名或候选名数组（如 ['w:val', 'val']）。
 */
export function xmlAttr(
  elem: XmlElementLike | null | undefined,
  names: string | readonly string[],
): string | null {
  if (!elem) return null;
  const nameList = typeof names === 'string' ? [names] : names;

  if (typeof elem.getAttribute === 'function') {
    for (const name of nameList) {
      const val = elem.getAttribute(name);
      if (val !== null && val !== undefined && val !== '') {
        return val;
      }
    }
  }

  const attrs = elem.attributes;
  if (attrs) {
    for (let i = 0; i < attrs.length; i += 1) {
      const attr = attrs[i];
      if (!attr) continue;
      const attrName = attr.name ?? '';
      const local =
        attr.localName ??
        (attrName.includes(':') ? attrName.slice(attrName.lastIndexOf(':') + 1) : attrName);
      if ((attrName && nameList.includes(attrName)) || (local && nameList.includes(local))) {
        if (attr.value !== undefined && attr.value !== null && attr.value !== '') {
          return attr.value;
        }
      }
    }
  }

  return null;
}

/**
 * 获取 stageEl 下所有的 Word 页面节元素（优先 .docx-wrapper > section.docx，回退 section.docx）。
 */
export function getPageSections(stageEl: HTMLElement | null | undefined): HTMLElement[] {
  if (!stageEl || typeof stageEl.querySelectorAll !== 'function') return [];
  const wrapped = Array.from(stageEl.querySelectorAll<HTMLElement>('.docx-wrapper > section.docx'));
  if (wrapped.length > 0) return wrapped;
  return Array.from(stageEl.querySelectorAll<HTMLElement>('section.docx'));
}

function extractMaxSectionEndFromElement(el: Element, currentMax: number | null): number | null {
  let maxIdx = currentMax;
  const classes = el.classList ? Array.from(el.classList) : (el.className ?? '').toString().split(/\s+/);
  for (const cls of classes) {
    if (!cls.startsWith(DOCX_SECTION_END_CLASS_PREFIX)) continue;
    const parsed = Number.parseInt(cls.slice(DOCX_SECTION_END_CLASS_PREFIX.length), 10);
    if (Number.isFinite(parsed) && (maxIdx === null || parsed > maxIdx)) {
      maxIdx = parsed;
    }
  }
  return maxIdx;
}

/**
 * 在指定元素（通常为 <section.docx>）及其后代中查找最大的分节结束标记索引（fp-sect-end-*）。
 */
export function findMaxEndedSectionIndex(el: Element): number | null {
  let maxIdx = extractMaxSectionEndFromElement(el, null);
  if (typeof el.querySelectorAll !== 'function') return maxIdx;
  const markers = el.querySelectorAll(`[class*="${DOCX_SECTION_END_CLASS_PREFIX}"]`);
  for (const marker of markers) {
    maxIdx = extractMaxSectionEndFromElement(marker, maxIdx);
  }
  return maxIdx;
}

function hasVisibleBlockContent(el: Element): boolean {
  const text = el.textContent;
  if (text && text.replace(/[\s\u00a0\u200B\uFEFF]/g, '').length > 0) {
    return true;
  }
  if (typeof el.querySelector === 'function') {
    return Boolean(el.querySelector('img, svg, math, canvas, table'));
  }
  return false;
}

function elementHasClass(el: Element, cls: string): boolean {
  if (el.classList && typeof el.classList.contains === 'function') {
    return el.classList.contains(cls);
  }
  return (el.className ?? '').toString().split(/\s+/).includes(cls);
}

/**
 * 检测某页的 fp-sect-end-* 标记是否仅为上一节带换页符末段被拆到本页首段的空尾屑：
 * 满足条件：非首页、该标记仅出现在本页首个 <article> 的首个空块上、且后续紧跟实际可见内容。
 */
function isDriftedLeadingEmptySectionEnd(
  sectionEl: Element,
  endedIdx: number,
  pageIndex: number,
): boolean {
  if (pageIndex <= 0) return false;
  const targetCls = `${DOCX_SECTION_END_CLASS_PREFIX}${endedIdx}`;

  let firstArticle: Element | null = null;
  let hasSubsequentContent = false;
  const children = Array.from(sectionEl.children ?? []);
  for (const ch of children) {
    if (ch.tagName?.toUpperCase() !== 'ARTICLE') continue;
    if (!firstArticle) {
      firstArticle = ch;
    } else if (hasVisibleBlockContent(ch)) {
      hasSubsequentContent = true;
    }
  }
  if (!firstArticle) return false;

  const firstArticleChildren = Array.from(firstArticle.children ?? []);
  if (firstArticleChildren.length === 0) return false;

  const firstBlock = firstArticleChildren[0];
  if (!elementHasClass(firstBlock, targetCls)) return false;
  if (hasVisibleBlockContent(firstBlock)) return false;

  for (let i = 1; i < firstArticleChildren.length; i += 1) {
    const blk = firstArticleChildren[i];
    if (elementHasClass(blk, targetCls)) return false;
    if (hasVisibleBlockContent(blk)) {
      hasSubsequentContent = true;
    }
  }
  return hasSubsequentContent;
}

/**
 * 根据当前页的 fp-sect-end-* 标记与当前游标计算本页所属分节索引及下一页游标：
 * - 强制分节索引单调不减，防止换页克隆出的重复 fp-sect-end-* 把后续页倒退回上一节；
 * - 识别带换页符分节末段漂移到下一节首页首行的空尾屑，避免误归类到上一节。
 */
export function resolveSectionIndexStep(
  sectionEl: Element,
  pageIndex: number,
  currentSectIdx: number,
  maxSectIdx: number,
): { sectIdx: number; nextSectIdx: number } {
  const endedIdx = findMaxEndedSectionIndex(sectionEl);
  if (endedIdx !== null && endedIdx >= currentSectIdx) {
    const clampedEnded = Math.min(endedIdx, maxSectIdx);
    const nextIdx = Math.min(clampedEnded + 1, maxSectIdx);
    if (isDriftedLeadingEmptySectionEnd(sectionEl, endedIdx, pageIndex)) {
      return { sectIdx: nextIdx, nextSectIdx: nextIdx };
    }
    return { sectIdx: clampedEnded, nextSectIdx: nextIdx };
  }
  return { sectIdx: currentSectIdx, nextSectIdx: currentSectIdx };
}

/**
 * 测量 1pt 对应的 CSS px 数（带按 stageEl 粒度的 WeakMap 缓存，避免重复插入探针触发回流）。
 */
export function measurePointToPixel(stageEl: HTMLElement): number {
  const cached = ptToPxCache.get(stageEl);
  if (cached !== undefined) return cached;

  if (typeof document === 'undefined' || typeof document.createElement !== 'function') {
    return DEFAULT_PT_TO_PX;
  }

  const probe = document.createElement('div');
  probe.style.position = 'absolute';
  probe.style.visibility = 'hidden';
  probe.style.pointerEvents = 'none';
  probe.style.width = '100pt';
  stageEl.appendChild(probe);
  const px = probe.offsetWidth;
  probe.remove();

  if (Number.isFinite(px) && px > 0) {
    const ratio = px / 100;
    ptToPxCache.set(stageEl, ratio);
    return ratio;
  }
  return DEFAULT_PT_TO_PX;
}

/**
 * 测量 1px 对应的 pt 数（复用 measurePointToPixel 的单次测量缓存）。
 */
export function measurePixelToPoint(stageEl: HTMLElement): number {
  const ptToPx = measurePointToPixel(stageEl);
  return ptToPx > 0 ? 1 / ptToPx : DEFAULT_PX_TO_PT;
}
