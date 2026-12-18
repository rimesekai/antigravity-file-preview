import {
  PptxViewer,
  type SlideHandle,
  type TextSearchResult,
} from '@aiden0z/pptx-renderer/browser';
import type {
  PptLayoutMode,
  PreviewRenderer,
  PreviewStateInfo,
} from '../types/preview';
import {
  PPTX_EMBEDDED_FONT_LIMITS,
  PPTX_ZIP_LIMITS,
  formatPptLoadError,
} from '../utils/pptConfig';
import { createDragPanner, type DragPannerController } from '../utils/dragPanner';
import { onLocaleChange, tr } from '../utils/i18n';
import {
  attachDragPannerEvents,
  clamp,
  isEditableTarget,
  isRendererShortcutActive,
  roundZoom,
} from '../utils/rendererCommon';
import { createWheelPager, type WheelPagerController } from '../utils/wheelPager';

const MIN_ZOOM = 0.5;
const MAX_ZOOM = 2.0;

function isAbortError(err: unknown): boolean {
  return (
    (err instanceof DOMException && err.name === 'AbortError') ||
    (err instanceof Error && err.name === 'AbortError')
  );
}

export function createPptRenderer(): PreviewRenderer {
  let rootEl: HTMLElement | null = null;
  let thumbsPanelEl: HTMLElement | null = null;
  let thumbsListEl: HTMLElement | null = null;
  let scrollEl: HTMLElement | null = null;
  let stageEl: HTMLElement | null = null;

  let viewer: PptxViewer | null = null;
  let wheelPager: WheelPagerController | null = null;
  let dragPanner: DragPannerController | null = null;
  let detachDragPannerEvents: (() => void) | null = null;
  let loadAbortController: AbortController | null = null;
  let thumbObserver: IntersectionObserver | null = null;
  const thumbHandles = new Map<number, SlideHandle>();
  const thumbItems = new Map<number, HTMLElement>();

  let destroyed = false;
  let loadGeneration = 0;
  let viewOpSeq = 0;
  let highlightSeq = 0;
  let suppressSlideChangeDepth = 0;

  let currentPage = 1;
  let totalPages = 0;
  let currentZoom = 1.0;
  let desiredZoomPercent = 100;
  let fitMode = true;
  let layoutMode: PptLayoutMode = 'slide';
  let thumbnailsVisible = false;
  let slideErrorCount = 0;

  let searchQuery = '';
  let searchResults: TextSearchResult[] = [];
  let activeMatchIndex = -1;

  let lastBuffer: ArrayBuffer | null = null;
  let lastMeta: { name: string; path: string; ext: string } | null = null;
  let stopLocaleSync: (() => void) | null = null;

  const stateListeners = new Set<(info: PreviewStateInfo) => void>();

  function emitState(): void {
    const warning =
      slideErrorCount > 0
        ? tr(
            `部分幻灯片（${slideErrorCount} 页）渲染异常，已跳过异常元素`,
            `${slideErrorCount} slide(s) had rendering errors; broken elements were skipped`,
          )
        : undefined;
    const info: PreviewStateInfo = {
      kind: 'ppt',
      page: totalPages > 0 ? currentPage : undefined,
      totalPages: totalPages > 0 ? totalPages : undefined,
      zoom: roundZoom(currentZoom),
      fitMode,
      layoutMode,
      thumbnailsVisible,
      searchMatches: searchResults.length,
      activeMatch: activeMatchIndex >= 0 ? activeMatchIndex + 1 : 0,
      warning,
    };
    for (const cb of stateListeners) {
      try {
        cb(info);
      } catch (err) {
        console.error('[pptRenderer] state listener error:', err);
      }
    }
    dragPanner?.syncState();
  }

  function disposeThumbnails(): void {
    if (thumbObserver) {
      thumbObserver.disconnect();
      thumbObserver = null;
    }
    for (const handle of thumbHandles.values()) {
      try {
        handle.dispose();
      } catch {
        // ignore disposal errors
      }
    }
    thumbHandles.clear();
    thumbItems.clear();
    if (thumbsListEl) {
      thumbsListEl.innerHTML = '';
    }
  }

  function updateActiveThumbnail(): void {
    if (!thumbnailsVisible) return;
    const activeIdx = currentPage - 1;
    for (const [idx, item] of thumbItems.entries()) {
      const isActive = idx === activeIdx;
      item.classList.toggle('is-active', isActive);
      item.setAttribute('aria-current', isActive ? 'true' : 'false');
      if (isActive) {
        item.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      }
    }
  }

  function buildThumbnails(): void {
    disposeThumbnails();
    if (!thumbnailsVisible || !thumbsListEl || !viewer || !viewer.presentationData) {
      return;
    }

    const count = viewer.slideCount;
    const slots: Array<{ index: number; item: HTMLElement; previewBox: HTMLElement }> = [];

    for (let i = 0; i < count; i++) {
      const item = document.createElement('button');
      item.type = 'button';
      item.className = 'fp-ppt-thumb-item';
      item.dataset.slideIndex = String(i);
      if (i === currentPage - 1) {
        item.classList.add('is-active');
        item.setAttribute('aria-current', 'true');
      }

      const previewBox = document.createElement('div');
      previewBox.className = 'fp-ppt-thumb-preview';

      const label = document.createElement('span');
      label.className = 'fp-ppt-thumb-label';
      label.textContent = String(i + 1);

      item.appendChild(previewBox);
      item.appendChild(label);
      item.addEventListener('click', () => {
        goToPage(i + 1);
      });

      thumbsListEl.appendChild(item);
      thumbItems.set(i, item);
      slots.push({ index: i, item, previewBox });
    }

    const mountThumb = (index: number, previewBox: HTMLElement): void => {
      if (destroyed || !viewer || thumbHandles.has(index)) return;
      try {
        const handle = viewer.renderThumbnailToContainer(index, previewBox, { width: 112 });
        if (handle) {
          thumbHandles.set(index, handle);
        }
      } catch (err) {
        console.warn(`[pptRenderer] thumbnail ${index + 1} render error:`, err);
      }
    };

    const unmountThumb = (index: number, previewBox: HTMLElement): void => {
      const handle = thumbHandles.get(index);
      if (handle) {
        try {
          handle.dispose();
        } catch {
          // ignore
        }
        thumbHandles.delete(index);
        previewBox.innerHTML = '';
      }
    };

    if (typeof IntersectionObserver !== 'undefined') {
      thumbObserver = new IntersectionObserver(
        (entries) => {
          for (const entry of entries) {
            const target = entry.target as HTMLElement;
            const idx = Number(target.dataset.slideIndex ?? '-1');
            if (idx < 0 || Number.isNaN(idx)) continue;
            const slot = slots[idx];
            if (!slot) continue;
            if (entry.isIntersecting) {
              mountThumb(idx, slot.previewBox);
            } else {
              unmountThumb(idx, slot.previewBox);
            }
          }
        },
        { root: thumbsListEl, rootMargin: '160px 160px', threshold: 0 }
      );
      for (const slot of slots) {
        thumbObserver.observe(slot.item);
      }
    } else {
      for (const slot of slots.slice(0, 12)) {
        mountThumb(slot.index, slot.previewBox);
      }
    }

    updateActiveThumbnail();
  }

  async function highlightActiveMatch(scroll = true): Promise<void> {
    const seq = ++highlightSeq;
    if (destroyed || !viewer || !viewer.presentationData) return;
    const gen = loadGeneration;
    const activeViewer = viewer;
    activeViewer.clearSearchHighlights();
    const match = activeMatchIndex >= 0 ? searchResults[activeMatchIndex] : undefined;
    if (!match) return;

    const handle = await activeViewer.highlightSearchResult(match, {
      className: 'fp-ppt-search-hit',
      borderColor: '#2563eb',
      backgroundColor: 'rgba(37, 99, 235, 0.18)',
      borderWidth: 2,
      borderRadius: 4,
      padding: 3,
      scrollIntoView: scroll ? { behavior: 'smooth', block: 'center' } : false,
    });

    if (destroyed || gen !== loadGeneration || seq !== highlightSeq || viewer !== activeViewer) {
      try {
        handle?.dispose();
      } catch {
        // ignore stale highlight disposal error
      }
      return;
    }

    if (scroll) {
      currentPage = match.slideIndex + 1;
      updateActiveThumbnail();
    }
  }

  function syncLayoutModeClass(targetEl: HTMLElement | null = stageEl): void {
    if (targetEl) {
      targetEl.classList.toggle('is-slide-mode', layoutMode === 'slide');
    }
  }

  function goToPage(page: number): void {
    if (destroyed || !viewer || totalPages <= 0 || !Number.isFinite(page)) return;
    const clamped = clamp(Math.round(page), 1, totalPages);
    currentPage = clamped;
    updateActiveThumbnail();
    emitState();
    void viewer.goToSlide(clamped - 1, { behavior: 'smooth', block: 'center' }).catch((err) => {
      if (!destroyed) {
        console.warn('[pptRenderer] goToSlide failed:', err);
      }
    });
    if (layoutMode === 'slide' && scrollEl) {
      scrollEl.scrollTop = 0;
      scrollEl.scrollLeft = 0;
    }
  }

  function nextPage(): void {
    if (totalPages <= 0 || currentPage >= totalPages) return;
    goToPage(currentPage + 1);
  }

  function prevPage(): void {
    if (totalPages <= 0 || currentPage <= 1) return;
    goToPage(currentPage - 1);
  }

  function handleKeyDown(e: KeyboardEvent): void {
    if (destroyed || !viewer || totalPages <= 0) return;
    if (!isRendererShortcutActive(rootEl)) return;
    if (e.defaultPrevented || e.isComposing) return;
    if (e.ctrlKey || e.metaKey || e.altKey || e.shiftKey) return;
    if (isEditableTarget(e.target)) return;

    if (e.key === 'ArrowLeft') {
      e.preventDefault();
      prevPage();
    } else if (e.key === 'ArrowRight') {
      e.preventDefault();
      nextPage();
    }
  }

  async function openBufferInternal(
    buffer: ArrayBuffer,
    meta: { name: string; path: string; ext: string },
    preserveViewState = false,
  ): Promise<void> {
    if (destroyed || !stageEl || !scrollEl) return;
    if (buffer.byteLength === 0) {
      throw formatPptLoadError(
        new Error(tr('PPTX 文件内容为空，无法渲染', 'PPTX file is empty and cannot be rendered.')),
      );
    }

    const useOffscreenSwap = preserveViewState && Boolean(viewer);
    const savedPage = preserveViewState ? currentPage : 1;
    const savedScrollTop = preserveViewState ? scrollEl.scrollTop : 0;
    const savedScrollLeft = preserveViewState ? scrollEl.scrollLeft : 0;
    const savedSearchQuery = preserveViewState ? searchQuery : '';
    const savedActiveMatchIndex = preserveViewState ? activeMatchIndex : -1;

    const gen = ++loadGeneration;
    if (!useOffscreenSwap) {
      viewOpSeq++;
      highlightSeq++;
      suppressSlideChangeDepth = 0;
    }

    if (loadAbortController) {
      loadAbortController.abort();
      loadAbortController = null;
    }
    loadAbortController = new AbortController();
    const signal = loadAbortController.signal;

    let targetStageEl: HTMLElement;
    let nextSlideErrorCount = 0;
    let promoted = !useOffscreenSwap;
    const initialZoomPercent = Math.round(currentZoom * 100);

    if (useOffscreenSwap) {
      targetStageEl = document.createElement('div');
      targetStageEl.className = 'fp-ppt-stage';
      syncLayoutModeClass(targetStageEl);
    } else {
      lastBuffer = buffer;
      lastMeta = meta;
      disposeThumbnails();
      if (viewer) {
        viewer.destroy();
        viewer = null;
      }
      stageEl.innerHTML = '';
      syncLayoutModeClass();
      wheelPager?.reset();
      dragPanner?.reset();
      searchResults = [];
      activeMatchIndex = -1;
      if (!preserveViewState) {
        searchQuery = '';
      }
      slideErrorCount = 0;
      currentPage = preserveViewState ? savedPage : 1;
      totalPages = 0;
      desiredZoomPercent = initialZoomPercent;
      targetStageEl = stageEl;
    }

    const instance = new PptxViewer(targetStageEl, {
      fitMode: 'contain',
      zoomPercent: initialZoomPercent,
      scrollContainer: scrollEl,
      zipLimits: PPTX_ZIP_LIMITS,
      embeddedFontLimits: PPTX_EMBEDDED_FONT_LIMITS,
      externalMedia: 'block',
      lazySlides: true,
      lazyMedia: true,
      pdfjs: false,
      onSlideChange: (index) => {
        if (destroyed || !promoted || viewer !== instance || suppressSlideChangeDepth > 0) return;
        currentPage = index + 1;
        updateActiveThumbnail();
        emitState();
      },
      onSlideError: (index, err) => {
        if (destroyed) return;
        if (!promoted) {
          if (gen === loadGeneration) {
            console.warn(`[pptRenderer] slide ${index + 1} error:`, err);
            nextSlideErrorCount++;
          }
          return;
        }
        if (viewer !== instance) return;
        console.warn(`[pptRenderer] slide ${index + 1} error:`, err);
        slideErrorCount++;
        emitState();
      },
    });

    if (!useOffscreenSwap) {
      viewer = instance;
      // 防止 open 内部初始 renderSlide(0)/renderList() 触发的 slidechange 覆盖待恢复页码
      suppressSlideChangeDepth++;
    }

    try {
      await instance.open(buffer, {
        renderMode: layoutMode,
        listOptions: {
          windowed: true,
          initialSlides: 4,
          batchSize: 6,
          overscanViewport: 1.5,
          showSlideLabels: true,
        },
        signal,
        lazySlides: true,
        lazyMedia: true,
      });
    } catch (err) {
      const aborted =
        signal.aborted || destroyed || gen !== loadGeneration || isAbortError(err);

      if (viewer === instance) {
        viewer = null;
      }
      try {
        instance.destroy();
      } catch {
        // 忽略清理失败
      }

      if (aborted) {
        if (gen === loadGeneration) {
          if (!useOffscreenSwap) {
            suppressSlideChangeDepth = Math.max(0, suppressSlideChangeDepth - 1);
          }
          if (loadAbortController?.signal === signal) {
            loadAbortController = null;
          }
        }
        return;
      }

      if (gen === loadGeneration) {
        if (loadAbortController?.signal === signal) {
          loadAbortController = null;
        }
        if (!useOffscreenSwap) {
          suppressSlideChangeDepth = 0;
          totalPages = 0;
          currentPage = 1;
          searchResults = [];
          activeMatchIndex = -1;
          slideErrorCount = 0;
          if (stageEl) {
            stageEl.innerHTML = '';
            syncLayoutModeClass();
            wheelPager?.reset();
            dragPanner?.reset();
          }
          emitState();
        }
      }
      throw formatPptLoadError(err);
    }

    if (destroyed || gen !== loadGeneration || !stageEl || !scrollEl) {
      if (viewer === instance) {
        viewer = null;
      }
      try {
        instance.destroy();
      } catch {
        // 忽略清理失败
      }
      return;
    }

    if (useOffscreenSwap) {
      viewOpSeq++;
      highlightSeq++;
      suppressSlideChangeDepth++;
      disposeThumbnails();
      const prevViewer = viewer;
      if (prevViewer) {
        try {
          prevViewer.destroy();
        } catch {
          // 忽略旧实例清理失败
        }
      }
      stageEl.replaceWith(targetStageEl);
      stageEl = targetStageEl;
      syncLayoutModeClass();
      viewer = instance;
      promoted = true;
      lastBuffer = buffer;
      lastMeta = meta;
      desiredZoomPercent = initialZoomPercent;
      slideErrorCount = nextSlideErrorCount;
      wheelPager?.reset();
      dragPanner?.reset();
      searchResults = [];
      activeMatchIndex = -1;
    }

    try {
      totalPages = instance.slideCount;
      if (totalPages <= 0) {
        currentPage = 0;
      } else if (preserveViewState) {
        currentPage = clamp(savedPage, 1, totalPages);
      } else {
        currentPage = instance.currentSlideIndex + 1;
      }

      if (preserveViewState && totalPages > 0) {
        if (layoutMode === 'slide') {
          if (currentPage - 1 !== instance.currentSlideIndex) {
            await instance.goToSlide(currentPage - 1, { behavior: 'instant', block: 'center' });
          }
          if (scrollEl) {
            scrollEl.scrollTop = savedScrollTop;
            scrollEl.scrollLeft = savedScrollLeft;
          }
        } else {
          if (savedScrollTop > 0 || savedScrollLeft > 0) {
            if (scrollEl) {
              scrollEl.scrollTop = savedScrollTop;
              scrollEl.scrollLeft = savedScrollLeft;
            }
          } else if (currentPage > 1) {
            await instance.goToSlide(currentPage - 1, { behavior: 'instant', block: 'center' });
          }
        }

        if (!destroyed && gen === loadGeneration && savedSearchQuery) {
          searchQuery = savedSearchQuery;
          searchResults = instance.searchText(savedSearchQuery, { matchCase: false });
          if (searchResults.length > 0) {
            activeMatchIndex =
              savedActiveMatchIndex >= 0
                ? clamp(savedActiveMatchIndex, 0, searchResults.length - 1)
                : 0;
            const match = searchResults[activeMatchIndex];
            // 原地刷新恢复高亮时不跳转页码，也不破坏既有滚动位置
            if (layoutMode === 'list' || (match && match.slideIndex === currentPage - 1)) {
              await highlightActiveMatch(false);
            }
          }
          if (scrollEl && layoutMode === 'list' && (savedScrollTop > 0 || savedScrollLeft > 0)) {
            scrollEl.scrollTop = savedScrollTop;
            scrollEl.scrollLeft = savedScrollLeft;
          }
        }
      } else if (scrollEl) {
        scrollEl.scrollTop = 0;
        scrollEl.scrollLeft = 0;
      }

      if (destroyed || gen !== loadGeneration) {
        return;
      }

      if (thumbnailsVisible) {
        buildThumbnails();
      } else {
        updateActiveThumbnail();
      }

      emitState();
    } finally {
      if (gen === loadGeneration) {
        suppressSlideChangeDepth = Math.max(0, suppressSlideChangeDepth - 1);
        if (loadAbortController?.signal === signal) {
          loadAbortController = null;
        }
      }
    }
  }

  function cleanupMountedListeners(): void {
    window.removeEventListener('keydown', handleKeyDown);
    if (scrollEl && wheelPager) {
      scrollEl.removeEventListener('wheel', wheelPager.handleWheel);
    }
    wheelPager?.destroy();
    wheelPager = null;

    detachDragPannerEvents?.();
    detachDragPannerEvents = null;
    dragPanner?.destroy();
    dragPanner = null;

    stopLocaleSync?.();
    stopLocaleSync = null;
  }

  return {
    mount(container: HTMLElement): void {
      cleanupMountedListeners();
      disposeThumbnails();
      if (viewer) {
        viewer.destroy();
        viewer = null;
      }
      if (destroyed) {
        destroyed = false;
      }
      container.innerHTML = '';

      rootEl = document.createElement('div');
      rootEl.className = 'fp-ppt-root';

      const bodyEl = document.createElement('div');
      bodyEl.className = 'fp-ppt-body';

      thumbsPanelEl = document.createElement('aside');
      thumbsPanelEl.className = 'fp-ppt-thumbs';
      thumbsPanelEl.hidden = !thumbnailsVisible;

      const thumbsHeaderEl = document.createElement('div');
      thumbsHeaderEl.className = 'fp-ppt-thumbs-header';

      const thumbsTitleEl = document.createElement('span');
      const thumbsCloseBtn = document.createElement('button');
      thumbsCloseBtn.type = 'button';
      thumbsCloseBtn.className = 'fp-ppt-thumbs-close';
      thumbsCloseBtn.textContent = '×';
      const applyPptLocale = () => {
        thumbsTitleEl.textContent = tr('幻灯片缩略图', 'Slides');
        const closeLabel = tr('收起缩略图', 'Collapse thumbnails');
        thumbsCloseBtn.title = closeLabel;
        thumbsCloseBtn.setAttribute('aria-label', closeLabel);
      };
      applyPptLocale();
      stopLocaleSync?.();
      stopLocaleSync = onLocaleChange(() => {
        applyPptLocale();
        if (slideErrorCount > 0) {
          emitState();
        }
      });
      thumbsCloseBtn.addEventListener('click', () => {
        this.toggleThumbnails?.(false);
      });

      thumbsHeaderEl.appendChild(thumbsTitleEl);
      thumbsHeaderEl.appendChild(thumbsCloseBtn);

      thumbsListEl = document.createElement('div');
      thumbsListEl.className = 'fp-ppt-thumbs-list';

      thumbsPanelEl.appendChild(thumbsHeaderEl);
      thumbsPanelEl.appendChild(thumbsListEl);

      scrollEl = document.createElement('div');
      scrollEl.className = 'fp-ppt-scroll';

      stageEl = document.createElement('div');
      stageEl.className = 'fp-ppt-stage';
      syncLayoutModeClass();

      wheelPager?.destroy();
      wheelPager = createWheelPager({
        getScrollContainer: () => scrollEl,
        isEnabled: () => !destroyed && Boolean(viewer) && layoutMode === 'slide' && totalPages > 1,
        getPageInfo: () => ({ currentPage, totalPages }),
        onPrevPage: prevPage,
        onNextPage: nextPage,
      });
      scrollEl.addEventListener('wheel', wheelPager.handleWheel, { passive: false });

      // 挂载放大后鼠标拖拽平移控制器（悬停文字选字、空白处拖拽平移）
      dragPanner?.destroy();
      dragPanner = createDragPanner({
        getScrollContainer: () => scrollEl,
        isEnabled: () => {
          if (destroyed || !viewer || fitMode) return false;
          if (currentZoom > 1) return true;
          const scrollContainer = scrollEl;
          return (
            scrollContainer !== null &&
            (scrollContainer.scrollWidth > scrollContainer.clientWidth + 2 ||
              scrollContainer.scrollHeight > scrollContainer.clientHeight + 2)
          );
        },
      });
      detachDragPannerEvents = attachDragPannerEvents(scrollEl, dragPanner, {
        detectTextHover: true,
      });

      scrollEl.appendChild(stageEl);
      bodyEl.appendChild(thumbsPanelEl);
      bodyEl.appendChild(scrollEl);
      rootEl.appendChild(bodyEl);
      container.appendChild(rootEl);

      window.addEventListener('keydown', handleKeyDown);
    },

    async loadBuffer(buffer: ArrayBuffer, meta: { name: string; path: string; ext: string }): Promise<void> {
      await openBufferInternal(buffer, meta, false);
    },

    async reloadBuffer(buffer: ArrayBuffer, meta: { name: string; path: string; ext: string }): Promise<void> {
      await openBufferInternal(buffer, meta, true);
    },

    async refresh(): Promise<void> {
      if (!lastBuffer || !lastMeta) return;
      await openBufferInternal(lastBuffer, lastMeta, true);
    },

    setZoom(zoom: number | 'fit'): void {
      if (zoom === 'fit') {
        fitMode = true;
        currentZoom = 1.0;
      } else if (Number.isFinite(zoom)) {
        fitMode = false;
        currentZoom = clamp(zoom, MIN_ZOOM, MAX_ZOOM);
      } else {
        return;
      }

      const seq = ++viewOpSeq;
      const targetPercent = Math.round(currentZoom * 100);
      const prevDesiredPercent = desiredZoomPercent;
      desiredZoomPercent = targetPercent;

      if (viewer && viewer.presentationData) {
        const activeViewer = viewer;
        const needsFitModeReset = activeViewer.fitMode !== 'contain';
        const needsUpdate = needsFitModeReset || prevDesiredPercent !== targetPercent;
        if (needsUpdate) {
          const gen = loadGeneration;
          suppressSlideChangeDepth++;
          const zoomTask = needsFitModeReset
            ? activeViewer.setFitMode('contain').then(() => activeViewer.setZoom(targetPercent))
            : activeViewer.setZoom(targetPercent);

          void zoomTask
            .then(async () => {
              if (
                destroyed ||
                gen !== loadGeneration ||
                seq !== viewOpSeq ||
                viewer !== activeViewer ||
                !activeViewer.presentationData
              ) {
                return;
              }
              if (layoutMode === 'list' && totalPages > 0) {
                const latestIndex = clamp(currentPage - 1, 0, totalPages - 1);
                await activeViewer.goToSlide(latestIndex, { behavior: 'instant', block: 'center' });
              }
              if (activeMatchIndex >= 0) {
                const match = searchResults[activeMatchIndex];
                if (layoutMode === 'list' || (match && match.slideIndex === currentPage - 1)) {
                  await highlightActiveMatch(false);
                }
              }
              dragPanner?.syncState();
            })
            .catch((err) => {
              if (!destroyed && gen === loadGeneration) {
                console.warn('[pptRenderer] setZoom failed:', err);
              }
            })
            .finally(() => {
              if (gen === loadGeneration) {
                suppressSlideChangeDepth = Math.max(0, suppressSlideChangeDepth - 1);
              }
            });
        }
      }
      emitState();
    },

    nextPage,
    prevPage,
    goToPage,

    setLayoutMode(mode: PptLayoutMode): void {
      if (mode !== 'slide' && mode !== 'list') return;
      if (layoutMode === mode) return;
      layoutMode = mode;
      syncLayoutModeClass();
      wheelPager?.reset();
      dragPanner?.reset();
      if (mode === 'slide' && scrollEl) {
        scrollEl.scrollTop = 0;
        scrollEl.scrollLeft = 0;
      }

      const seq = ++viewOpSeq;
      if (viewer && viewer.presentationData) {
        const gen = loadGeneration;
        const activeViewer = viewer;
        const initialTargetIndex = clamp(currentPage - 1, 0, Math.max(0, totalPages - 1));
        highlightSeq++;
        activeViewer.clearSearchHighlights();
        suppressSlideChangeDepth++;
        const switchTask =
          mode === 'slide'
            ? activeViewer.renderSlide(initialTargetIndex)
            : activeViewer.renderList({
                windowed: true,
                initialSlides: 4,
                batchSize: 6,
                overscanViewport: 1.5,
                showSlideLabels: true,
              });

        void switchTask
          .then(async () => {
            if (
              destroyed ||
              gen !== loadGeneration ||
              seq !== viewOpSeq ||
              viewer !== activeViewer ||
              !activeViewer.presentationData
            ) {
              return;
            }
            // 读取异步结束时最新的 currentPage，避免并发 goToPage 被旧闭包值覆盖
            const latestIndex = clamp(currentPage - 1, 0, Math.max(0, totalPages - 1));
            if (mode === 'list' || activeViewer.currentSlideIndex !== latestIndex) {
              await activeViewer.goToSlide(latestIndex, { behavior: 'instant', block: 'center' });
            }
            if (activeMatchIndex >= 0) {
              const match = searchResults[activeMatchIndex];
              if (mode === 'list' || (match && match.slideIndex === currentPage - 1)) {
                await highlightActiveMatch(false);
              }
            }
            dragPanner?.syncState();
          })
          .catch((err) => {
            if (!destroyed && gen === loadGeneration) {
              console.warn('[pptRenderer] setLayoutMode failed:', err);
            }
          })
          .finally(() => {
            if (gen === loadGeneration) {
              suppressSlideChangeDepth = Math.max(0, suppressSlideChangeDepth - 1);
            }
          });
      }
      emitState();
    },

    toggleThumbnails(visible?: boolean): void {
      const next = visible !== undefined ? visible : !thumbnailsVisible;
      if (next === thumbnailsVisible) return;
      thumbnailsVisible = next;
      if (thumbsPanelEl) {
        thumbsPanelEl.hidden = !thumbnailsVisible;
      }
      if (thumbnailsVisible) {
        buildThumbnails();
      } else {
        disposeThumbnails();
      }
      emitState();
    },

    async search(query: string): Promise<{ total: number; current: number }> {
      highlightSeq++;
      searchQuery = query.trim();
      if (!viewer || !viewer.presentationData) {
        searchResults = [];
        activeMatchIndex = -1;
        emitState();
        return { total: 0, current: 0 };
      }

      viewer.clearSearchHighlights();
      if (!searchQuery) {
        searchResults = [];
        activeMatchIndex = -1;
        emitState();
        return { total: 0, current: 0 };
      }

      searchResults = viewer.searchText(searchQuery, { matchCase: false });
      if (searchResults.length === 0) {
        activeMatchIndex = -1;
        emitState();
        return { total: 0, current: 0 };
      }

      activeMatchIndex = 0;
      await highlightActiveMatch(true);
      emitState();
      return { total: searchResults.length, current: 1 };
    },

    nextMatch(): void {
      if (searchResults.length === 0) return;
      activeMatchIndex = (activeMatchIndex + 1) % searchResults.length;
      void highlightActiveMatch(true)
        .then(() => {
          if (!destroyed) emitState();
        })
        .catch((err) => {
          if (!destroyed) {
            console.warn('[pptRenderer] nextMatch failed:', err);
          }
        });
    },

    prevMatch(): void {
      if (searchResults.length === 0) return;
      activeMatchIndex = (activeMatchIndex - 1 + searchResults.length) % searchResults.length;
      void highlightActiveMatch(true)
        .then(() => {
          if (!destroyed) emitState();
        })
        .catch((err) => {
          if (!destroyed) {
            console.warn('[pptRenderer] prevMatch failed:', err);
          }
        });
    },

    onStateChange(cb: (info: PreviewStateInfo) => void): void {
      stateListeners.add(cb);
    },

    destroy(): void {
      destroyed = true;
      loadGeneration++;
      viewOpSeq++;
      highlightSeq++;
      suppressSlideChangeDepth = 0;

      cleanupMountedListeners();

      if (loadAbortController) {
        loadAbortController.abort();
        loadAbortController = null;
      }

      disposeThumbnails();

      if (viewer) {
        viewer.destroy();
        viewer = null;
      }

      if (rootEl) {
        rootEl.remove();
      }

      rootEl = null;
      thumbsPanelEl = null;
      thumbsListEl = null;
      scrollEl = null;
      stageEl = null;
      lastBuffer = null;
      lastMeta = null;
      searchQuery = '';
      searchResults = [];
      activeMatchIndex = -1;
      totalPages = 0;
      currentPage = 1;
      stateListeners.clear();
    },
  };
}
