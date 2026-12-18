import type { DragPannerController } from './dragPanner';

export function clamp(value: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, value));
}

export function roundZoom(value: number): number {
  return Math.round(value * 100) / 100;
}

export function isEditableTarget(target: EventTarget | null): boolean {
  if (!target || typeof target !== 'object') {
    return false;
  }
  const maybeEl = target as Partial<HTMLElement> & { parentElement?: HTMLElement | null };
  const el =
    typeof maybeEl.tagName === 'string'
      ? maybeEl
      : maybeEl.parentElement && typeof maybeEl.parentElement.tagName === 'string'
        ? maybeEl.parentElement
        : null;
  if (!el || typeof el.tagName !== 'string') {
    return false;
  }
  const tag = el.tagName.toUpperCase();
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') {
    return true;
  }
  if (el.isContentEditable) {
    return true;
  }
  return Boolean(
    typeof el.closest === 'function' &&
      el.closest('[contenteditable="true"], [contenteditable=""], [role="textbox"]'),
  );
}

export function isRendererShortcutActive(rootEl: HTMLElement | null): boolean {
  if (!rootEl || !rootEl.isConnected) {
    return false;
  }
  if (rootEl.closest('[hidden]')) {
    return false;
  }
  if (typeof document !== 'undefined' && document.querySelector('dialog[open]')) {
    return false;
  }
  return true;
}

export function formatFileSize(bytes?: number): string {
  if (bytes === undefined || !Number.isFinite(bytes) || bytes <= 0) {
    return '';
  }
  if (bytes < 1024) {
    return `${Math.round(bytes)} B`;
  }
  if (bytes < 1024 * 1024) {
    return `${(bytes / 1024).toFixed(1)} KB`;
  }
  if (bytes < 1024 * 1024 * 1024) {
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

export function formatDuration(seconds: number): string {
  if (!Number.isFinite(seconds) || seconds < 0) {
    return '00:00';
  }
  const total = Math.floor(seconds);
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = total % 60;
  const mm = String(m).padStart(2, '0');
  const ss = String(s).padStart(2, '0');
  return h > 0 ? `${h}:${mm}:${ss}` : `${mm}:${ss}`;
}

export function attachDragPannerEvents(
  el: HTMLElement,
  panner: DragPannerController,
  options?: { detectTextHover?: boolean },
): () => void {
  const detectTextHover = options?.detectTextHover ?? true;

  el.addEventListener('mousedown', panner.handleMouseDown);
  if (detectTextHover) {
    el.addEventListener('mousemove', panner.handleHoverMove, { passive: true });
    el.addEventListener('mouseleave', panner.handleMouseLeave);
  }
  el.addEventListener('click', panner.handleClickCapture, true);

  return () => {
    el.removeEventListener('mousedown', panner.handleMouseDown);
    if (detectTextHover) {
      el.removeEventListener('mousemove', panner.handleHoverMove);
      el.removeEventListener('mouseleave', panner.handleMouseLeave);
    }
    el.removeEventListener('click', panner.handleClickCapture, true);
  };
}
