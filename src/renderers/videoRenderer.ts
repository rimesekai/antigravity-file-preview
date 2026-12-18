import {
  LARGE_PDF_THRESHOLD_BYTES,
  type PreviewRenderer,
  type PreviewStateInfo,
  type VideoMountInfo,
} from '../types/preview';
import { onLocaleChange, tr } from '../utils/i18n';
import { formatDuration, formatFileSize } from '../utils/rendererCommon';

/**
 * 创建 MP4 视频流式播放器（基于独立端口 HTTP Range 206 按需分片播放，支持 20MB 以上大视频）。
 */
export function createVideoRenderer(): PreviewRenderer {
  let container: HTMLElement | null = null;
  let rootEl: HTMLElement | null = null;
  let videoEl: HTMLVideoElement | null = null;
  let metaGroupEl: HTMLElement | null = null;
  let errorEl: HTMLElement | null = null;
  const stateListeners = new Set<(info: PreviewStateInfo) => void>();
  let activeObjectUrl: string | null = null;
  let currentExt = '';
  let currentSize: number | undefined;
  let playbackRate = 1;
  let loopEnabled = false;
  let destroyed = false;
  let hasLoadError = false;
  let stopLocaleSync: (() => void) | null = null;

  const emitState = () => {
    const info: PreviewStateInfo = {
      kind: 'mp4',
      fileSize: currentSize,
    };
    for (const cb of stateListeners) {
      try {
        cb(info);
      } catch (err) {
        console.error('[videoRenderer] state listener error:', err);
      }
    }
  };

  const revokeObjectUrl = () => {
    if (activeObjectUrl) {
      URL.revokeObjectURL(activeObjectUrl);
      activeObjectUrl = null;
    }
  };

  const resetVideoElement = () => {
    if (!videoEl) return;
    videoEl.pause();
    videoEl.removeAttribute('src');
    videoEl.load();
  };

  const updateMetaText = () => {
    if (!metaGroupEl) return;
    const parts: string[] = [];
    if (!hasLoadError && videoEl && videoEl.videoWidth > 0 && videoEl.videoHeight > 0) {
      parts.push(`${videoEl.videoWidth} × ${videoEl.videoHeight}`);
    }
    if (!hasLoadError && videoEl && Number.isFinite(videoEl.duration) && videoEl.duration > 0) {
      parts.push(tr(`时长 ${formatDuration(videoEl.duration)}`, `Duration ${formatDuration(videoEl.duration)}`));
    }
    const sizeText = formatFileSize(currentSize);
    if (sizeText) {
      parts.push(tr(`体积 ${sizeText}`, `Size ${sizeText}`));
    }
    if (currentExt) {
      parts.push(currentExt.replace(/^\./, '').toUpperCase());
    }
    if (currentSize && currentSize > LARGE_PDF_THRESHOLD_BYTES) {
      parts.push(tr('HTTP Range 分片流式播放', 'HTTP Range streaming'));
    }
    if (hasLoadError) {
      parts.push(tr('解码失败', 'Decode failed'));
    }
    metaGroupEl.textContent =
      parts.join('  ·  ') ||
      (hasLoadError
        ? tr('视频解码失败', 'Failed to decode video')
        : tr('正在加载视频元数据...', 'Loading video metadata...'));
  };

  const cleanupMounted = () => {
    stopLocaleSync?.();
    stopLocaleSync = null;
    if (videoEl) {
      resetVideoElement();
      videoEl = null;
    }
    if (rootEl) {
      rootEl.remove();
      rootEl = null;
    }
    metaGroupEl = null;
    errorEl = null;
  };

  return {
    mount(target: HTMLElement) {
      destroyed = true;
      cleanupMounted();
      revokeObjectUrl();
      destroyed = false;
      hasLoadError = false;
      container = target;
      container.innerHTML = '';
      rootEl = document.createElement('div');
      rootEl.className = 'fp-video-root';

      const infoBar = document.createElement('div');
      infoBar.className = 'fp-video-infobar';

      metaGroupEl = document.createElement('div');
      metaGroupEl.className = 'fp-video-meta-group';

      const controlsGroup = document.createElement('div');
      controlsGroup.className = 'fp-video-controls-group';

      const rateLabel = document.createElement('span');

      const rateSelect = document.createElement('select');
      rateSelect.className = 'fp-video-rate-select';
      for (const rate of [0.5, 0.75, 1, 1.25, 1.5, 2]) {
        const opt = document.createElement('option');
        opt.value = String(rate);
        opt.textContent = `${rate}x`;
        if (rate === 1) opt.selected = true;
        rateSelect.appendChild(opt);
      }
      rateSelect.addEventListener('change', () => {
        const nextRate = Number.parseFloat(rateSelect.value);
        if (Number.isFinite(nextRate)) {
          playbackRate = nextRate;
          if (videoEl) {
            videoEl.playbackRate = nextRate;
          }
        }
      });

      const loopBtn = document.createElement('button');
      loopBtn.type = 'button';
      loopBtn.className = 'fp-btn fp-btn-tonal fp-btn-compact';
      loopBtn.setAttribute('aria-pressed', String(loopEnabled));
      loopBtn.addEventListener('click', () => {
        loopEnabled = !loopEnabled;
        loopBtn.classList.toggle('is-active', loopEnabled);
        loopBtn.setAttribute('aria-pressed', String(loopEnabled));
        if (videoEl) {
          videoEl.loop = loopEnabled;
        }
      });

      controlsGroup.append(rateLabel, rateSelect, loopBtn);
      infoBar.append(metaGroupEl, controlsGroup);

      const stage = document.createElement('div');
      stage.className = 'fp-video-stage';

      videoEl = document.createElement('video');
      videoEl.className = 'fp-video-player';
      videoEl.controls = true;
      videoEl.preload = 'metadata';
      videoEl.playsInline = true;
      videoEl.addEventListener('loadedmetadata', () => {
        if (destroyed) return;
        hasLoadError = false;
        if (videoEl) {
          videoEl.playbackRate = playbackRate;
          videoEl.loop = loopEnabled;
        }
        if (errorEl) {
          errorEl.hidden = true;
        }
        updateMetaText();
      });
      videoEl.addEventListener('error', () => {
        if (destroyed) return;
        hasLoadError = true;
        if (errorEl && videoEl) {
          errorEl.hidden = false;
          videoEl.hidden = true;
        }
        updateMetaText();
      });

      errorEl = document.createElement('div');
      errorEl.className = 'fp-video-error';
      errorEl.hidden = true;

      const applyVideoLocale = () => {
        rateLabel.textContent = tr('倍速', 'Speed');
        rateSelect.setAttribute('aria-label', tr('视频播放倍速', 'Playback speed'));
        loopBtn.textContent = tr('循环', 'Loop');
        if (errorEl) {
          errorEl.textContent = tr(
            '视频无法播放：可能是编码格式不受当前内置浏览器支持（建议使用 H.264/AAC 的 MP4 或 VP8/VP9 的 WebM）。',
            'Unable to play video: codec may not be supported by the built-in webview (H.264/AAC MP4 or VP8/VP9 WebM recommended).',
          );
        }
        updateMetaText();
      };
      applyVideoLocale();
      stopLocaleSync?.();
      stopLocaleSync = onLocaleChange(applyVideoLocale);

      stage.append(videoEl, errorEl);
      rootEl.append(infoBar, stage);
      container.appendChild(rootEl);
    },

    async loadVideo(
      mountInfo: VideoMountInfo | null,
      objectUrl: string | null,
      meta: { name: string; path: string; ext: string; size?: number },
    ) {
      if (destroyed || !videoEl || !rootEl) {
        if (objectUrl && objectUrl !== activeObjectUrl) {
          URL.revokeObjectURL(objectUrl);
        }
        return;
      }

      const prevObjectUrl = activeObjectUrl;
      const src = mountInfo?.url ?? objectUrl;
      if (!src) {
        hasLoadError = true;
        resetVideoElement();
        revokeObjectUrl();
        if (objectUrl && objectUrl !== prevObjectUrl) {
          URL.revokeObjectURL(objectUrl);
        }
        currentExt = meta.ext;
        currentSize = mountInfo?.size ?? meta.size;
        updateMetaText();
        throw new Error(tr('缺少可用的视频流地址', 'Missing available video stream URL.'));
      }

      hasLoadError = false;
      currentExt = meta.ext;
      currentSize = mountInfo?.size ?? meta.size;
      activeObjectUrl = objectUrl ?? null;
      if (prevObjectUrl && prevObjectUrl !== activeObjectUrl) {
        URL.revokeObjectURL(prevObjectUrl);
      }

      if (errorEl) errorEl.hidden = true;
      videoEl.hidden = false;
      videoEl.src = src;
      videoEl.load();
      updateMetaText();
      emitState();
    },

    onStateChange(cb) {
      stateListeners.add(cb);
    },

    destroy() {
      destroyed = true;
      hasLoadError = false;
      cleanupMounted();
      revokeObjectUrl();
      container = null;
      currentExt = '';
      currentSize = undefined;
      stateListeners.clear();
    },
  };
}
