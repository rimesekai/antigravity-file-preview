import {
  type AudioMountInfo,
  LARGE_PDF_THRESHOLD_BYTES,
  type PreviewRenderer,
  type PreviewStateInfo,
} from '../types/preview';
import { onLocaleChange, tr } from '../utils/i18n';
import { createIcon } from '../utils/icons';
import { formatDuration, formatFileSize } from '../utils/rendererCommon';

/**
 * 创建音频流式播放器（支持 MP3 / WAV / M4A / OGG / FLAC，基于 HTTP Range 206 按需分片播放）。
 */
export function createAudioRenderer(): PreviewRenderer {
  let container: HTMLElement | null = null;
  let rootEl: HTMLElement | null = null;
  let audioEl: HTMLAudioElement | null = null;
  let artEl: HTMLElement | null = null;
  let titleEl: HTMLElement | null = null;
  let timeEl: HTMLElement | null = null;
  let metaGroupEl: HTMLElement | null = null;
  let errorEl: HTMLElement | null = null;
  const stateListeners = new Set<(info: PreviewStateInfo) => void>();
  let activeObjectUrl: string | null = null;
  let currentName = '';
  let currentExt = '';
  let currentSize: number | undefined;
  let playbackRate = 1;
  let loopEnabled = false;
  let destroyed = false;
  let hasLoadError = false;
  let stopLocaleSync: (() => void) | null = null;

  const emitState = () => {
    const info: PreviewStateInfo = {
      kind: 'audio',
      fileSize: currentSize,
    };
    for (const cb of stateListeners) {
      try {
        cb(info);
      } catch (err) {
        console.error('[audioRenderer] state listener error:', err);
      }
    }
  };

  const revokeObjectUrl = () => {
    if (activeObjectUrl) {
      URL.revokeObjectURL(activeObjectUrl);
      activeObjectUrl = null;
    }
  };

  const resetAudioElement = () => {
    if (!audioEl) return;
    audioEl.pause();
    audioEl.removeAttribute('src');
    audioEl.load();
  };

  const updateTimeDisplay = () => {
    if (destroyed || !timeEl || !audioEl) return;
    if (hasLoadError) {
      timeEl.textContent = '--:-- / --:--';
      return;
    }
    const current = Number.isFinite(audioEl.currentTime) ? audioEl.currentTime : 0;
    const duration = Number.isFinite(audioEl.duration) && audioEl.duration > 0 ? audioEl.duration : 0;
    timeEl.textContent = duration > 0
      ? `${formatDuration(current)} / ${formatDuration(duration)}`
      : '--:-- / --:--';
  };

  const updateMetaText = () => {
    if (!metaGroupEl) return;
    const parts: string[] = [];
    if (!hasLoadError && audioEl && Number.isFinite(audioEl.duration) && audioEl.duration > 0) {
      parts.push(tr(`时长 ${formatDuration(audioEl.duration)}`, `Duration ${formatDuration(audioEl.duration)}`));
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
        ? tr('音频解码失败', 'Failed to decode audio')
        : tr('正在加载音频元数据...', 'Loading audio metadata...'));
  };

  const cleanupMounted = () => {
    stopLocaleSync?.();
    stopLocaleSync = null;
    if (audioEl) {
      resetAudioElement();
      audioEl = null;
    }
    if (rootEl) {
      rootEl.remove();
      rootEl = null;
    }
    artEl = null;
    titleEl = null;
    timeEl = null;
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
      rootEl.className = 'fp-audio-root';

      const infoBar = document.createElement('div');
      infoBar.className = 'fp-audio-infobar';

      metaGroupEl = document.createElement('div');
      metaGroupEl.className = 'fp-audio-meta-group fc-tabular';

      const controlsGroup = document.createElement('div');
      controlsGroup.className = 'fp-audio-controls-group';

      const rateLabel = document.createElement('span');

      const rateSelect = document.createElement('select');
      rateSelect.className = 'fp-audio-rate-select';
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
          if (audioEl) {
            audioEl.playbackRate = nextRate;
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
        if (audioEl) {
          audioEl.loop = loopEnabled;
        }
      });

      controlsGroup.append(rateLabel, rateSelect, loopBtn);
      infoBar.append(metaGroupEl, controlsGroup);

      const stage = document.createElement('div');
      stage.className = 'fp-audio-stage';

      const card = document.createElement('div');
      card.className = 'fp-audio-card fc-card';

      const header = document.createElement('div');
      header.className = 'fp-audio-header';

      artEl = document.createElement('div');
      artEl.className = 'fp-audio-art';
      artEl.setAttribute('aria-hidden', 'true');
      artEl.appendChild(createIcon('music', 24));

      const titleWrap = document.createElement('div');
      titleWrap.className = 'fp-audio-title-wrap';

      titleEl = document.createElement('div');
      titleEl.className = 'fp-audio-title';

      timeEl = document.createElement('div');
      timeEl.className = 'fp-audio-time fc-tabular';
      timeEl.textContent = '--:-- / --:--';

      titleWrap.append(titleEl, timeEl);
      header.append(artEl, titleWrap);

      audioEl = document.createElement('audio');
      audioEl.className = 'fp-audio-player';
      audioEl.controls = true;
      audioEl.preload = 'metadata';

      audioEl.addEventListener('loadedmetadata', () => {
        if (destroyed) return;
        hasLoadError = false;
        if (audioEl) {
          audioEl.playbackRate = playbackRate;
          audioEl.loop = loopEnabled;
        }
        if (errorEl) {
          errorEl.hidden = true;
        }
        updateTimeDisplay();
        updateMetaText();
      });
      audioEl.addEventListener('timeupdate', () => {
        if (destroyed) return;
        updateTimeDisplay();
      });
      audioEl.addEventListener('play', () => {
        if (destroyed) return;
        artEl?.classList.add('is-playing');
      });
      audioEl.addEventListener('pause', () => {
        if (destroyed) return;
        artEl?.classList.remove('is-playing');
      });
      audioEl.addEventListener('ended', () => {
        if (destroyed) return;
        artEl?.classList.remove('is-playing');
      });
      audioEl.addEventListener('error', () => {
        if (destroyed) return;
        hasLoadError = true;
        artEl?.classList.remove('is-playing');
        if (errorEl && audioEl) {
          errorEl.hidden = false;
          audioEl.hidden = true;
        }
        updateTimeDisplay();
        updateMetaText();
      });

      errorEl = document.createElement('div');
      errorEl.className = 'fp-audio-error';
      errorEl.hidden = true;

      const applyAudioLocale = () => {
        rateLabel.textContent = tr('倍速', 'Speed');
        rateSelect.setAttribute('aria-label', tr('音频播放倍速', 'Audio playback speed'));
        loopBtn.textContent = tr('循环', 'Loop');
        if (audioEl) {
          audioEl.setAttribute(
            'aria-label',
            currentName ? tr(`音频播放器：${currentName}`, `Audio player: ${currentName}`) : tr('音频播放器', 'Audio player'),
          );
        }
        if (errorEl) {
          errorEl.textContent = tr(
            '音频无法播放：可能是编码格式不受当前内置浏览器支持（建议使用 MP3、WAV、AAC/M4A、OGG 或 FLAC）。',
            'Unable to play audio: codec may not be supported by the built-in webview (MP3, WAV, M4A, OGG, or FLAC recommended).',
          );
        }
        updateMetaText();
      };
      applyAudioLocale();
      stopLocaleSync?.();
      stopLocaleSync = onLocaleChange(applyAudioLocale);

      card.append(header, audioEl, errorEl);
      stage.appendChild(card);
      rootEl.append(infoBar, stage);
      container.appendChild(rootEl);
    },

    async loadAudio(
      mountInfo: AudioMountInfo | null,
      objectUrl: string | null,
      meta: { name: string; path: string; ext: string; size?: number },
    ) {
      if (destroyed || !audioEl || !rootEl) {
        if (objectUrl && objectUrl !== activeObjectUrl) {
          URL.revokeObjectURL(objectUrl);
        }
        return;
      }

      const prevObjectUrl = activeObjectUrl;
      const src = mountInfo?.url ?? objectUrl;
      if (!src) {
        hasLoadError = true;
        artEl?.classList.remove('is-playing');
        resetAudioElement();
        revokeObjectUrl();
        if (objectUrl && objectUrl !== prevObjectUrl) {
          URL.revokeObjectURL(objectUrl);
        }
        currentName = meta.name;
        currentExt = meta.ext;
        currentSize = mountInfo?.size ?? meta.size;
        updateTimeDisplay();
        updateMetaText();
        throw new Error(tr('缺少可用的音频流地址', 'Missing available audio stream URL.'));
      }

      hasLoadError = false;
      currentName = meta.name;
      currentExt = meta.ext;
      currentSize = mountInfo?.size ?? meta.size;
      activeObjectUrl = objectUrl ?? null;
      if (prevObjectUrl && prevObjectUrl !== activeObjectUrl) {
        URL.revokeObjectURL(prevObjectUrl);
      }

      if (titleEl) {
        titleEl.textContent = meta.name;
        titleEl.title = meta.path;
      }
      audioEl.setAttribute(
        'aria-label',
        tr(`音频播放器：${meta.name}`, `Audio player: ${meta.name}`),
      );
      artEl?.classList.remove('is-playing');
      if (errorEl) errorEl.hidden = true;
      audioEl.hidden = false;
      audioEl.src = src;
      audioEl.load();
      updateTimeDisplay();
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
      currentName = '';
      currentExt = '';
      currentSize = undefined;
      stateListeners.clear();
    },
  };
}
