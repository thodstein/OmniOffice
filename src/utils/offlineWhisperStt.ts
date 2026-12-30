/**
 * Offline Russian/English Speech-to-Text engine powered by
 * `@huggingface/transformers` (Whisper ONNX/WASM — zero cloud/Google dependency once cached).
 */

export type WhisperModelId = 'Xenova/whisper-tiny' | 'Xenova/whisper-base';
export type VoiceEngineMode = 'browser' | 'whisper';

export interface WhisperLoadProgress {
  status: 'idle' | 'loading' | 'ready' | 'recording' | 'transcribing' | 'error';
  progress: number; // 0..100
  file?: string;
  message: string;
}

const VOICE_ENGINE_STORAGE_KEY = 'omnioffice_voice_engine_mode_v1';

export function loadVoiceEngineMode(): VoiceEngineMode {
  try {
    const raw = localStorage.getItem(VOICE_ENGINE_STORAGE_KEY);
    return raw === 'whisper' ? 'whisper' : 'browser';
  } catch {
    return 'browser';
  }
}

export function saveVoiceEngineMode(mode: VoiceEngineMode): void {
  try {
    localStorage.setItem(VOICE_ENGINE_STORAGE_KEY, mode);
  } catch {
    // ignore storage quota errors
  }
}

/**
 * Pure linear resampler converting arbitrary microphone sample rates (44.1kHz / 48kHz)
 * into Whisper's required 16,000 Hz mono Float32Array PCM format.
 */
export function resampleTo16kHz(samples: Float32Array, sourceRate: number): Float32Array {
  const targetRate = 16000;
  if (!samples.length || sourceRate <= 0) return new Float32Array(0);
  if (Math.abs(sourceRate - targetRate) < 1) return samples;

  const ratio = sourceRate / targetRate;
  const outLength = Math.max(1, Math.round(samples.length / ratio));
  const out = new Float32Array(outLength);
  for (let i = 0; i < outLength; i++) {
    const srcIdx = i * ratio;
    const i0 = Math.floor(srcIdx);
    const i1 = Math.min(samples.length - 1, i0 + 1);
    const frac = srcIdx - i0;
    out[i] = samples[i0] * (1 - frac) + samples[i1] * frac;
  }
  return out;
}

/**
 * Concatenates multiple PCM Float32Array chunks into one contiguous buffer.
 */
export function mergePcmChunks(chunks: Float32Array[]): Float32Array {
  const total = chunks.reduce((acc, c) => acc + c.length, 0);
  const out = new Float32Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.length;
  }
  return out;
}

type AsrPipeline = (
  audio: Float32Array,
  options?: Record<string, unknown>
) => Promise<{ text?: string } | Array<{ text?: string }>>;

let cachedPipeline: AsrPipeline | null = null;
let cachedModelId: WhisperModelId | null = null;

export function isWhisperModelLoaded(modelId: WhisperModelId = 'Xenova/whisper-tiny'): boolean {
  return cachedPipeline !== null && cachedModelId === modelId;
}

/**
 * Lazily downloads/loads the quantized Whisper ONNX model into browser Cache/IndexedDB
 * via `@huggingface/transformers`. Subsequent runs work 100% offline.
 */
export async function ensureWhisperPipeline(
  modelId: WhisperModelId = 'Xenova/whisper-tiny',
  onProgress?: (p: WhisperLoadProgress) => void
): Promise<AsrPipeline> {
  if (cachedPipeline && cachedModelId === modelId) {
    onProgress?.({
      status: 'ready',
      progress: 100,
      message: `Модель ${modelId.replace('Xenova/', '')} готова (локальный кэш WASM)`,
    });
    return cachedPipeline;
  }

  onProgress?.({
    status: 'loading',
    progress: 5,
    message: `Загрузка оффлайн-модели ${modelId.replace('Xenova/', '')} (ONNX/WASM)…`,
  });

  const transformers = await import('@huggingface/transformers');
  // Allow browser Cache API persistence for offline reuse
  if (transformers.env) {
    transformers.env.allowLocalModels = false;
    transformers.env.useBrowserCache = true;
  }

  const pipe = await transformers.pipeline('automatic-speech-recognition', modelId, {
    dtype: 'q8',
    device: 'wasm',
    progress_callback: (info: { status?: string; progress?: number; file?: string }) => {
      const pct = typeof info.progress === 'number' ? Math.round(info.progress) : 15;
      onProgress?.({
        status: 'loading',
        progress: Math.max(5, Math.min(99, pct)),
        file: info.file,
        message: info.file
          ? `Кэширование ${info.file.split('/').pop()} (${pct}%)`
          : `Инициализация Whisper WASM (${pct}%)…`,
      });
    },
  });

  cachedPipeline = pipe as unknown as AsrPipeline;
  cachedModelId = modelId;

  onProgress?.({
    status: 'ready',
    progress: 100,
    message: `Оффлайн-модель ${modelId.replace('Xenova/', '')} готова к работе без интернета`,
  });

  return cachedPipeline;
}

/**
 * Transcribes 16kHz Float32 PCM audio locally in Russian/English.
 */
export async function transcribePcmWithWhisper(
  pcm16k: Float32Array,
  options?: {
    modelId?: WhisperModelId;
    language?: 'russian' | 'english';
    onProgress?: (p: WhisperLoadProgress) => void;
  }
): Promise<string> {
  if (pcm16k.length < 1600) {
    return '';
  }
  const modelId = options?.modelId || 'Xenova/whisper-tiny';
  const pipe = await ensureWhisperPipeline(modelId, options?.onProgress);

  options?.onProgress?.({
    status: 'transcribing',
    progress: 100,
    message: 'Локальная расшифровка речи (Whisper ONNX)…',
  });

  const out = await pipe(pcm16k, {
    language: options?.language || 'russian',
    task: 'transcribe',
    chunk_length_s: 20,
    stride_length_s: 4,
  });

  const text = Array.isArray(out) ? out.map((x) => x.text || '').join(' ') : out?.text || '';
  const cleaned = text.replace(/\[BLANK_AUDIO\]|\(музыка\)|\(тишина\)/gi, '').trim();

  options?.onProgress?.({
    status: 'ready',
    progress: 100,
    message: cleaned ? `Распознано локально: «${cleaned}»` : 'Речь не обнаружена',
  });

  return cleaned;
}

export interface OfflineWhisperSession {
  start: () => Promise<void>;
  stopAndTranscribe: () => Promise<string>;
  cancel: () => void;
  isRecording: () => boolean;
}

/**
 * Creates a microphone capture session backed by Web Audio PCM + local Whisper ONNX.
 */
export function createOfflineWhisperSession(options?: {
  modelId?: WhisperModelId;
  language?: 'russian' | 'english';
  onProgress?: (p: WhisperLoadProgress) => void;
}): OfflineWhisperSession {
  let stream: MediaStream | null = null;
  let audioCtx: AudioContext | null = null;
  let processor: ScriptProcessorNode | null = null;
  let sourceNode: MediaStreamAudioSourceNode | null = null;
  let chunks: Float32Array[] = [];
  let sourceSampleRate = 48000;
  let recording = false;

  const cleanup = () => {
    recording = false;
    try {
      processor?.disconnect();
    } catch {}
    try {
      sourceNode?.disconnect();
    } catch {}
    try {
      stream?.getTracks().forEach((t) => t.stop());
    } catch {}
    try {
      audioCtx?.close().catch(() => {});
    } catch {}
    processor = null;
    sourceNode = null;
    stream = null;
    audioCtx = null;
  };

  return {
    async start() {
      if (recording) return;
      if (typeof navigator === 'undefined' || !navigator.mediaDevices?.getUserMedia) {
        throw new Error('Микрофон недоступен в текущей среде браузера.');
      }
      // Warm up or verify pipeline first so recording is smooth
      await ensureWhisperPipeline(options?.modelId || 'Xenova/whisper-tiny', options?.onProgress);

      stream = await navigator.mediaDevices.getUserMedia({
        audio: {
          channelCount: 1,
          echoCancellation: true,
          noiseSuppression: true,
        },
      });
      const AudioCtx =
        window.AudioContext ||
        (window as unknown as { webkitAudioContext: typeof AudioContext }).webkitAudioContext;
      audioCtx = new AudioCtx();
      sourceSampleRate = audioCtx.sampleRate || 48000;
      sourceNode = audioCtx.createMediaStreamSource(stream);
      processor = audioCtx.createScriptProcessor(4096, 1, 1);
      chunks = [];

      processor.onaudioprocess = (ev) => {
        if (!recording) return;
        const input = ev.inputBuffer.getChannelData(0);
        chunks.push(new Float32Array(input));
      };

      sourceNode.connect(processor);
      processor.connect(audioCtx.destination);
      recording = true;

      options?.onProgress?.({
        status: 'recording',
        progress: 100,
        message: 'Идёт локальная запись для Whisper — нажмите микрофон ещё раз для распознавания',
      });
    },

    async stopAndTranscribe() {
      if (!recording) return '';
      const captured = chunks;
      const rate = sourceSampleRate;
      chunks = [];
      cleanup();

      const merged = mergePcmChunks(captured);
      const pcm16k = resampleTo16kHz(merged, rate);
      return transcribePcmWithWhisper(pcm16k, options);
    },

    cancel() {
      chunks = [];
      cleanup();
    },

    isRecording: () => recording,
  };
}
