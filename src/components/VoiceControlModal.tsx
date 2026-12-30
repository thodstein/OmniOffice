import React, { useState, useEffect, useMemo, useRef } from 'react';
import {
  CheckCircle2,
  Clock,
  Cpu,
  Download,
  FileSpreadsheet,
  FileText,
  Globe,
  HelpCircle,
  Loader2,
  Mic,
  MicOff,
  Moon,
  Play,
  Presentation,
  Send,
  Sliders,
  Volume2,
  VolumeX,
  X,
  Zap,
} from 'lucide-react';
import {
  VOICE_FEATURES,
  type VoiceAppContext,
  type VoiceCategory,
  type VoiceParseResult,
  parseVoiceCommand,
  playVoiceChime,
  speakVoiceText,
  stopSpeaking,
  isSpeechRecognitionSupported,
  isSpeechSynthesisSupported,
} from '../utils/voiceEngine';
import type {
  VoiceEngineMode,
  WhisperLoadProgress,
  WhisperModelId,
} from '../utils/offlineWhisperStt';

export interface VoiceHistoryEntry {
  id: string;
  phrase: string;
  feedback: string;
  time: string;
}

interface VoiceControlModalProps {
  isOpen: boolean;
  onClose: () => void;
  isListening: boolean;
  onToggleListening: () => void;
  onExecuteCommand: (result: VoiceParseResult) => void;
  lastTranscript?: string;
  lastResult?: VoiceParseResult | null;
  activeModule: 'word' | 'excel' | 'powerpoint' | 'files';
  isDarkMode: boolean;
  voiceContext: VoiceAppContext;
  commandHistory?: VoiceHistoryEntry[];
  voiceEngineMode?: VoiceEngineMode;
  onChangeVoiceEngineMode?: (mode: VoiceEngineMode) => void;
  whisperModelId?: WhisperModelId;
  onChangeWhisperModelId?: (modelId: WhisperModelId) => void;
  whisperProgress?: WhisperLoadProgress | null;
  onWarmupWhisper?: () => void;
}

const ACCENT_BY_MODULE: Record<
  'word' | 'excel' | 'powerpoint' | 'files',
  { solid: string; hover: string; soft: string; text: string; ring: string }
> = {
  word: {
    solid: 'bg-[#185ABD]',
    hover: 'hover:bg-[#144A9C]',
    soft: 'bg-[#EFF6FF] dark:bg-[#1E3A8A]/40',
    text: 'text-[#185ABD] dark:text-[#60A5FA]',
    ring: 'focus:border-[#185ABD]',
  },
  excel: {
    solid: 'bg-[#107C41]',
    hover: 'hover:bg-[#0D6635]',
    soft: 'bg-[#ECFDF5] dark:bg-[#064E3B]/40',
    text: 'text-[#107C41] dark:text-[#34D399]',
    ring: 'focus:border-[#107C41]',
  },
  powerpoint: {
    solid: 'bg-[#C43E1C]',
    hover: 'hover:bg-[#A33315]',
    soft: 'bg-[#FFF7ED] dark:bg-[#7C2D12]/40',
    text: 'text-[#C43E1C] dark:text-[#FB923C]',
    ring: 'focus:border-[#C43E1C]',
  },
  files: {
    solid: 'bg-[#185ABD]',
    hover: 'hover:bg-[#144A9C]',
    soft: 'bg-[#EFF6FF] dark:bg-[#1E3A8A]/40',
    text: 'text-[#185ABD] dark:text-[#60A5FA]',
    ring: 'focus:border-[#185ABD]',
  },
};

export function VoiceControlModal({
  isOpen,
  onClose,
  isListening,
  onToggleListening,
  onExecuteCommand,
  lastResult,
  activeModule,
  voiceContext,
  commandHistory = [],
  voiceEngineMode = 'browser',
  onChangeVoiceEngineMode,
  whisperModelId = 'Xenova/whisper-tiny',
  onChangeWhisperModelId,
  whisperProgress = null,
  onWarmupWhisper,
}: VoiceControlModalProps) {
  const [selectedCategory, setSelectedCategory] = useState<'all' | VoiceCategory>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [manualInput, setManualInput] = useState('');
  const [showSettings, setShowSettings] = useState(false);
  const [ttsRate, setTtsRate] = useState(1.0);
  const [soundChimesEnabled, setSoundChimesEnabled] = useState(true);
  const [isTtsPlaying, setIsTtsPlaying] = useState(false);
  const [localFeedback, setLocalFeedback] = useState<string | null>(null);

  const hasSpeechRec = useMemo(() => isSpeechRecognitionSupported(), []);
  const hasSpeechSynth = useMemo(() => isSpeechSynthesisSupported(), []);
  const accent = ACCENT_BY_MODULE[activeModule];
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    if (isOpen) {
      const t = window.setTimeout(() => inputRef.current?.focus(), 60);
      return () => window.clearTimeout(t);
    }
  }, [isOpen]);

  useEffect(() => {
    if (!isOpen) return;
    function handleKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    }
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, onClose]);

  const filteredFeatures = useMemo(() => {
    return VOICE_FEATURES.filter((f) => {
      const matchCat = selectedCategory === 'all' || f.category === selectedCategory;
      const q = searchQuery.toLowerCase().trim();
      const matchSearch =
        !q ||
        f.title.toLowerCase().includes(q) ||
        f.commandPattern.toLowerCase().includes(q) ||
        f.description.toLowerCase().includes(q) ||
        f.demoPhrase.toLowerCase().includes(q);
      return matchCat && matchSearch;
    });
  }, [selectedCategory, searchQuery]);

  const handleRunPhrase = (phrase: string) => {
    if (!phrase || !phrase.trim()) return;
    if (soundChimesEnabled) playVoiceChime('click');
    const res = parseVoiceCommand(phrase, voiceContext);
    setLocalFeedback(res.feedbackText);
    onExecuteCommand(res);
  };

  const handleManualSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!manualInput.trim()) return;
    handleRunPhrase(manualInput);
    setManualInput('');
  };

  const handleTestTts = (text: string) => {
    setIsTtsPlaying(true);
    speakVoiceText(text, {
      rate: ttsRate,
      onEnd: () => setIsTtsPlaying(false),
      onError: () => setIsTtsPlaying(false),
    });
  };

  const handleStopTts = () => {
    stopSpeaking();
    setIsTtsPlaying(false);
  };

  if (!isOpen) return null;

  const activeFeedback = localFeedback || lastResult?.feedbackText || null;

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label="Центр голосового управления OmniOffice"
      onClick={onClose}
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/60 p-2 sm:p-4 backdrop-blur-xs"
    >
      <div
        onClick={(e) => e.stopPropagation()}
        className="relative flex max-h-[92vh] w-full max-w-4xl flex-col overflow-hidden rounded-xl border border-[#CBD5E1] bg-white text-[#1E2430] shadow-2xl dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#F1F5F9]"
      >
        {/* Header */}
        <header className="flex items-center justify-between gap-3 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3.5 dark:border-[#334155] dark:bg-[#0F172A]">
          <div className="flex items-center gap-3 min-w-0">
            <div
              className={`flex h-9 w-9 shrink-0 items-center justify-center rounded-lg text-white transition-colors ${
                isListening ? 'bg-[#DC2626]' : accent.solid
              }`}
            >
              <Mic className="h-4.5 w-4.5" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <h2 className="font-display text-sm sm:text-base font-bold text-[#1E2430] dark:text-[#F8FAFC] truncate">
                Голосовое управление OmniOffice
              </h2>
              <p className="text-xs text-[#525C6E] dark:text-[#94A3B8] truncate">
                20 команд · Word, Excel ({voiceContext.excelActiveCell || 'C7'}), PowerPoint и ИИ Copilot ·{' '}
                {voiceEngineMode === 'whisper'
                  ? `Оффлайн Whisper (${whisperModelId.replace('Xenova/', '')})`
                  : hasSpeechRec
                    ? 'Web Speech API'
                    : 'Ручной ввод команд'}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={() => setShowSettings((v) => !v)}
              aria-label="Настройки голоса"
              title="Настройки микрофона и синтезатора речи"
              className={`rounded-md p-2 transition-colors ${
                showSettings
                  ? `${accent.soft} ${accent.text}`
                  : 'text-[#525C6E] hover:bg-[#E2E8F0] dark:text-[#94A3B8] dark:hover:bg-[#334155]'
              }`}
            >
              <Sliders className="h-4 w-4" aria-hidden="true" />
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Закрыть окно голосового управления"
              className="rounded-md p-2 text-[#525C6E] transition-colors hover:bg-[#E2E8F0] hover:text-[#1E2430] dark:text-[#94A3B8] dark:hover:bg-[#334155] dark:hover:text-[#F8FAFC]"
            >
              <X className="h-4.5 w-4.5" aria-hidden="true" />
            </button>
          </div>
        </header>

        {/* Settings Drawer */}
        {showSettings && (
          <div className="border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-3 text-xs dark:border-[#334155] dark:bg-[#0F172A]/80">
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-3">
              <div>
                <div className="mb-1 font-semibold text-[#334155] dark:text-[#CBD5E1]">
                  Язык распознавания
                </div>
                <div className="text-[#525C6E] dark:text-[#94A3B8] font-mono text-[11px]">
                  ru-RU · Русский · Авто-пунктуация
                </div>
              </div>

              <div>
                <label className="mb-1 block font-semibold text-[#334155] dark:text-[#CBD5E1]">
                  Скорость чтения TTS: <span className="font-mono tabular-nums">{ttsRate.toFixed(1)}×</span>
                </label>
                <input
                  type="range"
                  min="0.7"
                  max="1.5"
                  step="0.1"
                  value={ttsRate}
                  onChange={(e) => setTtsRate(parseFloat(e.target.value))}
                  className="w-full accent-[#185ABD]"
                />
              </div>

              <div>
                <div className="mb-1 font-semibold text-[#334155] dark:text-[#CBD5E1]">
                  Звуковой отклик
                </div>
                <button
                  type="button"
                  onClick={() => setSoundChimesEnabled((v) => !v)}
                  className={`inline-flex items-center gap-1.5 rounded-md border px-2.5 py-1 font-medium transition-colors ${
                    soundChimesEnabled
                      ? 'border-[#107C41]/40 bg-[#ECFDF5] text-[#107C41] dark:bg-[#064E3B]/50 dark:text-[#34D399]'
                      : 'border-[#CBD5E1] bg-white text-[#525C6E] dark:border-[#475569] dark:bg-[#1E293B] dark:text-[#94A3B8]'
                  }`}
                >
                  <Zap className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>{soundChimesEnabled ? 'Включён' : 'Выключен'}</span>
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Voice Command Console */}
        <div className="border-b border-[#E2E8F0] bg-white px-5 py-4 dark:border-[#334155] dark:bg-[#1E293B]">
          <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
            <div className="flex items-center gap-3">
              <button
                type="button"
                onClick={onToggleListening}
                className={`flex h-11 w-11 shrink-0 items-center justify-center rounded-xl text-white shadow-sm transition-colors ${
                  isListening
                    ? 'bg-[#DC2626] ring-4 ring-[#FCA5A5]/40'
                    : `${accent.solid} ${accent.hover}`
                }`}
                title="Включить или выключить микрофон (Alt+V)"
              >
                {isListening ? (
                  <Mic className="h-5 w-5" aria-hidden="true" />
                ) : (
                  <MicOff className="h-5 w-5" aria-hidden="true" />
                )}
              </button>

              <div>
                <div className="text-sm font-semibold text-[#1E2430] dark:text-[#F8FAFC]">
                  {isListening
                    ? voiceEngineMode === 'whisper'
                      ? 'Идёт локальная запись PCM для Whisper...'
                      : 'Идёт запись голосовой команды...'
                    : 'Готово к приёму команд'}
                </div>
                <p className="text-xs text-[#525C6E] dark:text-[#94A3B8]">
                  {isListening
                    ? voiceEngineMode === 'whisper'
                      ? 'Нажмите на микрофон ещё раз — Whisper расшифрует запись полностью оффлайн.'
                      : 'Говорите свободно — команда выполнится автоматически после паузы.'
                    : 'Нажмите на микрофон, клавиши Alt+V (или Alt+Shift+V в Desktop) либо введите фразу ниже.'}
                </p>
              </div>
            </div>

            {/* Clean Quick Action Buttons (Lucide icons, zero emoji) */}
            <div className="flex flex-wrap items-center gap-1.5 text-xs">
              <button
                type="button"
                onClick={() => handleRunPhrase('переключи на эксель')}
                className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5 font-medium text-[#1E2430] hover:bg-[#ECFDF5] hover:border-[#107C41]/50 dark:border-[#475569] dark:bg-[#0F172A] dark:text-[#E2E8F0] dark:hover:bg-[#334155]"
              >
                <FileSpreadsheet className="h-3.5 w-3.5 text-[#107C41] dark:text-[#34D399]" aria-hidden="true" />
                <span>В Excel</span>
              </button>
              <button
                type="button"
                onClick={() => handleRunPhrase('следующий слайд')}
                className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5 font-medium text-[#1E2430] hover:bg-[#FFF7ED] hover:border-[#C43E1C]/50 dark:border-[#475569] dark:bg-[#0F172A] dark:text-[#E2E8F0] dark:hover:bg-[#334155]"
              >
                <Presentation className="h-3.5 w-3.5 text-[#C43E1C] dark:text-[#FB923C]" aria-hidden="true" />
                <span>След. слайд</span>
              </button>
              <button
                type="button"
                onClick={() => handleRunPhrase('переключи тему')}
                className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5 font-medium text-[#1E2430] hover:bg-[#EFF6FF] hover:border-[#185ABD]/50 dark:border-[#475569] dark:bg-[#0F172A] dark:text-[#E2E8F0] dark:hover:bg-[#334155]"
              >
                <Moon className="h-3.5 w-3.5 text-[#185ABD] dark:text-[#60A5FA]" aria-hidden="true" />
                <span>Тема</span>
              </button>
              <button
                type="button"
                onClick={() => handleRunPhrase('вставь счёт на оплату')}
                className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-[#F8FAFC] px-2.5 py-1.5 font-medium text-[#1E2430] hover:bg-[#EFF6FF] hover:border-[#185ABD]/50 dark:border-[#475569] dark:bg-[#0F172A] dark:text-[#E2E8F0] dark:hover:bg-[#334155]"
              >
                <FileText className="h-3.5 w-3.5 text-[#185ABD] dark:text-[#60A5FA]" aria-hidden="true" />
                <span>Счёт + НДС</span>
              </button>
            </div>
          </div>

          {/* Speech Engine Selector: Browser Web Speech API vs Offline Whisper WASM/ONNX */}
          <div className="mt-3 flex flex-wrap items-center justify-between gap-2 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC] px-3 py-2 text-xs dark:border-[#334155] dark:bg-[#0F172A]">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="font-semibold text-[#334155] dark:text-[#CBD5E1] mr-1">
                Движок речи:
              </span>
              <button
                type="button"
                onClick={() => onChangeVoiceEngineMode?.('browser')}
                className={`inline-flex items-center gap-1.5 rounded-md px-2.5 py-1 font-medium transition-colors ${
                  voiceEngineMode === 'browser'
                    ? `${accent.solid} text-white`
                    : 'bg-white text-[#475569] border border-[#CBD5E1] hover:bg-[#F1F5F9] dark:border-[#475569] dark:bg-[#1E293B] dark:text-[#CBD5E1]'
                }`}
              >
                <Globe className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Браузер (Web Speech)</span>
              </button>
              <button
                type="button"
                onClick={() => onChangeVoiceEngineMode?.('whisper')}
                className={`inline-flex items-center gap-1.5 rounded-md px-2.5 py-1 font-medium transition-colors ${
                  voiceEngineMode === 'whisper'
                    ? `${accent.solid} text-white`
                    : 'bg-white text-[#475569] border border-[#CBD5E1] hover:bg-[#F1F5F9] dark:border-[#475569] dark:bg-[#1E293B] dark:text-[#CBD5E1]'
                }`}
              >
                <Cpu className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Оффлайн Whisper (WASM/ONNX)</span>
              </button>
            </div>

            {voiceEngineMode === 'whisper' && (
              <div className="flex flex-wrap items-center gap-1.5">
                <select
                  aria-label="Выбор модели Whisper ONNX"
                  value={whisperModelId}
                  onChange={(e) => onChangeWhisperModelId?.(e.target.value as WhisperModelId)}
                  className="rounded-md border border-[#CBD5E1] bg-white px-2 py-1 text-[11px] font-medium text-[#1E2430] focus:border-[#185ABD] focus:outline-none dark:border-[#475569] dark:bg-[#1E293B] dark:text-[#F1F5F9]"
                >
                  <option value="Xenova/whisper-tiny">whisper-tiny (быстрая, ~40 МБ)</option>
                  <option value="Xenova/whisper-base">whisper-base (точная RU, ~75 МБ)</option>
                </select>
                {onWarmupWhisper && (
                  <button
                    type="button"
                    disabled={whisperProgress?.status === 'loading' || whisperProgress?.status === 'transcribing'}
                    onClick={onWarmupWhisper}
                    className="inline-flex items-center gap-1 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1 text-[11px] font-semibold text-[#185ABD] hover:bg-[#EFF6FF] disabled:opacity-60 dark:border-[#475569] dark:bg-[#1E293B] dark:text-[#60A5FA] dark:hover:bg-[#334155]"
                  >
                    {whisperProgress?.status === 'loading' || whisperProgress?.status === 'transcribing' ? (
                      <Loader2 className="h-3 w-3 animate-spin" aria-hidden="true" />
                    ) : (
                      <Download className="h-3 w-3" aria-hidden="true" />
                    )}
                    <span>Загрузить в кэш</span>
                  </button>
                )}
              </div>
            )}
          </div>

          {voiceEngineMode === 'whisper' && whisperProgress && (
            <div className="mt-2 rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3 py-2 text-[11px] dark:border-[#334155] dark:bg-[#0F172A]">
              <div className="flex items-center justify-between gap-2 mb-1">
                <span className="font-medium text-[#1E2430] dark:text-[#E2E8F0] truncate">
                  {whisperProgress.message}
                </span>
                <span className="font-mono tabular-nums text-[#525C6E] dark:text-[#94A3B8]">
                  {whisperProgress.progress}%
                </span>
              </div>
              <div className="h-1.5 w-full overflow-hidden rounded-full bg-[#E2E8F0] dark:bg-[#334155]">
                <div
                  className={`h-full transition-all duration-200 ${
                    whisperProgress.status === 'error'
                      ? 'bg-[#DC2626]'
                      : whisperProgress.status === 'ready'
                        ? 'bg-[#107C41]'
                        : 'bg-[#185ABD]'
                  }`}
                  style={{ width: `${Math.max(4, Math.min(100, whisperProgress.progress))}%` }}
                />
              </div>
            </div>
          )}

          {/* Manual Command Bar */}
          <form onSubmit={handleManualSubmit} className="mt-3 flex items-center gap-2">
            <input
              ref={inputRef}
              type="text"
              value={manualInput}
              onChange={(e) => setManualInput(e.target.value)}
              placeholder="Введите или продиктуйте команду: «перейди в ячейку B4», «посчитай сумму», «режим фокуса»..."
              aria-label="Поле ввода голосовой команды"
              className={`flex-1 rounded-lg border border-[#CBD5E1] bg-[#F8FAFC] px-3.5 py-2 text-xs text-[#1E2430] placeholder:text-[#94A3B8] focus:bg-white focus:outline-none dark:border-[#475569] dark:bg-[#0F172A] dark:text-[#F1F5F9] dark:focus:bg-[#0F172A] ${accent.ring}`}
            />
            <button
              type="submit"
              className={`inline-flex items-center gap-1.5 rounded-lg px-4 py-2 text-xs font-semibold text-white transition-colors shrink-0 ${accent.solid} ${accent.hover}`}
            >
              <Send className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Выполнить</span>
            </button>
          </form>

          {/* Active Feedback Strip */}
          {activeFeedback && (
            <div className={`mt-2.5 flex items-center justify-between gap-2 rounded-lg border border-[#E2E8F0] px-3.5 py-2 text-xs dark:border-[#334155] ${accent.soft}`}>
              <div className="flex items-center gap-2 min-w-0">
                <CheckCircle2 className={`h-4 w-4 shrink-0 ${accent.text}`} aria-hidden="true" />
                <span className="truncate font-medium text-[#1E2430] dark:text-[#F1F5F9]">
                  {activeFeedback}
                </span>
              </div>
              {hasSpeechSynth && (
                <div className="flex items-center gap-1 shrink-0">
                  {isTtsPlaying ? (
                    <button
                      type="button"
                      onClick={handleStopTts}
                      className="rounded p-1 text-[#DC2626] hover:bg-white/60 dark:hover:bg-[#334155]"
                      title="Остановить чтение"
                    >
                      <VolumeX className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  ) : (
                    <button
                      type="button"
                      onClick={() => handleTestTts(activeFeedback)}
                      className={`rounded p-1 hover:bg-white/60 dark:hover:bg-[#334155] ${accent.text}`}
                      title="Озвучить результат (TTS)"
                    >
                      <Volume2 className="h-3.5 w-3.5" aria-hidden="true" />
                    </button>
                  )}
                </div>
              )}
            </div>
          )}

          {/* Recent Command History */}
          {commandHistory.length > 0 && (
            <div className="mt-2.5 flex items-center gap-2 overflow-x-auto text-[11px] text-[#525C6E] dark:text-[#94A3B8]">
              <Clock className="h-3 w-3 shrink-0" aria-hidden="true" />
              <span className="shrink-0 font-medium">Недавние:</span>
              {commandHistory.slice(0, 4).map((item) => (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => handleRunPhrase(item.phrase)}
                  title={`Повторить (${item.time}): ${item.feedback}`}
                  className="shrink-0 max-w-[180px] truncate rounded border border-[#E2E8F0] bg-[#F8FAFC] px-2 py-0.5 text-[#334155] hover:border-[#94A3B8] dark:border-[#334155] dark:bg-[#0F172A] dark:text-[#CBD5E1]"
                >
                  «{item.phrase}»
                </button>
              ))}
            </div>
          )}
        </div>

        {/* Category Filter Tabs & Search */}
        <div className="flex flex-col gap-2 border-b border-[#E2E8F0] bg-[#F8FAFC] px-5 py-2.5 dark:border-[#334155] dark:bg-[#0F172A] sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-1 overflow-x-auto pb-0.5 text-xs sm:pb-0">
            {(
              [
                { id: 'all', label: 'Все (20)' },
                { id: 'navigation', label: 'Навигация (4)' },
                { id: 'word', label: 'Word (6)' },
                { id: 'excel', label: 'Excel (6)' },
                { id: 'slides', label: 'Слайды (4)' },
              ] as const
            ).map((tab) => (
              <button
                key={tab.id}
                type="button"
                onClick={() => setSelectedCategory(tab.id)}
                className={`rounded-md px-2.5 py-1 font-semibold whitespace-nowrap transition-colors ${
                  selectedCategory === tab.id
                    ? `${accent.solid} text-white`
                    : 'text-[#475569] hover:bg-[#E2E8F0] dark:text-[#94A3B8] dark:hover:bg-[#1E293B]'
                }`}
              >
                {tab.label}
              </button>
            ))}
          </div>

          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Поиск по 20 командам..."
            aria-label="Поиск голосовых команд"
            className="w-full sm:w-52 rounded-md border border-[#CBD5E1] bg-white px-2.5 py-1 text-xs text-[#1E2430] placeholder:text-[#94A3B8] focus:border-[#185ABD] focus:outline-none dark:border-[#334155] dark:bg-[#1E293B] dark:text-[#F1F5F9]"
          />
        </div>

        {/* 20 Features Catalog Grid */}
        <div className="flex-1 overflow-y-auto bg-[#F3F4F6] p-4 sm:p-5 dark:bg-[#0F172A]">
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            {filteredFeatures.map((feat) => (
              <div
                key={feat.id}
                className="flex flex-col justify-between rounded-lg border border-[#E2E8F0] bg-white p-3.5 transition-colors hover:border-[#94A3B8] dark:border-[#334155] dark:bg-[#1E293B] dark:hover:border-[#475569]"
              >
                <div>
                  <div className="flex items-baseline justify-between gap-2">
                    <h3 className="text-xs font-bold text-[#1E2430] dark:text-[#F8FAFC]">
                      <span className={`mr-1.5 font-mono tabular-nums ${accent.text}`}>
                        {String(feat.num).padStart(2, '0')}
                      </span>
                      {feat.title}
                    </h3>
                    <span className="shrink-0 text-[10px] font-medium text-[#64748B] dark:text-[#94A3B8]">
                      {feat.categoryLabel}
                    </span>
                  </div>

                  <p className="mt-1 text-[11px] leading-relaxed text-[#525C6E] dark:text-[#94A3B8]">
                    {feat.description}
                  </p>

                  <div className="mt-2.5 rounded-md border border-[#E2E8F0] bg-[#F8FAFC] px-2.5 py-1.5 dark:border-[#334155] dark:bg-[#0F172A]">
                    <div className="text-[10px] font-semibold uppercase tracking-wide text-[#64748B] dark:text-[#94A3B8]">
                      Фраза
                    </div>
                    <code className="block font-mono text-[11px] text-[#1E2430] dark:text-[#E2E8F0]">
                      {feat.commandPattern}
                    </code>
                  </div>
                </div>

                <div className="mt-3 flex items-center justify-between gap-2 border-t border-[#E2E8F0] pt-2.5 dark:border-[#334155]">
                  <span
                    className="truncate text-[11px] text-[#64748B] dark:text-[#94A3B8]"
                    title={feat.demoPhrase}
                  >
                    «{feat.demoPhrase}»
                  </span>
                  <button
                    type="button"
                    onClick={() => handleRunPhrase(feat.demoPhrase)}
                    className={`inline-flex shrink-0 items-center gap-1 rounded-md px-2.5 py-1 text-[11px] font-semibold transition-colors ${accent.soft} ${accent.text} hover:brightness-95 dark:hover:brightness-110`}
                    title="Выполнить команду прямо сейчас"
                  >
                    <Play className="h-3 w-3" aria-hidden="true" />
                    <span>Выполнить</span>
                  </button>
                </div>
              </div>
            ))}
          </div>

          {filteredFeatures.length === 0 && (
            <div className="flex flex-col items-center justify-center py-12 text-center">
              <HelpCircle className="mb-2 h-8 w-8 text-[#94A3B8]" aria-hidden="true" />
              <p className="text-sm font-semibold text-[#334155] dark:text-[#CBD5E1]">
                Команд по запросу «{searchQuery}» не найдено
              </p>
              <button
                type="button"
                onClick={() => {
                  setSearchQuery('');
                  setSelectedCategory('all');
                }}
                className={`mt-2 text-xs font-medium hover:underline ${accent.text}`}
              >
                Сбросить фильтры
              </button>
            </div>
          )}
        </div>

        {/* Footer */}
        <footer className="flex items-center justify-between gap-3 border-t border-[#E2E8F0] bg-[#F8FAFC] px-5 py-2.5 text-xs text-[#525C6E] dark:border-[#334155] dark:bg-[#0F172A] dark:text-[#94A3B8]">
          <div className="flex items-center gap-2">
            <kbd className="rounded border border-[#CBD5E1] bg-white px-1.5 py-0.5 font-mono text-[10px] font-semibold text-[#1E2430] dark:border-[#475569] dark:bg-[#1E293B] dark:text-[#E2E8F0]">
              Alt + V
            </kbd>
            <span className="text-[11px]">Открыть центр или включить голосовой ввод · префикс «ИИ: ...» отправляет запрос в Copilot</span>
          </div>

          <button
            type="button"
            onClick={onClose}
            className="rounded-md border border-[#CBD5E1] bg-white px-3 py-1 font-semibold text-[#334155] hover:bg-[#F1F5F9] dark:border-[#475569] dark:bg-[#1E293B] dark:text-[#E2E8F0] dark:hover:bg-[#334155] shrink-0"
          >
            Закрыть
          </button>
        </footer>
      </div>
    </div>
  );
}
