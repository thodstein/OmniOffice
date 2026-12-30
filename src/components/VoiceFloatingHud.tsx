import { useState } from 'react';
import { ChevronRight, Maximize2, Mic, MicOff, VolumeX } from 'lucide-react';

interface VoiceFloatingHudProps {
  isListening: boolean;
  onToggleListening: () => void;
  onOpenModal: () => void;
  lastTranscript?: string;
  lastFeedback?: string;
  isSpeakingTts: boolean;
  onStopTts: () => void;
  isSupported: boolean;
  activeModule?: 'word' | 'excel' | 'powerpoint' | 'files';
  aiPanelOpen?: boolean;
}

const MODULE_ACCENT: Record<'word' | 'excel' | 'powerpoint' | 'files', string> = {
  word: 'text-[#185ABD] dark:text-[#60A5FA]',
  excel: 'text-[#107C41] dark:text-[#34D399]',
  powerpoint: 'text-[#C43E1C] dark:text-[#FB923C]',
  files: 'text-[#185ABD] dark:text-[#60A5FA]',
};

export function VoiceFloatingHud({
  isListening,
  onToggleListening,
  onOpenModal,
  lastTranscript,
  lastFeedback,
  isSpeakingTts,
  onStopTts,
  isSupported,
  activeModule = 'word',
  aiPanelOpen = false,
}: VoiceFloatingHudProps) {
  const [collapsed, setCollapsed] = useState(false);

  // Offset cleanly to the left of the docked 390px AI Copilot drawer and above bottom status bars
  const positionClass = aiPanelOpen
    ? 'hidden sm:flex bottom-11 right-[406px]'
    : 'flex bottom-16 md:bottom-11 right-3 sm:right-4';

  const accentText = MODULE_ACCENT[activeModule];

  if (collapsed && !isListening && !isSpeakingTts) {
    return (
      <aside
        aria-label="Компактная кнопка голосового управления"
        className={`no-print fixed ${positionClass} z-30 items-center rounded-full border border-[#CBD5E1] bg-white/95 p-1 shadow-md backdrop-blur-md transition-all dark:border-[#334155] dark:bg-[#1E293B]/95`}
      >
        <button
          type="button"
          onClick={() => setCollapsed(false)}
          aria-label="Развернуть панель голосового управления"
          title="Развернуть голосовую панель (Alt+V)"
          className={`flex h-8 w-8 items-center justify-center rounded-full bg-[#F1F5F9] hover:bg-[#E2E8F0] dark:bg-[#0F172A] dark:hover:bg-[#334155] transition-colors ${accentText}`}
        >
          <Mic className="h-4 w-4" aria-hidden="true" />
        </button>
      </aside>
    );
  }

  return (
    <aside
      aria-label="Плавающая панель голосового управления"
      className={`no-print fixed ${positionClass} z-30 items-center gap-2 rounded-full border border-[#CBD5E1] bg-white/95 px-2.5 py-1.5 shadow-lg backdrop-blur-md transition-all duration-200 dark:border-[#334155] dark:bg-[#1E293B]/95`}
    >
      {/* Listening Toggle Button */}
      <button
        type="button"
        onClick={onToggleListening}
        aria-label={isListening ? 'Выключить микрофон' : 'Включить микрофон'}
        title={
          isSupported
            ? isListening
              ? 'Микрофон включён — нажмите для остановки'
              : 'Включить микрофон (Alt+V)'
            : 'Открыть центр голосовых команд'
        }
        className={`relative flex h-8 w-8 shrink-0 items-center justify-center rounded-full transition-colors ${
          isListening
            ? 'bg-[#DC2626] text-white shadow-sm'
            : `bg-[#F1F5F9] hover:bg-[#E2E8F0] dark:bg-[#0F172A] dark:hover:bg-[#334155] ${accentText}`
        }`}
      >
        {isListening ? (
          <Mic className="h-4 w-4" aria-hidden="true" />
        ) : (
          <MicOff className="h-4 w-4 opacity-80" aria-hidden="true" />
        )}
      </button>

      {/* Active Listening Indicator Bars (only while actively recording) */}
      {isListening && (
        <div className="flex items-center gap-0.5 px-0.5" aria-hidden="true">
          <span className="h-2 w-0.5 animate-pulse rounded-full bg-[#DC2626]" />
          <span className="h-4 w-0.5 animate-pulse rounded-full bg-[#DC2626]" />
          <span className="h-3 w-0.5 animate-pulse rounded-full bg-[#DC2626]" />
          <span className="h-4 w-0.5 animate-pulse rounded-full bg-[#DC2626]" />
        </div>
      )}

      {/* Transcript / Status Trigger */}
      <button
        type="button"
        onClick={onOpenModal}
        className="flex max-w-[170px] sm:max-w-[230px] flex-col text-left transition-opacity hover:opacity-80"
        title="Открыть Центр голосового управления (20 команд)"
      >
        <div className="flex items-center gap-1.5">
          <span className="text-[11px] font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
            {isListening ? 'Слушаю...' : 'Голос'}
          </span>
          <span className="hidden sm:inline text-[10px] font-mono text-[#64748B] dark:text-[#94A3B8]">
            Alt+V
          </span>
        </div>
        <span className="truncate text-[10px] text-[#525C6E] dark:text-[#94A3B8]">
          {lastTranscript
            ? `«${lastTranscript}»`
            : lastFeedback
              ? lastFeedback
              : isListening
                ? 'Произнесите команду'
                : '20 команд · открыть'}
        </span>
      </button>

      {/* TTS Stop Button */}
      {isSpeakingTts && (
        <button
          type="button"
          onClick={onStopTts}
          aria-label="Остановить чтение вслух"
          title="Остановить озвучивание"
          className="flex h-7 w-7 shrink-0 items-center justify-center rounded-full bg-[#FEF2F2] text-[#B91C1C] transition-colors hover:bg-[#FEE2E2] dark:bg-[#450A0A]/70 dark:text-[#FCA5A5]"
        >
          <VolumeX className="h-3.5 w-3.5" aria-hidden="true" />
        </button>
      )}

      {/* Open Full Voice Modal */}
      <button
        type="button"
        onClick={onOpenModal}
        aria-label="Открыть Центр голосового управления"
        title="Открыть каталог голосовых команд"
        className="flex h-7 w-7 shrink-0 items-center justify-center rounded-full text-[#525C6E] transition-colors hover:bg-[#F1F5F9] dark:text-[#94A3B8] dark:hover:bg-[#334155]"
      >
        <Maximize2 className="h-3.5 w-3.5" aria-hidden="true" />
      </button>

      {/* Collapse Button */}
      {!isListening && !isSpeakingTts && (
        <button
          type="button"
          onClick={() => setCollapsed(true)}
          aria-label="Свернуть голосовую панель"
          title="Свернуть в компактную кнопку"
          className="flex h-6 w-6 shrink-0 items-center justify-center rounded-full text-[#94A3B8] transition-colors hover:bg-[#F1F5F9] hover:text-[#475569] dark:hover:bg-[#334155] dark:hover:text-[#E2E8F0]"
        >
          <ChevronRight className="h-3.5 w-3.5" aria-hidden="true" />
        </button>
      )}
    </aside>
  );
}
