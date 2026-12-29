import { useEffect, useState } from 'react';
import {
  CheckCircle2,
  Download,
  ExternalLink,
  GitBranch,
  Loader2,
  RefreshCw,
  ShieldCheck,
  Sparkles,
} from 'lucide-react';
import {
  APP_VERSION,
  checkForGitHubUpdate,
  getCurrentAppVersion,
  getGitHubActionsPageUrl,
  getGitHubReleasesPageUrl,
  loadAutoUpdateSettings,
  normalizeGitHubRepo,
  saveAutoUpdateSettings,
  type AutoUpdateSettings,
  type UpdateCheckOutcome,
} from '../services/autoUpdateService';

interface AutoUpdateCardProps {
  onNotify: (msg: string) => void;
}

function formatAssetSize(bytes: number): string {
  if (bytes <= 0) return '';
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} КБ`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} МБ`;
}

export function AutoUpdateCard({ onNotify }: AutoUpdateCardProps) {
  const [settings, setSettings] = useState<AutoUpdateSettings>(() => loadAutoUpdateSettings());
  const [repoDraft, setRepoDraft] = useState<string>(() => loadAutoUpdateSettings().githubRepo);
  const [currentVersion, setCurrentVersion] = useState<string>(APP_VERSION);
  const [isChecking, setIsChecking] = useState(false);
  const [outcome, setOutcome] = useState<UpdateCheckOutcome | null>(null);

  useEffect(() => {
    void getCurrentAppVersion().then((v) => setCurrentVersion(v));
  }, []);

  const handleSaveRepo = () => {
    const normalized = normalizeGitHubRepo(repoDraft);
    if (repoDraft.trim() && !normalized) {
      onNotify('Введите репозиторий в формате owner/repo (например: myuser/omnioffice).');
      return;
    }
    const next: AutoUpdateSettings = {
      ...settings,
      githubRepo: normalized || '',
    };
    setSettings(next);
    setRepoDraft(normalized || '');
    saveAutoUpdateSettings(next);
    onNotify(
      normalized
        ? `Репозиторий автообновления сохранён: ${normalized}`
        : 'Репозиторий автообновления очищен.'
    );
  };

  const handleToggleAutoCheck = (enabled: boolean) => {
    const next: AutoUpdateSettings = { ...settings, autoCheckOnLaunch: enabled };
    setSettings(next);
    saveAutoUpdateSettings(next);
  };

  const handleCheckNow = async () => {
    const normalized = normalizeGitHubRepo(repoDraft || settings.githubRepo);
    if (!normalized) {
      setOutcome({
        status: 'no-repo',
        currentVersion,
        error: 'Сначала укажите ваш репозиторий GitHub в формате owner/repo.',
      });
      return;
    }
    setIsChecking(true);
    try {
      const res = await checkForGitHubUpdate(normalized);
      setOutcome(res);
      const next: AutoUpdateSettings = {
        ...settings,
        githubRepo: normalized,
        lastCheckedAt: new Date().toISOString(),
      };
      setSettings(next);
      setRepoDraft(normalized);
      saveAutoUpdateSettings(next);

      if (res.status === 'update-available' && res.latestRelease) {
        onNotify(`Доступно обновление OmniOffice v${res.latestRelease.version}!`);
      } else if (res.status === 'up-to-date') {
        onNotify(`У вас установлена последняя версия OmniOffice v${res.currentVersion}.`);
      } else if (res.error) {
        onNotify(res.error);
      }
    } finally {
      setIsChecking(false);
    }
  };

  const releasesUrl = getGitHubReleasesPageUrl(repoDraft || settings.githubRepo);
  const actionsUrl = getGitHubActionsPageUrl(repoDraft || settings.githubRepo);

  return (
    <section
      aria-label="Автообновление и релизы GitHub"
      className="rounded-lg border border-[#D8DDE6] bg-white p-6 space-y-5"
    >
      <div className="flex flex-col gap-3 sm:flex-row sm:items-start sm:justify-between border-b border-[#E2E5EC] pb-4">
        <div className="space-y-1">
          <div className="flex flex-wrap items-center gap-2 text-xs text-[#525C6E]">
            <span className="inline-flex items-center gap-1 font-mono font-semibold text-[#185ABD]">
              <GitBranch className="h-3.5 w-3.5" aria-hidden="true" />
              <span>GitHub Releases</span>
            </span>
            <span aria-hidden="true">·</span>
            <span className="font-mono">v{currentVersion}</span>
            <span aria-hidden="true">·</span>
            <span className="inline-flex items-center gap-1 text-[#107C41] font-medium">
              <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Встроенный GITHUB_TOKEN (ручные токены не нужны)</span>
            </span>
          </div>
          <h2 className="font-display text-base font-semibold text-[#1E2430]">
            Автообновление и выпуск релизов (.exe / .msi / .apk) по кнопке
          </h2>
          <p className="text-xs leading-relaxed text-[#525C6E] max-w-3xl">
            В репозиторий добавлены два готовых workflow (<code className="font-mono">build-windows-android.yml</code> и{' '}
            <code className="font-mono">release-windows-android.yml</code>). Нажмите{' '}
            <strong>Actions → Release OmniOffice → Run workflow</strong> — GitHub сам соберёт Windows{' '}
            <code className="font-mono">.exe/.msi</code> и Android <code className="font-mono">.apk</code>, посчитает{' '}
            <code className="font-mono">SHA256SUMS.txt</code>, создаст манифест автообновления{' '}
            <code className="font-mono">latest.json</code> и опубликует всё во вкладку <strong>Releases</strong> с
            автоматическим встроенным токеном.
          </p>
        </div>

        <button
          type="button"
          onClick={() => void handleCheckNow()}
          disabled={isChecking}
          className="inline-flex items-center gap-1.5 rounded-md bg-[#185ABD] px-3.5 py-2 text-xs font-semibold text-white hover:bg-[#144A9C] disabled:opacity-60 whitespace-nowrap shrink-0"
        >
          {isChecking ? (
            <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
          ) : (
            <RefreshCw className="h-3.5 w-3.5" aria-hidden="true" />
          )}
          <span>{isChecking ? 'Проверка...' : 'Проверить обновления'}</span>
        </button>
      </div>

      {/* Repo configuration row */}
      <div className="grid grid-cols-1 gap-4 lg:grid-cols-12 items-end">
        <label className="lg:col-span-6 space-y-1 text-xs">
          <span className="font-semibold text-[#334155]">Ваш репозиторий GitHub (owner/repo):</span>
          <input
            type="text"
            value={repoDraft}
            onChange={(e) => setRepoDraft(e.target.value)}
            placeholder="например: a14334134/omnioffice"
            className="w-full rounded border border-[#CBD5E1] bg-white px-3 py-2 font-mono text-xs text-[#1E2430] focus:border-[#185ABD] focus:outline-none"
          />
        </label>

        <div className="lg:col-span-6 flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleSaveRepo}
            className="rounded border border-[#185ABD] bg-[#EFF6FF] px-3 py-2 text-xs font-semibold text-[#185ABD] hover:bg-[#DBEAFE] whitespace-nowrap"
          >
            Сохранить репозиторий
          </button>
          {releasesUrl && (
            <a
              href={releasesUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] bg-white px-3 py-2 text-xs font-medium text-[#334155] hover:bg-[#F8FAFC] whitespace-nowrap"
            >
              <ExternalLink className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Вкладка Releases</span>
            </a>
          )}
          {actionsUrl && (
            <a
              href={actionsUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] bg-white px-3 py-2 text-xs font-medium text-[#334155] hover:bg-[#F8FAFC] whitespace-nowrap"
            >
              <Sparkles className="h-3.5 w-3.5 text-[#107C41]" aria-hidden="true" />
              <span>Собрать по кнопке</span>
            </a>
          )}
        </div>
      </div>

      <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-[#475569]">
        <label className="inline-flex items-center gap-2 cursor-pointer">
          <input
            type="checkbox"
            checked={settings.autoCheckOnLaunch}
            onChange={(e) => handleToggleAutoCheck(e.target.checked)}
            className="rounded border-[#CBD5E1]"
          />
          <span>Автоматически проверять обновления при запуске OmniOffice</span>
        </label>
        {settings.lastCheckedAt && (
          <span className="font-mono text-[11px] text-[#64748B]">
            Последняя проверка: {new Date(settings.lastCheckedAt).toLocaleString('ru-RU')}
          </span>
        )}
      </div>

      {/* Check Outcome */}
      {outcome && (
        <div
          className={`rounded-md border p-3.5 text-xs space-y-2 ${
            outcome.status === 'update-available'
              ? 'border-[#FDBA74] bg-[#FFF7ED] text-[#9A3412]'
              : outcome.status === 'up-to-date'
                ? 'border-[#BBF7D0] bg-[#F0FDF4] text-[#166534]'
                : 'border-[#E2E8F0] bg-[#F8FAFC] text-[#475569]'
          }`}
        >
          {outcome.status === 'update-available' && outcome.latestRelease && (
            <>
              <div className="flex flex-wrap items-center justify-between gap-2 font-semibold">
                <span>
                  Доступно новое обновление: OmniOffice v{outcome.latestRelease.version} (текущая: v
                  {outcome.currentVersion})
                </span>
                <span className="font-mono text-[11px]">{outcome.latestRelease.tagName}</span>
              </div>
              {outcome.latestRelease.notes && (
                <p className="whitespace-pre-line text-[11px] leading-relaxed opacity-90">
                  {outcome.latestRelease.notes.slice(0, 600)}
                </p>
              )}
              {outcome.latestRelease.assets.length > 0 && (
                <div className="flex flex-wrap gap-2 pt-1">
                  {outcome.latestRelease.assets.map((asset) => (
                    <a
                      key={asset.name}
                      href={asset.downloadUrl}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-[#A33315]"
                    >
                      <Download className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>
                        {asset.name} {formatAssetSize(asset.size) ? `(${formatAssetSize(asset.size)})` : ''}
                      </span>
                    </a>
                  ))}
                </div>
              )}
            </>
          )}

          {outcome.status === 'up-to-date' && (
            <div className="flex items-center gap-2 font-semibold">
              <CheckCircle2 className="h-4 w-4 text-[#16A34A]" aria-hidden="true" />
              <span>Установлена актуальная версия OmniOffice v{outcome.currentVersion}.</span>
            </div>
          )}

          {(outcome.status === 'no-repo' || outcome.status === 'error') && (
            <p className="leading-relaxed">{outcome.error}</p>
          )}
        </div>
      )}

      {/* Optional signed updater keys note */}
      <div className="rounded border border-[#E2E5EC] bg-[#F8FAFC] p-3 text-[11px] leading-relaxed text-[#475569] space-y-1">
        <div className="font-semibold text-[#1E2430]">
          Цифровая подпись обновлений (опционально, локальные скрипты в <code className="font-mono">scripts/</code>)
        </div>
        <p>
          Для публикации сборок во вкладке Releases ручные токены не нужны — GitHub Actions автоматически выдаёт
          временный <code className="font-mono">GITHUB_TOKEN</code>. Если позже захотите включить криптоподпись
          Ed25519 для тихих обновлений Windows, выполните локально{' '}
          <code className="font-mono">./scripts/generate-updater-keys.sh</code> (или{' '}
          <code className="font-mono">.\scripts\generate-updater-keys.ps1</code>).
        </p>
      </div>
    </section>
  );
}
