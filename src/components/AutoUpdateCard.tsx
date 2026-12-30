import { useEffect, useState } from 'react';
import {
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Copy,
  Download,
  ExternalLink,
  GitBranch,
  Loader2,
  RefreshCw,
  ShieldCheck,
  Sparkles,
  UploadCloud,
} from 'lucide-react';
import {
  APP_VERSION,
  checkForGitHubUpdate,
  fetchGitHubWorkflowFiles,
  fetchReleaseSha256Sums,
  getCurrentAppVersion,
  getGitHubActionsPageUrl,
  getGitHubReleasesPageUrl,
  loadAutoUpdateSettings,
  normalizeGitHubRepo,
  runNativeWindowsSilentUpdate,
  saveAutoUpdateSettings,
  type AutoUpdateSettings,
  type GitHubWorkflowFileItem,
  type UpdateCheckOutcome,
} from '../services/autoUpdateService';
import { isNativeTauriRuntime } from '../services/nativeBridge';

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
  const [isInstalling, setIsInstalling] = useState(false);
  const [outcome, setOutcome] = useState<UpdateCheckOutcome | null>(null);
  const [sha256Map, setSha256Map] = useState<Record<string, string>>({});
  const [showPushHelper, setShowPushHelper] = useState(false);
  const [workflows, setWorkflows] = useState<GitHubWorkflowFileItem[]>([]);
  const [loadingWorkflows, setLoadingWorkflows] = useState(false);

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
    setSha256Map({});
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

      if (res.latestRelease?.assets?.length) {
        void fetchReleaseSha256Sums(res.latestRelease.assets).then((sums) => {
          if (Object.keys(sums).length > 0) setSha256Map(sums);
        });
      }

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

  const handleSilentUpdate = async () => {
    setIsInstalling(true);
    try {
      if (isNativeTauriRuntime()) {
        const res = await runNativeWindowsSilentUpdate();
        onNotify(res.message);
        if (res.triggered) return;
      }
      if (outcome?.recommendedAsset?.downloadUrl) {
        const link = document.createElement('a');
        link.href = outcome.recommendedAsset.downloadUrl;
        link.target = '_blank';
        link.rel = 'noopener noreferrer';
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        onNotify(`Запущена загрузка ${outcome.recommendedAsset.name} для обновления поверх текущей версии.`);
      } else {
        onNotify('Откройте нужный установочный файл (.exe / .apk) из списка ниже.');
      }
    } finally {
      setIsInstalling(false);
    }
  };

  const handleTogglePushHelper = async () => {
    const next = !showPushHelper;
    setShowPushHelper(next);
    if (next && workflows.length === 0) {
      setLoadingWorkflows(true);
      try {
        const files = await fetchGitHubWorkflowFiles();
        setWorkflows(files);
      } finally {
        setLoadingWorkflows(false);
      }
    }
  };

  const handleCopyWorkflow = async (wf: GitHubWorkflowFileItem) => {
    try {
      await navigator.clipboard.writeText(wf.content);
      onNotify(`Содержимое ${wf.path} скопировано в буфер обмена.`);
    } catch {
      onNotify('Не удалось скопировать в буфер — используйте кнопку скачивания .yml.');
    }
  };

  const handleDownloadWorkflow = (wf: GitHubWorkflowFileItem) => {
    const blob = new Blob([wf.content], { type: 'text/yaml;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = wf.name;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const releasesUrl = getGitHubReleasesPageUrl(repoDraft || settings.githubRepo);
  const actionsUrl = getGitHubActionsPageUrl(repoDraft || settings.githubRepo);

  return (
    <section
      aria-label="Автообновление и релизы GitHub"
      className="rounded-lg border border-[#D8DDE6] dark:border-[#334155] bg-white dark:bg-[#1E293B] p-6 space-y-5"
    >
      <div className="flex flex-col gap-3 sm:flex-row sm:items-start sm:justify-between border-b border-[#E2E5EC] dark:border-[#334155] pb-4">
        <div className="space-y-1">
          <div className="flex flex-wrap items-center gap-2 text-xs text-[#525C6E] dark:text-[#94A3B8]">
            <span className="inline-flex items-center gap-1 font-mono font-semibold text-[#185ABD] dark:text-[#60A5FA]">
              <GitBranch className="h-3.5 w-3.5" aria-hidden="true" />
              <span>GitHub Releases v2.0</span>
            </span>
            <span aria-hidden="true">·</span>
            <span className="font-mono font-semibold">v{currentVersion}</span>
            <span aria-hidden="true">·</span>
            <span className="inline-flex items-center gap-1 text-[#107C41] dark:text-[#34D399] font-medium">
              <ShieldCheck className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Ed25519 (Win) + SHA-256 APK (Android) · GITHUB_TOKEN авто</span>
            </span>
          </div>
          <h2 className="font-display text-base font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
            Тихое автообновление v2.0 и выпуск релизов (.exe / .msi / .apk) по кнопке
          </h2>
          <p className="text-xs leading-relaxed text-[#525C6E] dark:text-[#CBD5E1] max-w-3xl">
            В репозиторий встроены два готовых workflow (<code className="font-mono">build-windows-android.yml</code> и{' '}
            <code className="font-mono">release-windows-android.yml</code>). Нажмите{' '}
            <strong>Actions → Release OmniOffice → Run workflow</strong> — GitHub соберёт Windows{' '}
            <code className="font-mono">.exe/.msi</code> с опциональной подписью Ed25519 (<code className="font-mono">tauri-plugin-updater</code>) и Android{' '}
            <code className="font-mono">.apk</code> (обновление поверх установленной версии через FileProvider), посчитает{' '}
            <code className="font-mono">SHA256SUMS.txt</code> и сформирует <code className="font-mono">latest.json</code> во вкладке <strong>Releases</strong>.
          </p>
        </div>

        <button
          type="button"
          onClick={() => void handleCheckNow()}
          disabled={isChecking}
          className="inline-flex items-center gap-1.5 rounded-md bg-[#185ABD] px-3.5 py-2 min-h-[44px] text-xs font-semibold text-white hover:bg-[#144A9C] disabled:opacity-60 whitespace-nowrap shrink-0"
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
          <span className="font-semibold text-[#334155] dark:text-[#E2E8F0]">Ваш репозиторий GitHub (owner/repo):</span>
          <input
            type="text"
            value={repoDraft}
            onChange={(e) => setRepoDraft(e.target.value)}
            placeholder="например: a14334134/omnioffice"
            className="w-full rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 min-h-[40px] font-mono text-xs text-[#1E2430] dark:text-[#F1F5F9] focus:border-[#185ABD] focus:outline-none"
          />
        </label>

        <div className="lg:col-span-6 flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleSaveRepo}
            className="rounded border border-[#185ABD] bg-[#EFF6FF] dark:bg-[#1E3A8A]/40 px-3 py-2 min-h-[40px] text-xs font-semibold text-[#185ABD] dark:text-[#93C5FD] hover:bg-[#DBEAFE] whitespace-nowrap"
          >
            Сохранить репозиторий
          </button>
          {releasesUrl && (
            <a
              href={releasesUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 min-h-[40px] text-xs font-medium text-[#334155] dark:text-[#E2E8F0] hover:bg-[#F8FAFC] dark:hover:bg-[#334155] whitespace-nowrap"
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
              className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#0F172A] px-3 py-2 min-h-[40px] text-xs font-medium text-[#334155] dark:text-[#E2E8F0] hover:bg-[#F8FAFC] dark:hover:bg-[#334155] whitespace-nowrap"
            >
              <Sparkles className="h-3.5 w-3.5 text-[#107C41] dark:text-[#34D399]" aria-hidden="true" />
              <span>Собрать по кнопке</span>
            </a>
          )}
        </div>
      </div>

      <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-[#475569] dark:text-[#CBD5E1]">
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
          <span className="font-mono text-[11px] text-[#64748B] dark:text-[#94A3B8]">
            Последняя проверка: {new Date(settings.lastCheckedAt).toLocaleString('ru-RU')}
          </span>
        )}
      </div>

      {/* Check Outcome */}
      {outcome && (
        <div
          className={`rounded-md border p-3.5 text-xs space-y-2.5 ${
            outcome.status === 'update-available'
              ? 'border-[#FDBA74] bg-[#FFF7ED] text-[#9A3412] dark:border-[#C2410C] dark:bg-[#431407]/40 dark:text-[#FED7AA]'
              : outcome.status === 'up-to-date'
                ? 'border-[#BBF7D0] bg-[#F0FDF4] text-[#166534] dark:border-[#15803D] dark:bg-[#052E16]/40 dark:text-[#BBF7D0]'
                : 'border-[#E2E8F0] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] text-[#475569] dark:text-[#CBD5E1]'
          }`}
        >
          {outcome.status === 'update-available' && outcome.latestRelease && (
            <>
              <div className="flex flex-wrap items-center justify-between gap-2 font-semibold">
                <span>
                  Доступно новое обновление: OmniOffice v{outcome.latestRelease.version} (текущая: v
                  {outcome.currentVersion})
                </span>
                <div className="flex items-center gap-2">
                  <span className="font-mono text-[11px]">{outcome.latestRelease.tagName}</span>
                  <button
                    type="button"
                    disabled={isInstalling}
                    onClick={() => void handleSilentUpdate()}
                    className="inline-flex items-center gap-1.5 rounded bg-[#107C41] px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-[#0C6434] disabled:opacity-60"
                  >
                    {isInstalling ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                    ) : (
                      <Download className="h-3.5 w-3.5" aria-hidden="true" />
                    )}
                    <span>Обновить без переустановки</span>
                  </button>
                </div>
              </div>
              {outcome.latestRelease.notes && (
                <p className="whitespace-pre-line text-[11px] leading-relaxed opacity-90">
                  {outcome.latestRelease.notes.slice(0, 600)}
                </p>
              )}
              {outcome.latestRelease.assets.length > 0 && (
                <div className="flex flex-wrap gap-2 pt-1">
                  {outcome.latestRelease.assets.map((asset) => {
                    const sha = sha256Map[asset.name];
                    return (
                      <a
                        key={asset.name}
                        href={asset.downloadUrl}
                        target="_blank"
                        rel="noopener noreferrer"
                        title={sha ? `SHA-256: ${sha}` : undefined}
                        className="inline-flex items-center gap-1.5 rounded bg-[#C43E1C] px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-[#A33315]"
                      >
                        <Download className="h-3.5 w-3.5" aria-hidden="true" />
                        <span>
                          {asset.name} {formatAssetSize(asset.size) ? `(${formatAssetSize(asset.size)})` : ''}
                          {sha ? ` · SHA256:${sha.slice(0, 8)}` : ''}
                        </span>
                      </a>
                    );
                  })}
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

      {/* Windows Ed25519 + Android Keystore Status */}
      <div className="grid grid-cols-1 gap-3 md:grid-cols-2 text-[11px] leading-relaxed">
        <div className="rounded border border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-3 text-[#475569] dark:text-[#CBD5E1] space-y-1">
          <div className="font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
            Windows (.exe/.msi): Тихое обновление на месте
          </div>
          <p>
            Подключены <code className="font-mono">tauri-plugin-updater</code> и{' '}
            <code className="font-mono">tauri-plugin-process</code> с автоматической подстановкой{' '}
            <code className="font-mono">.sig</code> в <code className="font-mono">latest.json</code> при наличии секрета{' '}
            <code className="font-mono">TAURI_SIGNING_PRIVATE_KEY</code> (генератор:{' '}
            <code className="font-mono">scripts/generate-updater-keys.ps1</code>).
          </p>
        </div>
        <div className="rounded border border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-3 text-[#475569] dark:text-[#CBD5E1] space-y-1">
          <div className="font-semibold text-[#1E2430] dark:text-[#F1F5F9]">
            Android (.apk): Обновление без удаления данных
          </div>
          <p>
            ОС Android требует подтверждения установки пользователем: приложение скачивает APK, проверяет{' '}
            <code className="font-mono">SHA-256</code> через Rust (<code className="font-mono">verify_sha256_native</code>)
            и открывает системный установщик поверх текущей версии (при постоянном keystore в Secrets).
          </p>
        </div>
      </div>

      {/* GitHub Push Rescue / Workflow Copy Box */}
      <div className="border-t border-[#E2E5EC] dark:border-[#334155] pt-3">
        <button
          type="button"
          onClick={() => void handleTogglePushHelper()}
          aria-expanded={showPushHelper}
          className="inline-flex items-center gap-2 text-xs font-semibold text-[#185ABD] dark:text-[#60A5FA] hover:underline"
        >
          <UploadCloud className="h-3.5 w-3.5" aria-hidden="true" />
          <span>Отправка на GitHub без ошибок (если встроенный Push блокирует workflows)</span>
          {showPushHelper ? (
            <ChevronUp className="h-3.5 w-3.5" aria-hidden="true" />
          ) : (
            <ChevronDown className="h-3.5 w-3.5" aria-hidden="true" />
          )}
        </button>

        {showPushHelper && (
          <div className="mt-3 rounded-md border border-[#E2E5EC] dark:border-[#334155] bg-[#F8FAFC] dark:bg-[#0F172A] p-4 space-y-3 text-xs text-[#334155] dark:text-[#CBD5E1]">
            <p className="leading-relaxed">
              GitHub запрещает веб-IDE без отдельного OAuth-разрешения <code className="font-mono">workflow</code> отправлять файлы внутри{' '}
              <code className="font-mono">.github/workflows/</code>. Чтобы залить все файлы гарантированно:
            </p>
            <div className="flex flex-wrap items-center gap-2">
              <a
                href="/api/download-source-zip"
                download="OmniOffice_Rust_Win_Android.zip"
                className="inline-flex items-center gap-1.5 rounded bg-[#185ABD] px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-[#144A9C]"
              >
                <Download className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Скачать полный архив проекта (.zip)</span>
              </a>
              <span className="font-mono text-[11px] text-[#64748B] dark:text-[#94A3B8]">
                Затем в папке архива: <code className="font-mono text-[#1E2430] dark:text-[#E2E8F0]">.\scripts\push-to-github.ps1</code>
              </span>
            </div>

            {loadingWorkflows ? (
              <div className="flex items-center gap-2 text-[11px] text-[#64748B]">
                <Loader2 className="h-3.5 w-3.5 animate-spin" aria-hidden="true" />
                <span>Загрузка YAML-сценариев...</span>
              </div>
            ) : (
              workflows.length > 0 && (
                <div className="flex flex-wrap items-center gap-2 pt-1">
                  {workflows.map((wf) => (
                    <div key={wf.path} className="inline-flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => void handleCopyWorkflow(wf)}
                        className="inline-flex items-center gap-1.5 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2.5 py-1 text-[11px] font-medium text-[#1E2430] dark:text-[#F1F5F9] hover:bg-[#EFF6FF] dark:hover:bg-[#334155]"
                      >
                        <Copy className="h-3 w-3" aria-hidden="true" />
                        <span>Копировать {wf.name}</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => handleDownloadWorkflow(wf)}
                        title={`Скачать ${wf.name}`}
                        className="inline-flex items-center gap-1 rounded border border-[#CBD5E1] dark:border-[#475569] bg-white dark:bg-[#1E293B] px-2 py-1 text-[11px] text-[#525C6E] dark:text-[#94A3B8] hover:bg-[#F8FAFC] dark:hover:bg-[#334155]"
                      >
                        <Download className="h-3 w-3" aria-hidden="true" />
                      </button>
                    </div>
                  ))}
                </div>
              )
            )}
          </div>
        )}
      </div>
    </section>
  );
}

