import {
  AlertCircle,
  CloudUpload,
  History,
  Loader2,
  RefreshCw,
  ShieldCheck,
} from 'lucide-react';
import type { DriveFileItem, DriveRevisionItem } from '../types/office';
import { formatFileSize } from '../utils/tzBuilder';
import { GoogleSignInButton } from './GoogleSignInButton';

interface VersionsCollabViewProps {
  hasDriveToken: boolean;
  onSignIn: () => void;
  isSigningIn: boolean;
  inspectedFile: DriveFileItem | null;
  revisions: DriveRevisionItem[];
  isLoadingRevisions: boolean;
  revisionsError: string | null;
  onRefreshRevisions: () => void;
  onSelectFileFromDrive: () => void;
  onSaveTzSnapshotToDrive: () => void;
}

export function VersionsCollabView({
  hasDriveToken,
  onSignIn,
  isSigningIn,
  inspectedFile,
  revisions,
  isLoadingRevisions,
  revisionsError,
  onRefreshRevisions,
  onSelectFileFromDrive,
  onSaveTzSnapshotToDrive,
}: VersionsCollabViewProps) {
  return (
    <div className="mx-auto max-w-[1380px] p-6 space-y-6">
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 items-start">
        {/* Left: Real Google Drive Revisions Viewer */}
        <section className="lg:col-span-7 rounded-lg border border-[#E2E5EC] bg-white p-6 space-y-5">
          <div className="flex flex-wrap items-start justify-between gap-4">
            <div>
              <h1 className="font-display text-lg font-semibold text-[#1E2430]">
                Реальная история версий Google Диска
              </h1>
              <p className="mt-0.5 text-xs text-[#525C6E]">
                Загружает фактические ревизии выбранного файла через Google Drive API v3 (
                <code className="font-mono text-[11px]">/files/&#123;id&#125;/revisions</code>).
              </p>
            </div>

            {hasDriveToken && inspectedFile && (
              <button
                type="button"
                onClick={onRefreshRevisions}
                disabled={isLoadingRevisions}
                className="inline-flex items-center gap-1.5 rounded-md border border-[#CBD5E1] bg-white px-3 py-1.5 text-xs font-medium text-[#334155] hover:bg-[#F8FAFC] disabled:opacity-50"
              >
                <RefreshCw
                  className={`h-3.5 w-3.5 ${isLoadingRevisions ? 'animate-spin' : ''}`}
                  aria-hidden="true"
                />
                <span>Обновить</span>
              </button>
            )}
          </div>

          {!hasDriveToken ? (
            <div className="rounded-md border border-[#E2E5EC] bg-[#F8FAFC] p-7 text-center space-y-4">
              <History className="mx-auto h-8 w-8 text-[#464775]" aria-hidden="true" />
              <div className="space-y-1">
                <div className="text-sm font-semibold text-[#1E2430]">
                  Google Диск не подключён
                </div>
                <p className="mx-auto max-w-md text-xs text-[#525C6E]">
                  Войдите через Google, чтобы просматривать настоящие ревизии файлов вашего Омникора
                  и сохранять новые версии ТЗ прямо в облако.
                </p>
              </div>
              <div className="flex justify-center">
                <GoogleSignInButton
                  onClick={onSignIn}
                  disabled={isSigningIn}
                  label={isSigningIn ? 'Выполняется вход...' : 'Войти через Google'}
                />
              </div>
            </div>
          ) : !inspectedFile ? (
            <div className="rounded-md border border-dashed border-[#CBD5E1] bg-[#F8FAFC] p-7 text-center space-y-3">
              <p className="text-xs text-[#525C6E]">
                Файл для просмотра истории версий ещё не выбран. Нажмите иконку часов рядом с любым
                файлом во вкладке «Омникор (Диск)».
              </p>
              <button
                type="button"
                onClick={onSelectFileFromDrive}
                className="rounded-md bg-[#185ABD] px-4 py-2 text-xs font-semibold text-white hover:bg-[#144A9C]"
              >
                Выбрать файл в Google Диске
              </button>
            </div>
          ) : (
            <div className="space-y-4">
              <div className="flex items-center justify-between rounded-md border border-[#E2E5EC] bg-[#F8FAFC] px-4 py-2.5 text-xs">
                <span className="font-semibold text-[#1E2430] truncate">{inspectedFile.name}</span>
                <button
                  type="button"
                  onClick={onSelectFileFromDrive}
                  className="text-[#185ABD] hover:underline whitespace-nowrap shrink-0 ml-3"
                >
                  Выбрать другой файл
                </button>
              </div>

              {revisionsError && (
                <div
                  role="alert"
                  className="flex items-center gap-2 rounded-md border border-[#FECACA] bg-[#FEF2F2] px-4 py-3 text-xs text-[#991B1B]"
                >
                  <AlertCircle className="h-4 w-4 shrink-0" aria-hidden="true" />
                  <span>{revisionsError}</span>
                </div>
              )}

              {isLoadingRevisions ? (
                <div className="flex items-center justify-center gap-2 py-10 text-xs text-[#525C6E]">
                  <Loader2 className="h-4 w-4 animate-spin text-[#185ABD]" />
                  <span>Загружаем историю ревизий с Google Диска...</span>
                </div>
              ) : revisions.length === 0 ? (
                <div className="rounded-md border border-[#E2E5EC] p-6 text-center text-xs text-[#525C6E]">
                  Для этого файла Google Диск не вернул список ревизий (или файл создан только что).
                </div>
              ) : (
                <div className="overflow-x-auto rounded-md border border-[#E2E5EC]">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-[#E2E5EC] bg-[#FAFBFC] text-[11px] font-semibold text-[#525C6E]">
                        <th className="py-2.5 pl-4 pr-3">Ревизия</th>
                        <th className="py-2.5 px-3">Дата и время</th>
                        <th className="py-2.5 px-3">Автор</th>
                        <th className="py-2.5 pl-3 pr-4 text-right">Размер</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#EEF1F5]">
                      {revisions.map((rev, idx) => (
                        <tr key={rev.id} className="h-10 hover:bg-[#F8FAFC]">
                          <td className="py-2 pl-4 pr-3 font-mono text-[11px] tabular-nums text-[#1E2430]">
                            #{revisions.length - idx}
                            {rev.keepForever ? ' · Закреплена' : ''}
                          </td>
                          <td className="py-2 px-3 font-mono text-[11px] tabular-nums text-[#334155]">
                            {new Date(rev.modifiedTime).toLocaleString('ru-RU')}
                          </td>
                          <td className="py-2 px-3 text-[#475569]">
                            {rev.lastModifyingUser?.displayName ||
                              rev.lastModifyingUser?.emailAddress ||
                              'Владелец'}
                          </td>
                          <td className="py-2 pl-3 pr-4 text-right font-mono text-[11px] tabular-nums text-[#525C6E]">
                            {formatFileSize(rev.size)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          )}
        </section>

        {/* Right: Two-Tier Versioning + CRDT Blueprint */}
        <aside className="lg:col-span-5 space-y-5">
          <div className="rounded-lg border border-[#E2E5EC] bg-white p-6 space-y-4">
            <div className="flex items-center gap-2">
              <ShieldCheck className="h-4 w-4 text-[#185ABD]" aria-hidden="true" />
              <h2 className="font-display text-sm font-semibold text-[#1E2430]">
                Архитектура версий и одновременного редактирования
              </h2>
            </div>

            <ol className="space-y-3 text-xs leading-relaxed text-[#334155]">
              <li>
                <strong className="text-[#1E2430]">1. Мгновенный слой (Yjs + IndexedDB):</strong>{' '}
                каждое нажатие клавиши пишется локально и рассылается по WebSocket (Hocuspocus) на
                все ваши открытые устройства без конфликтов.
              </li>
              <li>
                <strong className="text-[#1E2430]">2. Микро-снапшоты (Time-Travel):</strong> каждые
                5 минут сохраняется вектор состояния Yjs/Loro — можно откатить отдельный абзац или
                формулу, не теряя правки в остальных частях документа.
              </li>
              <li>
                <strong className="text-[#1E2430]">3. Облачный слой (Google Drive Revisions):</strong>{' '}
                по Ctrl+S или закрытии вкладки файл коммитится в Google Диск с проверкой ETag,
                создавая официальную ревизию в облаке.
              </li>
              <li>
                <strong className="text-[#1E2430]">4. Защита от потерь:</strong> любое восстановление
                старой версии создаёт новую верхнюю ревизию поверх истории и требует подтверждения.
              </li>
            </ol>

            <div className="border-t border-[#EEF1F5] pt-4">
              <button
                type="button"
                onClick={onSaveTzSnapshotToDrive}
                className="w-full inline-flex items-center justify-center gap-2 rounded-md bg-[#185ABD] px-4 py-2.5 text-xs font-semibold text-white hover:bg-[#144A9C]"
              >
                <CloudUpload className="h-4 w-4" aria-hidden="true" />
                <span>Сохранить текущую редакцию ТЗ в Google Диск</span>
              </button>
            </div>
          </div>
        </aside>
      </div>
    </div>
  );
}
