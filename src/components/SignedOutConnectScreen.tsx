import { FileText, FolderOpen, GitBranch, History, Layers } from 'lucide-react';
import { GoogleSignInButton } from './GoogleSignInButton';

interface SignedOutConnectScreenProps {
  onSignIn: () => void;
  onOpenOfflineStudio: (initialTab?: 'home' | 'donors' | 'tz' | 'prototype') => void;
  isSigningIn: boolean;
  notice: string | null;
}

export function SignedOutConnectScreen({
  onSignIn,
  onOpenOfflineStudio,
  isSigningIn,
  notice,
}: SignedOutConnectScreenProps) {
  return (
    <div className="min-h-screen bg-[#F3F4F6] text-[#1E2430] flex flex-col">
      <header className="border-b border-[#E2E5EC] bg-white">
        <div className="mx-auto flex max-w-6xl items-center justify-between gap-8 px-6 py-4">
          <div className="flex items-center gap-2.5 whitespace-nowrap shrink-0">
            <span className="flex h-7 w-7 items-center justify-center rounded bg-[#185ABD] font-display text-sm font-bold text-white">
              O
            </span>
            <span className="font-display text-base font-bold tracking-tight text-[#1E2430]">
              OmniOffice
            </span>
          </div>

          <nav aria-label="Разделы студии" className="hidden md:flex items-center gap-6 text-sm font-medium text-[#525C6E]">
            <button
              type="button"
              onClick={onSignIn}
              className="hover:text-[#185ABD] hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Омникор (Google Диск)
            </button>
            <button
              type="button"
              onClick={() => onOpenOfflineStudio('donors')}
              className="hover:text-[#185ABD] hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Доноры GitHub
            </button>
            <button
              type="button"
              onClick={() => onOpenOfflineStudio('tz')}
              className="hover:text-[#185ABD] hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Конструктор ТЗ
            </button>
            <button
              type="button"
              onClick={() => onOpenOfflineStudio('prototype')}
              className="hover:text-[#185ABD] hover:underline underline-offset-4 transition-colors whitespace-nowrap shrink-0"
            >
              Офис (Word / Excel / PPT)
            </button>
          </nav>

          <button
            type="button"
            onClick={onSignIn}
            disabled={isSigningIn}
            className="rounded-md bg-[#185ABD] px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-[#144A9C] whitespace-nowrap shrink-0 disabled:opacity-60"
          >
            {isSigningIn ? 'Подключение...' : 'Подключить Диск'}
          </button>
        </div>
      </header>

      <main className="mx-auto flex w-full max-w-6xl flex-1 flex-col justify-center px-6 py-12">
        <div className="grid grid-cols-1 gap-8 lg:grid-cols-12 items-stretch">
          <section className="lg:col-span-7 flex flex-col justify-between rounded-lg border border-[#E2E5EC] bg-white p-8">
            <div className="space-y-6">
              <div className="text-xs font-medium text-[#525C6E]">
                Личный гибридный офис для Омникора · Google Drive · Open-Source «Франкенштейн»
              </div>

              <h1
                className="font-display text-3xl font-bold leading-tight tracking-tight text-[#1E2430] sm:text-4xl"
                style={{ textWrap: 'balance' }}
              >
                Подключите Google Диск для анализа вашего Омникора и сборки гибридного MS Office
              </h1>

              <p className="max-w-2xl text-[15px] leading-relaxed text-[#475569]">
                Студия работает в едином интерфейсе Microsoft Office Ribbon: читает реальные файлы
                ТЗ вашего проекта Омникор с Google Диска, подбирает связку open-source доноров с
                GitHub (независимо от лицензии для личного использования), формирует подробное ТЗ и
                управляет версиями документов в облаке.
              </p>

              {notice && (
                <div
                  role="alert"
                  className="rounded-md border border-[#FECACA] bg-[#FEF2F2] px-4 py-3 text-sm text-[#991B1B]"
                >
                  {notice}
                </div>
              )}

              <div className="flex flex-wrap items-center gap-4 pt-2">
                <GoogleSignInButton
                  onClick={onSignIn}
                  disabled={isSigningIn}
                  label={isSigningIn ? 'Выполняется вход...' : 'Войти через Google'}
                />
                <button
                  type="button"
                  onClick={() => onOpenOfflineStudio('prototype')}
                  className="rounded-md border border-[#CBD5E1] bg-white px-4 py-2.5 text-sm font-medium text-[#334155] transition-colors hover:bg-[#F8FAFC] hover:text-[#1E2430] whitespace-nowrap shrink-0"
                >
                  Работать автономно (без Google)
                </button>
                <a
                  href="/api/download-source-zip"
                  download="OmniOffice_SourceCode.zip"
                  className="rounded-md border border-[#C7D2FE] bg-[#EEF2FF] px-4 py-2.5 text-sm font-semibold text-[#3730A3] transition-colors hover:bg-[#E0E7FF] whitespace-nowrap shrink-0"
                >
                  Скачать исходный код (.zip)
                </a>
              </div>
            </div>

            <div className="mt-8 border-t border-[#E2E5EC] pt-5 text-xs text-[#525C6E]">
              Доступ к сервису: Google Диск (чтение ТЗ Омникора, просмотр истории версий и
              сохранение документов только после вашего явного подтверждения). Токен доступа
              хранится только в оперативной памяти браузера.
            </div>
          </section>

          <aside className="lg:col-span-5 flex flex-col justify-between rounded-lg border border-[#E2E5EC] bg-[#F8FAFC] p-7">
            <div className="space-y-5">
              <h2 className="font-display text-base font-semibold text-[#1E2430]">
                Что открывается после подключения Google Диска
              </h2>

              <ul className="space-y-4">
                <li className="flex items-start gap-3">
                  <FolderOpen
                    className="mt-0.5 h-5 w-5 shrink-0 text-[#185ABD]"
                    aria-hidden="true"
                  />
                  <div>
                    <div className="text-sm font-semibold text-[#1E2430]">
                      Анализ реального ТЗ Омникора
                    </div>
                    <p className="mt-0.5 text-xs leading-relaxed text-[#525C6E]">
                      Поиск и чтение Google Docs, DOCX, Markdown и таблиц с вашего Диска с разбором
                      архитектуры и точек интеграции.
                    </p>
                  </div>
                </li>

                <li className="flex items-start gap-3">
                  <GitBranch
                    className="mt-0.5 h-5 w-5 shrink-0 text-[#107C41]"
                    aria-hidden="true"
                  />
                  <div>
                    <div className="text-sm font-semibold text-[#1E2430]">
                      Конструктор «Франкенштейна» с GitHub
                    </div>
                    <p className="mt-0.5 text-xs leading-relaxed text-[#525C6E]">
                      14 проверенных open-source доноров (Univer, SuperDoc, Canvas-Editor, PPTist,
                      ONLYOFFICE x2t, Yjs, Fluent UI) и живой поиск новых репозиториев.
                    </p>
                  </div>
                </li>

                <li className="flex items-start gap-3">
                  <FileText
                    className="mt-0.5 h-5 w-5 shrink-0 text-[#185ABD]"
                    aria-hidden="true"
                  />
                  <div>
                    <div className="text-sm font-semibold text-[#1E2430]">
                      Подробное ТЗ на 10 разделов + экспорт
                    </div>
                    <p className="mt-0.5 text-xs leading-relaxed text-[#525C6E]">
                      Готовое техническое задание по единому MS Office Ribbon, облаку,
                      одновременному редактированию и сохранению прямо в Google Диск.
                    </p>
                  </div>
                </li>

                <li className="flex items-start gap-3">
                  <History
                    className="mt-0.5 h-5 w-5 shrink-0 text-[#464775]"
                    aria-hidden="true"
                  />
                  <div>
                    <div className="text-sm font-semibold text-[#1E2430]">
                      Реальная история версий Google Диска
                    </div>
                    <p className="mt-0.5 text-xs leading-relaxed text-[#525C6E]">
                      Просмотр ревизий файлов Омникора и архитектура двухуровневого версионирования
                      (CRDT + Drive Revisions).
                    </p>
                  </div>
                </li>

                <li className="flex items-start gap-3">
                  <Layers
                    className="mt-0.5 h-5 w-5 shrink-0 text-[#C43E1C]"
                    aria-hidden="true"
                  />
                  <div>
                    <div className="text-sm font-semibold text-[#1E2430]">
                      Полноценный Офис (Word / Excel / PowerPoint)
                    </div>
                    <p className="mt-0.5 text-xs leading-relaxed text-[#525C6E]">
                      Единая оболочка MS Office Ribbon под Windows и Android: OpenXML
                      .docx/.xlsx/.pptx, формулы, диаграммы, макросы, Diff и автономная работа.
                    </p>
                  </div>
                </li>
              </ul>
            </div>
          </aside>
        </div>
      </main>
    </div>
  );
}
