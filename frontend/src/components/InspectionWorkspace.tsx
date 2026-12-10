import { type DragEvent, useEffect, useState } from "react";
import {
  ArrowRight,
  ArrowSquareOut,
  CaretDown,
  CaretUp,
  CheckCircle,
  CloudArrowUp,
  DownloadSimple,
  FileArchive,
  FileDoc,
  FileXls,
  MagnifyingGlass,
  Plus,
  Trash,
  WarningCircle,
  X,
} from "@phosphor-icons/react";
import { api } from "../api";
import type {
  CarrierCaseSummary,
  ControlPlanResult,
  InspectionRun,
  KtuLetterRef,
  RegistrySnapshot,
} from "../types";
import { fmtDateRu } from "./StatusBadges";

const OFFICIAL_REGISTRY_PAGE_URL = "http://mintrans.krskstate.ru/transport/page8642";
const OFFICIAL_REGISTRY_FILE_URL = "http://mintrans.krskstate.ru/dat/File/29/reestr_mezhmun_marshrut_24.xlsx";

interface InspectionWorkspaceProps {
  runs: InspectionRun[];
  activeRun: InspectionRun | null;
  registry: RegistrySnapshot | null;
  planCaseIds?: number[];
  demoBusy: boolean;
  onSelectRun: (runId: number) => void;
  onRunCreated: (run: InspectionRun, planResult?: ControlPlanResult) => void;
  onRegistryUpdated: () => void;
  onOpenCase: (caseId: number) => void;
  onRunDemoQ2: () => Promise<void>;
  onRunDemoQ3: () => Promise<void>;
}

export function InspectionWorkspace({
  runs,
  activeRun,
  registry,
  planCaseIds,
  demoBusy,
  onSelectRun,
  onRunCreated,
  onRegistryUpdated,
  onOpenCase,
  onRunDemoQ2,
  onRunDemoQ3,
}: InspectionWorkspaceProps) {
  // Показывать форму загрузки если нет активной проверки или нажали «Новая проверка»
  const [showUploadForm, setShowUploadForm] = useState<boolean>(() => !activeRun);

  // Поля формы загрузки
  const [ktuFiles, setKtuFiles] = useState<File[]>([]);
  const [planFile, setPlanFile] = useState<File | null>(null);
  const [journalFile, setJournalFile] = useState<File | null>(null);
  const [registryFile, setRegistryFile] = useState<File | null>(null);
  // По умолчанию выключен – просит загрузить свежий файл Реестра; можно включить, чтобы взять сохранённый из базы
  const [useSavedRegistry, setUseSavedRegistry] = useState(false);
  const [showAdvanced, setShowAdvanced] = useState(false);
  const [periodLabel, setPeriodLabel] = useState("");
  const [approvalDate, setApprovalDate] = useState("");
  const [startDate, setStartDate] = useState("");
  const [endDate, setEndDate] = useState("");
  const [letters, setLetters] = useState<KtuLetterRef[]>([
    { month: "", date: "", number: "" },
  ]);

  const [submitting, setSubmitting] = useState(false);
  const [updatingRegistry, setUpdatingRegistry] = useState(false);
  const [dragZone, setDragZone] = useState<"ktu" | "plan" | "journal" | "registry" | null>(null);
  const [formError, setFormError] = useState<string | null>(null);
  const [formNotice, setFormNotice] = useState<string | null>(null);

  // Результаты активной проверки
  const [cases, setCases] = useState<CarrierCaseSummary[]>([]);
  const [casesLoading, setCasesLoading] = useState(false);
  const [search, setSearch] = useState("");
  const [onlyViolations, setOnlyViolations] = useState(false);
  const [onlyPlan, setOnlyPlan] = useState(() => Boolean(planCaseIds && planCaseIds.length > 0));
  const [showUnmatched, setShowUnmatched] = useState(false);

  // При переключении прогона или загрузке сохранённого Приложения № 1 автоматически включаем фильтр по плану
  useEffect(() => {
    setOnlyPlan(Boolean(planCaseIds && planCaseIds.length > 0));
  }, [activeRun?.id, planCaseIds?.length]);

  // Если все прогоны удалены («Очистить данные»), сразу показываем чистую форму загрузки
  useEffect(() => {
    if (!activeRun) {
      setShowUploadForm(true);
    }
  }, [activeRun]);

  const addKtuFiles = (incoming: File[]) => {
    if (incoming.length === 0) return;
    setFormError(null);
    const valid = incoming.filter((f) => /\.(xlsm|xlsx)$/i.test(f.name));
    if (valid.length === 0) {
      setFormError("Для сведений КТУ подходят только файлы .xlsm или .xlsx.");
      return;
    }
    const excerptFile = valid.find((f) => /выдержка/i.test(f.name));
    if (excerptFile) {
      setFormError(
        `Файл «${excerptFile.name}» похож на готовую Выдержку КТУ. Для расчёта загрузите исходные ежемесячные файлы формата «за месяц (Месяц).xlsm».`,
      );
      return;
    }
    setKtuFiles((prev) => {
      const merged = [...prev];
      for (const file of valid) {
        if (!merged.some((item) => item.name === file.name && item.size === file.size)) {
          merged.push(file);
        }
      }
      return merged.slice(0, 3);
    });
  };

  const makeDropHandlers = (
    zone: "ktu" | "plan" | "journal" | "registry",
    onFiles: (files: File[]) => void,
  ) => ({
    onDragEnter: (e: DragEvent) => {
      e.preventDefault();
      e.stopPropagation();
      setDragZone(zone);
    },
    onDragOver: (e: DragEvent) => {
      e.preventDefault();
      e.stopPropagation();
      if (e.dataTransfer) e.dataTransfer.dropEffect = "copy";
      if (dragZone !== zone) setDragZone(zone);
    },
    onDragLeave: (e: DragEvent) => {
      e.preventDefault();
      e.stopPropagation();
      if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
      setDragZone((cur) => (cur === zone ? null : cur));
    },
    onDrop: (e: DragEvent) => {
      e.preventDefault();
      e.stopPropagation();
      setDragZone(null);
      const dropped = Array.from(e.dataTransfer?.files || []);
      if (dropped.length > 0) onFiles(dropped);
    },
  });

  // Если Реестр в базе очистили (0 маршрутов), автоматически выключаем переключатель «из базы»
  useEffect(() => {
    if (!registry || registry.summary.routes_total === 0) {
      setUseSavedRegistry(false);
    }
  }, [registry]);

  const hasRegistryInDb = Boolean(registry && registry.summary.routes_total > 0);
  const savedJournal = registry?.saved_journal;
  const registrySatisfied = registryFile !== null || (useSavedRegistry && hasRegistryInDb);
  const missingRequired: string[] = [];
  if (ktuFiles.length === 0) missingRequired.push("сведения КТУ (.xlsm)");
  if (!planFile) missingRequired.push("Приложение № 1 (.docx)");
  if (!registrySatisfied) missingRequired.push("Реестр маршрутов (.xlsx)");
  const canSubmit = !submitting && missingRequired.length === 0;

  // Загружаем список перевозчиков для активной проверки
  useEffect(() => {
    if (!activeRun || showUploadForm) {
      return;
    }
    let cancelled = false;
    setCasesLoading(true);
    api
      .getRunCases(activeRun.id, {
        only_violations: onlyViolations,
        search,
      })
      .then((res) => {
        if (!cancelled) setCases(res.items);
      })
      .catch((err) => {
        if (!cancelled) setFormError(err instanceof Error ? err.message : "Ошибка загрузки результатов");
      })
      .finally(() => {
        if (!cancelled) setCasesLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [activeRun?.id, showUploadForm, onlyViolations, search]);

  const handleQuickRegistryUpload = async (file: File | null) => {
    if (!file) return;
    setUpdatingRegistry(true);
    setFormError(null);
    setFormNotice(null);
    try {
      const fd = new FormData();
      fd.append("file", file);
      fd.append("force", "true");
      const res = await api.uploadRegistry(fd);
      onRegistryUpdated();
      setFormNotice(
        `Реестр обновлён: ${res.routes_total} маршрутов по нерегулируемым тарифам (смен перевозчика: ${res.routes_owner_changed}).`,
      );
    } catch (err) {
      setFormError(err instanceof Error ? err.message : "Не удалось обновить Реестр");
    } finally {
      setUpdatingRegistry(false);
    }
  };

  const handleStartInspection = async (e: React.FormEvent) => {
    e.preventDefault();
    if (missingRequired.length > 0) {
      setFormError(`Заполните обязательные пункты: ${missingRequired.join(", ")}.`);
      return;
    }

    setSubmitting(true);
    setFormError(null);
    setFormNotice(null);

    try {
      // 1. Загружаем файлы КТУ + Реестр (если не включено «Взять из базы») + Журнал (если загружен новый; иначе подставится сохранённый)
      const fd = new FormData();
      ktuFiles.forEach((f) => fd.append("ktu_files", f));
      if (!useSavedRegistry && registryFile) {
        fd.append("registry_file", registryFile);
      }
      if (journalFile) {
        fd.append("journal_file", journalFile);
      }
      fd.append("use_saved_journal", "true");
      if (periodLabel.trim()) fd.append("period_label", periodLabel.trim());
      const filledLetters = letters.filter((l) => l.number.trim() || l.date.trim());
      if (filledLetters.length > 0) {
        fd.append("ktu_letters_json", JSON.stringify(filledLetters));
      }

      const uploadRes = await api.uploadRun(fd);
      const createdRun = uploadRes.run;

      // 2. Если приложено «Приложение № 1», автоматически применяем перечень перевозчиков и даты
      let appliedPlan: ControlPlanResult | undefined;
      if (planFile) {
        const planFd = new FormData();
        planFd.append("file", planFile);
        if (approvalDate) planFd.append("approval_date", approvalDate);
        planFd.append("update_carrier_names", "true");
        appliedPlan = await api.applyControlPlan(createdRun.id, planFd);
        setOnlyPlan(appliedPlan.matched_case_ids.length > 0);
      } else if (approvalDate && startDate && endDate) {
        // 3. Или раскладываем рабочие даты по заданному окну
        await api.scheduleRun(createdRun.id, {
          approval_date: approvalDate,
          start_date: startDate,
          end_date: endDate,
        });
      }

      onRunCreated(createdRun, appliedPlan);
      setKtuFiles([]);
      setPlanFile(null);
      setJournalFile(null);
      setRegistryFile(null);
      setShowUploadForm(false);
      setFormNotice(
        appliedPlan
          ? `Проверка сформирована: выбрано ${appliedPlan.matched_case_ids.length} перевозчиков по Приложению № 1, даты распределены по рабочим дням.`
          : `Проверка сформирована: обработано ${uploadRes.cases_created} перевозчиков.`,
      );
    } catch (err) {
      setFormError(err instanceof Error ? err.message : "Ошибка при обработке файлов");
    } finally {
      setSubmitting(false);
    }
  };

  const handleRunDemo = async (which: "q2" | "q3") => {
    setFormError(null);
    setFormNotice(null);
    if (which === "q2") {
      await onRunDemoQ2();
    } else {
      await onRunDemoQ3();
    }
    setShowUploadForm(false);
  };

  const displayedCases =
    onlyPlan && planCaseIds && planCaseIds.length > 0
      ? cases.filter((c) => planCaseIds.includes(c.id))
      : cases;

  const exportCaseIds =
    onlyPlan && planCaseIds && planCaseIds.length > 0 ? planCaseIds : undefined;

  const modeHint =
    ktuFiles.length === 0
      ? "Загрузите 1 файл для ежемесячной проверки ГЛОНАСС или 3 файла за квартал (срывы >10% + ГЛОНАСС)"
      : ktuFiles.length === 3
        ? "Квартальная проверка: будут рассчитаны срывы рейсов за 3 месяца (>10%) и передача ГЛОНАСС за последний месяц"
        : "Ежемесячная проверка: будет проверена передача навигационных данных ГЛОНАСС";

  // ==================== РЕЖИМ 1: ЗАГРУЗКА ФАЙЛОВ ====================
  if (showUploadForm || !activeRun) {
    return (
      <div className="max-w-3xl mx-auto px-4 sm:px-6 py-8 space-y-6">
        <div className="flex items-start justify-between gap-4">
          <div>
            <h1 className="text-2xl font-bold tracking-tight text-[var(--ink-primary)]">
              Новая проверка перевозчиков
            </h1>
            <p className="mt-1 text-sm text-[var(--ink-secondary)]">
              Загрузите таблицы КТУ – система сверит маршруты по нерегулируемым тарифам, рассчитает нарушения и подготовит пакет документов.
            </p>
          </div>
          {activeRun && (
            <button
              type="button"
              onClick={() => setShowUploadForm(false)}
              className="shrink-0 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] hover:bg-[var(--bg-subtle)] px-3 py-2 text-xs font-semibold text-[var(--ink-primary)] cursor-pointer"
            >
              К текущей проверке
            </button>
          )}
        </div>

        {formNotice && (
          <div className="rounded-lg border border-emerald-200 dark:border-emerald-900 bg-emerald-50 dark:bg-emerald-950/50 px-4 py-3 text-xs font-medium text-emerald-800 dark:text-emerald-200 flex items-center gap-2">
            <CheckCircle size={16} weight="bold" className="shrink-0" />
            <span>{formNotice}</span>
          </div>
        )}

        {formError && (
          <div className="rounded-lg border border-red-200 dark:border-red-900 bg-red-50 dark:bg-red-950/50 px-4 py-3 text-xs text-red-700 dark:text-red-300">
            {formError}
          </div>
        )}

        <form
          onSubmit={handleStartInspection}
          className="rounded-2xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-6 space-y-6"
        >
          {/* 1. Главный обязательный шаг – файлы КТУ (с Drag & Drop) */}
          <div className="space-y-2.5">
            <div className="flex items-center justify-between gap-2">
              <label className="text-sm font-semibold text-[var(--ink-primary)]">
                1. Сведения о перевозчиках от КТУ (.xlsm)
              </label>
              <span className="text-xs font-semibold text-[var(--accent)]">Обязательно</span>
            </div>

            <label
              {...makeDropHandlers("ktu", addKtuFiles)}
              className={`block rounded-xl border-2 border-dashed p-5 text-center transition-all cursor-pointer ${
                dragZone === "ktu"
                  ? "border-[var(--accent)] bg-[var(--accent-tint)] scale-[1.01]"
                  : ktuFiles.length > 0
                    ? "border-emerald-400/70 bg-emerald-50/30 dark:bg-emerald-950/20"
                    : "border-[var(--border-hairline)] hover:border-[var(--accent)] bg-[var(--bg-canvas)]"
              }`}
            >
              <CloudArrowUp size={32} className="mx-auto text-[var(--accent)]" />
              <div className="mt-1.5 text-sm font-semibold text-[var(--ink-primary)]">
                {dragZone === "ktu"
                  ? "Отпустите файлы КТУ здесь"
                  : "Перетащите сюда 1 или 3 файла КТУ – или нажмите для выбора"}
              </div>
              <div className="mt-1 text-xs text-[var(--ink-muted)]">{modeHint}</div>
              <input
                type="file"
                multiple
                accept=".xlsm,.xlsx"
                className="hidden"
                onChange={(e) => {
                  addKtuFiles(Array.from(e.target.files || []));
                  e.target.value = "";
                }}
              />
            </label>

            {ktuFiles.length > 0 && (
              <div className="space-y-1.5 pt-1">
                {ktuFiles.map((file, idx) => (
                  <div
                    key={`${file.name}-${idx}`}
                    className="flex items-center justify-between gap-2 rounded-lg bg-[var(--bg-subtle)] px-3 py-2 text-xs"
                  >
                    <span className="font-medium text-[var(--ink-primary)] truncate">
                      {file.name}
                    </span>
                    <button
                      type="button"
                      onClick={() => setKtuFiles((prev) => prev.filter((_, i) => i !== idx))}
                      className="text-[var(--ink-muted)] hover:text-red-600 cursor-pointer"
                      aria-label={`Удалить ${file.name}`}
                    >
                      <Trash size={14} />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* 2. Приложение № 1 – Обязательно */}
          <div className="space-y-2.5 pt-3 border-t border-[var(--border-hairline)]">
            <div className="flex items-center justify-between gap-2">
              <span className="text-sm font-semibold text-[var(--ink-primary)]">
                2. Перечень контролируемых лиц (.docx)
              </span>
              <span className="text-xs font-semibold text-[var(--accent)]">Обязательно</span>
            </div>

            <div
              {...makeDropHandlers("plan", (files) => {
                const f = files.find((x) => /\.docx$/i.test(x.name));
                if (!f) {
                  setFormError("Для Приложения № 1 нужен файл Word (.docx).");
                  return;
                }
                setFormError(null);
                setPlanFile(f);
              })}
              className={`relative rounded-xl border-2 border-dashed p-4 transition-all ${
                dragZone === "plan"
                  ? "border-[var(--accent)] bg-[var(--accent-tint)]"
                  : planFile
                    ? "border-emerald-400/70 bg-emerald-50/30 dark:bg-emerald-950/20"
                    : "border-[var(--border-hairline)] hover:border-[var(--accent)] bg-[var(--bg-canvas)]"
              }`}
            >
              <label className="flex items-center justify-between gap-3 cursor-pointer">
                <div className="min-w-0 pr-6">
                  <div className="text-xs font-semibold text-[var(--ink-primary)] truncate">
                    {dragZone === "plan"
                      ? "Отпустите файл Приложения № 1 здесь"
                      : planFile
                        ? planFile.name
                        : "Перетащите Перечень контролируемых лиц (.docx) сюда – или нажмите для выбора"}
                  </div>
                  <div className="mt-0.5 text-[11px] text-[var(--ink-muted)]">
                    Задаёт список проверяемых перевозчиков, требования и период дат проведения
                  </div>
                </div>
                <span className="shrink-0 text-xs font-semibold text-[var(--accent)]">
                  {planFile ? "Заменить" : "Выбрать"}
                </span>
                <input
                  type="file"
                  accept=".docx"
                  className="hidden"
                  onChange={(e) => {
                    setPlanFile(e.target.files?.[0] || null);
                    e.target.value = "";
                  }}
                />
              </label>
              {planFile && (
                <button
                  type="button"
                  aria-label="Убрать Приложение № 1"
                  onClick={() => setPlanFile(null)}
                  className="absolute top-3 right-3 text-[var(--ink-muted)] hover:text-red-600 cursor-pointer"
                >
                  <X size={14} weight="bold" />
                </button>
              )}
            </div>
          </div>

          {/* 3. Реестр маршрутов НР – по умолчанию обязателен, есть ссылка на сайт Минтранса и переключатель «из базы» */}
          <div className="space-y-2.5 pt-3 border-t border-[var(--border-hairline)]">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2 flex-wrap">
                <span className="text-sm font-semibold text-[var(--ink-primary)]">
                  3. Реестр межмуниципальных маршрутов НР (.xlsx)
                </span>
                <span
                  className={`text-xs font-semibold ${
                    useSavedRegistry ? "text-[var(--ink-muted)]" : "text-[var(--accent)]"
                  }`}
                >
                  {useSavedRegistry ? "Из базы" : "Обязательно"}
                </span>
              </div>

              {/* Переключатель: по умолчанию ВЫКЛЮЧЕН (просит загрузить свежий файл) */}
              <label
                className={`inline-flex items-center gap-2 text-xs select-none ${
                  hasRegistryInDb ? "cursor-pointer text-[var(--ink-secondary)]" : "opacity-50 cursor-not-allowed text-[var(--ink-muted)]"
                }`}
                title={
                  hasRegistryInDb
                    ? "Включите, чтобы не загружать файл заново и взять сохранённый Реестр из базы"
                    : "Сначала загрузите файл Реестра хотя бы один раз"
                }
              >
                <button
                  type="button"
                  role="switch"
                  aria-checked={useSavedRegistry}
                  disabled={!hasRegistryInDb}
                  onClick={() => {
                    if (!hasRegistryInDb) return;
                    setUseSavedRegistry((v) => !v);
                    setFormError(null);
                  }}
                  className={`relative inline-flex h-5 w-9 shrink-0 items-center rounded-full transition-colors cursor-pointer disabled:cursor-not-allowed ${
                    useSavedRegistry ? "bg-[var(--accent)]" : "bg-slate-300 dark:bg-slate-600"
                  }`}
                >
                  <span
                    className={`inline-block h-3.5 w-3.5 transform rounded-full bg-white shadow transition-transform ${
                      useSavedRegistry ? "translate-x-4.5" : "translate-x-1"
                    }`}
                  />
                </button>
                <span className="font-medium">
                  Взять из базы{hasRegistryInDb ? ` (${registry?.summary.routes_total} маршр.)` : " (пусто)"}
                </span>
              </label>
            </div>

            {/* Прямые ссылки на официальный сайт Минтранса для быстрого скачивания */}
            <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5 rounded-lg bg-[var(--bg-canvas)] border border-[var(--border-hairline)] px-3 py-2 text-xs">
              <span className="text-[var(--ink-muted)]">Официальный источник:</span>
              <a
                href={OFFICIAL_REGISTRY_FILE_URL}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1 font-semibold text-[var(--accent)] hover:underline"
              >
                <DownloadSimple size={14} weight="bold" />
                Скачать актуальный reestr_mezhmun_marshrut_24.xlsx
              </a>
              <a
                href={OFFICIAL_REGISTRY_PAGE_URL}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1 text-[var(--ink-secondary)] hover:text-[var(--ink-primary)] hover:underline"
              >
                <ArrowSquareOut size={13} weight="bold" />
                Страница на сайте Минтранса
              </a>
            </div>

            {useSavedRegistry && hasRegistryInDb ? (
              <div className="rounded-xl border border-emerald-200 dark:border-emerald-900 bg-emerald-50/50 dark:bg-emerald-950/30 px-4 py-3 text-xs text-emerald-800 dark:text-emerald-200 flex items-center gap-2">
                <CheckCircle size={16} weight="bold" className="shrink-0" />
                <span>
                  Будет использован уже сохранённый в системе Реестр ({registry?.summary.routes_total} маршр. НР, {registry?.summary.carriers_total} перевозчиков). Чтобы обновить, выключите переключатель выше и перетащите новый файл.
                </span>
              </div>
            ) : (
              <div
                {...makeDropHandlers("registry", (files) => {
                  const f = files.find((x) => /\.xlsx$/i.test(x.name));
                  if (!f) {
                    setFormError("Для Реестра маршрутов нужен файл Excel (.xlsx).");
                    return;
                  }
                  setFormError(null);
                  setRegistryFile(f);
                })}
                className={`relative rounded-xl border-2 border-dashed p-4 transition-all ${
                  dragZone === "registry"
                    ? "border-[var(--accent)] bg-[var(--accent-tint)]"
                    : registryFile
                      ? "border-emerald-400/70 bg-emerald-50/30 dark:bg-emerald-950/20"
                      : "border-[var(--border-hairline)] hover:border-[var(--accent)] bg-[var(--bg-canvas)]"
                }`}
              >
                <label className="flex items-center justify-between gap-3 cursor-pointer">
                  <div className="min-w-0 pr-6">
                    <div className="text-xs font-semibold text-[var(--ink-primary)] truncate">
                      {dragZone === "registry"
                        ? "Отпустите файл Реестра (.xlsx) здесь"
                        : registryFile
                          ? registryFile.name
                          : "Перетащите скачанный Реестр (.xlsx) сюда – или нажмите для выбора"}
                    </div>
                    <div className="mt-0.5 text-[11px] text-[var(--ink-muted)]">
                      Скачайте свежий файл по ссылке выше и перетащите его прямо в это окно
                    </div>
                  </div>
                  <span className="shrink-0 text-xs font-semibold text-[var(--accent)]">
                    {registryFile ? "Заменить" : "Выбрать"}
                  </span>
                  <input
                    type="file"
                    accept=".xlsx"
                    className="hidden"
                    onChange={(e) => {
                      setRegistryFile(e.target.files?.[0] || null);
                      e.target.value = "";
                    }}
                  />
                </label>
                {registryFile && (
                  <button
                    type="button"
                    aria-label="Убрать файл Реестра"
                    onClick={() => setRegistryFile(null)}
                    className="absolute top-3 right-3 text-[var(--ink-muted)] hover:text-red-600 cursor-pointer"
                  >
                    <X size={14} weight="bold" />
                  </button>
                )}
              </div>
            )}
          </div>

          {/* 4. Журнал заданий – Необязательно (если уже загружался, сохраняется и подставляется автоматически) */}
          <div className="space-y-2.5 pt-3 border-t border-[var(--border-hairline)]">
            <div className="flex items-center justify-between gap-2">
              <span className="text-sm font-semibold text-[var(--ink-primary)]">
                4. Журнал учёта заданий (.xlsx)
              </span>
              <span className="text-xs text-[var(--ink-muted)]">Необязательно</span>
            </div>

            {savedJournal?.exists && !journalFile && (
              <div className="rounded-lg border border-emerald-200 dark:border-emerald-900 bg-emerald-50/50 dark:bg-emerald-950/30 px-3 py-2 text-xs text-emerald-800 dark:text-emerald-200 flex items-center gap-2">
                <CheckCircle size={15} weight="bold" className="shrink-0" />
                <span>
                  В системе уже сохранён журнал <strong>{savedJournal.filename}</strong> (записей: {savedJournal.entries_count}, след. № <strong>{savedJournal.next_task_number}</strong>) – он подставится автоматически.
                </span>
              </div>
            )}

            <div
              {...makeDropHandlers("journal", (files) => {
                const f = files.find((x) => /\.xlsx$/i.test(x.name));
                if (!f) {
                  setFormError("Для Журнала заданий нужен файл Excel (.xlsx).");
                  return;
                }
                setFormError(null);
                setJournalFile(f);
              })}
              className={`relative rounded-xl border border-dashed p-3.5 transition-all ${
                dragZone === "journal"
                  ? "border-[var(--accent)] bg-[var(--accent-tint)]"
                  : journalFile
                    ? "border-emerald-400/70 bg-emerald-50/30 dark:bg-emerald-950/20"
                    : "border-[var(--border-hairline)] hover:border-[var(--accent)] bg-[var(--bg-canvas)]"
              }`}
            >
              <label className="flex items-center justify-between gap-3 cursor-pointer">
                <div className="min-w-0 pr-6">
                  <div className="text-xs font-semibold text-[var(--ink-primary)] truncate">
                    {dragZone === "journal"
                      ? "Отпустите Журнал заданий (.xlsx) здесь"
                      : journalFile
                        ? journalFile.name
                        : savedJournal?.exists
                          ? "Перетащите новый Журнал (.xlsx), если нужно заменить сохранённый"
                          : "Перетащите Журнал заданий (.xlsx) – сохранится в системе на будущее"}
                  </div>
                  <div className="mt-0.5 text-[11px] text-[var(--ink-muted)]">
                    {savedJournal?.exists
                      ? "Можно оставить пустым – нумерация продолжится автоматически"
                      : "Если не загружать, система создаст новый журнал по форме с № 001НР"}
                  </div>
                </div>
                <span className="shrink-0 text-xs font-medium text-[var(--accent)]">
                  {journalFile ? "Заменить" : "Выбрать"}
                </span>
                <input
                  type="file"
                  accept=".xlsx"
                  className="hidden"
                  onChange={(e) => {
                    setJournalFile(e.target.files?.[0] || null);
                    e.target.value = "";
                  }}
                />
              </label>
              {journalFile && (
                <button
                  type="button"
                  aria-label="Убрать Журнал заданий"
                  onClick={() => setJournalFile(null)}
                  className="absolute top-3 right-3 text-[var(--ink-muted)] hover:text-red-600 cursor-pointer"
                >
                  <X size={14} weight="bold" />
                </button>
              )}
            </div>
          </div>

          {/* Сворачиваемые реквизиты писем КТУ и дат */}
          <div className="pt-1">
            <button
              type="button"
              onClick={() => setShowAdvanced((v) => !v)}
              className="inline-flex items-center gap-1.5 text-xs font-semibold text-[var(--ink-secondary)] hover:text-[var(--ink-primary)] cursor-pointer"
            >
              {showAdvanced ? <CaretUp size={14} weight="bold" /> : <CaretDown size={14} weight="bold" />}
              Реквизиты писем КТУ и даты проведения (необязательно)
            </button>

            {showAdvanced && (
              <div className="mt-3 rounded-xl bg-[var(--bg-canvas)] border border-[var(--border-hairline)] p-4 space-y-4 text-xs">
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block text-[11px] text-[var(--ink-muted)] mb-1">
                      Название периода (если нужно уточнить)
                    </label>
                    <input
                      type="text"
                      value={periodLabel}
                      onChange={(e) => setPeriodLabel(e.target.value)}
                      placeholder="Например: II квартал 2026"
                      className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] text-[var(--ink-muted)] mb-1">
                      Дата утверждения заданий
                    </label>
                    <input
                      type="date"
                      value={approvalDate}
                      onChange={(e) => setApprovalDate(e.target.value)}
                      className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-2.5 py-1.5"
                    />
                  </div>
                </div>

                {!planFile && (
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                    <div>
                      <label className="block text-[11px] text-[var(--ink-muted)] mb-1">
                        Начало периода проведения (Пн–Пт)
                      </label>
                      <input
                        type="date"
                        value={startDate}
                        onChange={(e) => setStartDate(e.target.value)}
                        className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-2.5 py-1.5"
                      />
                    </div>
                    <div>
                      <label className="block text-[11px] text-[var(--ink-muted)] mb-1">
                        Окончание периода проведения
                      </label>
                      <input
                        type="date"
                        value={endDate}
                        onChange={(e) => setEndDate(e.target.value)}
                        className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-2.5 py-1.5"
                      />
                    </div>
                  </div>
                )}

                <div className="space-y-2">
                  <div className="flex items-center justify-between">
                    <span className="text-[11px] font-medium text-[var(--ink-muted)]">
                      Входящие письма КТУ (указываются в п. 7 Задания)
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        setLetters((prev) => [...prev, { month: "", date: "", number: "" }])
                      }
                      className="text-[var(--accent)] hover:underline inline-flex items-center gap-1 cursor-pointer"
                    >
                      <Plus size={12} weight="bold" /> Добавить
                    </button>
                  </div>
                  {letters.map((l, idx) => (
                    <div key={idx} className="grid grid-cols-12 gap-2">
                      <input
                        type="text"
                        value={l.month}
                        onChange={(e) =>
                          setLetters((prev) =>
                            prev.map((item, i) => (i === idx ? { ...item, month: e.target.value } : item)),
                          )
                        }
                        placeholder="Месяц (Июнь 2026)"
                        className="col-span-4 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-2.5 py-1.5"
                      />
                      <input
                        type="text"
                        value={l.date}
                        onChange={(e) =>
                          setLetters((prev) =>
                            prev.map((item, i) => (i === idx ? { ...item, date: e.target.value } : item)),
                          )
                        }
                        placeholder="Дата (14.07.2026)"
                        className="col-span-3 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-2.5 py-1.5"
                      />
                      <input
                        type="text"
                        value={l.number}
                        onChange={(e) =>
                          setLetters((prev) =>
                            prev.map((item, i) => (i === idx ? { ...item, number: e.target.value } : item)),
                          )
                        }
                        placeholder="Номер (83-83/1-464)"
                        className="col-span-4 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-2.5 py-1.5"
                      />
                      <button
                        type="button"
                        aria-label="Удалить строку письма"
                        onClick={() => setLetters((prev) => prev.filter((_, i) => i !== idx))}
                        className="col-span-1 flex items-center justify-center rounded-lg border border-[var(--border-hairline)] text-[var(--ink-muted)] hover:text-red-600 cursor-pointer"
                      >
                        <Trash size={13} />
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>

          {/* Главная кнопка действия */}
          <div className="space-y-1.5">
            <button
              type="submit"
              disabled={!canSubmit}
              className="w-full rounded-xl bg-[var(--accent)] hover:bg-[var(--accent-hover)] text-white py-3 text-sm font-semibold transition-colors disabled:opacity-45 cursor-pointer disabled:cursor-not-allowed"
            >
              {submitting ? "Выполняется расчёт и формирование документов..." : "Проверить и сформировать документы"}
            </button>
            {missingRequired.length > 0 && (
              <div className="text-center text-[11px] text-[var(--ink-muted)]">
                Для запуска добавьте: {missingRequired.join(", ")}
              </div>
            )}
          </div>
        </form>

        {/* Скромная строка с тестовыми данными (не мешает работе в «голой» системе) */}
        <div className="flex flex-wrap items-center justify-between gap-3 px-1 text-xs text-[var(--ink-muted)]">
          <span>Нет файлов под рукой? Можно загрузить пример из кейса:</span>
          <div className="flex items-center gap-3">
            <button
              type="button"
              disabled={demoBusy}
              onClick={() => handleRunDemo("q2")}
              className="font-semibold text-[var(--accent)] hover:underline disabled:opacity-50 cursor-pointer"
            >
              II квартал (Апрель–Июнь)
            </button>
            <span>·</span>
            <button
              type="button"
              disabled={demoBusy}
              onClick={() => handleRunDemo("q3")}
              className="font-semibold text-[var(--accent)] hover:underline disabled:opacity-50 cursor-pointer"
            >
              III квартал (Июль–Сентябрь)
            </button>
          </div>
        </div>
      </div>
    );
  }

  // ==================== РЕЖИМ 2: РЕЗУЛЬТАТЫ ПРОВЕРКИ И ОТЧЁТЫ ====================
  return (
    <div className="max-w-[1360px] mx-auto px-4 sm:px-6 py-6 space-y-5">
      {/* Верхняя полоса: текущая проверка, переключение и загрузка новой */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div className="space-y-1">
          <div className="flex items-center gap-3 flex-wrap">
            <h1 className="text-xl font-bold tracking-tight text-[var(--ink-primary)]">
              Результаты проверки: {activeRun.period_label}
            </h1>
            {runs.length > 1 && (
              <select
                aria-label="Переключить проверку"
                value={activeRun.id}
                onChange={(e) => onSelectRun(Number(e.target.value))}
                className="rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-2.5 py-1 text-xs font-medium"
              >
                {runs.map((r) => (
                  <option key={r.id} value={r.id}>
                    #{r.id} · {r.period_label}
                  </option>
                ))}
              </select>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs text-[var(--ink-muted)] tabular-nums">
            <span>
              Проверено: <strong className="text-[var(--ink-primary)]">{activeRun.cases_total}</strong>
            </span>
            <span>
              С нарушениями:{" "}
              <strong className="text-red-600 dark:text-red-400">
                {activeRun.cases_with_violations}
              </strong>
            </span>
            <span>
              Без нарушений:{" "}
              <strong className="text-emerald-700 dark:text-emerald-400">
                {activeRun.cases_total - activeRun.cases_with_violations}
              </strong>
            </span>
            {registry && (
              <span className="inline-flex items-center gap-2 text-[var(--ink-muted)]">
                <span>· Реестр: {registry.summary.routes_total} маршр. НР</span>
                <a
                  href={OFFICIAL_REGISTRY_FILE_URL}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="inline-flex items-center gap-0.5 text-[var(--accent)] hover:underline font-medium"
                >
                  скачать с сайта
                  <ArrowSquareOut size={11} weight="bold" />
                </a>
                <span>/</span>
                <label className="hover:text-[var(--accent)] hover:underline cursor-pointer">
                  <span>{updatingRegistry ? "загрузка..." : "загрузить .xlsx"}</span>
                  <input
                    type="file"
                    accept=".xlsx"
                    className="hidden"
                    onChange={(e) => handleQuickRegistryUpload(e.target.files?.[0] || null)}
                  />
                </label>
              </span>
            )}
          </div>
        </div>

        <button
          type="button"
          onClick={() => setShowUploadForm(true)}
          className="inline-flex items-center gap-1.5 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] hover:bg-[var(--bg-subtle)] px-3.5 py-2 text-xs font-semibold text-[var(--ink-primary)] shrink-0 cursor-pointer"
        >
          <Plus size={15} weight="bold" />
          Загрузить новую проверку
        </button>
      </div>

      {formNotice && (
        <div className="rounded-lg border border-emerald-200 dark:border-emerald-900 bg-emerald-50 dark:bg-emerald-950/50 px-4 py-2.5 text-xs font-medium text-emerald-800 dark:text-emerald-200 flex items-center gap-2">
          <CheckCircle size={15} weight="bold" />
          <span>{formNotice}</span>
        </div>
      )}

      {formError && (
        <div className="rounded-lg border border-red-200 dark:border-red-900 bg-red-50 dark:bg-red-950/50 px-4 py-2.5 text-xs text-red-700 dark:text-red-300">
          {formError}
        </div>
      )}

      {/* Главная панель скачивания готовых отчётов */}
      <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div className="text-xs text-[var(--ink-secondary)]">
          <div className="text-sm font-semibold text-[var(--ink-primary)]">
            Готовые документы по проверке
          </div>
          Задания, выдержки КТУ в Excel, проекты предостережений, сводные данные и обновлённый Журнал
        </div>
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <a
            href={api.urls.runJournal(activeRun.id, exportCaseIds)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-[var(--border-hairline)] hover:bg-[var(--bg-subtle)] px-3 py-2 text-xs font-medium text-[var(--ink-primary)]"
          >
            <FileXls size={15} weight="bold" className="text-emerald-600" />
            Журнал (.xlsx)
          </a>
          <a
            href={api.urls.runSummary(activeRun.id, exportCaseIds)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-[var(--border-hairline)] hover:bg-[var(--bg-subtle)] px-3 py-2 text-xs font-medium text-[var(--ink-primary)]"
          >
            <FileDoc size={15} weight="bold" className="text-blue-600" />
            Сводные данные (.docx)
          </a>
          <a
            href={api.urls.runExportZip(activeRun.id, exportCaseIds)}
            className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--accent)] hover:bg-[var(--accent-hover)] text-white px-4 py-2 text-xs font-semibold"
          >
            <FileArchive size={15} weight="bold" />
            Скачать весь пакет (.zip)
          </a>
        </div>
      </div>

      {/* Предупреждение о несоответствиях с Реестром (только если они реально есть!) */}
      {activeRun.unmatched_rows.length > 0 && (
        <div className="rounded-xl border border-amber-200 dark:border-amber-900 bg-amber-50/70 dark:bg-amber-950/30 p-3.5 text-xs text-amber-900 dark:text-amber-200 space-y-2">
          <div className="flex items-center justify-between gap-2">
            <div className="flex items-center gap-2 font-semibold">
              <WarningCircle size={16} weight="bold" />
              <span>
                Найдены расхождения КТУ с Реестром ({activeRun.unmatched_rows.length}) – проверьте актуальность перевозчика
              </span>
            </div>
            <button
              type="button"
              onClick={() => setShowUnmatched((v) => !v)}
              className="underline font-medium cursor-pointer shrink-0"
            >
              {showUnmatched ? "Скрыть" : "Показать"}
            </button>
          </div>
          {showUnmatched && (
            <div className="pt-1 space-y-1 border-t border-amber-200/70 dark:border-amber-900">
              {activeRun.unmatched_rows.map((u, idx) => (
                <div key={idx}>
                  <strong>№ {u.route_number_norm}</strong> – в КТУ «{u.ktu_carrier_raw}» ({u.note || u.method})
                </div>
              ))}
            </div>
          )}
        </div>
      )}

      {/* Простой поиск и фильтр */}
      <div className="flex flex-wrap items-center gap-3">
        <div className="relative flex-1 min-w-[240px]">
          <MagnifyingGlass
            size={15}
            className="absolute left-3 top-1/2 -translate-y-1/2 text-[var(--ink-muted)]"
          />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Найти перевозчика по названию, ИНН или номеру маршрута..."
            className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] pl-9 pr-3 py-2 text-sm text-[var(--ink-primary)] placeholder:text-[var(--ink-muted)]"
          />
        </div>

        <label className="inline-flex items-center gap-2 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-3 py-2 text-xs font-medium text-[var(--ink-secondary)] cursor-pointer select-none">
          <input
            type="checkbox"
            checked={onlyViolations}
            onChange={(e) => setOnlyViolations(e.target.checked)}
          />
          Только с нарушениями
        </label>

        {planCaseIds && planCaseIds.length > 0 && (
          <label className="inline-flex items-center gap-2 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-3 py-2 text-xs font-medium text-[var(--accent)] cursor-pointer select-none">
            <input
              type="checkbox"
              checked={onlyPlan}
              onChange={(e) => setOnlyPlan(e.target.checked)}
            />
            Только по Приложению № 1 ({planCaseIds.length})
          </label>
        )}
      </div>

      {/* Чистая таблица перевозчиков с прямым скачиванием документов */}
      <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-sm border-collapse">
            <thead>
              <tr className="border-b border-[var(--border-hairline)] bg-[var(--bg-subtle)] text-xs font-semibold text-[var(--ink-muted)] text-left">
                <th className="px-4 py-3">Задание</th>
                <th className="px-4 py-3">Перевозчик</th>
                <th className="px-4 py-3">Маршруты</th>
                <th className="px-4 py-3">Результат проверки</th>
                <th className="px-4 py-3 text-right">Документы и проверка</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[var(--border-hairline)]">
              {casesLoading ? (
                <tr>
                  <td colSpan={5} className="px-4 py-10 text-center text-sm text-[var(--ink-muted)]">
                    Загрузка списка перевозчиков...
                  </td>
                </tr>
              ) : displayedCases.length === 0 ? (
                <tr>
                  <td colSpan={5} className="px-4 py-10 text-center text-sm text-[var(--ink-muted)]">
                    Перевозчики по заданному запросу не найдены.
                  </td>
                </tr>
              ) : (
                displayedCases.map((item) => (
                  <tr
                    key={item.id}
                    onClick={() => onOpenCase(item.id)}
                    className="hover:bg-[var(--bg-subtle)] transition-colors cursor-pointer"
                  >
                    <td className="px-4 py-3 whitespace-nowrap tabular-nums">
                      <div className="font-semibold text-[var(--ink-primary)]">
                        {item.task_number || `№ ${item.id}`}
                      </div>
                      <div className="text-[11px] text-[var(--ink-muted)]">
                        {fmtDateRu(item.inspection_date)}
                      </div>
                    </td>

                    <td className="px-4 py-3 max-w-[280px]">
                      <div className="font-medium text-[var(--ink-primary)] truncate">
                        {item.carrier.name}
                      </div>
                      <div className="text-xs text-[var(--ink-muted)] tabular-nums">
                        ИНН {item.carrier.inn}
                      </div>
                    </td>

                    <td className="px-4 py-3 max-w-[200px]">
                      <div className="text-xs text-[var(--ink-secondary)] tabular-nums truncate">
                        {item.route_numbers?.length
                          ? item.route_numbers.map((r) => `№ ${r}`).join(", ")
                          : `${item.routes_count} маршр.`}
                      </div>
                      {item.borderline_routes.length > 0 && (
                        <div className="text-[11px] text-amber-700 dark:text-amber-400 mt-0.5 font-medium">
                          Рядом с 10%: № {item.borderline_routes.join(", ")}
                        </div>
                      )}
                    </td>

                    <td className="px-4 py-3">
                      {!item.has_violations ? (
                        <span className="inline-flex items-center px-2.5 py-0.5 rounded-md text-xs font-medium border bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-900">
                          Нарушений нет
                        </span>
                      ) : (
                        <div className="flex flex-wrap gap-1.5">
                          {item.violation_b_count > 0 && (
                            <span className="inline-flex items-center px-2 py-0.5 rounded-md text-xs font-medium border bg-red-50 text-red-700 border-red-200 dark:bg-red-950/60 dark:text-red-300 dark:border-red-900 tabular-nums">
                              Срывы &gt;10%: {item.violation_b_count}
                            </span>
                          )}
                          {item.violation_v_count > 0 && (
                            <span className="inline-flex items-center px-2 py-0.5 rounded-md text-xs font-medium border bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-900 tabular-nums">
                              ГЛОНАСС: {item.violation_v_count}
                            </span>
                          )}
                        </div>
                      )}
                      {item.hitl_status === "confirmed" && (
                        <div className="mt-1 text-[11px] text-emerald-700 dark:text-emerald-400 font-medium">
                          Проверено инспектором
                        </div>
                      )}
                    </td>

                    <td
                      className="px-4 py-3 whitespace-nowrap text-right"
                      onClick={(e) => e.stopPropagation()}
                    >
                      <div className="inline-flex items-center gap-1.5">
                        <a
                          href={api.urls.caseDownload(item.id, "task_docx")}
                          title="Скачать Задание (.docx)"
                          className="rounded-md border border-[var(--border-hairline)] hover:bg-[var(--bg-canvas)] px-2 py-1 text-xs font-medium text-[var(--ink-secondary)]"
                        >
                          Задание
                        </a>
                        <a
                          href={api.urls.caseDownload(item.id, "act_excerpt_xlsx")}
                          title="Скачать Выдержку КТУ для Акта (.xlsx)"
                          className="rounded-md border border-[var(--border-hairline)] hover:bg-[var(--bg-canvas)] px-2 py-1 text-xs font-medium text-[var(--ink-secondary)]"
                        >
                          Выдержка
                        </a>
                        {item.has_violations && (
                          <a
                            href={api.urls.caseDownload(item.id, "warning_docx")}
                            title="Скачать проект Предостережения (.docx)"
                            className="rounded-md border border-[var(--border-hairline)] hover:bg-[var(--bg-canvas)] px-2 py-1 text-xs font-medium text-amber-800 dark:text-amber-300"
                          >
                            Предост.
                          </a>
                        )}
                        <button
                          type="button"
                          onClick={() => onOpenCase(item.id)}
                          className="inline-flex items-center gap-1 rounded-md bg-[var(--accent)] hover:bg-[var(--accent-hover)] text-white px-2.5 py-1 text-xs font-semibold cursor-pointer"
                        >
                          Открыть
                          <ArrowRight size={13} weight="bold" />
                        </button>
                      </div>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
