import { useEffect, useState } from "react";
import {
  ArrowLeft,
  CaretDown,
  CaretUp,
  Check,
  CheckCircle,
  Copy,
  FileDoc,
  FilePdf,
  FileText,
  FileXls,
  FloppyDisk,
  WarningCircle,
} from "@phosphor-icons/react";
import { api } from "../api";
import type { CarrierCaseDetail, HitlStatus, RouteAssessment } from "../types";
import { fmtPct } from "./StatusBadges";

interface CaseDetailViewProps {
  caseId: number;
  onBack: () => void;
  onCaseUpdated?: () => void;
}

type PreviewDocType = "task_pdf" | "act_excerpt_pdf" | "warning_pdf";

interface RouteDraft {
  excused_trips_hitl: number;
  excused_reason: string;
  glonass_missing_days: string;
  confirm_match: boolean;
}

export function CaseDetailView({ caseId, onBack, onCaseUpdated }: CaseDetailViewProps) {
  const [data, setData] = useState<CarrierCaseDetail | null>(null);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [toast, setToast] = useState<string | null>(null);

  // Реквизиты документа
  const [showRequisites, setShowRequisites] = useState(false);
  const [taskNumber, setTaskNumber] = useState("");
  const [approvalDate, setApprovalDate] = useState("");
  const [inspectionDate, setInspectionDate] = useState("");
  const [actDate, setActDate] = useState("");
  const [actNumber, setActNumber] = useState("");
  const [warningDate, setWarningDate] = useState("");
  const [warningNumber, setWarningNumber] = useState("");
  const [hitlNote, setHitlNote] = useState("");
  const [routeDrafts, setRouteDrafts] = useState<Record<number, RouteDraft>>({});
  const [expandedTraceId, setExpandedTraceId] = useState<number | null>(null);

  // Правая панель: копипаста для ЕРКНМ и живое превью PDF
  const [rightTab, setRightTab] = useState<"erknm" | "preview">("erknm");
  const [previewDoc, setPreviewDoc] = useState<PreviewDocType>("task_pdf");
  const [previewVersion, setPreviewVersion] = useState(1);
  const [copiedKey, setCopiedKey] = useState<"excerpt" | "warning" | null>(null);

  const hydrate = (detail: CarrierCaseDetail) => {
    setData(detail);
    setTaskNumber(detail.task_number || "");
    setApprovalDate(detail.approval_date || "");
    setInspectionDate(detail.inspection_date || "");
    setActDate(detail.act_date || "");
    setActNumber(detail.act_number || "");
    setWarningDate(detail.warning_date || "");
    setWarningNumber(detail.warning_number || "");
    setHitlNote(detail.hitl_note || "");

    const drafts: Record<number, RouteDraft> = {};
    for (const r of detail.routes) {
      drafts[r.id] = {
        excused_trips_hitl: r.excused_trips_hitl,
        excused_reason: r.excused_reason || "",
        glonass_missing_days: r.glonass_missing_days || "",
        confirm_match: false,
      };
    }
    setRouteDrafts(drafts);
  };

  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    setError(null);
    api
      .getCase(caseId)
      .then((res) => {
        if (!cancelled) hydrate(res);
      })
      .catch((err) => {
        if (!cancelled) setError(err instanceof Error ? err.message : "Ошибка загрузки карточки");
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [caseId]);

  const showToast = (msg: string) => {
    setToast(msg);
    setTimeout(() => setToast(null), 3200);
  };

  const handleSave = async (nextStatus?: HitlStatus) => {
    if (!data) return;
    setSaving(true);
    setError(null);
    try {
      const routeUpdates = data.routes.map((r) => {
        const d = routeDrafts[r.id];
        return {
          assessment_id: r.id,
          excused_trips_hitl: d ? d.excused_trips_hitl : r.excused_trips_hitl,
          excused_reason: d ? d.excused_reason || null : r.excused_reason,
          glonass_missing_days: d ? d.glonass_missing_days : r.glonass_missing_days || "",
          confirm_match: d?.confirm_match || undefined,
        };
      });

      const updated = await api.updateCaseHitl(data.id, {
        hitl_status: nextStatus || data.hitl_status,
        hitl_note: hitlNote || null,
        task_number: taskNumber || null,
        approval_date: approvalDate || null,
        inspection_date: inspectionDate || null,
        act_date: actDate || null,
        act_number: actNumber || null,
        warning_date: warningDate || null,
        warning_number: warningNumber || null,
        route_updates: routeUpdates,
      });
      hydrate(updated);
      setPreviewVersion((v) => v + 1);
      onCaseUpdated?.();
      showToast(
        nextStatus === "confirmed"
          ? "Проверка подтверждена, все документы обновлены"
          : "Правки сохранены и пересчитаны",
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : "Не удалось сохранить изменения");
    } finally {
      setSaving(false);
    }
  };

  const handleCopy = async (text: string, key: "excerpt" | "warning") => {
    try {
      await navigator.clipboard.writeText(text);
      setCopiedKey(key);
      setTimeout(() => setCopiedKey(null), 2000);
    } catch {
      showToast("Не удалось скопировать текст");
    }
  };

  if (loading) {
    return <div className="p-8 text-sm text-[var(--ink-muted)]">Загрузка карточки перевозчика...</div>;
  }
  if (!data) {
    return (
      <div className="p-8 space-y-3">
        <button
          type="button"
          onClick={onBack}
          className="inline-flex items-center gap-1.5 text-sm text-[var(--accent)] hover:underline cursor-pointer"
        >
          <ArrowLeft size={16} /> Назад к списку
        </button>
        <div className="text-sm text-red-600">{error || "Карточка не найдена"}</div>
      </div>
    );
  }

  const m1 = data.month_labels[0]?.split(" ")[0] || "Мес. 1";
  const m2 = data.month_labels[1]?.split(" ")[0] || "Мес. 2";
  const m3 = data.month_labels[2]?.split(" ")[0] || "Мес. 3";

  const updateRouteDraft = (id: number, patch: Partial<RouteDraft>) => {
    setRouteDrafts((prev) => ({
      ...prev,
      [id]: { ...prev[id], ...patch },
    }));
  };

  return (
    <div className="max-w-[1440px] mx-auto px-4 sm:px-6 py-5 space-y-4">
      {/* Шапка карточки */}
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-3">
        <div className="flex items-start gap-3">
          <button
            type="button"
            onClick={onBack}
            className="mt-0.5 p-2 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] hover:bg-[var(--bg-subtle)] text-[var(--ink-primary)] cursor-pointer"
            aria-label="Вернуться к списку перевозчиков"
          >
            <ArrowLeft size={16} weight="bold" />
          </button>
          <div>
            <div className="flex items-center gap-2.5 flex-wrap">
              <h1 className="text-lg font-bold text-[var(--ink-primary)]">
                {data.carrier.full_name || data.carrier.name}
              </h1>
              {data.hitl_status === "confirmed" && (
                <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-xs font-medium bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-900">
                  <Check size={12} weight="bold" />
                  Проверено
                </span>
              )}
            </div>
            <div className="mt-0.5 text-xs text-[var(--ink-muted)] tabular-nums flex flex-wrap gap-x-3 gap-y-0.5">
              <span>ИНН {data.carrier.inn}</span>
              {data.carrier.ogrn && <span>ОГРН(ИП) {data.carrier.ogrn}</span>}
              <span>Задание № {data.task_number || "б/н"}</span>
              <span>Период: {data.period_label}</span>
            </div>
          </div>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            disabled={saving}
            onClick={() => handleSave("overridden")}
            className="inline-flex items-center gap-1.5 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] hover:bg-[var(--bg-subtle)] px-3.5 py-2 text-xs font-semibold text-[var(--ink-primary)] disabled:opacity-50 cursor-pointer"
          >
            <FloppyDisk size={15} weight="bold" />
            Сохранить правки
          </button>
          <button
            type="button"
            disabled={saving}
            onClick={() => handleSave("confirmed")}
            className="inline-flex items-center gap-1.5 rounded-lg bg-[var(--accent)] hover:bg-[var(--accent-hover)] text-white px-4 py-2 text-xs font-semibold disabled:opacity-50 cursor-pointer"
          >
            <CheckCircle size={15} weight="bold" />
            Подтвердить проверку
          </button>
        </div>
      </div>

      {toast && (
        <div className="rounded-lg border border-emerald-200 dark:border-emerald-900 bg-emerald-50 dark:bg-emerald-950/50 px-4 py-2.5 text-xs font-medium text-emerald-800 dark:text-emerald-200 flex items-center gap-2">
          <Check size={15} weight="bold" />
          {toast}
        </div>
      )}

      {error && (
        <div className="rounded-lg border border-red-200 dark:border-red-900 bg-red-50 dark:bg-red-950/50 px-4 py-2.5 text-xs text-red-700 dark:text-red-300">
          {error}
        </div>
      )}

      <div className="grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
        {/* ЛЕВАЯ ЧАСТЬ: проверка расчётов по маршрутам */}
        <div className="xl:col-span-7 space-y-4">
          <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] overflow-hidden">
            <div className="px-4 py-3 border-b border-[var(--border-hairline)] flex items-center justify-between">
              <h2 className="text-sm font-semibold text-[var(--ink-primary)]">
                Расчёт по маршрутам (нерегулируемые тарифы)
              </h2>
              <span className="text-xs text-[var(--ink-muted)] tabular-nums">
                Маршрутов: {data.routes.length}
              </span>
            </div>

            <div className="divide-y divide-[var(--border-hairline)]">
              {data.routes.map((r: RouteAssessment) => {
                const draft = routeDrafts[r.id] || {
                  excused_trips_hitl: r.excused_trips_hitl,
                  excused_reason: r.excused_reason || "",
                  glonass_missing_days: r.glonass_missing_days || "",
                  confirm_match: false,
                };
                const traceOpen = expandedTraceId === r.id;

                return (
                  <div key={r.id} className="p-4 space-y-3">
                    <div className="flex flex-wrap items-start justify-between gap-2">
                      <div>
                        <div className="flex items-center gap-2 flex-wrap">
                          <span className="text-sm font-bold tabular-nums">№ {r.route_number}</span>
                          <span className="text-xs text-[var(--ink-secondary)]">
                            {r.route_name || ""}
                          </span>
                          {r.is_borderline && (
                            <span className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-medium bg-yellow-50 text-yellow-800 border border-yellow-200 dark:bg-yellow-950/60 dark:text-yellow-300 dark:border-yellow-900">
                              <WarningCircle size={12} weight="bold" />
                              Рядом с порогом 10%
                            </span>
                          )}
                        </div>
                      </div>

                      <div className="flex items-center gap-1.5">
                        {r.violation_b && (
                          <span className="px-2 py-0.5 rounded-md text-xs font-semibold bg-red-50 text-red-700 border border-red-200 dark:bg-red-950/60 dark:text-red-300 dark:border-red-900">
                            Срывы {fmtPct(r.q_fail_pct)}
                          </span>
                        )}
                        {r.violation_v && (
                          <span className="px-2 py-0.5 rounded-md text-xs font-semibold bg-amber-50 text-amber-800 border border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-900">
                            Нет ГЛОНАСС ({r.glonass_missing_days_count} дн.)
                          </span>
                        )}
                        {!r.violation_b && !r.violation_v && (
                          <span className="px-2 py-0.5 rounded-md text-xs font-medium bg-emerald-50 text-emerald-700 border border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-900">
                            Норма ({fmtPct(r.q_fail_pct)})
                          </span>
                        )}
                      </div>
                    </div>

                    {/* Помесячные цифры: невыполнено / предусмотрено */}
                    <div className="grid grid-cols-2 sm:grid-cols-5 gap-2 text-xs tabular-nums">
                      <div className="rounded-lg bg-[var(--bg-subtle)] px-2.5 py-1.5">
                        <div className="text-[11px] text-[var(--ink-muted)]">{m1}</div>
                        <div className="font-semibold">
                          {r.unfulfilled_m1} / {r.planned_m1}
                        </div>
                      </div>
                      <div className="rounded-lg bg-[var(--bg-subtle)] px-2.5 py-1.5">
                        <div className="text-[11px] text-[var(--ink-muted)]">{m2}</div>
                        <div className="font-semibold">
                          {r.unfulfilled_m2} / {r.planned_m2}
                        </div>
                      </div>
                      <div className="rounded-lg bg-[var(--bg-subtle)] px-2.5 py-1.5">
                        <div className="text-[11px] text-[var(--ink-muted)]">{m3}</div>
                        <div className="font-semibold">
                          {r.unfulfilled_m3} / {r.planned_m3}
                        </div>
                      </div>
                      <div className="rounded-lg bg-[var(--bg-subtle)] px-2.5 py-1.5">
                        <div className="text-[11px] text-[var(--ink-muted)]">Итого</div>
                        <div className="font-semibold">
                          {r.unfulfilled_effective} / {r.planned_total}
                        </div>
                      </div>
                      <div className="rounded-lg bg-[var(--bg-subtle)] px-2.5 py-1.5">
                        <div className="text-[11px] text-[var(--ink-muted)]">Срывы, %</div>
                        <div
                          className={`font-bold ${
                            r.violation_b
                              ? "text-red-600 dark:text-red-400"
                              : r.is_borderline
                                ? "text-amber-600 dark:text-amber-400"
                                : "text-emerald-700 dark:text-emerald-400"
                          }`}
                        >
                          {fmtPct(r.q_fail_pct)}
                        </div>
                      </div>
                    </div>

                    {/* Учёт уважительных причин (ДТП / ЧС / погода) и правка ГЛОНАСС */}
                    <div className="grid grid-cols-1 sm:grid-cols-12 gap-2.5 pt-1">
                      <div className="sm:col-span-3">
                        <label className="block text-[11px] text-[var(--ink-muted)] mb-1">
                          Исключить рейсы (ЧС/ДТП)
                        </label>
                        <input
                          type="number"
                          min={0}
                          value={draft.excused_trips_hitl}
                          onChange={(e) =>
                            updateRouteDraft(r.id, {
                              excused_trips_hitl: Math.max(0, Number(e.target.value) || 0),
                            })
                          }
                          className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5 text-xs tabular-nums"
                        />
                      </div>
                      <div className="sm:col-span-5">
                        <label className="block text-[11px] text-[var(--ink-muted)] mb-1">
                          Причина исключения
                        </label>
                        <input
                          type="text"
                          value={draft.excused_reason}
                          onChange={(e) =>
                            updateRouteDraft(r.id, { excused_reason: e.target.value })
                          }
                          placeholder="Погода, ДТП, техсбой КТУ..."
                          className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5 text-xs"
                        />
                      </div>
                      <div className="sm:col-span-4">
                        <label className="block text-[11px] text-[var(--ink-muted)] mb-1">
                          Дни без ГЛОНАСС
                        </label>
                        <input
                          type="text"
                          value={draft.glonass_missing_days}
                          onChange={(e) =>
                            updateRouteDraft(r.id, { glonass_missing_days: e.target.value })
                          }
                          placeholder="Нет нарушений"
                          className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5 text-xs tabular-nums"
                        />
                      </div>
                    </div>

                    <button
                      type="button"
                      onClick={() => setExpandedTraceId(traceOpen ? null : r.id)}
                      className="text-xs font-medium text-[var(--accent)] hover:underline cursor-pointer"
                    >
                      {traceOpen ? "Скрыть исходные строки КТУ" : "Показать исходные строки из файлов КТУ"}
                    </button>

                    {traceOpen && (
                      <div className="rounded-lg bg-[var(--bg-subtle)] p-3 text-xs space-y-1.5 tabular-nums">
                        {r.source_trace.ktu_rows?.map((kr, idx) => (
                          <div
                            key={idx}
                            className="flex flex-wrap items-center justify-between gap-2 border-b last:border-b-0 border-[var(--border-hairline)] pb-1.5 last:pb-0"
                          >
                            <span className="font-medium">
                              {kr.month} · {kr.file} (строка {kr.row})
                            </span>
                            <span className="text-[var(--ink-secondary)]">
                              План: {kr.planned}, невып.: {kr.unfulfilled}, ГЛОНАСС: {kr.glonass_missing_days || "ок"}
                            </span>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          </div>

          {/* Сворачиваемые реквизиты задания / акта / предостережения */}
          <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-4">
            <button
              type="button"
              onClick={() => setShowRequisites((v) => !v)}
              className="w-full flex items-center justify-between text-sm font-semibold text-[var(--ink-primary)] cursor-pointer"
            >
              <span>Реквизиты задания, акта и комментарий</span>
              {showRequisites ? <CaretUp size={16} weight="bold" /> : <CaretDown size={16} weight="bold" />}
            </button>

            {showRequisites && (
              <div className="mt-4 space-y-3 text-xs">
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                  <div>
                    <label className="block text-[11px] text-[var(--ink-muted)] mb-1">Номер задания</label>
                    <input
                      type="text"
                      value={taskNumber}
                      onChange={(e) => setTaskNumber(e.target.value)}
                      className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] text-[var(--ink-muted)] mb-1">Дата утверждения</label>
                    <input
                      type="date"
                      value={approvalDate}
                      onChange={(e) => setApprovalDate(e.target.value)}
                      className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] text-[var(--ink-muted)] mb-1">Дата наблюдения</label>
                    <input
                      type="date"
                      value={inspectionDate}
                      onChange={(e) => setInspectionDate(e.target.value)}
                      className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] text-[var(--ink-muted)] mb-1">Номер акта ЕРКНМ</label>
                    <input
                      type="text"
                      value={actNumber}
                      onChange={(e) => setActNumber(e.target.value)}
                      className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] text-[var(--ink-muted)] mb-1">Дата акта</label>
                    <input
                      type="date"
                      value={actDate}
                      onChange={(e) => setActDate(e.target.value)}
                      className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] text-[var(--ink-muted)] mb-1">№ предостережения</label>
                    <input
                      type="text"
                      value={warningNumber}
                      onChange={(e) => setWarningNumber(e.target.value)}
                      className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5"
                    />
                  </div>
                </div>
                <div>
                  <label className="block text-[11px] text-[var(--ink-muted)] mb-1">Комментарий инспектора</label>
                  <textarea
                    rows={2}
                    value={hitlNote}
                    onChange={(e) => setHitlNote(e.target.value)}
                    placeholder="Заметка по проверке..."
                    className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-3 py-2"
                  />
                </div>
              </div>
            )}
          </div>
        </div>

        {/* ПРАВАЯ ЧАСТЬ: скачивание документов, тексты для ЕРКНМ и предпросмотр PDF */}
        <div className="xl:col-span-5 space-y-4 xl:sticky xl:top-20">
          <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-4 space-y-3">
            <h2 className="text-sm font-semibold text-[var(--ink-primary)]">
              Скачать документы по перевозчику
            </h2>
            <div className="grid grid-cols-2 gap-2">
              <a
                href={api.urls.caseDownload(data.id, "task_docx")}
                className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-[var(--border-hairline)] hover:bg-[var(--bg-subtle)] px-3 py-2 text-xs font-medium"
              >
                <FileDoc size={15} weight="bold" className="text-blue-600" />
                Задание (.docx)
              </a>
              <a
                href={api.urls.caseDownload(data.id, "act_excerpt_xlsx")}
                className="inline-flex items-center justify-center gap-1.5 rounded-lg border border-[var(--border-hairline)] hover:bg-[var(--bg-subtle)] px-3 py-2 text-xs font-medium"
              >
                <FileXls size={15} weight="bold" className="text-emerald-600" />
                Выдержка КТУ (.xlsx)
              </a>
              {data.has_violations ? (
                <a
                  href={api.urls.caseDownload(data.id, "warning_docx")}
                  className="col-span-2 inline-flex items-center justify-center gap-1.5 rounded-lg border border-amber-200 dark:border-amber-900 bg-amber-50/70 dark:bg-amber-950/40 hover:bg-amber-100/70 px-3 py-2 text-xs font-semibold text-amber-900 dark:text-amber-200"
                >
                  <FileDoc size={15} weight="bold" />
                  Проект Предостережения (.docx)
                </a>
              ) : (
                <div className="col-span-2 rounded-lg bg-[var(--bg-subtle)] px-3 py-2 text-center text-xs text-[var(--ink-muted)]">
                  Нарушений нет — предостережение не формируется
                </div>
              )}
            </div>
          </div>

          <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] overflow-hidden">
            <div className="flex border-b border-[var(--border-hairline)] bg-[var(--bg-subtle)] p-1 gap-1">
              <button
                type="button"
                onClick={() => setRightTab("erknm")}
                className={`flex-1 inline-flex items-center justify-center gap-1.5 py-2 text-xs font-semibold rounded-lg transition-colors cursor-pointer ${
                  rightTab === "erknm"
                    ? "bg-[var(--bg-surface)] text-[var(--ink-primary)] shadow-xs"
                    : "text-[var(--ink-secondary)] hover:text-[var(--ink-primary)]"
                }`}
              >
                <FileText size={14} weight="bold" />
                Тексты для ЕРКНМ
              </button>
              <button
                type="button"
                onClick={() => setRightTab("preview")}
                className={`flex-1 inline-flex items-center justify-center gap-1.5 py-2 text-xs font-semibold rounded-lg transition-colors cursor-pointer ${
                  rightTab === "preview"
                    ? "bg-[var(--bg-surface)] text-[var(--ink-primary)] shadow-xs"
                    : "text-[var(--ink-secondary)] hover:text-[var(--ink-primary)]"
                }`}
              >
                <FilePdf size={14} weight="bold" />
                Предпросмотр PDF
              </button>
            </div>

            {rightTab === "erknm" ? (
              <div className="p-4 space-y-4">
                <div className="space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-xs font-semibold text-[var(--ink-primary)]">
                      Текст для Акта в ЕРКНМ и Журнала
                    </span>
                    <button
                      type="button"
                      onClick={() => handleCopy(data.erknm_excerpt_text, "excerpt")}
                      className="inline-flex items-center gap-1 rounded-md bg-[var(--accent)] hover:bg-[var(--accent-hover)] text-white px-2.5 py-1 text-xs font-medium cursor-pointer"
                    >
                      {copiedKey === "excerpt" ? <Check size={13} weight="bold" /> : <Copy size={13} />}
                      {copiedKey === "excerpt" ? "Скопировано" : "Скопировать"}
                    </button>
                  </div>
                  <pre className="whitespace-pre-wrap font-sans text-xs leading-relaxed rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] p-3 max-h-[210px] overflow-y-auto text-[var(--ink-secondary)]">
                    {data.erknm_excerpt_text}
                  </pre>
                </div>

                {data.has_violations && (
                  <div className="space-y-2">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-xs font-semibold text-[var(--ink-primary)]">
                        Текст Предостережения (для Госуслуг)
                      </span>
                      <button
                        type="button"
                        onClick={() => handleCopy(data.warning_text, "warning")}
                        className="inline-flex items-center gap-1 rounded-md border border-[var(--border-hairline)] hover:bg-[var(--bg-subtle)] px-2.5 py-1 text-xs font-medium text-[var(--ink-primary)] cursor-pointer"
                      >
                        {copiedKey === "warning" ? <Check size={13} weight="bold" /> : <Copy size={13} />}
                        {copiedKey === "warning" ? "Скопировано" : "Скопировать"}
                      </button>
                    </div>
                    <pre className="whitespace-pre-wrap font-sans text-xs leading-relaxed rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] p-3 max-h-[260px] overflow-y-auto text-[var(--ink-secondary)]">
                      {data.warning_text}
                    </pre>
                  </div>
                )}
              </div>
            ) : (
              <div className="p-3 space-y-2.5">
                <div className="flex items-center gap-1.5 flex-wrap">
                  {(
                    [
                      { id: "task_pdf", label: "Задание" },
                      { id: "act_excerpt_pdf", label: "Свод к Акту" },
                      ...(data.has_violations
                        ? [{ id: "warning_pdf" as const, label: "Предостережение" }]
                        : []),
                    ] as Array<{ id: PreviewDocType; label: string }>
                  ).map((doc) => (
                    <button
                      key={doc.id}
                      type="button"
                      onClick={() => setPreviewDoc(doc.id)}
                      className={`px-2.5 py-1 rounded-md text-xs font-medium cursor-pointer ${
                        previewDoc === doc.id
                          ? "bg-[var(--accent)] text-white"
                          : "bg-[var(--bg-subtle)] text-[var(--ink-secondary)]"
                      }`}
                    >
                      {doc.label}
                    </button>
                  ))}
                </div>
                <iframe
                  key={`${data.id}-${previewDoc}-${previewVersion}`}
                  title="Предпросмотр документа PDF"
                  src={api.urls.casePreview(data.id, previewDoc, previewVersion)}
                  className="w-full h-[520px] rounded-lg border border-[var(--border-hairline)] bg-white"
                />
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
