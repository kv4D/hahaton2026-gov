import { useEffect, useMemo, useState } from "react";
import {
  Bar,
  CartesianGrid,
  ComposedChart,
  Legend,
  Line,
  ReferenceLine,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";
import {
  ArrowRight,
  ArrowsLeftRight,
  Broadcast,
  CaretDown,
  CaretUp,
  FilePdf,
  MagnifyingGlass,
  WarningCircle,
} from "@phosphor-icons/react";
import { api } from "../api";
import type {
  CarrierAnalyticsItem,
  InspectionRun,
  RunAnalytics,
  RunComparison,
} from "../types";
import { fmtPct } from "./StatusBadges";

interface SummaryViewProps {
  runs: InspectionRun[];
  activeRun: InspectionRun | null;
  onOpenCase: (caseId: number) => void;
  onRunDemoQ3: () => void;
}

const DYNAMICS_LABEL: Record<
  RunComparison["items"][number]["dynamics_status"],
  { label: string; cls: string }
> = {
  resolved: {
    label: "Исправился",
    cls: "bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-900",
  },
  improved: {
    label: "Стало лучше",
    cls: "bg-teal-50 text-teal-700 border-teal-200 dark:bg-teal-950/60 dark:text-teal-300 dark:border-teal-900",
  },
  clean_both: {
    label: "Без нарушений",
    cls: "bg-slate-100 text-slate-600 border-slate-200 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700",
  },
  persistent_violation: {
    label: "Нарушает повторно",
    cls: "bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-900",
  },
  worsened: {
    label: "Стало хуже",
    cls: "bg-red-50 text-red-700 border-red-200 dark:bg-red-950/60 dark:text-red-300 dark:border-red-900",
  },
  new_violation: {
    label: "Новое нарушение",
    cls: "bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-900",
  },
};

export function SummaryView({
  runs,
  activeRun,
  onOpenCase,
  onRunDemoQ3,
}: SummaryViewProps) {
  const [analytics, setAnalytics] = useState<RunAnalytics | null>(null);
  const [loading, setLoading] = useState(false);

  const [carrierSearch, setCarrierSearch] = useState("");
  const [carrierFilter, setCarrierFilter] = useState<"all" | "violations" | "clean">("all");
  const [selectedInn, setSelectedInn] = useState<string | null>(null);
  const [showRegionOverview, setShowRegionOverview] = useState(false);

  const [runA, setRunA] = useState<number | "">("");
  const [runB, setRunB] = useState<number | "">("");
  const [comparison, setComparison] = useState<RunComparison | null>(null);

  useEffect(() => {
    if (!activeRun) {
      setAnalytics(null);
      return;
    }
    let cancelled = false;
    setLoading(true);
    api
      .getRunAnalytics(activeRun.id)
      .then((res) => {
        if (!cancelled) {
          setAnalytics(res);
          const list = res.carriers_breakdown || [];
          setSelectedInn((prev) =>
            prev && list.some((c) => c.inn === prev) ? prev : (list[0]?.inn ?? null),
          );
        }
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [activeRun?.id]);

  useEffect(() => {
    if (runs.length >= 2 && runA === "" && runB === "") {
      const sorted = [...runs].sort((a, b) => a.id - b.id);
      setRunA(sorted[sorted.length - 2].id);
      setRunB(sorted[sorted.length - 1].id);
    }
  }, [runs, runA, runB]);

  useEffect(() => {
    if (runA === "" || runB === "" || runA === runB) {
      setComparison(null);
      return;
    }
    let cancelled = false;
    api
      .compareRuns(Number(runA), Number(runB))
      .then((res) => {
        if (!cancelled) setComparison(res);
      })
      .catch(() => {
        if (!cancelled) setComparison(null);
      });
    return () => {
      cancelled = true;
    };
  }, [runA, runB]);

  const allCarriers: CarrierAnalyticsItem[] = useMemo(
    () => analytics?.carriers_breakdown || [],
    [analytics],
  );

  const filteredCarriers = useMemo(() => {
    const q = carrierSearch.trim().toLowerCase();
    return allCarriers.filter((c) => {
      if (carrierFilter === "violations" && !c.has_violations) return false;
      if (carrierFilter === "clean" && c.has_violations) return false;
      if (!q) return true;
      return (
        c.carrier_name.toLowerCase().includes(q) ||
        c.inn.includes(q) ||
        c.routes.some(
          (r) =>
            r.route_number.toLowerCase().includes(q) ||
            r.route_name.toLowerCase().includes(q),
        )
      );
    });
  }, [allCarriers, carrierSearch, carrierFilter]);

  const selectedCarrier = useMemo(() => {
    if (!selectedInn) return filteredCarriers[0] || allCarriers[0] || null;
    return (
      allCarriers.find((c) => c.inn === selectedInn) ||
      filteredCarriers[0] ||
      allCarriers[0] ||
      null
    );
  }, [allCarriers, filteredCarriers, selectedInn]);

  const selectedAnomalies = useMemo(() => {
    if (!analytics || !selectedCarrier) return [];
    return analytics.anomalies.filter((a) => a.inn === selectedCarrier.inn);
  }, [analytics, selectedCarrier]);

  const selectedWarnings = useMemo(() => {
    if (!analytics || !selectedCarrier) return [];
    return analytics.early_warnings.filter((w) => w.inn === selectedCarrier.inn);
  }, [analytics, selectedCarrier]);

  const selectedComparisonRow = useMemo(() => {
    if (!comparison || !selectedCarrier) return null;
    return comparison.items.find((item) => item.inn === selectedCarrier.inn) || null;
  }, [comparison, selectedCarrier]);

  if (!activeRun) {
    return (
      <div className="max-w-2xl mx-auto px-6 py-16 text-center text-sm text-[var(--ink-muted)]">
        Сначала загрузите файлы проверки на вкладке «Проверка», чтобы посмотреть аналитику по перевозчикам.
      </div>
    );
  }

  const monthLabels = activeRun.month_labels || [];
  const m1Label = monthLabels[0]?.split(" ")[0] || "М1";
  const m2Label = monthLabels[1]?.split(" ")[0] || "М2";
  const m3Label = monthLabels[2]?.split(" ")[0] || "М3";

  return (
    <div className="max-w-[1320px] mx-auto px-4 sm:px-6 py-6 space-y-5">
      {/* Заголовок вкладки */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div>
          <h1 className="text-xl font-bold tracking-tight text-[var(--ink-primary)]">
            Аналитика по перевозчикам - {activeRun.period_label}
          </h1>
          <p className="text-xs text-[var(--ink-muted)] mt-0.5">
            Выберите перевозчика слева, чтобы увидеть его график срывов, детализацию по каждому маршруту и динамику
          </p>
        </div>
        <a
          href={api.urls.runAnalyticsPdf(activeRun.id)}
          target="_blank"
          rel="noreferrer"
          className="inline-flex items-center gap-2 rounded-lg bg-[var(--accent)] hover:bg-[var(--accent-hover)] text-white px-4 py-2 text-xs font-semibold shrink-0"
        >
          <FilePdf size={16} weight="bold" />
          Скачать отчёт (PDF)
        </a>
      </div>

      {loading || !analytics ? (
        <div className="text-sm text-[var(--ink-muted)] py-8">Подготовка аналитики...</div>
      ) : (
        <>
          {/* Предупреждение о системных сбоях ГЛОНАСС на стороне КТУ */}
          {analytics.glonass_outage_candidates.length > 0 && (
            <div className="rounded-xl border border-amber-200 dark:border-amber-900 bg-amber-50/70 dark:bg-amber-950/30 p-4 space-y-1 text-xs text-amber-900 dark:text-amber-200">
              <div className="flex items-center gap-2 text-sm font-semibold">
                <Broadcast size={17} weight="bold" />
                Возможные технические сбои ГЛОНАСС на стороне КТУ
              </div>
              {analytics.glonass_outage_candidates.map((o) => (
                <div key={o.day}>
                  <strong>{o.day}-е число:</strong> {o.hint}
                </div>
              ))}
            </div>
          )}

          {/* Главный блок: слева список перевозчиков, справа подробная аналитика выбранного */}
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-5 items-start">
            {/* Левая колонка - список перевозчиков */}
            <aside className="lg:col-span-4 rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] overflow-hidden flex flex-col">
              <div className="p-3.5 border-b border-[var(--border-hairline)] space-y-2.5">
                <div className="relative">
                  <MagnifyingGlass
                    size={15}
                    className="absolute left-2.5 top-1/2 -translate-y-1/2 text-[var(--ink-muted)]"
                  />
                  <input
                    type="text"
                    value={carrierSearch}
                    onChange={(e) => setCarrierSearch(e.target.value)}
                    placeholder="Поиск по перевозчику, ИНН или № маршрута..."
                    className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] pl-8 pr-3 py-1.5 text-xs"
                  />
                </div>
                <div className="flex items-center gap-1 text-[11px]">
                  {(
                    [
                      ["all", `Все (${allCarriers.length})`],
                      [
                        "violations",
                        `С нарушениями (${allCarriers.filter((c) => c.has_violations).length})`,
                      ],
                      [
                        "clean",
                        `Чистые (${allCarriers.filter((c) => !c.has_violations).length})`,
                      ],
                    ] as const
                  ).map(([key, label]) => (
                    <button
                      key={key}
                      type="button"
                      onClick={() => setCarrierFilter(key)}
                      className={`px-2.5 py-1 rounded-md font-medium transition-colors cursor-pointer ${
                        carrierFilter === key
                          ? "bg-[var(--accent-tint)] text-[var(--accent)]"
                          : "text-[var(--ink-secondary)] hover:bg-[var(--bg-subtle)]"
                      }`}
                    >
                      {label}
                    </button>
                  ))}
                </div>
              </div>

              <div className="divide-y divide-[var(--border-hairline)] max-h-[680px] overflow-y-auto">
                {filteredCarriers.length === 0 ? (
                  <div className="p-6 text-center text-xs text-[var(--ink-muted)]">
                    Перевозчики по фильтру не найдены
                  </div>
                ) : (
                  filteredCarriers.map((c) => {
                    const isSelected = selectedCarrier?.inn === c.inn;
                    return (
                      <button
                        key={c.inn}
                        type="button"
                        onClick={() => setSelectedInn(c.inn)}
                        className={`w-full text-left px-3.5 py-3 transition-colors cursor-pointer ${
                          isSelected
                            ? "bg-[var(--accent-tint)] border-l-3 border-l-[var(--accent)]"
                            : "hover:bg-[var(--bg-subtle)]"
                        }`}
                      >
                        <div className="flex items-start justify-between gap-2">
                          <div className="min-w-0">
                            <div className="text-xs font-semibold text-[var(--ink-primary)] truncate">
                              {c.carrier_name}
                            </div>
                            <div className="text-[11px] text-[var(--ink-muted)] tabular-nums">
                              ИНН {c.inn} · маршр.: {c.routes_count}
                            </div>
                          </div>
                          {c.has_violations ? (
                            <span className="shrink-0 rounded-md bg-red-50 dark:bg-red-950/60 text-red-700 dark:text-red-300 border border-red-200 dark:border-red-900 px-1.5 py-0.5 text-[10px] font-semibold">
                              Нарушения
                            </span>
                          ) : (
                            <span className="shrink-0 rounded-md bg-emerald-50 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-900 px-1.5 py-0.5 text-[10px] font-semibold">
                              Чисто
                            </span>
                          )}
                        </div>
                        <div className="mt-1.5 flex items-center gap-3 text-[11px] text-[var(--ink-secondary)] tabular-nums">
                          <span>
                            Макс. срыв:{" "}
                            <strong
                              className={
                                c.max_fail_pct > 10
                                  ? "text-red-600 dark:text-red-400"
                                  : "text-[var(--ink-primary)]"
                              }
                            >
                              {fmtPct(c.max_fail_pct)}
                            </strong>
                          </span>
                          <span>
                            ГЛОНАСС:{" "}
                            <strong
                              className={
                                c.max_glonass_days > 0
                                  ? "text-amber-700 dark:text-amber-300"
                                  : "text-[var(--ink-primary)]"
                              }
                            >
                              {c.max_glonass_days} дн.
                            </strong>
                          </span>
                        </div>
                      </button>
                    );
                  })
                )}
              </div>
            </aside>

            {/* Правая колонка - детальная аналитика выбранного перевозчика */}
            <section className="lg:col-span-8 space-y-4">
              {!selectedCarrier ? (
                <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-8 text-center text-xs text-[var(--ink-muted)]">
                  Выберите перевозчика из списка слева
                </div>
              ) : (
                <>
                  {/* Шапка выбранного перевозчика + переход к делу */}
                  <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-5 space-y-4">
                    <div className="flex flex-wrap items-start justify-between gap-3">
                      <div>
                        <h2 className="text-base font-bold text-[var(--ink-primary)]">
                          {selectedCarrier.carrier_name}
                        </h2>
                        <div className="mt-0.5 flex flex-wrap items-center gap-x-3 gap-y-1 text-xs text-[var(--ink-muted)] tabular-nums">
                          <span>ИНН: {selectedCarrier.inn}</span>
                          {selectedCarrier.task_number && (
                            <span>Задание № {selectedCarrier.task_number}</span>
                          )}
                          <span>Маршрутов НР: {selectedCarrier.routes_count}</span>
                        </div>
                      </div>
                      <button
                        type="button"
                        onClick={() => onOpenCase(selectedCarrier.case_id)}
                        className="inline-flex items-center gap-1.5 rounded-lg border border-[var(--border-hairline)] hover:border-[var(--accent)] hover:text-[var(--accent)] px-3 py-1.5 text-xs font-semibold text-[var(--ink-primary)] cursor-pointer"
                      >
                        Открыть дело и документы
                        <ArrowRight size={14} weight="bold" />
                      </button>
                    </div>

                    {/* 4 ключевых показателя по этому перевозчику */}
                    <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs tabular-nums">
                      <div className="rounded-lg bg-[var(--bg-canvas)] border border-[var(--border-hairline)] p-3">
                        <div className="text-[11px] text-[var(--ink-muted)]">Невыполнено / План</div>
                        <div className="mt-1 text-base font-bold text-[var(--ink-primary)]">
                          {selectedCarrier.unfulfilled_total} / {selectedCarrier.planned_total}
                        </div>
                        <div className="text-[11px] text-[var(--ink-muted)]">
                          средний срыв: {fmtPct(selectedCarrier.weighted_fail_pct)}
                        </div>
                      </div>

                      <div className="rounded-lg bg-[var(--bg-canvas)] border border-[var(--border-hairline)] p-3">
                        <div className="text-[11px] text-[var(--ink-muted)]">Макс. срыв по маршруту</div>
                        <div
                          className={`mt-1 text-base font-bold ${
                            selectedCarrier.max_fail_pct > 10
                              ? "text-red-600 dark:text-red-400"
                              : "text-emerald-700 dark:text-emerald-400"
                          }`}
                        >
                          {fmtPct(selectedCarrier.max_fail_pct)}
                        </div>
                        <div className="text-[11px] text-[var(--ink-muted)]">
                          наруш. пп. «б»: {selectedCarrier.violation_b_count} маршр.
                        </div>
                      </div>

                      <div className="rounded-lg bg-[var(--bg-canvas)] border border-[var(--border-hairline)] p-3">
                        <div className="text-[11px] text-[var(--ink-muted)]">Дней без ГЛОНАСС</div>
                        <div
                          className={`mt-1 text-base font-bold ${
                            selectedCarrier.max_glonass_days > 0
                              ? "text-amber-700 dark:text-amber-300"
                              : "text-emerald-700 dark:text-emerald-400"
                          }`}
                        >
                          {selectedCarrier.max_glonass_days} дн.
                        </div>
                        <div className="text-[11px] text-[var(--ink-muted)]">
                          наруш. пп. «в»: {selectedCarrier.violation_v_count} маршр.
                        </div>
                      </div>

                      <div className="rounded-lg bg-[var(--bg-canvas)] border border-[var(--border-hairline)] p-3">
                        <div className="text-[11px] text-[var(--ink-muted)]">Опоздания &gt; 10 мин</div>
                        <div className="mt-1 text-base font-bold text-[var(--ink-primary)]">
                          {selectedCarrier.delayed_total} рейс.
                        </div>
                        <div className="text-[11px] text-[var(--ink-muted)]">за весь период</div>
                      </div>
                    </div>

                    {/* Личная динамика перевозчика при сравнении 2 периодов */}
                    {selectedComparisonRow && (
                      <div className="rounded-lg bg-[var(--bg-subtle)] px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
                        <div className="flex items-center gap-2">
                          <span className="text-[var(--ink-muted)]">Динамика к прошлому периоду:</span>
                          <span
                            className={`inline-flex px-2 py-0.5 rounded-md border font-semibold ${
                              DYNAMICS_LABEL[selectedComparisonRow.dynamics_status].cls
                            }`}
                          >
                            {DYNAMICS_LABEL[selectedComparisonRow.dynamics_status].label}
                          </span>
                        </div>
                        <div className="flex items-center gap-4 tabular-nums text-[var(--ink-secondary)]">
                          <span>
                            Макс. срыв: {fmtPct(selectedComparisonRow.max_fail_a)} →{" "}
                            <strong>{fmtPct(selectedComparisonRow.max_fail_b)}</strong>
                          </span>
                          <span>
                            ГЛОНАСС: {selectedComparisonRow.glonass_days_a} →{" "}
                            <strong>{selectedComparisonRow.glonass_days_b} дн.</strong>
                          </span>
                        </div>
                      </div>
                    )}
                  </div>

                  {/* График рейсов и срывов по месяцам именно этого перевозчика */}
                  <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-5 space-y-3">
                    <h3 className="text-sm font-semibold text-[var(--ink-primary)]">
                      Выполнение расписания по месяцам - {selectedCarrier.carrier_name}
                    </h3>
                    <div className="h-[230px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <ComposedChart data={selectedCarrier.monthly_trend}>
                          <CartesianGrid strokeDasharray="3 3" stroke="var(--border-hairline)" />
                          <XAxis
                            dataKey="month_label"
                            tick={{ fontSize: 12, fill: "var(--ink-muted)" }}
                          />
                          <YAxis yAxisId="left" tick={{ fontSize: 12, fill: "var(--ink-muted)" }} />
                          <YAxis
                            yAxisId="right"
                            orientation="right"
                            unit="%"
                            tick={{ fontSize: 12, fill: "var(--ink-muted)" }}
                          />
                          <Tooltip
                            contentStyle={{
                              backgroundColor: "var(--bg-surface)",
                              borderColor: "var(--border-hairline)",
                              borderRadius: 8,
                              fontSize: 12,
                            }}
                          />
                          <Legend wrapperStyle={{ fontSize: 12 }} />
                          <ReferenceLine
                            yAxisId="right"
                            y={10}
                            stroke="#dc2626"
                            strokeDasharray="4 4"
                            label={{
                              value: "Порог 10%",
                              position: "insideTopRight",
                              fill: "#dc2626",
                              fontSize: 11,
                            }}
                          />
                          <Bar
                            yAxisId="left"
                            dataKey="planned"
                            name="По расписанию"
                            fill="#94a3b8"
                            radius={[4, 4, 0, 0]}
                          />
                          <Bar
                            yAxisId="left"
                            dataKey="unfulfilled"
                            name="Не выполнено"
                            fill="#dc2626"
                            radius={[4, 4, 0, 0]}
                          />
                          <Line
                            yAxisId="right"
                            type="monotone"
                            dataKey="fail_pct"
                            name="Доля срывов, %"
                            stroke="#1d4ed8"
                            strokeWidth={2.5}
                            dot={{ r: 4 }}
                          />
                        </ComposedChart>
                      </ResponsiveContainer>
                    </div>
                  </div>

                  {/* Детализация по каждому маршруту этого перевозчика */}
                  <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-5 space-y-3">
                    <h3 className="text-sm font-semibold text-[var(--ink-primary)]">
                      Разбор по маршрутам ({selectedCarrier.routes.length})
                    </h3>
                    <div className="overflow-x-auto">
                      <table className="w-full text-xs border-collapse">
                        <thead>
                          <tr className="border-b border-[var(--border-hairline)] text-[var(--ink-muted)] text-left">
                            <th className="py-2 pr-3">Маршрут</th>
                            {activeRun.is_quarterly ? (
                              <>
                                <th className="py-2 px-2 text-center">{m1Label}</th>
                                <th className="py-2 px-2 text-center">{m2Label}</th>
                                <th className="py-2 px-2 text-center">{m3Label}</th>
                              </>
                            ) : null}
                            <th className="py-2 px-2 text-center">Итого срывы</th>
                            <th className="py-2 px-2 text-right">Доля %</th>
                            <th className="py-2 px-2 text-center">Нет ГЛОНАСС</th>
                            <th className="py-2 px-2 text-center">Опозд. &gt;10м</th>
                            <th className="py-2 pl-2 text-right">Статус</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-[var(--border-hairline)] tabular-nums">
                          {selectedCarrier.routes.map((r) => {
                            const tags: string[] = [];
                            if (r.violation_b) tags.push("пп. «б»");
                            if (r.violation_v) tags.push("пп. «в»");
                            if (r.violation_d) tags.push("пп. «д»");
                            return (
                              <tr key={r.route_number} className="hover:bg-[var(--bg-subtle)]">
                                <td className="py-2.5 pr-3">
                                  <div className="font-semibold text-[var(--ink-primary)]">
                                    № {r.route_number}
                                  </div>
                                  {r.route_name && (
                                    <div className="text-[11px] text-[var(--ink-muted)] max-w-[240px] truncate">
                                      {r.route_name}
                                    </div>
                                  )}
                                </td>
                                {activeRun.is_quarterly ? (
                                  <>
                                    <td className="py-2.5 px-2 text-center">
                                      {r.unfulfilled_m1}/{r.planned_m1}
                                    </td>
                                    <td className="py-2.5 px-2 text-center">
                                      {r.unfulfilled_m2}/{r.planned_m2}
                                    </td>
                                    <td className="py-2.5 px-2 text-center">
                                      {r.unfulfilled_m3}/{r.planned_m3}
                                    </td>
                                  </>
                                ) : null}
                                <td className="py-2.5 px-2 text-center font-medium">
                                  {r.unfulfilled_effective}/{r.planned_total}
                                </td>
                                <td
                                  className={`py-2.5 px-2 text-right font-semibold ${
                                    r.violation_b
                                      ? "text-red-600 dark:text-red-400"
                                      : r.is_borderline
                                        ? "text-amber-600 dark:text-amber-400"
                                        : "text-[var(--ink-primary)]"
                                  }`}
                                >
                                  {fmtPct(r.fail_pct)}
                                </td>
                                <td className="py-2.5 px-2 text-center">
                                  {r.glonass_days ? (
                                    <span className="text-amber-700 dark:text-amber-300 font-medium">
                                      {r.glonass_days}
                                    </span>
                                  ) : (
                                    <span className="text-[var(--ink-muted)]">-</span>
                                  )}
                                </td>
                                <td className="py-2.5 px-2 text-center">{r.delayed_trips_gt10m}</td>
                                <td className="py-2.5 pl-2 text-right whitespace-nowrap">
                                  {tags.length > 0 ? (
                                    <span className="inline-flex px-2 py-0.5 rounded-md bg-red-50 dark:bg-red-950/60 text-red-700 dark:text-red-300 border border-red-200 dark:border-red-900 font-semibold">
                                      {tags.join(", ")}
                                    </span>
                                  ) : (
                                    <span className="inline-flex px-2 py-0.5 rounded-md bg-emerald-50 dark:bg-emerald-950/60 text-emerald-700 dark:text-emerald-300 border border-emerald-200 dark:border-emerald-900 font-medium">
                                      Норма
                                    </span>
                                  )}
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  {/* Сигналы и наблюдения именно по этому перевозчику */}
                  {(selectedAnomalies.length > 0 || selectedWarnings.length > 0) && (
                    <div className="rounded-xl border border-amber-200 dark:border-amber-900 bg-amber-50/50 dark:bg-amber-950/20 p-4 space-y-2 text-xs">
                      <div className="flex items-center gap-1.5 font-semibold text-amber-900 dark:text-amber-200">
                        <WarningCircle size={16} weight="bold" />
                        На что обратить внимание по этому перевозчику
                      </div>
                      <ul className="space-y-1 text-amber-900/90 dark:text-amber-200/90 list-disc pl-4">
                        {selectedWarnings.map((w, i) => (
                          <li key={`w-${i}`}>
                            <strong>Маршрут № {w.route_number}:</strong> {w.reason}
                          </li>
                        ))}
                        {selectedAnomalies.map((a, i) => (
                          <li key={`a-${i}`}>
                            <strong>Маршрут № {a.route_number}:</strong> {a.explanation}
                          </li>
                        ))}
                      </ul>
                    </div>
                  )}
                </>
              )}
            </section>
          </div>

          {/* Сравнение двух периодов (кто исправился после предостережения) */}
          <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-5 space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="flex items-center gap-2">
                <ArrowsLeftRight size={18} weight="bold" className="text-[var(--accent)]" />
                <div>
                  <h2 className="text-sm font-semibold text-[var(--ink-primary)]">
                    Кто исправился после предостережения (сравнение периодов)
                  </h2>
                  <p className="text-xs text-[var(--ink-muted)]">
                    Нажмите на перевозчика в таблице, чтобы сразу открыть его детальную карточку
                  </p>
                </div>
              </div>

              {runs.length >= 2 ? (
                <div className="flex items-center gap-2 text-xs">
                  <select
                    aria-label="Первый период"
                    value={runA}
                    onChange={(e) => setRunA(Number(e.target.value))}
                    className="rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5"
                  >
                    {runs.map((r) => (
                      <option key={r.id} value={r.id}>
                        #{r.id} · {r.period_label}
                      </option>
                    ))}
                  </select>
                  <span className="text-[var(--ink-muted)]">→</span>
                  <select
                    aria-label="Второй период"
                    value={runB}
                    onChange={(e) => setRunB(Number(e.target.value))}
                    className="rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-1.5"
                  >
                    {runs.map((r) => (
                      <option key={r.id} value={r.id}>
                        #{r.id} · {r.period_label}
                      </option>
                    ))}
                  </select>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={onRunDemoQ3}
                  className="rounded-lg border border-[var(--border-hairline)] hover:bg-[var(--bg-subtle)] px-3 py-1.5 text-xs font-semibold text-[var(--accent)] cursor-pointer"
                >
                  Загрузить III квартал для сравнения
                </button>
              )}
            </div>

            {comparison && (
              <div className="space-y-3">
                <p className="text-xs text-[var(--ink-secondary)] bg-[var(--bg-subtle)] rounded-lg px-3.5 py-2.5">
                  {comparison.narrative}
                </p>
                <div className="overflow-x-auto">
                  <table className="w-full text-xs border-collapse">
                    <thead>
                      <tr className="border-b border-[var(--border-hairline)] text-[var(--ink-muted)] text-left">
                        <th className="py-2 pr-3">Перевозчик</th>
                        <th className="py-2 px-3">Динамика</th>
                        <th className="py-2 px-3 text-right">Было (макс. срыв)</th>
                        <th className="py-2 px-3 text-right">Стало</th>
                        <th className="py-2 pl-3 text-right">Дни без ГЛОНАСС</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[var(--border-hairline)] tabular-nums">
                      {comparison.items.map((row) => {
                        const dm = DYNAMICS_LABEL[row.dynamics_status];
                        return (
                          <tr
                            key={row.inn}
                            onClick={() => setSelectedInn(row.inn)}
                            className="hover:bg-[var(--bg-subtle)] cursor-pointer"
                          >
                            <td className="py-2.5 pr-3">
                              <div className="font-medium text-[var(--ink-primary)]">{row.carrier_name}</div>
                              <div className="text-[11px] text-[var(--ink-muted)]">ИНН {row.inn}</div>
                            </td>
                            <td className="py-2.5 px-3">
                              <span className={`inline-flex px-2 py-0.5 rounded-md border font-medium ${dm.cls}`}>
                                {dm.label}
                              </span>
                            </td>
                            <td className="py-2.5 px-3 text-right">{fmtPct(row.max_fail_a)}</td>
                            <td className="py-2.5 px-3 text-right font-semibold">{fmtPct(row.max_fail_b)}</td>
                            <td className="py-2.5 pl-3 text-right">
                              {row.glonass_days_a} → <strong>{row.glonass_days_b}</strong>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>

          {/* Общий график по всем маршрутам НР - спрятан в раскрываемый блок, чтобы не мешать */}
          <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-4">
            <button
              type="button"
              onClick={() => setShowRegionOverview((v) => !v)}
              className="w-full flex items-center justify-between text-xs font-semibold text-[var(--ink-secondary)] hover:text-[var(--ink-primary)] cursor-pointer"
            >
              <span>Общая сводка по всем маршрутам НР края ({analytics.kpis.total_routes} маршр.)</span>
              {showRegionOverview ? <CaretUp size={15} weight="bold" /> : <CaretDown size={15} weight="bold" />}
            </button>
            {showRegionOverview && (
              <div className="mt-4 h-[230px]">
                <ResponsiveContainer width="100%" height="100%">
                  <ComposedChart data={analytics.monthly_trend}>
                    <CartesianGrid strokeDasharray="3 3" stroke="var(--border-hairline)" />
                    <XAxis dataKey="month_label" tick={{ fontSize: 12, fill: "var(--ink-muted)" }} />
                    <YAxis yAxisId="left" tick={{ fontSize: 12, fill: "var(--ink-muted)" }} />
                    <YAxis
                      yAxisId="right"
                      orientation="right"
                      unit="%"
                      tick={{ fontSize: 12, fill: "var(--ink-muted)" }}
                    />
                    <Tooltip
                      contentStyle={{
                        backgroundColor: "var(--bg-surface)",
                        borderColor: "var(--border-hairline)",
                        borderRadius: 8,
                        fontSize: 12,
                      }}
                    />
                    <Legend wrapperStyle={{ fontSize: 12 }} />
                    <Bar
                      yAxisId="left"
                      dataKey="planned"
                      name="По расписанию"
                      fill="#94a3b8"
                      radius={[4, 4, 0, 0]}
                    />
                    <Bar
                      yAxisId="left"
                      dataKey="unfulfilled"
                      name="Не выполнено"
                      fill="#dc2626"
                      radius={[4, 4, 0, 0]}
                    />
                    <Line
                      yAxisId="right"
                      type="monotone"
                      dataKey="fail_pct"
                      name="Доля срывов, %"
                      stroke="#1d4ed8"
                      strokeWidth={2.5}
                      dot={{ r: 4 }}
                    />
                  </ComposedChart>
                </ResponsiveContainer>
              </div>
            )}
          </div>
        </>
      )}
    </div>
  );
}
