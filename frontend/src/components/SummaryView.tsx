import { useEffect, useState } from "react";
import {
  Bar,
  CartesianGrid,
  ComposedChart,
  Legend,
  Line,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";
import { ArrowsLeftRight, Broadcast, FilePdf } from "@phosphor-icons/react";
import { api } from "../api";
import type { InspectionRun, RunAnalytics, RunComparison } from "../types";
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
        if (!cancelled) setAnalytics(res);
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

  if (!activeRun) {
    return (
      <div className="max-w-2xl mx-auto px-6 py-16 text-center text-sm text-[var(--ink-muted)]">
        Сначала загрузите файлы проверки на вкладке «Проверка», чтобы сформировать сводку для руководства.
      </div>
    );
  }

  return (
    <div className="max-w-[1240px] mx-auto px-4 sm:px-6 py-6 space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div>
          <h1 className="text-xl font-bold tracking-tight text-[var(--ink-primary)]">
            Сводка для руководства — {activeRun.period_label}
          </h1>
          <p className="text-xs text-[var(--ink-muted)] mt-0.5">
            Динамика по перевозчикам после предостережений, общие срывы рейсов и системные сбои ГЛОНАСС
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
        <div className="text-sm text-[var(--ink-muted)] py-8">Подготовка сводки...</div>
      ) : (
        <>
          {/* Предупреждение о массовых сбоях ГЛОНАСС КТУ */}
          {analytics.glonass_outage_candidates.length > 0 && (
            <div className="rounded-xl border border-amber-200 dark:border-amber-900 bg-amber-50/70 dark:bg-amber-950/30 p-4 space-y-1.5 text-xs text-amber-900 dark:text-amber-200">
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

          {/* График выполнения рейсов по месяцам */}
          <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-5 space-y-3">
            <h2 className="text-sm font-semibold text-[var(--ink-primary)]">
              Выполнение расписания по месяцам (все маршруты НР)
            </h2>
            <div className="h-[250px]">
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
                    name="Предусмотрено расписанием"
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

          {/* Сравнение двух периодов (досье для беседы руководителя с перевозчиком) */}
          <div className="rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-5 space-y-4">
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="flex items-center gap-2">
                <ArrowsLeftRight size={18} weight="bold" className="text-[var(--accent)]" />
                <div>
                  <h2 className="text-sm font-semibold text-[var(--ink-primary)]">
                    Кто исправился после предостережения (сравнение периодов)
                  </h2>
                  <p className="text-xs text-[var(--ink-muted)]">
                    Помогает подготовить справку для беседы руководства с перевозчиком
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
                        {r.period_label}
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
                        {r.period_label}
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
                            onClick={() => onOpenCase(row.case_id_b)}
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
        </>
      )}
    </div>
  );
}
