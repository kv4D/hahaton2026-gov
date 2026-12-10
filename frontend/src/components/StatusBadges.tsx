import type { HitlStatus, RiskLevel, RouteMapStatus } from "../types";

export const ROUTE_STATUS_META: Record<
  RouteMapStatus,
  { label: string; shortLabel: string; color: string; pillClass: string }
> = {
  violation_both: {
    label: "Срыв >10% и ГЛОНАСС",
    shortLabel: "пп. «б» + «в»",
    color: "#dc2626",
    pillClass:
      "bg-red-50 text-red-700 border-red-200 dark:bg-red-950/60 dark:text-red-300 dark:border-red-900",
  },
  violation_b: {
    label: "Срыв расписания >10%",
    shortLabel: "пп. «б» >10%",
    color: "#e11d48",
    pillClass:
      "bg-rose-50 text-rose-700 border-rose-200 dark:bg-rose-950/60 dark:text-rose-300 dark:border-rose-900",
  },
  violation_v: {
    label: "Нет передачи ГЛОНАСС",
    shortLabel: "пп. «в» ГЛОНАСС",
    color: "#d97706",
    pillClass:
      "bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-900",
  },
  borderline: {
    label: "Пограничная зона 9–11%",
    shortLabel: "9–11% HITL",
    color: "#ca8a04",
    pillClass:
      "bg-yellow-50 text-yellow-800 border-yellow-200 dark:bg-yellow-950/60 dark:text-yellow-300 dark:border-yellow-900",
  },
  clean: {
    label: "Нарушений нет",
    shortLabel: "Норма",
    color: "#16a34a",
    pillClass:
      "bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-900",
  },
  unassigned: {
    label: "Без перевозчика",
    shortLabel: "Нет ИП/юрлица",
    color: "#64748b",
    pillClass:
      "bg-slate-100 text-slate-600 border-slate-200 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700",
  },
  no_data: {
    label: "Нет данных КТУ",
    shortLabel: "Нет в КТУ",
    color: "#94a3b8",
    pillClass:
      "bg-slate-100 text-slate-600 border-slate-200 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700",
  },
};

export function RiskBadge({
  level,
  score,
}: {
  level: RiskLevel | null | undefined;
  score?: number | null;
}) {
  if (!level) {
    return (
      <span className="inline-flex items-center px-2 py-0.5 text-xs font-medium rounded-md border border-[var(--border-hairline)] text-[var(--ink-muted)]">
        –
      </span>
    );
  }
  const map: Record<RiskLevel, { label: string; cls: string }> = {
    critical: {
      label: "Критический",
      cls: "bg-red-50 text-red-700 border-red-200 dark:bg-red-950/60 dark:text-red-300 dark:border-red-900",
    },
    high: {
      label: "Высокий",
      cls: "bg-orange-50 text-orange-800 border-orange-200 dark:bg-orange-950/60 dark:text-orange-300 dark:border-orange-900",
    },
    medium: {
      label: "Средний",
      cls: "bg-amber-50 text-amber-800 border-amber-200 dark:bg-amber-950/60 dark:text-amber-300 dark:border-amber-900",
    },
    low: {
      label: "Низкий",
      cls: "bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-900",
    },
  };
  const cfg = map[level];
  return (
    <span
      className={`inline-flex items-center gap-1.5 px-2 py-0.5 text-xs font-medium rounded-md border tabular-nums ${cfg.cls}`}
    >
      <span>{cfg.label}</span>
      {typeof score === "number" && <span className="opacity-80">{score.toFixed(1)}</span>}
    </span>
  );
}

export function HitlBadge({ status }: { status: HitlStatus | null | undefined }) {
  const map: Record<HitlStatus, { label: string; cls: string }> = {
    pending: {
      label: "Ожидает HITL",
      cls: "bg-slate-100 text-slate-700 border-slate-200 dark:bg-slate-800 dark:text-slate-300 dark:border-slate-700",
    },
    confirmed: {
      label: "Подтверждено",
      cls: "bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-900",
    },
    overridden: {
      label: "Скорректировано",
      cls: "bg-blue-50 text-blue-700 border-blue-200 dark:bg-blue-950/60 dark:text-blue-300 dark:border-blue-900",
    },
  };
  const cfg = map[status || "pending"];
  return (
    <span className={`inline-flex items-center px-2 py-0.5 text-xs font-medium rounded-md border ${cfg.cls}`}>
      {cfg.label}
    </span>
  );
}

export function RouteStatusBadge({ status }: { status: RouteMapStatus }) {
  const cfg = ROUTE_STATUS_META[status];
  return (
    <span className={`inline-flex items-center gap-1.5 px-2 py-0.5 text-xs font-medium rounded-md border ${cfg.pillClass}`}>
      <span
        className="w-1.5 h-1.5 rounded-full shrink-0"
        style={{ backgroundColor: cfg.color }}
      />
      <span>{cfg.shortLabel}</span>
    </span>
  );
}

export function fmtPct(val: number | null | undefined): string {
  if (val === null || val === undefined) return "–";
  return `${val.toFixed(1).replace(".", ",")}%`;
}

export function fmtDateRu(iso: string | null | undefined): string {
  if (!iso) return "–";
  const parts = iso.slice(0, 10).split("-");
  if (parts.length !== 3) return iso;
  return `${parts[2]}.${parts[1]}.${parts[0]}`;
}
