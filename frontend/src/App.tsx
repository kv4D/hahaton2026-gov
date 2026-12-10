import { useCallback, useEffect, useState } from "react";
import {
  ChartBar,
  ClipboardText,
  MapTrifold,
  Moon,
  Sun,
} from "@phosphor-icons/react";
import { api } from "./api";
import { CaseDetailView } from "./components/CaseDetailView";
import { InspectionWorkspace } from "./components/InspectionWorkspace";
import { MapView } from "./components/MapView";
import { SummaryView } from "./components/SummaryView";
import type { ControlPlanResult, InspectionRun, MapPayload, RegistrySnapshot } from "./types";

type NavTab = "inspection" | "map" | "summary";

export function App() {
  const [darkMode, setDarkMode] = useState<boolean>(() => {
    if (typeof window === "undefined") return false;
    return window.localStorage.getItem("mintrans-theme") === "dark";
  });

  // Главная вкладка по умолчанию — «Проверка» (загрузка таблиц и получение отчётов)
  const [activeTab, setActiveTab] = useState<NavTab>("inspection");
  const [runs, setRuns] = useState<InspectionRun[]>([]);
  const [activeRunId, setActiveRunId] = useState<number | null>(null);
  const [openedCaseId, setOpenedCaseId] = useState<number | null>(null);
  const [planCaseIdsByRun, setPlanCaseIdsByRun] = useState<Record<number, number[]>>({});

  const [registry, setRegistry] = useState<RegistrySnapshot | null>(null);
  const [mapData, setMapData] = useState<MapPayload | null>(null);
  const [mapLoading, setMapLoading] = useState(false);

  const [backendStatus, setBackendStatus] = useState<"checking" | "online" | "offline">("checking");
  const [demoBusy, setDemoBusy] = useState(false);
  const [globalError, setGlobalError] = useState<string | null>(null);

  useEffect(() => {
    document.documentElement.classList.toggle("dark", darkMode);
    window.localStorage.setItem("mintrans-theme", darkMode ? "dark" : "light");
  }, [darkMode]);

  const loadBaseData = useCallback(async (preferredRunId?: number) => {
    try {
      await api.health();
      setBackendStatus("online");
      const [runsRes, regRes] = await Promise.all([api.listRuns(), api.getRegistry()]);
      setRuns(runsRes.items);
      setRegistry(regRes);
      setActiveRunId((prev) => {
        if (preferredRunId !== undefined) return preferredRunId;
        if (prev && runsRes.items.some((r) => r.id === prev)) return prev;
        return runsRes.items[0]?.id ?? null;
      });
    } catch {
      setBackendStatus("offline");
    }
  }, []);

  const loadMap = useCallback(async (runId: number | null) => {
    setMapLoading(true);
    try {
      const payload = runId !== null ? await api.getRunMap(runId) : await api.getRegistryMap();
      setMapData(payload);
    } catch (err) {
      setGlobalError(err instanceof Error ? err.message : "Не удалось загрузить карту");
    } finally {
      setMapLoading(false);
    }
  }, []);

  useEffect(() => {
    loadBaseData();
  }, [loadBaseData]);

  useEffect(() => {
    if (backendStatus === "online" && activeTab === "map") {
      loadMap(activeRunId);
    }
  }, [backendStatus, activeTab, activeRunId, loadMap]);

  const activeRun = runs.find((r) => r.id === activeRunId) || null;

  const handleRunDemoQ2 = async () => {
    setDemoBusy(true);
    setGlobalError(null);
    try {
      const res = await api.createDemoQ2();
      await loadBaseData(res.run.id);
    } catch (err) {
      setGlobalError(err instanceof Error ? err.message : "Ошибка загрузки примера Q2");
    } finally {
      setDemoBusy(false);
    }
  };

  const handleRunDemoQ3 = async () => {
    setDemoBusy(true);
    setGlobalError(null);
    try {
      const res = await api.createDemoQ3();
      await loadBaseData(res.run.id);
    } catch (err) {
      setGlobalError(err instanceof Error ? err.message : "Ошибка загрузки примера Q3");
    } finally {
      setDemoBusy(false);
    }
  };

  const handleRunCreated = (run: InspectionRun, planResult?: ControlPlanResult) => {
    if (planResult) {
      setPlanCaseIdsByRun((prev) => ({
        ...prev,
        [planResult.run_id]: planResult.matched_case_ids,
      }));
    }
    loadBaseData(run.id);
  };

  const handleOpenCase = (caseId: number) => {
    setOpenedCaseId(caseId);
    setActiveTab("inspection");
  };

  const navItems: Array<{ id: NavTab; label: string; icon: typeof ClipboardText }> = [
    { id: "inspection", label: "Проверка", icon: ClipboardText },
    { id: "map", label: "Карта маршрутов", icon: MapTrifold },
    { id: "summary", label: "Сводка", icon: ChartBar },
  ];

  return (
    <div className="min-h-[100dvh] flex flex-col bg-[var(--bg-canvas)] text-[var(--ink-primary)]">
      {/* Простая верхняя панель — всего 3 понятных раздела */}
      <header className="sticky top-0 z-[500] h-16 border-b border-[var(--border-hairline)] bg-[var(--bg-surface)] px-4 sm:px-6 flex items-center justify-between gap-4">
        <div className="flex items-center gap-6 min-w-0">
          <div className="flex items-center gap-2.5 shrink-0">
            <div className="w-8 h-8 rounded-lg bg-[var(--accent)] text-white flex items-center justify-center font-bold text-xs">
              МТ
            </div>
            <div className="hidden sm:block leading-tight">
              <div className="text-sm font-bold text-[var(--ink-primary)]">
                Контроль перевозчиков
              </div>
              <div className="text-[11px] text-[var(--ink-muted)]">
                Минтранс Красноярского края
              </div>
            </div>
          </div>

          <nav aria-label="Разделы" className="flex items-center gap-1">
            {navItems.map((item) => {
              const Icon = item.icon;
              const active = activeTab === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  onClick={() => {
                    setActiveTab(item.id);
                    if (item.id !== "inspection") setOpenedCaseId(null);
                  }}
                  className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg text-xs font-semibold whitespace-nowrap transition-colors cursor-pointer ${
                    active
                      ? "bg-[var(--accent-tint)] text-[var(--accent)]"
                      : "text-[var(--ink-secondary)] hover:bg-[var(--bg-subtle)] hover:text-[var(--ink-primary)]"
                  }`}
                >
                  <Icon size={16} weight={active ? "fill" : "regular"} />
                  <span>{item.label}</span>
                </button>
              );
            })}
          </nav>
        </div>

        <button
          type="button"
          aria-label={darkMode ? "Светлая тема" : "Тёмная тема"}
          onClick={() => setDarkMode((d) => !d)}
          className="p-2 rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] hover:bg-[var(--bg-subtle)] text-[var(--ink-secondary)] cursor-pointer"
        >
          {darkMode ? <Sun size={16} weight="bold" /> : <Moon size={16} weight="bold" />}
        </button>
      </header>

      {backendStatus === "offline" && (
        <div className="border-b border-red-200 dark:border-red-900 bg-red-50 dark:bg-red-950/60 px-4 py-2.5 text-xs text-red-800 dark:text-red-200 flex flex-wrap items-center justify-between gap-2">
          <span>
            Сервер расчётов не отвечает (<code>http://localhost:8000</code>). Запустите его командой{" "}
            <code>docker compose up --build</code> или <code>cd backend &amp;&amp; uv run backend</code>.
          </span>
          <button
            type="button"
            onClick={() => loadBaseData()}
            className="rounded-md bg-red-700 text-white px-2.5 py-1 font-semibold cursor-pointer"
          >
            Повторить
          </button>
        </div>
      )}

      {globalError && (
        <div className="border-b border-amber-200 dark:border-amber-900 bg-amber-50 dark:bg-amber-950/50 px-4 py-2 text-xs text-amber-900 dark:text-amber-200 flex items-center justify-between">
          <span>{globalError}</span>
          <button
            type="button"
            onClick={() => setGlobalError(null)}
            className="font-semibold underline cursor-pointer"
          >
            Скрыть
          </button>
        </div>
      )}

      <main className="flex-1">
        {activeTab === "inspection" &&
          (openedCaseId !== null ? (
            <CaseDetailView
              caseId={openedCaseId}
              onBack={() => setOpenedCaseId(null)}
              onCaseUpdated={() => loadBaseData(activeRunId ?? undefined)}
            />
          ) : (
            <InspectionWorkspace
              runs={runs}
              activeRun={activeRun}
              registry={registry}
              planCaseIds={
                activeRun
                  ? activeRun.plan_case_ids && activeRun.plan_case_ids.length > 0
                    ? activeRun.plan_case_ids
                    : planCaseIdsByRun[activeRun.id]
                  : undefined
              }
              demoBusy={demoBusy}
              onSelectRun={(id) => {
                setActiveRunId(id);
                setOpenedCaseId(null);
              }}
              onRunCreated={handleRunCreated}
              onRegistryUpdated={() => loadBaseData(activeRunId ?? undefined)}
              onOpenCase={(id) => setOpenedCaseId(id)}
              onRunDemoQ2={handleRunDemoQ2}
              onRunDemoQ3={handleRunDemoQ3}
            />
          ))}

        {activeTab === "map" && (
          <MapView
            mapData={mapData}
            loading={mapLoading}
            darkMode={darkMode}
            onOpenCase={handleOpenCase}
            onMapReload={() => loadMap(activeRunId)}
          />
        )}

        {activeTab === "summary" && (
          <SummaryView
            runs={runs}
            activeRun={activeRun}
            onOpenCase={handleOpenCase}
            onRunDemoQ3={handleRunDemoQ3}
          />
        )}
      </main>
    </div>
  );
}

export default App;
