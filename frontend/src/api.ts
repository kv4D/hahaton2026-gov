import type {
  Carrier,
  CarrierCaseDetail,
  CarrierCaseSummary,
  ControlPlanResult,
  HitlStatus,
  InspectionRun,
  MapPayload,
  RegistrySnapshot,
  RiskLevel,
  RunAnalytics,
  RunComparison,
  TariffAnalysis,
} from "./types";

const API_BASE = import.meta.env.VITE_API_BASE || "";

async function apiFetch<T>(path: string, init?: RequestInit): Promise<T> {
  const res = await fetch(`${API_BASE}${path}`, init);
  if (!res.ok) {
    let detail = `Ошибка ${res.status}`;
    try {
      const data = await res.json();
      if (data?.detail) detail = String(data.detail);
    } catch {
      // ignore non-json error body
    }
    throw new Error(detail);
  }
  return (await res.json()) as T;
}

export const api = {
  health: () => apiFetch<{ status: string }>("/api/health"),

  listRuns: () => apiFetch<{ items: InspectionRun[] }>("/api/runs"),

  createDemoQ2: () =>
    apiFetch<{ run: InspectionRun; cases_created: number }>("/api/runs/demo-q2", {
      method: "POST",
    }),

  createDemoQ3: () =>
    apiFetch<{ run: InspectionRun; cases_created: number }>("/api/runs/demo-q3", {
      method: "POST",
    }),

  uploadRun: (formData: FormData) =>
    apiFetch<{
      run: InspectionRun;
      cases_created: number;
      assessments_created: number;
    }>("/api/runs/upload", {
      method: "POST",
      body: formData,
    }),

  getRunMap: (runId: number) => apiFetch<MapPayload>(`/api/runs/${runId}/map`),

  getRegistryMap: () => apiFetch<MapPayload>("/api/registry/map"),

  rebuildRegistryGeometry: (force = false) =>
    apiFetch<{ routes_total: number; routes_updated: number; routes_road_routed: number }>(
      `/api/registry/rebuild-geometry?force=${force}`,
      { method: "POST" },
    ),

  getRunCases: (
    runId: number,
    params?: {
      only_violations?: boolean;
      only_attention?: boolean;
      risk_level?: RiskLevel | "";
      search?: string;
    },
  ) => {
    const qs = new URLSearchParams();
    if (params?.only_violations) qs.set("only_violations", "true");
    if (params?.only_attention) qs.set("only_attention", "true");
    if (params?.risk_level) qs.set("risk_level", params.risk_level);
    if (params?.search?.trim()) qs.set("search", params.search.trim());
    const q = qs.toString();
    return apiFetch<{
      run: InspectionRun;
      total: number;
      items: CarrierCaseSummary[];
    }>(`/api/runs/${runId}/cases${q ? `?${q}` : ""}`);
  },

  getCase: (caseId: number) =>
    apiFetch<CarrierCaseDetail>(`/api/cases/${caseId}`),

  updateCaseHitl: (
    caseId: number,
    payload: {
      hitl_status?: HitlStatus;
      hitl_note?: string | null;
      task_number?: string | null;
      approval_date?: string | null;
      inspection_date?: string | null;
      act_date?: string | null;
      act_number?: string | null;
      warning_date?: string | null;
      warning_number?: string | null;
      route_updates?: Array<{
        assessment_id: number;
        excused_trips_hitl?: number;
        excused_reason?: string | null;
        violation_d?: boolean;
        tariff_violation_text?: string | null;
        glonass_missing_days?: string | null;
        confirm_match?: boolean;
      }>;
    },
  ) =>
    apiFetch<CarrierCaseDetail>(`/api/cases/${caseId}/hitl`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  analyzeTariffLetter: (caseId: number, formData: FormData) =>
    apiFetch<{ analysis: TariffAnalysis; case: CarrierCaseDetail }>(
      `/api/cases/${caseId}/tariff-letter`,
      {
        method: "POST",
        body: formData,
      },
    ),

  scheduleRun: (
    runId: number,
    payload: {
      approval_date: string;
      start_date: string;
      end_date: string;
      case_ids?: number[];
      start_seq?: number;
    },
  ) =>
    apiFetch<{
      run_id: number;
      scheduled_count: number;
      items: Array<{
        case_id: number;
        journal_seq: number | null;
        task_number: string | null;
        approval_date: string | null;
        inspection_date: string | null;
      }>;
    }>(`/api/runs/${runId}/schedule`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  applyControlPlan: (runId: number, formData: FormData) =>
    apiFetch<ControlPlanResult>(`/api/runs/${runId}/apply-plan`, {
      method: "POST",
      body: formData,
    }),

  getRunAnalytics: (runId: number) =>
    apiFetch<RunAnalytics>(`/api/runs/${runId}/analytics?include_daily_krai=true`),

  compareRuns: (runA: number, runB: number) =>
    apiFetch<RunComparison>(`/api/runs/compare?run_a=${runA}&run_b=${runB}`),

  getRegistry: () => apiFetch<RegistrySnapshot>("/api/registry"),

  uploadRegistry: (formData: FormData) =>
    apiFetch<Record<string, unknown>>("/api/registry/upload", {
      method: "POST",
      body: formData,
    }),

  syncRegistry: (force = false) =>
    apiFetch<Record<string, unknown>>(`/api/registry/sync?force=${force}`, {
      method: "POST",
    }),

  syncRegistryOnline: (force = false) =>
    apiFetch<{
      status: string;
      source_name: string;
      source_url: string;
      routes_total: number;
      routes_added: number;
      routes_updated: number;
      routes_owner_changed: number;
      carriers_added: number;
    }>(`/api/registry/sync-online?force=${force}`, {
      method: "POST",
    }),

  resetAllData: (includeRegistry = false) =>
    apiFetch<{
      status: string;
      include_registry: boolean;
      deleted_runs: number;
      deleted_cases: number;
      deleted_routes: number;
      deleted_carriers: number;
    }>(`/api/admin/reset?include_registry=${includeRegistry}`, {
      method: "POST",
    }),

  updateCarrier: (carrierId: number, payload: Partial<Carrier>) =>
    apiFetch<Carrier>(`/api/carriers/${carrierId}`, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  urls: {
    casePreview: (caseId: number, docType: "task_pdf" | "act_excerpt_pdf" | "warning_pdf", bust?: number) =>
      `${API_BASE}/api/cases/${caseId}/preview/${docType}${bust ? `?v=${bust}` : ""}`,
    caseDownload: (
      caseId: number,
      docType:
        | "task_docx"
        | "task_pdf"
        | "act_excerpt_pdf"
        | "act_excerpt_xlsx"
        | "warning_docx"
        | "warning_pdf",
    ) => `${API_BASE}/api/cases/${caseId}/download/${docType}`,
    runJournal: (runId: number, caseIds?: number[]) => {
      const qs = caseIds?.length ? `?${caseIds.map((id) => `case_ids=${id}`).join("&")}` : "";
      return `${API_BASE}/api/runs/${runId}/journal.xlsx${qs}`;
    },
    runSummary: (runId: number, caseIds?: number[]) => {
      const qs = caseIds?.length ? `?${caseIds.map((id) => `case_ids=${id}`).join("&")}` : "";
      return `${API_BASE}/api/runs/${runId}/summary.docx${qs}`;
    },
    runAnalyticsPdf: (runId: number) => `${API_BASE}/api/runs/${runId}/analytics.pdf`,
    runExportZip: (runId: number, caseIds?: number[]) => {
      const qs = caseIds?.length ? `?${caseIds.map((id) => `case_ids=${id}`).join("&")}` : "";
      return `${API_BASE}/api/runs/${runId}/export.zip${qs}`;
    },
  },
};
