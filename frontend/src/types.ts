export type RiskLevel = "low" | "medium" | "high" | "critical";
export type HitlStatus = "pending" | "confirmed" | "overridden";
export type RouteMapStatus =
  | "violation_both"
  | "violation_b"
  | "violation_v"
  | "borderline"
  | "clean"
  | "unassigned"
  | "no_data";

export interface Carrier {
  id: number;
  inn: string;
  ogrn: string | null;
  name: string;
  full_name: string | null;
  director: string | null;
  address: string | null;
  email: string | null;
  phone: string | null;
  carrier_type: "ip" | "legal_entity";
  aliases: string[];
  routes_count?: number;
}

export interface KtuLetterRef {
  month: string;
  date: string;
  number: string;
}

export interface UnmatchedRow {
  route_number_norm: string;
  ktu_carrier_raw: string;
  method: string;
  confidence: number;
  note: string | null;
  months: Array<{
    month: string;
    file: string;
    row: number;
    planned: number;
    unfulfilled: number;
    glonass: string;
  }>;
}

export interface InspectionRun {
  id: number;
  period_label: string;
  report_year: number;
  report_month: number;
  is_quarterly: boolean;
  month_labels: string[];
  ktu_letters: KtuLetterRef[];
  status: string;
  created_at: string;
  cases_total: number;
  cases_with_violations: number;
  cases_needing_attention: number;
  unmatched_count: number;
  unmatched_rows: UnmatchedRow[];
  plan_case_ids?: number[];
}

export interface SourceTraceKtuRow {
  month: string;
  file: string;
  row: number;
  ktu_carrier_raw: string;
  planned: number;
  unfulfilled: number;
  glonass_missing_days: string;
  full_day_miss_days: string;
  delayed_trips_gt10m: number;
}

export interface RouteAssessment {
  id: number;
  route_id: number | null;
  route_number: string;
  route_name: string | null;
  ktu_carrier_raw: string | null;
  match_confidence: number;
  match_method: string;
  planned_m1: number;
  planned_m2: number;
  planned_m3: number;
  unfulfilled_m1: number;
  unfulfilled_m2: number;
  unfulfilled_m3: number;
  excused_trips_hitl: number;
  excused_reason: string | null;
  planned_total: number;
  unfulfilled_effective: number;
  q_fail_pct: number | null;
  is_borderline: boolean;
  violation_b: boolean;
  glonass_missing_days: string | null;
  glonass_missing_days_list: number[];
  glonass_missing_days_count: number;
  violation_v: boolean;
  violation_d: boolean;
  tariff_violation_text: string | null;
  full_day_miss_days: string | null;
  delayed_trips_gt10m: number;
  source_trace: {
    reestr_row?: number | null;
    match_note?: string | null;
    ktu_rows?: SourceTraceKtuRow[];
  };
}

export interface TariffAnalysis {
  route_numbers: string[];
  submission_date: string | null;
  effective_date: string | null;
  notice_days: number | null;
  shortfall_days: number;
  violation_d: boolean;
  form_compliant_hint: boolean;
  old_tariff_rub: number | null;
  new_tariff_rub: number | null;
  legal_summary: string;
  used_llm_fallback: boolean;
  pii_masked_count: number;
}

export interface CarrierCaseSummary {
  id: number;
  run_id: number;
  journal_seq: number | null;
  task_number: string | null;
  approval_date: string | null;
  inspection_date: string | null;
  act_date: string | null;
  act_number: string | null;
  warning_date: string | null;
  warning_number: string | null;
  match_confidence: number;
  needs_attention: boolean;
  has_violations: boolean;
  violation_b_count: number;
  violation_v_count: number;
  violation_d_count: number;
  hitl_status: HitlStatus;
  hitl_note: string | null;
  hitl_updated_at: string | null;
  tariff_violation: TariffAnalysis | null;
  risk_score: number | null;
  risk_level: RiskLevel | null;
  ai_summary: string | null;
  routes_count: number;
  route_numbers?: string[];
  borderline_routes: string[];
  carrier: Carrier;
}

export interface CarrierCaseDetail extends CarrierCaseSummary {
  month_labels: string[];
  is_quarterly: boolean;
  period_label: string;
  routes: RouteAssessment[];
  erknm_excerpt_text: string;
  warning_text: string;
}

export interface MapWaypoint {
  name: string;
  key: string;
  lat: number;
  lon: number;
}

export interface MapRouteAssessment {
  id: number;
  planned_m1: number;
  planned_m2: number;
  planned_m3: number;
  unfulfilled_m1: number;
  unfulfilled_m2: number;
  unfulfilled_m3: number;
  planned_total: number;
  unfulfilled_effective: number;
  excused_trips_hitl: number;
  q_fail_pct: number | null;
  is_borderline: boolean;
  violation_b: boolean;
  violation_v: boolean;
  violation_d: boolean;
  glonass_missing_days: string | null;
  glonass_missing_days_list: number[];
  glonass_missing_days_count: number;
  delayed_trips_gt10m: number;
  match_confidence: number;
  match_method: string;
}

export interface MapRouteItem {
  id: number;
  route_number: string;
  base_number: string;
  corridor_key: string;
  route_name: string;
  length_km: number | null;
  routed_distance_km?: number | null;
  is_road_routed?: boolean;
  stops: string[];
  stops_count: number;
  roads_raw: string | null;
  waypoints: MapWaypoint[];
  coordinates: [number, number][];
  is_suspended: boolean;
  permit_valid_until: string | null;
  carrier_id: number | null;
  carrier_name: string | null;
  carrier_full_name: string | null;
  carrier_inn: string | null;
  carrier_type: "ip" | "legal_entity" | null;
  status: RouteMapStatus;
  case_id: number | null;
  task_number: string | null;
  hitl_status: HitlStatus | null;
  risk_score: number | null;
  risk_level: RiskLevel | null;
  assessment: MapRouteAssessment | null;
}

export interface MapCorridor {
  corridor_key: string;
  base_number: string;
  route_name: string;
  length_km: number | null;
  coordinates: [number, number][];
  waypoints: MapWaypoint[];
  stops: string[];
  worst_status: RouteMapStatus;
  route_numbers: string[];
  routes: MapRouteItem[];
}

export interface MapCarrierOption {
  id: number;
  name: string;
  full_name: string | null;
  inn: string;
  carrier_type: "ip" | "legal_entity";
  case_id: number | null;
  has_violations: boolean;
  risk_score: number | null;
  risk_level: RiskLevel | null;
  routes_count: number;
  violations_count: number;
}

export interface MapHub {
  key: string;
  name: string;
  lat: number;
  lon: number;
  routes_count: number;
  violations_count: number;
}

export interface MapPayload {
  run_id: number | null;
  period_label: string;
  month_labels: string[];
  is_quarterly: boolean;
  summary: {
    routes_total: number;
    corridors_total: number;
    mapped_routes: number;
    road_routed_routes?: number;
    status_counts: Record<string, number>;
  };
  carriers: MapCarrierOption[];
  corridors: MapCorridor[];
  routes: MapRouteItem[];
  hubs: MapHub[];
}

export interface RunAnalytics {
  run_id: number;
  period_label: string;
  kpis: {
    total_cases: number;
    total_routes: number;
    cases_with_violations: number;
    cases_needing_attention: number;
    routes_violation_b: number;
    routes_violation_v: number;
    early_warnings_count: number;
    anomalies_count: number;
  };
  monthly_trend: Array<{
    month_label: string;
    planned: number;
    unfulfilled: number;
    fail_pct: number;
    routes_over_10pct: number;
  }>;
  risk_distribution: Record<RiskLevel, number>;
  top_violators: Array<{
    case_id: number;
    task_number: string | null;
    carrier_name: string;
    inn: string;
    routes_count: number;
    has_violations: boolean;
    violation_b_count: number;
    violation_v_count: number;
    violation_d_count: number;
    needs_attention: boolean;
    risk_score: number;
    risk_level: RiskLevel;
    max_fail_pct: number;
    max_glonass_days: number;
    ai_summary: string;
  }>;
  early_warnings: Array<{
    carrier_name: string;
    inn: string;
    route_number: string;
    current_pct: number;
    slope_per_month: number;
    projected_next_pct: number;
    reason: string;
  }>;
  anomalies: Array<{
    anomaly_type: string;
    severity: string;
    carrier_name: string;
    inn: string;
    route_number: string;
    metric_value?: number;
    anomaly_score?: number;
    explanation: string;
  }>;
  carriers_breakdown?: CarrierAnalyticsItem[];
  glonass_outage_candidates: Array<{
    day: number;
    affected_carriers: number;
    affected_routes: number;
    routes: string[];
    median_baseline: number;
    hint: string;
  }>;
  executive_summary: string;
  daily_krai?: {
    source_file: string;
    routes_analyzed: number;
    weekday_profile: Array<{
      weekday: string;
      planned: number;
      executed: number;
      unfulfilled: number;
      fail_pct: number;
      no_glonass_trips: number;
      passengers: number;
    }>;
    daily_peaks: Array<{
      date: string;
      weekday: string;
      planned: number;
      unfulfilled: number;
      fail_pct: number;
      no_glonass_trips: number;
      passengers: number;
    }>;
    high_impact_routes: Array<{
      route_number: string;
      route_name: string;
      carrier_name: string;
      planned: number;
      executed: number;
      unfulfilled: number;
      fail_pct: number;
      no_glonass: number;
      passengers: number;
    }>;
  };
}

export interface CarrierAnalyticsRoute {
  route_number: string;
  route_name: string;
  planned_m1: number;
  planned_m2: number;
  planned_m3: number;
  unfulfilled_m1: number;
  unfulfilled_m2: number;
  unfulfilled_m3: number;
  planned_total: number;
  unfulfilled_effective: number;
  fail_pct: number;
  glonass_days: string;
  glonass_count: number;
  full_day_miss_days: string;
  delayed_trips_gt10m: number;
  violation_b: boolean;
  violation_v: boolean;
  violation_d: boolean;
  is_borderline: boolean;
}

export interface CarrierAnalyticsItem {
  case_id: number;
  task_number: string | null;
  carrier_name: string;
  inn: string;
  routes_count: number;
  has_violations: boolean;
  violation_b_count: number;
  violation_v_count: number;
  violation_d_count: number;
  needs_attention: boolean;
  risk_score: number;
  risk_level: RiskLevel;
  planned_total: number;
  unfulfilled_total: number;
  weighted_fail_pct: number;
  max_fail_pct: number;
  max_glonass_days: number;
  delayed_total: number;
  ai_summary: string | null;
  monthly_trend: Array<{
    month_label: string;
    planned: number;
    unfulfilled: number;
    fail_pct: number;
  }>;
  routes: CarrierAnalyticsRoute[];
}

export interface RunComparison {
  run_a: { id: number; period_label: string };
  run_b: { id: number; period_label: string };
  summary: {
    carriers_compared: number;
    resolved: number;
    improved: number;
    clean_both: number;
    persistent_violation: number;
    worsened: number;
    new_violation: number;
  };
  narrative: string;
  items: Array<{
    inn: string;
    carrier_name: string;
    full_name: string | null;
    case_id_a: number;
    case_id_b: number;
    dynamics_status:
      | "resolved"
      | "improved"
      | "clean_both"
      | "persistent_violation"
      | "worsened"
      | "new_violation";
    has_violations_a: boolean;
    has_violations_b: boolean;
    risk_score_a: number;
    risk_score_b: number;
    risk_delta: number;
    max_fail_a: number;
    max_fail_b: number;
    max_fail_delta: number;
    glonass_days_a: number;
    glonass_days_b: number;
    glonass_days_delta: number;
  }>;
}

export interface RegistrySyncLogItem {
  id: number;
  source_name: string;
  file_hash: string;
  status: string;
  routes_total: number;
  routes_added: number;
  routes_updated: number;
  routes_owner_changed: number;
  routes_unassigned: number;
  carriers_added: number;
  carriers_updated: number;
  diff: {
    message?: string;
    added_routes?: string[];
    added_carriers_inns?: string[];
    owner_changed?: Array<{
      route_number: string;
      old_inn: string | null;
      old_carrier: string | null;
      new_inn: string | null;
      new_carrier: string | null;
    }>;
    unassigned_routes?: string[];
  };
  synced_at: string;
}

export interface RegistryRouteItem {
  id: number;
  registry_number: string | null;
  route_number: string;
  route_name: string;
  carrier_id: number | null;
  carrier_name: string | null;
  carrier_inn: string | null;
  permit_valid_text: string | null;
  permit_valid_until: string | null;
  is_suspended: boolean;
  suspension_info: string | null;
  length_km: number | null;
  source_row: number | null;
}

export interface SavedJournalInfo {
  exists: boolean;
  filename: string | null;
  entries_count: number;
  last_seq: number;
  next_task_number: string;
}

export interface RegistrySnapshot {
  summary: {
    carriers_total: number;
    routes_total: number;
    routes_unassigned: number;
    routes_suspended: number;
    permits_expiring_180d: number;
  };
  saved_journal?: SavedJournalInfo;
  last_sync: RegistrySyncLogItem | null;
  sync_history: RegistrySyncLogItem[];
  alerts: {
    unassigned_routes: RegistryRouteItem[];
    expiring_permits: RegistryRouteItem[];
    suspended_routes: RegistryRouteItem[];
  };
  carriers: Carrier[];
  routes: RegistryRouteItem[];
}

export interface ControlPlanResult {
  run_id: number;
  source_file: string;
  start_date: string | null;
  end_date: string | null;
  check_quarterly: boolean;
  check_glonass: boolean;
  check_tariffs: boolean;
  matched_case_ids: number[];
  missing_inns: string[];
  scheduled_items: Array<{
    case_id: number;
    journal_seq: number | null;
    task_number: string | null;
    approval_date: string | null;
    inspection_date: string | null;
  }>;
}
