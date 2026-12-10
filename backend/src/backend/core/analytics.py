import json
import math
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Optional

import numpy as np
import openpyxl
from sklearn.ensemble import IsolationForest
from sklearn.preprocessing import StandardScaler
from sqlmodel import Session, select

from ..models import (
    Carrier,
    CarrierCase,
    InspectionRun,
    RiskLevel,
    RouteAssessment,
    parse_day_list,
)
from .parser import _clean_text, _to_int, normalize_route_number
from .pii import mask_and_call

WEEKDAY_NAMES_RU = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]


def _classify_risk_level(score: float) -> RiskLevel:
    """Переводит числовой индекс риска (0..100) в категорию светофора."""
    if score >= 75.0:
        return RiskLevel.CRITICAL
    if score >= 50.0:
        return RiskLevel.HIGH
    if score >= 25.0:
        return RiskLevel.MEDIUM
    return RiskLevel.LOW


def _monthly_rates(assessment: RouteAssessment, num_months: int) -> list[Optional[float]]:
    """Возвращает помесячные доли срывов (%) для 1..3 месяцев."""
    pairs = [
        (assessment.planned_m1, assessment.unfulfilled_m1),
        (assessment.planned_m2, assessment.unfulfilled_m2),
        (assessment.planned_m3, assessment.unfulfilled_m3),
    ][: max(1, min(3, num_months))]
    rates: list[Optional[float]] = []
    for planned, unfulfilled in pairs:
        if planned > 0:
            rates.append(round((unfulfilled / planned) * 100.0, 2))
        else:
            rates.append(None)
    return rates


def _trend_and_projection(rates: list[Optional[float]]) -> tuple[float, float]:
    """Оценивает линейный тренд срывов (% в месяц) и прогноз на следующий месяц."""
    points = [(idx, val) for idx, val in enumerate(rates) if val is not None]
    if not points:
        return 0.0, 0.0
    if len(points) == 1:
        return 0.0, round(points[0][1], 1)

    xs = np.array([p[0] for p in points], dtype=float)
    ys = np.array([p[1] for p in points], dtype=float)
    slope = float(np.polyfit(xs, ys, 1)[0])
    projected = float(np.clip(ys[-1] + slope, 0.0, 100.0))
    return round(slope, 2), round(projected, 1)


def detect_systemic_glonass_outages(
    carrier_route_days: list[tuple[str, str, list[int]]],
    *,
    min_carriers: int = 4,
) -> list[dict[str, Any]]:
    """Выявляет календарные дни синхронного провала ГЛОНАСС у многих независимых перевозчиков (признак техсбоя КТУ)."""
    day_carriers: dict[int, set[str]] = defaultdict(set)
    day_routes: dict[int, list[str]] = defaultdict(list)

    for carrier_key, route_num, days in carrier_route_days:
        for d in days:
            day_carriers[d].add(carrier_key)
            day_routes[d].append(route_num)

    if not day_carriers:
        return []

    counts_all_days = [len(day_carriers.get(d, set())) for d in range(1, 32)]
    median_bg = float(np.median(counts_all_days))

    candidates: list[dict[str, Any]] = []
    for day in range(1, 32):
        affected_carriers = len(day_carriers.get(day, set()))
        if affected_carriers >= min_carriers and affected_carriers >= max(min_carriers, median_bg * 1.8):
            candidates.append(
                {
                    "day": day,
                    "affected_carriers": affected_carriers,
                    "affected_routes": len(day_routes[day]),
                    "routes": sorted(set(day_routes[day])),
                    "median_baseline": round(median_bg, 1),
                    "hint": (
                        f"Синхронное отсутствие ГЛОНАСС {day}-го числа сразу у {affected_carriers} "
                        f"независимых перевозчиков – рекомендуется проверить наличие техсбоя КТУ (ст. 12.3)."
                    ),
                }
            )
    candidates.sort(key=lambda item: (-item["affected_carriers"], item["day"]))
    return candidates


def _build_case_summary(
    carrier: Carrier,
    case: CarrierCase,
    assessments: list[RouteAssessment],
    max_proj_pct: float,
    max_slope: float,
) -> str:
    """Формирует краткое объяснимое резюме по делу перевозчика для карточки инспектора."""
    parts: list[str] = [
        f"{carrier.name}: риск {case.risk_score:.1f}/100 ({case.risk_level}).",
        f"Проверено маршрутов: {len(assessments)}.",
    ]
    if case.has_violations:
        v_chunks: list[str] = []
        if case.violation_b_count:
            v_chunks.append(f"пп. «б» (расписание >10%): {case.violation_b_count}")
        if case.violation_v_count:
            v_chunks.append(f"пп. «в» (ГЛОНАСС): {case.violation_v_count}")
        if case.violation_d_count:
            v_chunks.append(f"пп. «д» (тарифы): {case.violation_d_count}")
        parts.append("Выявлены нарушения – " + ", ".join(v_chunks) + ".")
    else:
        parts.append("Нарушений обязательных требований не выявлено.")

    borderline_routes = [a.route_number_snapshot for a in assessments if a.is_borderline]
    if borderline_routes:
        parts.append(
            f"Пограничная зона 9–11% на маршрутах: {', '.join(borderline_routes)} (требуется проверка HITL)."
        )
    if max_slope >= 2.0:
        parts.append(
            f"Отрицательная динамика: срывы растут (+{max_slope:.1f} п.п./мес., прогноз {max_proj_pct:.1f}%)."
        )
    return " ".join(parts)


def compute_run_analytics(
    session: Session,
    run_id: int,
    *,
    persist: bool = True,
    llm_summarizer: Optional[Callable[[str], str]] = None,
) -> dict[str, Any]:
    """Выполняет ML риск-скоринг, поиск аномалий (IsolationForest + доменные правила) и готовит JSON дашборда."""
    run = session.get(InspectionRun, run_id)
    if run is None:
        raise ValueError(f"Прогон с id={run_id} не найден.")

    month_labels: list[str] = json.loads(run.month_labels_json or "[]")
    num_months = max(1, min(3, len(month_labels) or (3 if run.is_quarterly else 1)))
    if not month_labels:
        month_labels = [f"Месяц {i + 1}" for i in range(num_months)]

    cases = session.exec(
        select(CarrierCase).where(CarrierCase.run_id == run_id)
    ).all()
    if not cases:
        return {
            "run_id": run_id,
            "period_label": run.period_label,
            "kpis": {"total_cases": 0, "total_routes": 0},
            "monthly_trend": [],
            "risk_distribution": {lvl.value: 0 for lvl in RiskLevel},
            "top_violators": [],
            "carriers_breakdown": [],
            "early_warnings": [],
            "anomalies": [],
            "glonass_outage_candidates": [],
            "executive_summary": "В прогоне отсутствуют дела перевозчиков.",
        }

    carriers_by_id: dict[int, Carrier] = {}
    assessments_by_case: dict[int, list[RouteAssessment]] = {}
    all_route_rows: list[tuple[Carrier, CarrierCase, RouteAssessment]] = []

    for case in cases:
        carrier = session.get(Carrier, case.carrier_id)
        if carrier is None:
            continue
        carriers_by_id[case.carrier_id] = carrier
        rows = session.exec(
            select(RouteAssessment).where(RouteAssessment.carrier_case_id == case.id)
        ).all()
        assessments_by_case[case.id] = rows
        for row in rows:
            all_route_rows.append((carrier, case, row))

    # 1. Помесячный тренд по всему региону (для графиков Recharts)
    monthly_trend: list[dict[str, Any]] = []
    for m_idx in range(num_months):
        planned_sum = 0
        unfulfilled_sum = 0
        over_10_count = 0
        for _, _, a in all_route_rows:
            p = [a.planned_m1, a.planned_m2, a.planned_m3][m_idx]
            u = [a.unfulfilled_m1, a.unfulfilled_m2, a.unfulfilled_m3][m_idx]
            planned_sum += p
            unfulfilled_sum += u
            if p > 0 and (u / p) * 100.0 > 10.0:
                over_10_count += 1
        fail_pct = round((unfulfilled_sum / planned_sum) * 100.0, 1) if planned_sum > 0 else 0.0
        monthly_trend.append(
            {
                "month_label": month_labels[m_idx],
                "planned": planned_sum,
                "unfulfilled": unfulfilled_sum,
                "fail_pct": fail_pct,
                "routes_over_10pct": over_10_count,
            }
        )

    # 2. Тренды, прогнозы и признаки маршрутов для ML IsolationForest
    route_metrics: dict[int, dict[str, Any]] = {}
    feature_matrix: list[list[float]] = []
    feature_refs: list[tuple[Carrier, CarrierCase, RouteAssessment]] = []
    glonass_events: list[tuple[str, str, list[int]]] = []
    early_warnings: list[dict[str, Any]] = []
    anomalies: list[dict[str, Any]] = []

    for carrier, case, a in all_route_rows:
        rates = _monthly_rates(a, num_months)
        slope, projected_pct = _trend_and_projection(rates)
        eff_pct = (
            a.q_fail_pct
            if a.q_fail_pct is not None
            else (round((a.unfulfilled_effective / a.planned_total) * 100.0, 1) if a.planned_total > 0 else 0.0)
        )
        full_miss_days = parse_day_list(a.full_day_miss_days)
        glonass_days = parse_day_list(a.glonass_missing_days)
        if glonass_days:
            glonass_events.append((carrier.inn, a.route_number_snapshot, glonass_days))

        delayed_rate = (a.delayed_trips_gt10m / a.planned_total) * 100.0 if a.planned_total > 0 else 0.0
        route_metrics[a.id] = {
            "eff_pct": eff_pct,
            "slope": slope,
            "projected_pct": projected_pct,
            "full_miss_count": len(full_miss_days),
            "delayed_rate": round(delayed_rate, 2),
        }

        feature_matrix.append(
            [
                float(eff_pct),
                float(slope),
                float(a.glonass_missing_days_count),
                float(len(full_miss_days)),
                float(delayed_rate),
                math.log1p(max(0, a.planned_total)),
            ]
        )
        feature_refs.append((carrier, case, a))

        # Раннее предупреждение: ещё не превысил 10%, но тренд ведёт к пробитию порога
        if not a.violation_b and projected_pct > 10.0 and slope > 0.5:
            early_warnings.append(
                {
                    "carrier_name": carrier.name,
                    "inn": carrier.inn,
                    "route_number": a.route_number_snapshot,
                    "current_pct": eff_pct,
                    "slope_per_month": slope,
                    "projected_next_pct": projected_pct,
                    "reason": f"Тренд +{slope:.1f} п.п./мес. выводит маршрут за порог 10% (прогноз {projected_pct:.1f}%).",
                }
            )

        # Доменные аномалии
        if a.is_borderline:
            anomalies.append(
                {
                    "anomaly_type": "borderline_risk",
                    "severity": "high",
                    "carrier_name": carrier.name,
                    "inn": carrier.inn,
                    "route_number": a.route_number_snapshot,
                    "metric_value": eff_pct,
                    "explanation": (
                        f"Пограничная зона срывов ({eff_pct:.1f}% при пороге 10.0%): "
                        f"высокий риск пропуска или оспаривания – требуется HITL-проверка."
                    ),
                }
            )
        last_month_planned = [a.planned_m1, a.planned_m2, a.planned_m3][num_months - 1]
        if eff_pct >= 30.0 and a.glonass_missing_days_count == 0 and last_month_planned > 0:
            anomalies.append(
                {
                    "anomaly_type": "ghost_trips",
                    "severity": "medium",
                    "carrier_name": carrier.name,
                    "inn": carrier.inn,
                    "route_number": a.route_number_snapshot,
                    "metric_value": eff_pct,
                    "explanation": (
                        f"ГЛОНАСС передавался без сбоев (0 дн. простоя), но сорвано {eff_pct:.1f}% рейсов – "
                        f"автобусы не выходят на расписание при исправной навигации."
                    ),
                }
            )
        if eff_pct < 5.0 and a.glonass_missing_days_count >= 5:
            anomalies.append(
                {
                    "anomaly_type": "blind_operation",
                    "severity": "medium",
                    "carrier_name": carrier.name,
                    "inn": carrier.inn,
                    "route_number": a.route_number_snapshot,
                    "metric_value": a.glonass_missing_days_count,
                    "explanation": (
                        f"Низкий процент срывов ({eff_pct:.1f}%), но {a.glonass_missing_days_count} дн. "
                        f"без передачи ГЛОНАСС – вероятна неисправность или отключение навигационного блока."
                    ),
                }
            )

    # 3. ML-детектор статистических выбросов (IsolationForest)
    if len(feature_matrix) >= 8:
        X = np.array(feature_matrix, dtype=float)
        scaler = StandardScaler()
        X_scaled = scaler.fit_transform(X)
        iso = IsolationForest(
            n_estimators=100,
            contamination=0.15,
            random_state=42,
        )
        preds = iso.fit_predict(X_scaled)
        scores = -iso.decision_function(X_scaled)  # чем выше, тем аномальнее

        for idx, pred in enumerate(preds):
            if pred == -1:
                carrier, _, a = feature_refs[idx]
                m = route_metrics[a.id]
                # Определяем ведущий фактор выброса по z-score
                z = X_scaled[idx]
                factor_labels = [
                    f"доля срывов {m['eff_pct']:.1f}%",
                    f"тренд {m['slope']:+.1f} п.п./мес.",
                    f"простой ГЛОНАСС {a.glonass_missing_days_count} дн.",
                    f"дней полного срыва {m['full_miss_count']}",
                    f"доля опозданий >10 мин {m['delayed_rate']:.1f}%",
                    f"объём плана {a.planned_total} рейсов",
                ]
                top_dims = np.argsort(np.abs(z))[::-1][:2]
                drivers = "; ".join(factor_labels[d] for d in top_dims)
                anomalies.append(
                    {
                        "anomaly_type": "ml_isolation_forest",
                        "severity": "high" if scores[idx] > 0.1 else "medium",
                        "carrier_name": carrier.name,
                        "inn": carrier.inn,
                        "route_number": a.route_number_snapshot,
                        "anomaly_score": round(float(scores[idx]), 3),
                        "explanation": f"Статистический выброс IsolationForest ({drivers}).",
                    }
                )

    # 4. Композитный риск-скор на уровне CarrierCase и запись в БД
    risk_distribution: dict[str, int] = {lvl.value: 0 for lvl in RiskLevel}
    scored_cases: list[dict[str, Any]] = []

    for case in cases:
        carrier = carriers_by_id.get(case.carrier_id)
        if carrier is None:
            continue
        rows = assessments_by_case.get(case.id, [])
        if not rows:
            case.risk_score = 0.0
            case.risk_level = RiskLevel.LOW
            case.ai_summary = f"{carrier.name}: маршруты в выгрузке отсутствуют."
            risk_distribution[RiskLevel.LOW.value] += 1
            if persist:
                session.add(case)
            continue

        eff_pcts = [route_metrics[a.id]["eff_pct"] for a in rows]
        slopes = [route_metrics[a.id]["slope"] for a in rows]
        projs = [route_metrics[a.id]["projected_pct"] for a in rows]
        glonass_max = max(a.glonass_missing_days_count for a in rows)
        full_miss_max = max(route_metrics[a.id]["full_miss_count"] for a in rows)
        delayed_max_rate = max(route_metrics[a.id]["delayed_rate"] for a in rows)

        total_planned = sum(a.planned_total for a in rows)
        total_unfulfilled = sum(a.unfulfilled_effective for a in rows)
        total_delayed = sum(a.delayed_trips_gt10m for a in rows)
        weighted_fail = (total_unfulfilled / total_planned) * 100.0 if total_planned > 0 else 0.0
        max_fail = max(eff_pcts)
        max_slope = max(slopes)
        max_proj = max(projs)

        carrier_monthly: list[dict[str, Any]] = []
        for m_idx in range(num_months):
            p_sum = sum([a.planned_m1, a.planned_m2, a.planned_m3][m_idx] for a in rows)
            u_sum = sum([a.unfulfilled_m1, a.unfulfilled_m2, a.unfulfilled_m3][m_idx] for a in rows)
            f_pct = round((u_sum / p_sum) * 100.0, 1) if p_sum > 0 else 0.0
            carrier_monthly.append(
                {
                    "month_label": month_labels[m_idx],
                    "planned": p_sum,
                    "unfulfilled": u_sum,
                    "fail_pct": f_pct,
                }
            )

        carrier_routes_detail = [
            {
                "route_number": a.route_number_snapshot,
                "route_name": a.route_name_snapshot or "",
                "planned_m1": a.planned_m1,
                "planned_m2": a.planned_m2,
                "planned_m3": a.planned_m3,
                "unfulfilled_m1": a.unfulfilled_m1,
                "unfulfilled_m2": a.unfulfilled_m2,
                "unfulfilled_m3": a.unfulfilled_m3,
                "planned_total": a.planned_total,
                "unfulfilled_effective": a.unfulfilled_effective,
                "fail_pct": route_metrics[a.id]["eff_pct"],
                "glonass_days": ",".join(str(d) for d in parse_day_list(a.glonass_missing_days)),
                "glonass_count": a.glonass_missing_days_count,
                "full_day_miss_days": ",".join(str(d) for d in parse_day_list(a.full_day_miss_days)),
                "delayed_trips_gt10m": a.delayed_trips_gt10m,
                "violation_b": a.violation_b,
                "violation_v": a.violation_v,
                "violation_d": a.violation_d,
                "is_borderline": a.is_borderline,
            }
            for a in sorted(rows, key=lambda item: item.route_number_snapshot)
        ]

        # Объяснимая аддитивная шкала 0..100
        fail_component = min(40.0, (0.65 * max_fail + 0.35 * weighted_fail) * 0.45)
        trend_component = min(15.0, max(0.0, max_slope) * 1.5)
        glonass_component = min(25.0, (glonass_max / 30.0) * 25.0)
        ops_component = min(10.0, full_miss_max * 0.5 + delayed_max_rate * 0.25)
        systemic_component = min(
            10.0,
            (3.0 if case.violation_b_count > 0 else 0.0)
            + (3.0 if case.violation_v_count > 0 else 0.0)
            + (2.0 if case.violation_d_count > 0 else 0.0)
            + (2.0 if (case.violation_b_count + case.violation_v_count) >= 2 else 0.0),
        )

        # Если нарушений нет, но есть риск – ограничиваем верхнюю границу чтобы чистые перевозчики не попадали в HIGH
        raw_score = fail_component + trend_component + glonass_component + ops_component + systemic_component
        if not case.has_violations:
            raw_score = min(raw_score, 24.9)

        case.risk_score = round(min(100.0, max(0.0, raw_score)), 1)
        case.risk_level = _classify_risk_level(case.risk_score)
        case.ai_summary = _build_case_summary(carrier, case, rows, max_proj, max_slope)
        risk_distribution[case.risk_level.value] += 1

        if persist:
            session.add(case)

        scored_cases.append(
            {
                "case_id": case.id,
                "task_number": case.task_number,
                "carrier_name": carrier.name,
                "inn": carrier.inn,
                "routes_count": len(rows),
                "has_violations": case.has_violations,
                "violation_b_count": case.violation_b_count,
                "violation_v_count": case.violation_v_count,
                "violation_d_count": case.violation_d_count,
                "needs_attention": case.needs_attention,
                "risk_score": case.risk_score,
                "risk_level": case.risk_level.value,
                "planned_total": total_planned,
                "unfulfilled_total": total_unfulfilled,
                "weighted_fail_pct": round(weighted_fail, 1),
                "max_fail_pct": round(max_fail, 1),
                "max_glonass_days": glonass_max,
                "delayed_total": total_delayed,
                "ai_summary": case.ai_summary,
                "monthly_trend": carrier_monthly,
                "routes": carrier_routes_detail,
            }
        )

    if persist:
        session.commit()

    scored_cases.sort(key=lambda item: (-item["risk_score"], item["carrier_name"]))
    glonass_outages = detect_systemic_glonass_outages(glonass_events)

    cases_with_violations = sum(1 for c in cases if c.has_violations)
    cases_needing_attention = sum(1 for c in cases if c.needs_attention)
    routes_with_b = sum(1 for _, _, a in all_route_rows if a.violation_b)
    routes_with_v = sum(1 for _, _, a in all_route_rows if a.violation_v)
    borderline_list = [
        f"№ {a.route_number_snapshot} ({carrier.name}, {a.q_fail_pct}%)"
        for carrier, _, a in all_route_rows
        if a.is_borderline
    ]

    # 5. Управленческое резюме (детерминированная основа + опциональный LLM через PiiMasker)
    top3_str = ", ".join(
        f"{item['carrier_name']} ({item['risk_score']}/100)" for item in scored_cases[:3]
    )
    summary_lines = [
        f"Период: {run.period_label}. Проверено {len(cases)} перевозчиков ({len(all_route_rows)} маршрутов НР).",
        f"Нарушения выявлены у {cases_with_violations} из {len(cases)} перевозчиков "
        f"(пп. «б» >10%: {routes_with_b} маршр.; пп. «в» ГЛОНАСС: {routes_with_v} маршр.).",
        f"Дел, требующих внимания инспектора (HITL): {cases_needing_attention}.",
        f"Топ-3 по индексу риска: {top3_str}.",
    ]
    if borderline_list:
        summary_lines.append("Пограничная зона 9–11%: " + "; ".join(borderline_list) + ".")
    if glonass_outages:
        days_str = ", ".join(f"{o['day']}-е ({o['affected_carriers']} перев.)" for o in glonass_outages[:3])
        summary_lines.append(f"Потенциальные системные сбои ГЛОНАСС КТУ: {days_str}.")

    executive_summary = "\n".join(summary_lines)
    if llm_summarizer is not None:
        known_names = [
            c.director for c in carriers_by_id.values() if c.director
        ]
        executive_summary, _ = mask_and_call(
            executive_summary,
            llm_summarizer,
            known_names=known_names,
        )

    return {
        "run_id": run_id,
        "period_label": run.period_label,
        "kpis": {
            "total_cases": len(cases),
            "total_routes": len(all_route_rows),
            "cases_with_violations": cases_with_violations,
            "cases_needing_attention": cases_needing_attention,
            "routes_violation_b": routes_with_b,
            "routes_violation_v": routes_with_v,
            "early_warnings_count": len(early_warnings),
            "anomalies_count": len(anomalies),
        },
        "monthly_trend": monthly_trend,
        "risk_distribution": risk_distribution,
        "top_violators": scored_cases[:10],
        "carriers_breakdown": scored_cases,
        "early_warnings": early_warnings,
        "anomalies": anomalies,
        "glonass_outage_candidates": glonass_outages,
        "executive_summary": executive_summary,
    }


def analyze_daily_krai_sheet(
    xlsm_path: Path | str,
    *,
    filter_route_numbers: Optional[set[str]] = None,
) -> dict[str, Any]:
    """Анализирует подённый лист 'Край' (1 322 строки из майского .xlsm): профиль по дням недели, пики сбоев и пассажиропоток."""
    wb = openpyxl.load_workbook(xlsm_path, data_only=True, read_only=True)
    try:
        if "Край" not in wb.sheetnames:
            raise ValueError(f"В файле {Path(xlsm_path).name} отсутствует лист 'Край'.")
        ws = wb["Край"]

        date_columns: list[tuple[int, date]] = []
        weekday_stats: dict[int, dict[str, int]] = {
            wd: {"planned": 0, "executed": 0, "no_glonass": 0, "passengers": 0}
            for wd in range(7)
        }
        daily_stats: dict[date, dict[str, int]] = {}
        route_agg: dict[tuple[str, str], dict[str, Any]] = {}

        row_iter = ws.iter_rows(min_row=1, max_col=40, values_only=True)
        _row1 = next(row_iter, None)
        row2 = next(row_iter, None)
        if row2 is None:
            return {"routes_analyzed": 0, "weekday_profile": [], "daily_peaks": [], "high_impact_routes": []}

        for col_idx, val in enumerate(row2):
            if isinstance(val, datetime):
                d = val.date()
                date_columns.append((col_idx, d))
                daily_stats[d] = {"planned": 0, "executed": 0, "no_glonass": 0, "passengers": 0}
            elif isinstance(val, date):
                date_columns.append((col_idx, val))
                daily_stats[val] = {"planned": 0, "executed": 0, "no_glonass": 0, "passengers": 0}

        metric_map = {
            "план": "planned",
            "выполнено": "executed",
            "без навигации": "no_glonass",
            "пассажиров": "passengers",
        }

        for row in row_iter:
            if len(row) < 6:
                continue
            metric_raw = (_clean_text(row[4]) or "").lower()
            metric_key = metric_map.get(metric_raw)
            if not metric_key:
                continue

            route_norm = normalize_route_number(row[1])
            if not route_norm or route_norm in {"ВСЕ", "ИТОГО", "ВСЕГО"}:
                continue
            if filter_route_numbers is not None and route_norm not in filter_route_numbers:
                continue

            carrier_raw = _clean_text(row[3]) or "Не указан"
            if carrier_raw.lower().startswith("все перевозчики"):
                continue
            route_name = _clean_text(row[2]) or ""
            r_bucket = route_agg.setdefault(
                (route_norm, carrier_raw),
                {
                    "route_number": route_norm,
                    "route_name": route_name,
                    "carrier_name": carrier_raw,
                    "planned": 0,
                    "executed": 0,
                    "no_glonass": 0,
                    "passengers": 0,
                },
            )

            for col_idx, d in date_columns:
                if col_idx >= len(row):
                    continue
                val = max(0, _to_int(row[col_idx]))
                if val == 0:
                    continue
                weekday_stats[d.weekday()][metric_key] += val
                daily_stats[d][metric_key] += val
                r_bucket[metric_key] += val

        weekday_profile: list[dict[str, Any]] = []
        for wd in range(7):
            st = weekday_stats[wd]
            planned = st["planned"]
            unfulfilled = max(0, planned - st["executed"])
            fail_pct = round((unfulfilled / planned) * 100.0, 1) if planned > 0 else 0.0
            weekday_profile.append(
                {
                    "weekday": WEEKDAY_NAMES_RU[wd],
                    "planned": planned,
                    "executed": st["executed"],
                    "unfulfilled": unfulfilled,
                    "fail_pct": fail_pct,
                    "no_glonass_trips": st["no_glonass"],
                    "passengers": st["passengers"],
                }
            )

        daily_peaks: list[dict[str, Any]] = []
        for d, st in sorted(daily_stats.items()):
            planned = st["planned"]
            unfulfilled = max(0, planned - st["executed"])
            fail_pct = round((unfulfilled / planned) * 100.0, 1) if planned > 0 else 0.0
            daily_peaks.append(
                {
                    "date": d.isoformat(),
                    "weekday": WEEKDAY_NAMES_RU[d.weekday()],
                    "planned": planned,
                    "unfulfilled": unfulfilled,
                    "fail_pct": fail_pct,
                    "no_glonass_trips": st["no_glonass"],
                    "passengers": st["passengers"],
                }
            )
        daily_peaks.sort(key=lambda item: (-item["fail_pct"], -item["no_glonass_trips"]))

        high_impact_routes: list[dict[str, Any]] = []
        for bucket in route_agg.values():
            planned = bucket["planned"]
            if planned <= 0:
                continue
            unfulfilled = max(0, planned - bucket["executed"])
            fail_pct = round((unfulfilled / planned) * 100.0, 1)
            if fail_pct > 10.0 or bucket["no_glonass"] > 0:
                high_impact_routes.append(
                    {
                        **bucket,
                        "unfulfilled": unfulfilled,
                        "fail_pct": fail_pct,
                    }
                )
        high_impact_routes.sort(
            key=lambda item: (-item["passengers"] * (item["fail_pct"] / 100.0), -item["fail_pct"])
        )

        return {
            "source_file": Path(xlsm_path).name,
            "routes_analyzed": len(route_agg),
            "weekday_profile": weekday_profile,
            "daily_peaks": daily_peaks[:10],
            "high_impact_routes": high_impact_routes[:10],
        }
    finally:
        wb.close()


def compare_runs(
    session: Session,
    run_a_id: int,
    run_b_id: int,
) -> dict[str, Any]:
    """Сравнивает два прогона (например, Q2 и Q3) по ИНН: кто исправился после предостережения, а кто ухудшил показатели."""
    run_a = session.get(InspectionRun, run_a_id)
    run_b = session.get(InspectionRun, run_b_id)
    if run_a is None or run_b is None:
        raise ValueError("Один или оба прогона для сравнения не найдены.")

    def _collect(run_id: int) -> dict[str, dict[str, Any]]:
        cases = session.exec(
            select(CarrierCase).where(CarrierCase.run_id == run_id)
        ).all()
        result: dict[str, dict[str, Any]] = {}
        for case in cases:
            carrier = session.get(Carrier, case.carrier_id)
            if carrier is None:
                continue
            rows = session.exec(
                select(RouteAssessment).where(RouteAssessment.carrier_case_id == case.id)
            ).all()
            max_fail = max(
                (
                    a.q_fail_pct
                    if a.q_fail_pct is not None
                    else (
                        round((a.unfulfilled_effective / a.planned_total) * 100.0, 1)
                        if a.planned_total > 0
                        else 0.0
                    )
                )
                for a in rows
            ) if rows else 0.0
            max_glonass = max((a.glonass_missing_days_count for a in rows), default=0)
            result[carrier.inn] = {
                "case_id": case.id,
                "carrier_name": carrier.name,
                "full_name": carrier.full_name,
                "has_violations": case.has_violations,
                "violation_b_count": case.violation_b_count,
                "violation_v_count": case.violation_v_count,
                "risk_score": float(case.risk_score or 0.0),
                "risk_level": case.risk_level.value if case.risk_level else None,
                "max_fail_pct": round(float(max_fail), 1),
                "max_glonass_days": max_glonass,
                "routes_count": len(rows),
            }
        return result

    map_a = _collect(run_a_id)
    map_b = _collect(run_b_id)
    common_inns = sorted(set(map_a.keys()) & set(map_b.keys()))

    counts = {
        "resolved": 0,
        "improved": 0,
        "clean_both": 0,
        "persistent_violation": 0,
        "worsened": 0,
        "new_violation": 0,
    }
    items: list[dict[str, Any]] = []

    for inn in common_inns:
        a = map_a[inn]
        b = map_b[inn]
        risk_delta = round(b["risk_score"] - a["risk_score"], 1)
        fail_delta = round(b["max_fail_pct"] - a["max_fail_pct"], 1)
        glonass_delta = b["max_glonass_days"] - a["max_glonass_days"]

        if not a["has_violations"] and not b["has_violations"]:
            status = "clean_both"
        elif a["has_violations"] and not b["has_violations"]:
            status = "resolved"
        elif not a["has_violations"] and b["has_violations"]:
            status = "new_violation"
        elif risk_delta <= -5.0 or fail_delta <= -5.0:
            status = "improved"
        elif risk_delta >= 5.0 or fail_delta >= 5.0:
            status = "worsened"
        else:
            status = "persistent_violation"

        counts[status] += 1
        items.append(
            {
                "inn": inn,
                "carrier_name": b["carrier_name"],
                "full_name": b["full_name"],
                "case_id_a": a["case_id"],
                "case_id_b": b["case_id"],
                "dynamics_status": status,
                "has_violations_a": a["has_violations"],
                "has_violations_b": b["has_violations"],
                "risk_score_a": a["risk_score"],
                "risk_score_b": b["risk_score"],
                "risk_delta": risk_delta,
                "max_fail_a": a["max_fail_pct"],
                "max_fail_b": b["max_fail_pct"],
                "max_fail_delta": fail_delta,
                "glonass_days_a": a["max_glonass_days"],
                "glonass_days_b": b["max_glonass_days"],
                "glonass_days_delta": glonass_delta,
            }
        )

    items.sort(key=lambda x: (-x["risk_delta"], -x["risk_score_b"]))
    narrative = (
        f"Сравнение «{run_a.period_label}» → «{run_b.period_label}» по {len(common_inns)} перевозчикам: "
        f"полностью исправились – {counts['resolved']}, улучшили показатели – {counts['improved']}, "
        f"без нарушений в обоих периодах – {counts['clean_both']}, "
        f"хронические нарушители – {counts['persistent_violation']}, "
        f"ухудшили показатели – {counts['worsened']}, новые нарушители – {counts['new_violation']}."
    )

    return {
        "run_a": {"id": run_a.id, "period_label": run_a.period_label},
        "run_b": {"id": run_b.id, "period_label": run_b.period_label},
        "summary": {
            "carriers_compared": len(common_inns),
            **counts,
        },
        "narrative": narrative,
        "items": items,
    }

