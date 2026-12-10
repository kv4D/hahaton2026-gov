import tempfile
import unittest
from pathlib import Path

from sqlmodel import Session, select

from backend.core.analytics import (
    analyze_daily_krai_sheet,
    compare_runs,
    compute_run_analytics,
    detect_systemic_glonass_outages,
)
from backend.core.parser import ingest_inspection_run
from backend.db import create_db_and_tables, create_db_engine
from backend.models import Carrier, CarrierCase, RiskLevel

REPO_ROOT = Path(__file__).resolve().parents[2]
CASE_DOCS_DIR = REPO_ROOT / "docs" / "Министерство транспорта кейс2"
REGISTRY_FILE = CASE_DOCS_DIR / "reestr_mezhmun_marshrut_24.xlsx"
KTU_DIR = CASE_DOCS_DIR / "Сведения о перевозчиках" / "месячные"
KTU_APRIL = KTU_DIR / "за месяц (Апрель).xlsm"
KTU_MAY = KTU_DIR / "за месяц (Май).xlsm"
KTU_JUNE = KTU_DIR / "за месяц (Июнь).xlsm"
KTU_JULY = KTU_DIR / "за месяц (Июль).xlsm"
KTU_AUGUST = KTU_DIR / "за месяц (Август).xlsm"
KTU_SEPTEMBER = KTU_DIR / "за месяц (Сентябрь).xlsm"
JOURNAL_FILE = CASE_DOCS_DIR / "К кейсу 2 — Журнал заданий.xlsx"


class AnalyticsAndMLTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self._tmpdir = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmpdir.name) / "analytics.db"
        self.engine = create_db_engine(f"sqlite:///{self.db_path}")
        create_db_and_tables(self.engine)

    def tearDown(self) -> None:
        self.engine.dispose()
        self._tmpdir.cleanup()

    def test_detect_systemic_glonass_outages_identifies_synchronous_spike(self) -> None:
        # 5 независимых перевозчиков провалились в 17-й день, при фоне 0..1 в остальные дни
        carrier_days = [
            ("inn1", "501", [17]),
            ("inn2", "502", [17, 18]),
            ("inn3", "503", [17]),
            ("inn4", "504", [3, 17]),
            ("inn5", "505", [17]),
        ]
        outages = detect_systemic_glonass_outages(carrier_days, min_carriers=4)
        self.assertEqual(len(outages), 1)
        self.assertEqual(outages[0]["day"], 17)
        self.assertEqual(outages[0]["affected_carriers"], 5)

    def test_compute_run_analytics_scores_all_20_q2_cases_and_finds_anomalies(self) -> None:
        with Session(self.engine) as session:
            ingest_res = ingest_inspection_run(
                session=session,
                registry_path=REGISTRY_FILE,
                ktu_paths=[KTU_APRIL, KTU_MAY, KTU_JUNE],
                journal_path=JOURNAL_FILE,
            )
            analytics = compute_run_analytics(session, ingest_res.run.id)

            # 1. Проверим общую сводку и помесячный тренд Апр–Май–Июнь
            self.assertEqual(analytics["kpis"]["total_cases"], 20)
            self.assertEqual(analytics["kpis"]["total_routes"], 50)
            self.assertEqual(len(analytics["monthly_trend"]), 3)
            self.assertEqual(
                [m["month_label"] for m in analytics["monthly_trend"]],
                ["Апрель 2026", "Май 2026", "Июнь 2026"],
            )
            for m in analytics["monthly_trend"]:
                self.assertGreater(m["planned"], 0)

            # 2. Все 20 дел в БД получили risk_score (0..100), risk_level и ai_summary
            cases = session.exec(
                select(CarrierCase).where(CarrierCase.run_id == ingest_res.run.id)
            ).all()
            cases_by_inn: dict[str, CarrierCase] = {}
            for c in cases:
                self.assertIsNotNone(c.risk_score)
                self.assertGreaterEqual(c.risk_score, 0.0)
                self.assertLessEqual(c.risk_score, 100.0)
                self.assertIsNotNone(c.risk_level)
                self.assertTrue(c.ai_summary)
                carrier = session.get(Carrier, c.carrier_id)
                assert carrier is not None
                cases_by_inn[carrier.inn] = c

            # Козычев (100% срывов + 30 дн ГЛОНАСС) должен иметь CRITICAL риск,
            # а Никитин (0 нарушений) – LOW риск
            self.assertEqual(cases_by_inn["240300195915"].risk_level, RiskLevel.CRITICAL)
            self.assertEqual(cases_by_inn["246300046600"].risk_level, RiskLevel.LOW)
            self.assertGreater(
                cases_by_inn["240300195915"].risk_score,
                cases_by_inn["246300046600"].risk_score,
            )

            # 3. ML-детектор (IsolationForest) + доменные правила нашли аномалии, вкл. пограничную Юрьеву
            self.assertGreater(len(analytics["anomalies"]), 0)
            anomaly_types = {a["anomaly_type"] for a in analytics["anomalies"]}
            self.assertIn("ml_isolation_forest", anomaly_types)
            self.assertIn("borderline_risk", anomaly_types)

            # 4. Управленческое резюме непустое и содержит ключевые факты
            self.assertIn("20", analytics["executive_summary"])
            self.assertIn("612", analytics["executive_summary"])

    def test_analyze_daily_krai_sheet_computes_weekday_profile_and_passengers(self) -> None:
        krai = analyze_daily_krai_sheet(KTU_MAY)

        self.assertGreater(krai["routes_analyzed"], 50)
        self.assertEqual(len(krai["weekday_profile"]), 7)
        weekdays = [w["weekday"] for w in krai["weekday_profile"]]
        self.assertEqual(weekdays, ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"])

        total_planned = sum(w["planned"] for w in krai["weekday_profile"])
        total_passengers = sum(w["passengers"] for w in krai["weekday_profile"])
        self.assertGreater(total_planned, 1000)
        self.assertGreater(total_passengers, 10000)
        self.assertGreater(len(krai["daily_peaks"]), 0)
        self.assertGreater(len(krai["high_impact_routes"]), 0)
        # Итоговая строка 'ВСЕ / Все перевозчики' не должна попадать в маршруты и удваивать суммы
        for r in krai["high_impact_routes"]:
            self.assertNotEqual(r["route_number"], "ВСЕ")
            self.assertNotIn("все перевозчики", r["carrier_name"].lower())

    def test_compare_runs_q2_vs_q3_tracks_carrier_dynamics(self) -> None:
        with Session(self.engine) as session:
            q2 = ingest_inspection_run(
                session,
                REGISTRY_FILE,
                [KTU_APRIL, KTU_MAY, KTU_JUNE],
                period_label="Q2 2026",
            )
            q3 = ingest_inspection_run(
                session,
                None,
                [KTU_JULY, KTU_AUGUST, KTU_SEPTEMBER],
                period_label="Q3 2026",
            )
            compute_run_analytics(session, q2.run.id, persist=True)
            compute_run_analytics(session, q3.run.id, persist=True)

            diff = compare_runs(session, q2.run.id, q3.run.id)
            self.assertEqual(diff["summary"]["carriers_compared"], 20)
            self.assertGreater(len(diff["items"]), 0)
            statuses = {item["dynamics_status"] for item in diff["items"]}
            self.assertTrue(
                statuses.issubset(
                    {"improved", "worsened", "persistent_violation", "resolved", "new_violation", "clean_both"}
                )
            )
            # У каждого элемента есть дельты риска и срывов
            sample = diff["items"][0]
            self.assertIn("risk_delta", sample)
            self.assertIn("max_fail_delta", sample)
            self.assertIn("glonass_days_delta", sample)


if __name__ == "__main__":
    unittest.main()
