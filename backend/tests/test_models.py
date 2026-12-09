import tempfile
import unittest
from datetime import date
from pathlib import Path

from sqlalchemy import inspect, text
from sqlalchemy.exc import IntegrityError
from sqlmodel import Session, select

from backend.db import create_db_and_tables, create_db_engine
from backend.models import (
    Carrier,
    CarrierCase,
    CarrierType,
    DocumentType,
    GeneratedDocument,
    HitlStatus,
    InspectionRun,
    RiskLevel,
    Route,
    RouteAssessment,
    RunStatus,
)


class DomainModelsTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self._tmpdir = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmpdir.name) / "test.db"
        self.engine = create_db_engine(f"sqlite:///{self.db_path}")
        create_db_and_tables(self.engine)

    def tearDown(self) -> None:
        self.engine.dispose()
        self._tmpdir.cleanup()

    def test_sqlite_wal_pragmas_and_all_tables_created(self) -> None:
        with self.engine.connect() as conn:
            journal_mode = conn.execute(text("PRAGMA journal_mode")).scalar_one()
            foreign_keys = conn.execute(text("PRAGMA foreign_keys")).scalar_one()
            busy_timeout = conn.execute(text("PRAGMA busy_timeout")).scalar_one()

        self.assertEqual(journal_mode.lower(), "wal")
        self.assertEqual(foreign_keys, 1)
        self.assertEqual(busy_timeout, 5000)

        table_names = set(inspect(self.engine).get_table_names())
        expected_tables = {
            "inspection_runs",
            "carriers",
            "routes",
            "carrier_cases",
            "route_assessments",
            "generated_documents",
        }
        self.assertTrue(expected_tables.issubset(table_names))

    def test_carrier_preserves_leading_zero_inn_and_enforces_uniqueness(self) -> None:
        with Session(self.engine) as session:
            carrier = Carrier(
                inn="032101531434",
                ogrn="318246800020544",
                name="ИП Сергеев М.А.",
                full_name="Индивидуальный предприниматель Сергеев Михаил Александрович",
                director="Сергеев Михаил Александрович",
                carrier_type=CarrierType.IP,
            )
            session.add(carrier)
            session.commit()

            fetched = session.exec(
                select(Carrier).where(Carrier.inn == "032101531434")
            ).one()
            self.assertEqual(fetched.inn, "032101531434")
            self.assertEqual(fetched.carrier_type, CarrierType.IP)

            duplicate = Carrier(
                inn="032101531434",
                name="ИП Сергеев М.А. (дубль)",
                carrier_type=CarrierType.IP,
            )
            session.add(duplicate)
            with self.assertRaises(IntegrityError):
                session.commit()
            session.rollback()

    def test_route_allows_null_carrier_for_unassigned_nr_routes(self) -> None:
        with Session(self.engine) as session:
            route = Route(
                carrier_id=None,
                registry_number="71",
                route_number_raw="514",
                route_number_norm="514",
                route_name="город Красноярск – село Сухобузимское",
                tariff_type="регулярные перевозки по нерегулируемым тарифам",
                is_unregulated=True,
                source_row=57,
            )
            session.add(route)
            session.commit()
            session.refresh(route)

            self.assertIsNotNone(route.id)
            self.assertIsNone(route.carrier_id)
            self.assertTrue(route.is_unregulated)

    def test_carrier_case_unique_per_run_and_carrier(self) -> None:
        with Session(self.engine) as session:
            run1 = InspectionRun(
                period_label="Q2 2026 (Апрель–Июнь)",
                report_year=2026,
                report_month=6,
                is_quarterly=True,
            )
            run2 = InspectionRun(
                period_label="Июль 2026",
                report_year=2026,
                report_month=7,
                is_quarterly=False,
            )
            carrier = Carrier(
                inn="240100226524",
                name="ИП Коваль В.Э.",
                carrier_type=CarrierType.IP,
            )
            session.add_all([run1, run2, carrier])
            session.commit()

            case_run1 = CarrierCase(
                run_id=run1.id,
                carrier_id=carrier.id,
                journal_seq=81,
                task_number="081НР",
                approval_date=date(2026, 8, 4),
                inspection_date=date(2026, 8, 5),
            )
            case_run2 = CarrierCase(
                run_id=run2.id,
                carrier_id=carrier.id,
                journal_seq=90,
                task_number="090НР",
            )
            session.add_all([case_run1, case_run2])
            session.commit()

            dup_case = CarrierCase(run_id=run1.id, carrier_id=carrier.id)
            session.add(dup_case)
            with self.assertRaises(IntegrityError):
                session.commit()
            session.rollback()

    def test_route_assessment_recalculate_quarterly_borderline_and_hitl(self) -> None:
        # 1. Коваль 567/1: 32 / 182 = 17.6% -> violation_b=True, not borderline
        koval_567 = RouteAssessment(
            carrier_case_id=1,
            route_number_snapshot="567/1",
            planned_m1=60,
            planned_m2=62,
            planned_m3=60,
            unfulfilled_m1=10,
            unfulfilled_m2=12,
            unfulfilled_m3=10,
        )
        koval_567.recalculate(is_quarterly=True)
        self.assertEqual(koval_567.planned_total, 182)
        self.assertEqual(koval_567.unfulfilled_effective, 32)
        self.assertEqual(koval_567.q_fail_pct, 17.6)
        self.assertTrue(koval_567.violation_b)
        self.assertFalse(koval_567.is_borderline)
        self.assertFalse(koval_567.violation_v)

        # 2. Юрьева 612: 19 / 182 = 10.4% -> violation_b=True, borderline=True
        yurieva_612 = RouteAssessment(
            carrier_case_id=1,
            route_number_snapshot="612",
            planned_m1=60,
            planned_m2=62,
            planned_m3=60,
            unfulfilled_m1=6,
            unfulfilled_m2=7,
            unfulfilled_m3=6,
        )
        yurieva_612.recalculate(is_quarterly=True)
        self.assertEqual(yurieva_612.q_fail_pct, 10.4)
        self.assertTrue(yurieva_612.violation_b)
        self.assertTrue(yurieva_612.is_borderline)

        # HITL снимает 2 рейса по уважительной причине -> 17 / 182 = 9.3% -> violation_b=False, но зона остаётся пограничной
        yurieva_612.excused_trips_hitl = 2
        yurieva_612.excused_reason = "Перекрытие трассы Р-255"
        yurieva_612.recalculate(is_quarterly=True)
        self.assertEqual(yurieva_612.unfulfilled_effective, 17)
        self.assertEqual(yurieva_612.q_fail_pct, 9.3)
        self.assertFalse(yurieva_612.violation_b)
        self.assertTrue(yurieva_612.is_borderline)

        # 3. Креков 548: 3 / 182 = 1.6%, ГЛОНАСС отсутствует 5 дней
        krekov_548 = RouteAssessment(
            carrier_case_id=1,
            route_number_snapshot="548",
            planned_m1=60,
            planned_m2=62,
            planned_m3=60,
            unfulfilled_m1=1,
            unfulfilled_m2=1,
            unfulfilled_m3=1,
            glonass_missing_days="1,17,18,19,20,",
        )
        krekov_548.recalculate(is_quarterly=True)
        self.assertEqual(krekov_548.q_fail_pct, 1.6)
        self.assertFalse(krekov_548.violation_b)
        self.assertEqual(krekov_548.glonass_missing_days_count, 5)
        self.assertTrue(krekov_548.violation_v)

        # 4. Неквартальный прогон: пп. 'б' не считается, но ГЛОНАСС проверяется
        monthly_only = RouteAssessment(
            carrier_case_id=1,
            route_number_snapshot="618",
            planned_m1=240,
            unfulfilled_m1=120,
            glonass_missing_days="3,16,",
        )
        monthly_only.recalculate(is_quarterly=False)
        self.assertIsNone(monthly_only.q_fail_pct)
        self.assertFalse(monthly_only.violation_b)
        self.assertFalse(monthly_only.is_borderline)
        self.assertEqual(monthly_only.glonass_missing_days_count, 2)
        self.assertTrue(monthly_only.violation_v)

        # 5. Граничный случай: нулевой план и превышение уважительных рейсов над срывами
        edge = RouteAssessment(
            carrier_case_id=1,
            route_number_snapshot="500",
            planned_m1=0,
            unfulfilled_m1=2,
            excused_trips_hitl=10,
        )
        edge.recalculate(is_quarterly=True)
        self.assertEqual(edge.unfulfilled_effective, 0)
        self.assertIsNone(edge.q_fail_pct)
        self.assertFalse(edge.violation_b)

    def test_carrier_case_recalculate_summary_aggregates_flags_and_attention(self) -> None:
        case = CarrierCase(run_id=1, carrier_id=1)

        a1 = RouteAssessment(
            carrier_case_id=1,
            route_number_snapshot="577/2",
            planned_m1=182,
            unfulfilled_m1=8,
            glonass_missing_days="30",
            match_confidence=0.85,
        )
        a1.recalculate(is_quarterly=True)

        a2 = RouteAssessment(
            carrier_case_id=1,
            route_number_snapshot="580/1",
            planned_m1=182,
            unfulfilled_m1=93,
            glonass_missing_days="24",
            violation_d=True,
            tariff_violation_text="Нарушение срока уведомления на 2 дня",
            match_confidence=0.98,
        )
        a2.recalculate(is_quarterly=True)

        case.recalculate_summary([a1, a2])

        self.assertEqual(case.violation_b_count, 1)
        self.assertEqual(case.violation_v_count, 2)
        self.assertEqual(case.violation_d_count, 1)
        self.assertTrue(case.has_violations)
        self.assertAlmostEqual(case.match_confidence, 0.85)
        self.assertTrue(case.needs_attention)

    def test_relationships_documents_and_cascade_delete_preserve_master_data(self) -> None:
        with Session(self.engine) as session:
            carrier = Carrier(
                inn="246520108838",
                name="ИП Креков Ю.И.",
                full_name="Индивидуальный предприниматель Креков Юрий Иванович",
                carrier_type=CarrierType.IP,
            )
            session.add(carrier)
            session.commit()

            route = Route(
                carrier_id=carrier.id,
                route_number_raw="548",
                route_number_norm="548",
                route_name="город Красноярск – село Ермаковское",
                tariff_type="регулярные перевозки по нерегулируемым тарифам",
                is_unregulated=True,
            )
            run = InspectionRun(
                period_label="Q2 2026 (Апрель–Июнь)",
                report_year=2026,
                report_month=6,
                is_quarterly=True,
                status=RunStatus.REVIEW,
            )
            session.add_all([route, run])
            session.commit()

            case = CarrierCase(
                run_id=run.id,
                carrier_id=carrier.id,
                task_number="083НР",
                hitl_status=HitlStatus.PENDING,
                risk_score=0.72,
                risk_level=RiskLevel.HIGH,
            )
            session.add(case)
            session.commit()

            assessment = RouteAssessment(
                carrier_case_id=case.id,
                route_id=route.id,
                route_number_snapshot="548",
                planned_m1=182,
                unfulfilled_m1=3,
                glonass_missing_days="1,17,18,19,20",
            )
            assessment.recalculate(is_quarterly=True)

            doc_task = GeneratedDocument(
                run_id=run.id,
                carrier_case_id=case.id,
                doc_type=DocumentType.TASK_DOCX,
                file_name="Задание_083НР_Креков.docx",
                file_path="storage/files/runs/1/task_083.docx",
            )
            doc_journal = GeneratedDocument(
                run_id=run.id,
                carrier_case_id=None,
                doc_type=DocumentType.JOURNAL_XLSX,
                file_name="Журнал_заданий.xlsx",
                file_path="storage/files/runs/1/journal.xlsx",
            )
            session.add_all([assessment, doc_task, doc_journal])
            session.commit()

            session.refresh(run)
            session.refresh(case)
            self.assertEqual(len(run.carrier_cases), 1)
            self.assertEqual(len(run.documents), 2)
            self.assertEqual(len(case.route_assessments), 1)
            self.assertEqual(len(case.documents), 1)

            # Удаление прогона каскадно удаляет дела, оценки и документы, сохраняя справочники Carrier и Route
            session.delete(run)
            session.commit()

            self.assertEqual(len(session.exec(select(CarrierCase)).all()), 0)
            self.assertEqual(len(session.exec(select(RouteAssessment)).all()), 0)
            self.assertEqual(len(session.exec(select(GeneratedDocument)).all()), 0)
            self.assertEqual(len(session.exec(select(Carrier)).all()), 1)
            self.assertEqual(len(session.exec(select(Route)).all()), 1)


if __name__ == "__main__":
    unittest.main()
