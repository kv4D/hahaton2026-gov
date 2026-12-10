import json
import tempfile
import unittest
from datetime import date
from pathlib import Path

from sqlmodel import Session, select

from backend.core.parser import (
    ingest_inspection_run,
    normalize_carrier_name,
    normalize_inn,
    normalize_route_number,
    parse_control_plan_docx,
    parse_journal_xlsx,
    parse_ktu_xlsm,
    parse_permit_valid_until,
    parse_registry_xlsx,
)
from backend.db import create_db_and_tables, create_db_engine
from backend.models import Carrier, CarrierCase, RouteAssessment, parse_day_list

REPO_ROOT = Path(__file__).resolve().parents[2]
CASE_DOCS_DIR = REPO_ROOT / "docs" / "Министерство транспорта кейс2"
REGISTRY_FILE = CASE_DOCS_DIR / "reestr_mezhmun_marshrut_24.xlsx"
KTU_DIR = CASE_DOCS_DIR / "Сведения о перевозчиках" / "месячные"
KTU_APRIL = KTU_DIR / "за месяц (Апрель).xlsm"
KTU_MAY = KTU_DIR / "за месяц (Май).xlsm"
KTU_JUNE = KTU_DIR / "за месяц (Июнь).xlsm"
JOURNAL_FILE = CASE_DOCS_DIR / "К кейсу 2 — Журнал заданий.xlsx"
CONTROL_PLAN_FILE = CASE_DOCS_DIR / "Приложение 1 Перечень контролируемых лиц.docx"


class NormalizationUnitTestCase(unittest.TestCase):
    def test_normalize_route_number(self) -> None:
        self.assertEqual(normalize_route_number(567), "567")
        self.assertEqual(normalize_route_number(567.0), "567")
        self.assertEqual(normalize_route_number(" 567 / 1 "), "567/1")
        self.assertEqual(normalize_route_number("№ 618 "), "618")

    def test_normalize_inn_preserves_leading_zero(self) -> None:
        self.assertEqual(normalize_inn("032101531434"), "032101531434")
        self.assertEqual(normalize_inn(240100226524), "240100226524")
        self.assertEqual(normalize_inn(" 2464156080 "), "2464156080")
        self.assertIsNone(normalize_inn(None))
        self.assertIsNone(normalize_inn("   "))

    def test_normalize_carrier_name_strips_branches_and_noise(self) -> None:
        self.assertEqual(
            normalize_carrier_name('АО "Краевое АТП" (Ирбейский филиал)'),
            "ао краевое атп",
        )
        self.assertEqual(
            normalize_carrier_name("ИП Куницин Денис Анатольевич. "),
            "ип куницин денис анатольевич",
        )
        self.assertEqual(
            normalize_carrier_name('ООО "Енисейское АТП - МП"'),
            normalize_carrier_name('ООО "Енисейское АТП-МП"'),
        )
        self.assertEqual(
            normalize_carrier_name('ООО ТК "Сибирь"'),
            normalize_carrier_name('ООО "ТК Сибирь"'),
        )
        self.assertEqual(
            normalize_carrier_name('ООО "Южное направление" \n\n\n'),
            "ооо южное направление",
        )

    def test_parse_permit_valid_until(self) -> None:
        self.assertEqual(
            parse_permit_valid_until("с 01.12.2025 до 01.12.2030"),
            date(2030, 12, 1),
        )
        self.assertEqual(
            parse_permit_valid_until("с 18.07.2025 по 18.07.2030"),
            date(2030, 7, 18),
        )
        self.assertIsNone(parse_permit_valid_until(None))


class RealFilesParserAndBacktestTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self._tmpdir = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmpdir.name) / "backtest.db"
        self.engine = create_db_engine(f"sqlite:///{self.db_path}")
        create_db_and_tables(self.engine)

    def tearDown(self) -> None:
        self.engine.dispose()
        self._tmpdir.cleanup()

    def test_parse_real_registry_filters_unregulated_routes(self) -> None:
        rows = parse_registry_xlsx(REGISTRY_FILE, only_unregulated=True)
        self.assertEqual(len(rows), 56)

        inns = {r.inn for r in rows if r.inn}
        self.assertEqual(len(inns), 21)
        self.assertIn("032101531434", inns)

        unassigned = [r for r in rows if r.inn is None]
        self.assertEqual(len(unassigned), 4)
        self.assertIn("514", {r.route_number_norm for r in unassigned})

        krekov_548 = next(r for r in rows if r.route_number_norm == "548")
        self.assertEqual(krekov_548.inn, "246520108838")
        self.assertEqual(
            krekov_548.carrier_full_name,
            "Индивидуальный предприниматель Креков Юрий Иванович",
        )

    def test_parse_real_ktu_files_bypass_ref_errors_and_skip_footnotes(self) -> None:
        apr = parse_ktu_xlsm(KTU_APRIL)
        may = parse_ktu_xlsm(KTU_MAY)
        jun = parse_ktu_xlsm(KTU_JUNE)

        self.assertEqual((apr.report_year, apr.report_month, len(apr.rows)), (2026, 4, 51))
        self.assertEqual((may.report_year, may.report_month, len(may.rows)), (2026, 5, 51))
        self.assertEqual((jun.report_year, jun.report_month, len(jun.rows)), (2026, 6, 50))

        # Убеждаемся, что нет сносок-футеров и формул #REF!
        for month_data in (apr, may, jun):
            for row in month_data.rows:
                self.assertNotIn("#REF!", row.ktu_carrier_raw)
                self.assertFalse(row.ktu_carrier_raw.startswith("*"))
                self.assertGreaterEqual(row.planned, 0)
                self.assertGreaterEqual(row.unfulfilled, 0)

    def test_parse_real_journal_extracts_entries_and_next_task_number(self) -> None:
        journal = parse_journal_xlsx(JOURNAL_FILE)
        self.assertEqual(len(journal.entries), 9)
        self.assertEqual(journal.entries[0].task_number, "080НР")
        self.assertEqual(journal.entries[0].inn, "2464156080")
        self.assertEqual(journal.entries[-1].task_number, "088НР")
        self.assertEqual(journal.entries[-1].inn, "241901869600")
        self.assertEqual(journal.last_seq, 88)
        self.assertEqual(journal.next_seq, 89)
        self.assertEqual(journal.next_task_number, "089НР")

    def test_parse_real_control_plan_appendix_1_docx(self) -> None:
        plan = parse_control_plan_docx(CONTROL_PLAN_FILE)
        self.assertEqual(plan.start_date, date(2026, 8, 4))
        self.assertEqual(plan.end_date, date(2026, 8, 13))
        self.assertEqual(len(plan.carriers), 9)
        self.assertEqual(plan.inns[0], "2464156080")
        self.assertEqual(plan.inns[-1], "241901869600")
        self.assertTrue(plan.check_quarterly)
        self.assertTrue(plan.check_glonass)
        self.assertTrue(plan.check_tariffs)

    def test_backtest_q2_2026_matches_all_9_reference_cases(self) -> None:
        with Session(self.engine) as session:
            result = ingest_inspection_run(
                session=session,
                registry_path=REGISTRY_FILE,
                ktu_paths=[KTU_JUNE, KTU_APRIL, KTU_MAY],  # намеренно вразнобой – должно отсортировать
                journal_path=JOURNAL_FILE,
                period_label="Q2 2026 (Апрель–Июнь)",
            )
            run = result.run

            self.assertEqual(run.report_year, 2026)
            self.assertEqual(run.report_month, 6)
            self.assertTrue(run.is_quarterly)
            self.assertEqual(
                json.loads(run.month_labels_json),
                ["Апрель 2026", "Май 2026", "Июнь 2026"],
            )

            # Проверяем, что конфликтный 503/1 (ИП Бондарев) отсечён в unmatched и не попал в Краевое АТП
            self.assertEqual(len(result.unmatched_rows), 1)
            self.assertEqual(result.unmatched_rows[0]["route_number_norm"], "503/1")

            # Удобный словарь дел по ИНН
            cases_by_inn: dict[str, CarrierCase] = {}
            assessments_by_inn: dict[str, dict[str, RouteAssessment]] = {}
            for case in session.exec(
                select(CarrierCase).where(CarrierCase.run_id == run.id)
            ).all():
                carrier = session.get(Carrier, case.carrier_id)
                assert carrier is not None
                cases_by_inn[carrier.inn] = case
                assessments = session.exec(
                    select(RouteAssessment).where(
                        RouteAssessment.carrier_case_id == case.id
                    )
                ).all()
                assessments_by_inn[carrier.inn] = {
                    a.route_number_snapshot: a for a in assessments
                }

            # 1. АО "Краевое АТП" (2464156080) – 14 маршрутов, нарушения на 503, 532, 551
            katp = assessments_by_inn["2464156080"]
            self.assertEqual(len(katp), 14)
            self.assertNotIn("503/1", katp)
            self.assertTrue(katp["503"].violation_v)
            self.assertEqual(parse_day_list(katp["503"].glonass_missing_days), [11])
            self.assertFalse(katp["503"].violation_b)
            self.assertEqual((katp["532"].unfulfilled_effective, katp["532"].planned_total), (249, 416))
            self.assertTrue(katp["532"].violation_b)
            self.assertTrue(katp["532"].violation_v)
            self.assertEqual(parse_day_list(katp["532"].glonass_missing_days), [26])
            self.assertEqual((katp["551"].unfulfilled_effective, katp["551"].planned_total), (462, 1110))
            self.assertEqual(katp["551"].q_fail_pct, 41.6)
            self.assertTrue(katp["551"].violation_b)
            clean_katp_routes = [r for r in katp if r not in {"503", "532", "551"}]
            for rnum in clean_katp_routes:
                self.assertFalse(katp[rnum].violation_b, f"Ожидалось без пп. б на {rnum}")
                self.assertFalse(katp[rnum].violation_v, f"Ожидалось без пп. в на {rnum}")

            # 2. ИП Коваль В.Э. (240100226524)
            koval = assessments_by_inn["240100226524"]
            self.assertEqual((koval["567/1"].unfulfilled_effective, koval["567/1"].planned_total), (32, 182))
            self.assertEqual(koval["567/1"].q_fail_pct, 17.6)
            self.assertTrue(koval["567/1"].violation_b)
            self.assertEqual((koval["618"].unfulfilled_effective, koval["618"].planned_total), (395, 728))
            self.assertEqual(koval["618"].q_fail_pct, 54.3)
            self.assertTrue(koval["618"].violation_b)
            self.assertEqual(parse_day_list(koval["618"].glonass_missing_days), [3, 16])

            # 3. ИП Козычев И.В. (240300195915)
            kozychev = assessments_by_inn["240300195915"]
            self.assertEqual((kozychev["577/1"].unfulfilled_effective, kozychev["577/1"].planned_total), (273, 273))
            self.assertEqual(kozychev["577/1"].q_fail_pct, 100.0)
            self.assertTrue(kozychev["577/1"].violation_b)
            self.assertEqual(kozychev["577/1"].glonass_missing_days_count, 30)

            # 4. ИП Креков Ю.И. (246520108838) – склейка "ИП Креков Ю.И." и "ИП Креков Юрий Иванович"
            krekov = assessments_by_inn["246520108838"]
            self.assertEqual(set(krekov.keys()), {"548", "560"})
            self.assertEqual((krekov["548"].unfulfilled_effective, krekov["548"].planned_total), (3, 182))
            self.assertEqual(krekov["548"].q_fail_pct, 1.6)
            self.assertFalse(krekov["548"].violation_b)
            self.assertEqual(parse_day_list(krekov["548"].glonass_missing_days), [1, 17, 18, 19, 20])
            self.assertEqual((krekov["560"].unfulfilled_effective, krekov["560"].planned_total), (286, 606))
            self.assertEqual(krekov["560"].q_fail_pct, 47.2)
            self.assertTrue(krekov["560"].violation_b)
            self.assertEqual(parse_day_list(krekov["560"].glonass_missing_days), [1, 2, 17, 18, 19, 20, 22, 23])

            # 5. ИП Куницин Д.А. (246111483147)
            kunitsin = assessments_by_inn["246111483147"]
            self.assertEqual((kunitsin["577/2"].unfulfilled_effective, kunitsin["577/2"].planned_total), (8, 182))
            self.assertEqual(kunitsin["577/2"].q_fail_pct, 4.4)
            self.assertFalse(kunitsin["577/2"].violation_b)
            self.assertEqual(parse_day_list(kunitsin["577/2"].glonass_missing_days), [30])
            self.assertEqual((kunitsin["580/1"].unfulfilled_effective, kunitsin["580/1"].planned_total), (93, 182))
            self.assertEqual(kunitsin["580/1"].q_fail_pct, 51.1)
            self.assertTrue(kunitsin["580/1"].violation_b)
            self.assertEqual(parse_day_list(kunitsin["580/1"].glonass_missing_days), [24])

            # 6. ООО "МИНТРАНСКОМ" (2455030482)
            mintrans = assessments_by_inn["2455030482"]
            self.assertEqual((mintrans["557/1"].unfulfilled_effective, mintrans["557/1"].planned_total), (138, 728))
            self.assertTrue(mintrans["557/1"].violation_b)
            self.assertFalse(mintrans["557/1"].violation_v)

            # 7. ИП Никитин И.В. (246300046600) – без нарушений
            self.assertFalse(cases_by_inn["246300046600"].has_violations)
            self.assertEqual(set(assessments_by_inn["246300046600"].keys()), {"545/2", "555", "559"})

            # 8. ИП Никитина М.П. (246310831504) – без нарушений
            self.assertFalse(cases_by_inn["246310831504"].has_violations)
            self.assertEqual(set(assessments_by_inn["246310831504"].keys()), {"545", "545/1", "555/1", "559/1"})

            # 9. ИП Юрьева А.А. (241901869600) – киллер-кейс: 19/182 = 10.4% (пограничная зона!)
            yurieva_case = cases_by_inn["241901869600"]
            yurieva = assessments_by_inn["241901869600"]
            self.assertEqual((yurieva["612"].unfulfilled_effective, yurieva["612"].planned_total), (19, 182))
            self.assertEqual(yurieva["612"].q_fail_pct, 10.4)
            self.assertTrue(yurieva["612"].violation_b)
            self.assertTrue(yurieva["612"].is_borderline)
            self.assertTrue(yurieva_case.has_violations)
            self.assertTrue(yurieva_case.needs_attention)

            # Проверка Entity Resolution на нетривиальных кейсах:
            # ИП Сергеев (032101531434) – маршрут 514 без владельца в Реестре сматчен по ФИО и подсвечен HITL
            sergeev = assessments_by_inn["032101531434"]
            self.assertIn("514", sergeev)
            self.assertEqual(sergeev["514"].match_method, "fuzzy_carrier_no_reestr_owner")
            self.assertTrue(cases_by_inn["032101531434"].needs_attention)

            # Автоколонна 1967 (2460000959) – 506 (-М) и 574 (-ЗП) сматчены и подсвечены HITL
            self.assertTrue(cases_by_inn["2460000959"].needs_attention)

            # Номера заданий стартуют с 089НР
            task_nums = sorted(c.task_number for c in cases_by_inn.values() if c.task_number)
            self.assertEqual(task_nums[0], "089НР")


if __name__ == "__main__":
    unittest.main()
