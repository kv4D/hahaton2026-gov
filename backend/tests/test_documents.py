import io
import tempfile
import unittest
import zipfile
from datetime import date
from pathlib import Path

import openpyxl
from docx import Document
from sqlmodel import Session, select

from backend.core.analytics import compute_run_analytics
from backend.core.documents import (
    build_run_export_zip,
    build_warning_text,
    render_act_excerpt_pdf,
    render_act_excerpt_xlsx,
    render_analytics_pdf,
    render_run_summary_docx,
    render_task_docx,
    render_task_pdf,
    render_updated_journal_xlsx,
    render_warning_docx,
    render_warning_pdf,
    schedule_run_cases,
)
from backend.core.parser import ingest_inspection_run
from backend.db import create_db_and_tables, create_db_engine
from backend.models import Carrier, CarrierCase

REPO_ROOT = Path(__file__).resolve().parents[2]
CASE_DOCS_DIR = REPO_ROOT / "docs" / "Министерство транспорта кейс2"
REGISTRY_FILE = CASE_DOCS_DIR / "reestr_mezhmun_marshrut_24.xlsx"
KTU_DIR = CASE_DOCS_DIR / "Сведения о перевозчиках" / "месячные"
KTU_APRIL = KTU_DIR / "за месяц (Апрель).xlsm"
KTU_MAY = KTU_DIR / "за месяц (Май).xlsm"
KTU_JUNE = KTU_DIR / "за месяц (Июнь).xlsm"
JOURNAL_FILE = CASE_DOCS_DIR / "К кейсу 2 — Журнал заданий.xlsx"

DEMO_LETTERS = [
    {"month": "Апрель 2026", "date": "14.05.2026", "number": "83-83/1-302"},
    {"month": "Май 2026", "date": "16.06.2026", "number": "83-83/1-388"},
    {"month": "Июнь 2026", "date": "14.07.2026", "number": "83-83/1-464"},
]


class DocumentsGeneratorTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self._tmpdir = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmpdir.name) / "docs.db"
        self.engine = create_db_engine(f"sqlite:///{self.db_path}")
        create_db_and_tables(self.engine)
        with Session(self.engine) as session:
            ingest = ingest_inspection_run(
                session=session,
                registry_path=REGISTRY_FILE,
                ktu_paths=[KTU_APRIL, KTU_MAY, KTU_JUNE],
                journal_path=JOURNAL_FILE,
                ktu_letters=DEMO_LETTERS,
                period_label="2 квартал 2026 года",
                is_quarterly=True,
            )
            self.run_id = ingest.run.id
            compute_run_analytics(session, self.run_id, persist=True)

    def tearDown(self) -> None:
        self.engine.dispose()
        self._tmpdir.cleanup()

    def _get_case_by_inn(self, session: Session, inn: str) -> CarrierCase:
        carrier = session.exec(select(Carrier).where(Carrier.inn == inn)).one()
        return session.exec(
            select(CarrierCase).where(
                CarrierCase.run_id == self.run_id,
                CarrierCase.carrier_id == carrier.id,
            )
        ).one()

    def test_schedule_run_cases_assigns_only_weekdays_and_sequential_numbers(self) -> None:
        with Session(self.engine) as session:
            scheduled = schedule_run_cases(
                session,
                self.run_id,
                approval_date=date(2026, 8, 4),
                start_date=date(2026, 8, 5),
                end_date=date(2026, 8, 19),
                start_seq=89,
            )
            self.assertEqual(len(scheduled), 20)
            self.assertEqual(scheduled[0].task_number, "089НР")
            self.assertEqual(scheduled[-1].task_number, "108НР")
            for case in scheduled:
                self.assertEqual(case.approval_date, date(2026, 8, 4))
                self.assertIsNotNone(case.inspection_date)
                assert case.inspection_date is not None
                # Суббота (5) и воскресенье (6) должны быть исключены
                self.assertLess(case.inspection_date.weekday(), 5)
                self.assertGreaterEqual(case.inspection_date, date(2026, 8, 5))
                self.assertLessEqual(case.inspection_date, date(2026, 8, 19))

    def test_render_all_case_documents_docx_pdf_and_ktu_xlsx(self) -> None:
        with Session(self.engine) as session:
            schedule_run_cases(
                session,
                self.run_id,
                approval_date=date(2026, 8, 4),
                start_date=date(2026, 8, 5),
                end_date=date(2026, 8, 14),
            )
            koval = self._get_case_by_inn(session, "240100226524")

            # 1. Задание DOCX
            task_docx = render_task_docx(session, koval.id)
            doc = Document(io.BytesIO(task_docx))
            full_text = "\n".join(p.text for p in doc.paragraphs)
            self.assertIn("240100226524", full_text)
            self.assertIn("Коваль Владимир Эдмундович", full_text)
            self.assertIn("567/1", full_text)
            self.assertIn("618", full_text)
            self.assertIn("83-83/1-464", full_text)

            # 2. Задание PDF (Typst)
            task_pdf = render_task_pdf(session, koval.id)
            self.assertTrue(task_pdf.startswith(b"%PDF-"))
            self.assertGreater(len(task_pdf), 5000)

            # 3. Выдержка для Акта PDF (Typst) и Excel-приложение КТУ (.xlsx)
            act_pdf = render_act_excerpt_pdf(session, koval.id)
            self.assertTrue(act_pdf.startswith(b"%PDF-"))

            act_xlsx = render_act_excerpt_xlsx(session, koval.id)
            wb = openpyxl.load_workbook(io.BytesIO(act_xlsx), data_only=False)
            self.assertEqual(wb.sheetnames, ["Выдержка КТУ", "Квартальный расчёт"])
            ws_excerpt = wb["Выдержка КТУ"]
            excerpt_text = " ".join(
                str(cell)
                for row in ws_excerpt.iter_rows(values_only=True)
                for cell in row
                if cell is not None
            )
            self.assertIn("Апрель 2026", excerpt_text)
            self.assertIn("Май 2026", excerpt_text)
            self.assertIn("Июнь 2026", excerpt_text)
            self.assertIn("83-83/1-464", excerpt_text)
            self.assertIn("К невыполненным рейсам не относятся", excerpt_text)

            ws_calc = wb["Квартальный расчёт"]
            calc_text = " ".join(
                str(cell)
                for row in ws_calc.iter_rows(values_only=True)
                for cell in row
                if cell is not None
            )
            self.assertIn("567/1", calc_text)
            self.assertIn("618", calc_text)
            self.assertIn("240100226524", calc_text)
            wb.close()

            # 3b. Единый документ «Сводные данные о выявленных нарушениях» (.docx)
            nikitin = self._get_case_by_inn(session, "246300046600")
            summary_docx = render_run_summary_docx(
                session,
                self.run_id,
                case_ids=[koval.id, nikitin.id],
            )
            sdoc = Document(io.BytesIO(summary_docx))
            stext = "\n".join(p.text for p in sdoc.paragraphs)
            self.assertIn("Сводные данные о выявленных нарушениях", stext)
            self.assertIn("240100226524", stext)
            self.assertIn("17,6%", stext)
            self.assertIn("54,3%", stext)
            self.assertIn("Нарушений не выявлено.", stext)

            # 4. Предостережение (текст + DOCX + PDF)
            w_text = build_warning_text(session, koval.id)
            self.assertIn("17,6%", w_text)
            self.assertIn("54,3%", w_text)
            self.assertIn("ГЛОНАСС", w_text)
            self.assertIn("911-П", w_text)

            warn_docx = render_warning_docx(session, koval.id)
            wdoc = Document(io.BytesIO(warn_docx))
            w_docx_text = "\n".join(p.text for p in wdoc.paragraphs)
            self.assertIn("Коваль Владимир Эдмундович", w_docx_text)
            self.assertIn("911-П", w_docx_text)

            warn_pdf = render_warning_pdf(session, koval.id)
            self.assertTrue(warn_pdf.startswith(b"%PDF-"))

            # 5. Управленческий отчёт PDF (Typst)
            analytics_pdf = render_analytics_pdf(session, self.run_id)
            self.assertTrue(analytics_pdf.startswith(b"%PDF-"))

    def test_render_updated_journal_preserves_existing_and_appends_new_rows(self) -> None:
        with Session(self.engine) as session:
            koval = self._get_case_by_inn(session, "240100226524")
            nikitin = self._get_case_by_inn(session, "246300046600")
            journal_bytes = render_updated_journal_xlsx(
                session,
                self.run_id,
                case_ids=[koval.id, nikitin.id],
                template_journal_path=JOURNAL_FILE,
            )
            wb = openpyxl.load_workbook(io.BytesIO(journal_bytes))
            ws = wb.active
            # Старые строки 080НР..088НР сохранены
            self.assertEqual(ws.cell(4, 3).value, "080НР")
            self.assertEqual(ws.cell(12, 3).value, "088НР")
            # Новые 2 строки дописаны в строки 13 и 14
            self.assertEqual(ws.cell(13, 3).value, koval.task_number)
            self.assertIn("240100226524", str(ws.cell(13, 5).value))
            self.assertIn("567/1", str(ws.cell(13, 8).value))
            self.assertEqual(ws.cell(14, 3).value, nikitin.task_number)
            self.assertEqual(ws.cell(14, 8).value, "Нарушения обязательных требований не выявлены")
            self.assertEqual(ws.cell(14, 10).value, "Нет")
            wb.close()

    def test_build_run_export_zip_contains_all_expected_artifacts(self) -> None:
        with Session(self.engine) as session:
            koval = self._get_case_by_inn(session, "240100226524")
            nikitin = self._get_case_by_inn(session, "246300046600")
            zip_bytes = build_run_export_zip(
                session,
                self.run_id,
                case_ids=[koval.id, nikitin.id],
            )
            with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
                names = zf.namelist()
                self.assertIn("00_Журнал_заданий.xlsx", names)
                self.assertIn("00_Сводные_данные_о_нарушениях.docx", names)
                self.assertIn("00_Управленческий_отчёт.pdf", names)
                # У Коваля есть нарушения -> должен быть файл Предостережения
                self.assertTrue(
                    any("Коваль" in n and "Предостережение" in n and n.endswith(".docx") for n in names),
                    names,
                )
                self.assertTrue(
                    any("Коваль" in n and "Выдержка_КТУ" in n and n.endswith(".xlsx") for n in names),
                    names,
                )
                # У Никитина нарушений нет -> Предостережения быть не должно, но Задание и Выдержка есть
                self.assertTrue(
                    any("Никитин" in n and "Задание" in n and n.endswith(".docx") for n in names),
                    names,
                )
                self.assertFalse(
                    any("Никитин" in n and "Предостережение" in n for n in names),
                    names,
                )


if __name__ == "__main__":
    unittest.main()
