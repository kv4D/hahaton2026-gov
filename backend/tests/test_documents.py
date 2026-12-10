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
    _typst_mintrans_header,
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

    def test_task_docx_matches_official_form_for_quarterly_and_monthly_runs(self) -> None:
        with Session(self.engine) as session:
            # Квартальный прогон (из setUp): проверяем Коваля (2 маршрута) и Минтранском (1 маршрут)
            koval = self._get_case_by_inn(session, "240100226524")
            mintrans = self._get_case_by_inn(session, "2455030482")

            # Даже до явного вызова schedule_run_cases даты по умолчанию уже должны быть заполнены (Пн–Пт)
            self.assertIsNotNone(koval.approval_date)
            self.assertIsNotNone(koval.inspection_date)
            assert koval.inspection_date is not None
            self.assertLess(koval.inspection_date.weekday(), 5)

            koval_doc = Document(io.BytesIO(render_task_docx(session, koval.id)))
            koval_paras = [p.text for p in koval_doc.paragraphs]
            koval_text = "\n".join(koval_paras)
            # Официальное наименование ИП без ОГРН(ИП) в п. 1 и правильная формулировка «осуществляется»
            self.assertIn("в отношении которого осуществляется контрольное", koval_text)
            self.assertIn("Индивидуальный предприниматель Коваль Владимир Эдмундович, ИНН: 240100226524", koval_text)
            self.assertNotIn("ОГРН(ИП)", koval_text)
            # Без плана с тарифами – только пп. «б» и пп. «в», без пп. «д» и без лишних табов
            self.assertIn("пп. «б»", koval_text)
            self.assertIn("пп. «в»", koval_text)
            self.assertNotIn("пп. «д»", koval_text)
            self.assertNotIn("\t\t", koval_text)
            # Подсказка к п. 3 – в отдельном абзаце, не склеена с текстом требования
            hint_3_paras = [t for t in koval_paras if "указываются обязательные требования" in t]
            self.assertEqual(len(hint_3_paras), 1)
            self.assertTrue(hint_3_paras[0].strip().startswith("(указываются обязательные требования"))
            # Множественное число для 2 маршрутов и слово «года» в п. 7
            self.assertIn("по межмуниципальным маршрутам регулярных перевозок № 567/1", koval_text)
            self.assertIn("за июнь 2026 года", koval_text)
            self.assertIn("(указываются иные сведения (при необходимости))", koval_text)

            # Проверка вёрстки 1-в-1 с оригиналом Word:
            # 1) Вертикальный отступ после даты «от «__» ...» перед «на проведение»
            self.assertTrue(
                koval_doc.paragraphs[1].text.endswith("\n"),
                f"Ожидался перенос строки в P[01] для отступа перед 'на проведение': {koval_doc.paragraphs[1].text!r}",
            )
            # 2) В п. 2 предлог «с» перенесён на новую строку вместе с «контролируемым лицом»
            self.assertIn("без взаимодействия\nс контролируемым лицом уполномочены:", koval_doc.paragraphs[8].text)
            # 3) Непрерывное подчёркивание до правого края через правую табуляцию (<w:tab w:val="right"/>)
            w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
            for p_idx in (2, 4, 6, 8):
                p_el = koval_doc.paragraphs[p_idx]._p
                right_tabs = [
                    t for t in p_el.findall(f".//{w_ns}tabs/{w_ns}tab")
                    if t.attrib.get(f"{w_ns}val") == "right"
                ]
                self.assertTrue(right_tabs, f"P[{p_idx}] missing right tab stop for continuous underline")
                self.assertTrue(
                    koval_doc.paragraphs[p_idx].text.endswith("\t"),
                    f"P[{p_idx}] missing trailing underlined tab",
                )
            # 4) Второй пункт требований и подсказка к п. 3 НЕ имеют красной строки (firstLine)
            for p in koval_doc.paragraphs:
                if p.text.startswith("2) ") or p.text.startswith("(указываются обязательные требования"):
                    ind = p._p.find(f"{w_ns}pPr/{w_ns}ind")
                    self.assertTrue(
                        ind is None or f"{w_ns}firstLine" not in ind.attrib,
                        f"Лишний отступ firstLine у абзаца: {p.text[:60]!r}",
                    )

            # Единственное число для перевозчика с 1 маршрутом
            mintrans_doc = Document(io.BytesIO(render_task_docx(session, mintrans.id)))
            mintrans_text = "\n".join(p.text for p in mintrans_doc.paragraphs)
            self.assertIn("по межмуниципальному маршруту регулярных перевозок № 557/1", mintrans_text)

            # Ежемесячный прогон (1 файл Июль, без писем КТУ и без тарифов)
            monthly = ingest_inspection_run(
                session=session,
                registry_path=None,
                ktu_paths=[KTU_DIR / "за месяц (Июль).xlsm"],
                journal_path=JOURNAL_FILE,
                ktu_letters=[],
                is_quarterly=False,
            )
            m_case = session.exec(
                select(CarrierCase).where(CarrierCase.run_id == monthly.run.id)
            ).first()
            assert m_case is not None
            self.assertIsNotNone(m_case.approval_date)
            self.assertIsNotNone(m_case.inspection_date)

            m_doc = Document(io.BytesIO(render_task_docx(session, m_case.id)))
            m_paras = [p.text for p in m_doc.paragraphs]
            m_text = "\n".join(m_paras)
            self.assertNotIn("пп. «б»", m_text)
            self.assertIn("пп. «в»", m_text)
            self.assertNotIn("пп. «д»", m_text)
            self.assertIn("Закона Красноярского края от 16.03.2017 № 3-502", m_text)
            self.assertIn("за июль 2026 года", m_text)
            self.assertNotIn("за отчётный период", m_text)
            self.assertNotIn("уведомления об изменении тарифов", m_text)
            m_hint_3 = [t for t in m_paras if "указываются обязательные требования" in t]
            self.assertEqual(len(m_hint_3), 1)
            self.assertTrue(m_hint_3[0].strip().startswith("(указываются обязательные требования"))

    def test_task_pdf_centers_coat_of_arms_and_matches_official_form(self) -> None:
        header_typst = _typst_mintrans_header()
        # Герб и наименование министерства строго по центру, без левой сетки 7.8cm и лишних реквизитов
        self.assertIn("#align(center)", header_typst)
        self.assertNotIn("columns: (7.8cm", header_typst)
        self.assertNotIn("ОКПО", header_typst)
        self.assertIn("http://mintrans.krskstate.ru", header_typst)

        with Session(self.engine) as session:
            from backend.core import documents as docs_mod

            koval = self._get_case_by_inn(session, "240100226524")
            src = docs_mod._build_task_typst_source(session, koval.id)
            self.assertIn("Контролируемое лицо, в отношении которого осуществляется контрольное", src)
            self.assertNotIn("(при наличии):", src)
            self.assertIn("2\\. На проведение контрольного (надзорного) мероприятия без взаимодействия", src)
            self.assertIn("3\\. Контрольное (надзорное) мероприятие без взаимодействия с контролируемым лицом проводится в целях оценки соблюдения следующих обязательных требований:", src)
            self.assertIn("указываются обязательные требования, нормативные правовые акты", src)
            self.assertIn("указываются деятельность, действия граждан и организаций", src)
            self.assertIn("указывается место проведения контрольного", src)
            self.assertIn("указываются дата или период времени проведения", src)
            self.assertIn("указываются иные сведения (при необходимости)", src)
            self.assertIn("Романчук Денис Петрович", src)
            self.assertNotIn("пп. «д»", src)
            # Компиляция в валидный PDF
            pdf_bytes = render_task_pdf(session, koval.id)
            self.assertTrue(pdf_bytes.startswith(b"%PDF-"))

    def test_schedule_subset_keeps_unique_task_numbers_across_entire_run(self) -> None:
        with Session(self.engine) as session:
            koval = self._get_case_by_inn(session, "240100226524")
            yurieva = self._get_case_by_inn(session, "241901869600")
            mintrans = self._get_case_by_inn(session, "2455030482")

            scheduled = schedule_run_cases(
                session,
                self.run_id,
                approval_date=date(2026, 8, 4),
                start_date=date(2026, 8, 4),
                end_date=date(2026, 8, 13),
                case_ids=[mintrans.id, koval.id, yurieva.id],
                start_seq=89,
            )
            self.assertEqual([c.id for c in scheduled], [mintrans.id, koval.id, yurieva.id])
            self.assertEqual([c.task_number for c in scheduled], ["089НР", "090НР", "091НР"])

            all_cases = session.exec(
                select(CarrierCase).where(CarrierCase.run_id == self.run_id)
            ).all()
            seqs = [c.journal_seq for c in all_cases]
            task_nums = [c.task_number for c in all_cases]
            self.assertEqual(len(seqs), len(set(seqs)), f"Дубликаты journal_seq: {seqs}")
            self.assertEqual(len(task_nums), len(set(task_nums)), f"Дубликаты task_number: {task_nums}")

    def test_updated_journal_sets_row_heights_wrap_text_and_fills_missing_dates(self) -> None:
        with Session(self.engine) as session:
            koval = self._get_case_by_inn(session, "240100226524")
            nikitin = self._get_case_by_inn(session, "246300046600")
            # Симулируем старую запись в БД с пустыми датами и коллизией номера
            koval.approval_date = None
            koval.inspection_date = None
            nikitin.journal_seq = koval.journal_seq
            nikitin.task_number = koval.task_number
            session.add(koval)
            session.add(nikitin)
            session.commit()

            journal_bytes = render_updated_journal_xlsx(
                session,
                self.run_id,
                case_ids=[koval.id, nikitin.id],
                template_journal_path=JOURNAL_FILE,
            )
            wb = openpyxl.load_workbook(io.BytesIO(journal_bytes))
            ws = wb.active

            # Строка 13 (Коваль с нарушениями) и строка 14 (Никитин без нарушений)
            for row_idx in (13, 14):
                # Высота строки НЕ должна оставаться 15.75pt из пустых строк шаблона
                h = ws.row_dimensions[row_idx].height
                self.assertIsNotNone(h)
                assert h is not None
                self.assertGreaterEqual(h, 63.0, f"Row {row_idx} height too small: {h}")
                # Перенос текста включён для всех текстовых колонок, включая «Вид КНМ» (col 4) и col 10
                for col_idx in (4, 5, 6, 8, 9, 10):
                    self.assertTrue(
                        ws.cell(row_idx, col_idx).alignment.wrap_text,
                        f"Row {row_idx} col {col_idx} missing wrap_text",
                    )
                # Даты выдачи и срока проведения никогда не пустые
                self.assertIsNotNone(ws.cell(row_idx, 2).value, f"Row {row_idx} missing approval_date")
                self.assertIsNotNone(ws.cell(row_idx, 7).value, f"Row {row_idx} missing inspection_date")

            # У Коваля многострочный текст нарушений -> строка существенно выше 63pt
            assert ws.row_dimensions[13].height is not None
            self.assertGreater(ws.row_dimensions[13].height, 120.0)
            # Номера заданий в выгруженном журнале не дублируются
            self.assertNotEqual(ws.cell(13, 3).value, ws.cell(14, 3).value)
            wb.close()

    def test_task_expands_legal_forms_and_official_address_without_abbreviations(self) -> None:
        from backend.core import documents as docs_mod

        # Проверка расшифровки адресов (край, район, город, посёлок, улица, здание/дом, строение, квартира)
        self.assertEqual(
            docs_mod._format_official_address("660121, г. Красноярск, ул. Парашютная, 90", is_ip=False),
            "660121, Красноярский край, город Красноярск, улица Парашютная, здание 90",
        )
        self.assertEqual(
            docs_mod._format_official_address("660020, г. Красноярск, ул.Спандаряна,6", is_ip=False),
            "660020, Красноярский край, город Красноярск, улица Спандаряна, здание 6",
        )
        self.assertEqual(
            docs_mod._format_official_address(
                "662608, Красноярский край, г. Минусинск, ул. Штабная, 60А, стр. 3",
                is_ip=False,
            ),
            "662608, Красноярский край, город Минусинск, улица Штабная, здание 60А, строение 3",
        )
        self.assertEqual(
            docs_mod._format_official_address(
                "663401, Красноярский край, Мотыгинский муниципальный округ, гп. Мотыгино, ул. Орджоникидзе, 44",
                is_ip=False,
            ),
            "663401, Красноярский край, Мотыгинский муниципальный округ, городской поселок Мотыгино, улица Орджоникидзе, здание 44",
        )
        self.assertEqual(
            docs_mod._format_official_address(
                "663740, Красноярский край, Абанский р-н, п. Абан, ул. Пятницкого, д. 36, кв. 1",
                is_ip=True,
            ),
            "663740, Красноярский край, Абанский район, поселок Абан, улица Пятницкого, дом 36, квартира 1",
        )
        self.assertEqual(
            docs_mod._format_official_address(
                "663020, Красноярский край, Емельяновский р-н, пгт Емельяново",
                is_ip=True,
            ),
            "663020, Красноярский край, Емельяновский район, поселок городского типа Емельяново",
        )

        # Проверка реального Задания DOCX и PDF для юрлиц (АО и ООО)
        with Session(self.engine) as session:
            atp = self._get_case_by_inn(session, "2464156080")
            mintrans = self._get_case_by_inn(session, "2455030482")

            atp_doc = Document(io.BytesIO(render_task_docx(session, atp.id)))
            atp_p6 = atp_doc.paragraphs[6].text
            self.assertIn("Акционерное общество «", atp_p6)
            self.assertNotIn("АО «", atp_p6)
            self.assertNotIn('АО "', atp_p6)
            self.assertIn(
                "660121, Красноярский край, город Красноярск, улица Парашютная, здание 90",
                atp_p6,
            )

            atp_typst = docs_mod._build_task_typst_source(session, atp.id)
            self.assertIn("Акционерное общество «", atp_typst)
            self.assertIn(
                "660121, Красноярский край, город Красноярск, улица Парашютная, здание 90",
                atp_typst,
            )

            mt_doc = Document(io.BytesIO(render_task_docx(session, mintrans.id)))
            mt_p6 = mt_doc.paragraphs[6].text
            self.assertIn("Общество с ограниченной ответственностью «", mt_p6)
            self.assertNotIn("ООО ", mt_p6)
            self.assertIn(
                "662608, Красноярский край, город Минусинск, улица Штабная, здание 60А, строение 3",
                mt_p6,
            )

    def test_warning_docx_and_pdf_match_official_form_and_grammar(self) -> None:
        from backend.core import documents as docs_mod

        w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        with Session(self.engine) as session:
            # 1. Коваль: пп. «б» (2 маршрута: 567/1, 618) + пп. «в» (1 маршрут: 618)
            koval = self._get_case_by_inn(session, "240100226524")
            w_doc = Document(io.BytesIO(render_warning_docx(session, koval.id)))
            w_paras = [p.text for p in w_doc.paragraphs]
            w_text = "\n".join(w_paras)

            # Баланс скобок в п. 3 (исправлена пропущенная закрывающая скобка)
            self.assertIn("(далее – Закон края)).", w_text)
            self.assertNotIn("(далее – Закон края).\t", w_text)
            # Ед./мн. число маршрутов в п. 4
            self.assertIn("по маршрутам регулярных перевозок № 567/1", w_text)
            self.assertIn("по маршруту регулярных перевозок № 618", w_text)
            self.assertNotIn("по маршрутам регулярных перевозок № 618", w_text)
            # Нумерация 1) и 2) присутствует при 2 видах нарушений
            self.assertIn("1) Организовать выполнение рейсов", w_text)
            self.assertIn("2) На транспортных средствах", w_text)
            # Подсказки вынесены в отдельные абзацы, а заполняемые строки имеют правую табуляцию
            for p_idx in (5, 7):
                p_el = w_doc.paragraphs[p_idx]._p
                right_tabs = [
                    t for t in p_el.findall(f".//{w_ns}tabs/{w_ns}tab")
                    if t.attrib.get(f"{w_ns}val") == "right"
                ]
                self.assertTrue(right_tabs, f"Warning P[{p_idx}] missing right tab stop")
                self.assertTrue(w_doc.paragraphs[p_idx].text.endswith("\t"))
            hint_paras = [t for t in w_paras if t.startswith("(приводится описание") or t.startswith("(указываются меры")]
            self.assertEqual(len(hint_paras), 2, hint_paras)
            # Таблица подписей T2 заполнена из run.approver_* и run.inspector_*
            t2_text = "\n".join(c.text for row in w_doc.tables[2].rows for c in row.cells)
            self.assertIn("Черных Артем Владимирович", t2_text)
            self.assertIn("Романчук Денис Петрович", t2_text)

            # PDF-превью Предостережения: герб по центру, без ОКПО/QR, официальный п. 2, рамка ЕРКНМ
            w_typst = docs_mod._build_warning_typst_source(session, koval.id)
            self.assertIn("#align(center)", w_typst)
            self.assertNotIn("ОКПО", w_typst)
            self.assertNotIn("QR-кода", w_typst)
            self.assertIn("Отметка о размещении (дата и учетный номер)", w_typst)
            self.assertIn("2\\. При осуществлении #underline[регионального государственного контроля", w_typst)
            self.assertIn("(далее – Закон края)).", w_typst)
            self.assertIn("по маршруту регулярных перевозок № 618", w_typst)
            self.assertIn("Черных Артем Владимирович", w_typst)
            self.assertIn("Романчук Денис Петрович", w_typst)
            w_pdf = render_warning_pdf(session, koval.id)
            self.assertTrue(w_pdf.startswith(b"%PDF-"))

            # 2. Минтранском: 1 нарушение (пп. «б») по 1 маршруту (557/1) — без «1)» и в ед. ч.
            mintrans = self._get_case_by_inn(session, "2455030482")
            mt_doc = Document(io.BytesIO(render_warning_docx(session, mintrans.id)))
            mt_text = "\n".join(p.text for p in mt_doc.paragraphs)
            self.assertIn("по маршруту регулярных перевозок № 557/1", mt_text)
            self.assertNotIn("по маршрутам регулярных перевозок № 557/1", mt_text)
            self.assertNotIn("1) Организовать выполнение рейсов", mt_text)
            self.assertNotIn("(далее – Закон края)", mt_text)
            self.assertIn("Закона Красноярского края от 16.03.2017 № 3-502", mt_text)

            # 3. Ежемесячный прогон (только пп. «в» на 1 маршруте): полное название Закона № 3-502 в п. 3 и ед. ч.
            monthly = ingest_inspection_run(
                session=session,
                registry_path=None,
                ktu_paths=[KTU_DIR / "за месяц (Июль).xlsm"],
                journal_path=JOURNAL_FILE,
                ktu_letters=[],
                is_quarterly=False,
            )
            single_v_case = session.exec(
                select(CarrierCase).where(
                    CarrierCase.run_id == monthly.run.id,
                    CarrierCase.violation_v_count == 1,
                )
            ).first()
            assert single_v_case is not None
            km_doc = Document(io.BytesIO(render_warning_docx(session, single_v_case.id)))
            km_text = "\n".join(p.text for p in km_doc.paragraphs)
            self.assertIn("Закона Красноярского края от 16.03.2017 № 3-502", km_text)
            self.assertIn("по маршруту регулярных перевозок № ", km_text)
            self.assertNotIn("по маршрутам регулярных перевозок", km_text)
            self.assertNotIn("(далее – Закон края)", km_text)

    def test_monthly_act_excerpt_pdf_and_xlsx_have_no_fake_month_columns(self) -> None:
        from backend.core import documents as docs_mod

        with Session(self.engine) as session:
            # 1-месячный прогон (Июль 2026)
            monthly = ingest_inspection_run(
                session=session,
                registry_path=None,
                ktu_paths=[KTU_DIR / "за месяц (Июль).xlsm"],
                journal_path=JOURNAL_FILE,
                ktu_letters=[],
                is_quarterly=False,
            )
            atp_carrier = session.exec(select(Carrier).where(Carrier.inn == "2464156080")).one()
            atp_m = session.exec(
                select(CarrierCase).where(
                    CarrierCase.run_id == monthly.run.id,
                    CarrierCase.carrier_id == atp_carrier.id,
                )
            ).one()

            src_1m = docs_mod._build_act_excerpt_typst_source(session, atp_m.id)
            self.assertIn("Июль (невып./план)", src_1m)
            self.assertNotIn("[*М2*]", src_1m)
            self.assertNotIn("[*М3*]", src_1m)
            self.assertNotIn("[0/0]", src_1m)
            self.assertNotIn("[*Срыв %*]", src_1m)
            pdf_1m = render_act_excerpt_pdf(session, atp_m.id)
            self.assertTrue(pdf_1m.startswith(b"%PDF-"))

            xlsx_1m = render_act_excerpt_xlsx(session, atp_m.id)
            wb1 = openpyxl.load_workbook(io.BytesIO(xlsx_1m), data_only=False)
            self.assertEqual(wb1.sheetnames, ["Выдержка КТУ", "Ежемесячный свод"])
            ws1_s2 = wb1["Ежемесячный свод"]
            headers_1m = [ws1_s2.cell(4, c).value for c in range(1, ws1_s2.max_column + 1)]
            self.assertEqual(
                headers_1m,
                [
                    "№ маршрута",
                    "Наименование маршрута",
                    "План (Июль 2026)",
                    "Срывы (Июль 2026)",
                    "Дни без ГЛОНАСС (Июль 2026)",
                    "Вывод (пп. «в» / пп. «д»)",
                ],
            )
            wb1.close()

            # 2-месячный прогон (Апрель–Май 2026)
            two_m = ingest_inspection_run(
                session=session,
                registry_path=None,
                ktu_paths=[KTU_APRIL, KTU_MAY],
                journal_path=JOURNAL_FILE,
                ktu_letters=[],
                is_quarterly=False,
            )
            atp_2m = session.exec(
                select(CarrierCase).where(
                    CarrierCase.run_id == two_m.run.id,
                    CarrierCase.carrier_id == atp_carrier.id,
                )
            ).one()
            src_2m = docs_mod._build_act_excerpt_typst_source(session, atp_2m.id)
            self.assertIn("[*Апрель*]", src_2m)
            self.assertIn("[*Май*]", src_2m)
            self.assertNotIn("[*М3*]", src_2m)
            self.assertNotIn("[*Срыв %*]", src_2m)
            self.assertTrue(render_act_excerpt_pdf(session, atp_2m.id).startswith(b"%PDF-"))

            xlsx_2m = render_act_excerpt_xlsx(session, atp_2m.id)
            wb2 = openpyxl.load_workbook(io.BytesIO(xlsx_2m), data_only=False)
            self.assertEqual(wb2.sheetnames, ["Выдержка КТУ", "Свод за период"])
            ws2_s2 = wb2["Свод за период"]
            headers_2m = [ws2_s2.cell(4, c).value for c in range(1, ws2_s2.max_column + 1)]
            self.assertNotIn("План (Месяц 3)", headers_2m)
            self.assertNotIn("Доля срывов, %", headers_2m)
            self.assertIn("План (Май 2026)", headers_2m)
            wb2.close()


if __name__ == "__main__":
    unittest.main()
