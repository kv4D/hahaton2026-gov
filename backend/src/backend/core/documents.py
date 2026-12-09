import copy
import io
import json
import re
import zipfile
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import openpyxl
import typst
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sqlmodel import Session, select

from ..models import (
    Carrier,
    CarrierCase,
    CarrierType,
    InspectionRun,
    RouteAssessment,
    parse_day_list,
)
from .analytics import compute_run_analytics

MONTH_PREPOSITIONAL_RU: dict[int, str] = {
    1: "январе",
    2: "феврале",
    3: "марте",
    4: "апреле",
    5: "мае",
    6: "июне",
    7: "июле",
    8: "августе",
    9: "сентябре",
    10: "октябре",
    11: "ноябре",
    12: "декабре",
}

MONTH_GENITIVE_RU: dict[int, str] = {
    1: "января",
    2: "февраля",
    3: "марта",
    4: "апреля",
    5: "мая",
    6: "июня",
    7: "июля",
    8: "августа",
    9: "сентября",
    10: "октября",
    11: "ноября",
    12: "декабря",
}

FONT_DIR = Path(__file__).resolve().parents[3] / "fonts" / "times_new_roman"
TEMPLATES_DIR = Path(__file__).resolve().parents[1] / "templates"
TASK_TEMPLATE_PATH = TEMPLATES_DIR / "task_template.docx"
WARNING_TEMPLATE_PATH = TEMPLATES_DIR / "warning_template.docx"
SUMMARY_TEMPLATE_PATH = TEMPLATES_DIR / "summary_template.docx"
EXCERPT_TEMPLATE_PATH = TEMPLATES_DIR / "excerpt_template.xlsx"
JOURNAL_TEMPLATE_PATH = TEMPLATES_DIR / "journal_template.xlsx"
COAT_OF_ARMS_PATH = TEMPLATES_DIR / "coat_of_arms.jpg"


def _quarter_label_ru(run: InspectionRun) -> str:
    """Форматирует период для официальных бланков вида '2 квартал 2026 года'."""
    if run.is_quarterly:
        q_num = ((run.report_month - 1) // 3) + 1
        return f"{q_num} квартал {run.report_year} года"
    return run.period_label


def _typst_escape(text: Any) -> str:
    """Экранирует спецсимволы разметки Typst в пользовательском тексте."""
    s = "" if text is None else str(text)
    for ch in ("\\", "#", "*", "_", "[", "]", "$", "@", "<", ">", "`", "~"):
        s = s.replace(ch, f"\\{ch}")
    return s


def _compile_typst(source: str) -> bytes:
    """Компилирует исходник Typst в PDF-байты с кириллическими шрифтами Times New Roman."""
    font_paths = [str(FONT_DIR)] if FONT_DIR.is_dir() else []
    kwargs: dict[str, Any] = {"font_paths": font_paths}
    if TEMPLATES_DIR.is_dir():
        kwargs["root"] = str(TEMPLATES_DIR)
    return typst.compile(source.encode("utf-8"), **kwargs)


def _safe_slug(text: str, max_len: int = 40) -> str:
    """Формирует безопасное имя файла/папки для ZIP и скачивания."""
    cleaned = re.sub(r'[«»"\'\\/:*?<>|.,]+', " ", text)
    cleaned = re.sub(r"\s+", "_", cleaned).strip("_")
    return cleaned[:max_len] or "carrier"


def _fmt_date_ru(d: date | None) -> str:
    return d.strftime("%d.%m.%Y") if d else "«___» _________ 20___ г."


def _fmt_pct_ru(val: float | None) -> str:
    if val is None:
        return "—"
    return f"{val:.1f}%".replace(".", ",")


def _carrier_display_name(carrier: Carrier) -> str:
    """Возвращает официальное полное наименование контролируемого лица."""
    if carrier.full_name:
        return carrier.full_name
    if carrier.carrier_type == CarrierType.IP and carrier.director:
        return f"Индивидуальный предприниматель {carrier.director}"
    return carrier.name


def _format_routes_inline(assessments: list[RouteAssessment]) -> str:
    """Формирует перечень маршрутов вида '№ 567/1 (город Красноярск – поселок Абан), № 618 (...)'."""
    items: list[str] = []
    for a in assessments:
        if a.route_name_snapshot:
            items.append(f"№ {a.route_number_snapshot} ({a.route_name_snapshot})")
        else:
            items.append(f"№ {a.route_number_snapshot}")
    return ", ".join(items)


def _format_ktu_letters_clause(run: InspectionRun) -> str:
    """Формирует формулировку п. 7 Задания с реквизитами писем КГКУ «КТУ»."""
    letters: list[dict[str, str]] = json.loads(run.ktu_letters_json or "[]")
    month_labels: list[str] = json.loads(run.month_labels_json or "[]")
    last_month_label = (
        month_labels[-1].lower()
        if month_labels
        else f"{MONTH_PREPOSITIONAL_RU.get(run.report_month, '')} {run.report_year} года"
    )

    if letters:
        main_letter = letters[-1]
        other_letters = letters[:-1]
        main_ref = f"от {main_letter.get('date', '___')} № {main_letter.get('number', '___')}"
        extra = ""
        if other_letters:
            extra_refs = ", ".join(
                f"от {item.get('date', '___')} № {item.get('number', '___')}"
                for item in other_letters
            )
            extra = (
                f", в том числе {extra_refs} "
                f"(необходимые для оценки соблюдения обязательного требования, указанного в пп. 1 п. 3 задания)"
            )
    else:
        main_ref = "за отчётный период"
        extra = ""

    return (
        f"сведения, поступившие от КГКУ «Краевое транспортное управление» {main_ref} "
        f"о юридических лицах, индивидуальных предпринимателях, уполномоченных участниках договора "
        f"простого товарищества, осуществляющих регулярные перевозки пассажиров и багажа по нерегулируемым "
        f"тарифам по межмуниципальным маршрутам регулярных перевозок за {last_month_label}{extra}; "
        f"информация о действующих на маршрутах регулярных перевозок тарифах и уведомления об изменении "
        f"тарифов, поступившие в министерство транспорта Красноярского края."
    )


def _load_case_bundle(
    session: Session,
    case_id: int,
) -> tuple[InspectionRun, CarrierCase, Carrier, list[RouteAssessment]]:
    """Загружает связку (InspectionRun, CarrierCase, Carrier, RouteAssessments) по id дела."""
    case = session.get(CarrierCase, case_id)
    if case is None:
        raise ValueError(f"Дело перевозчика id={case_id} не найдено.")
    run = session.get(InspectionRun, case.run_id)
    carrier = session.get(Carrier, case.carrier_id)
    if run is None or carrier is None:
        raise ValueError(f"Связанный прогон или перевозчик для дела id={case_id} не найден.")
    assessments = session.exec(
        select(RouteAssessment)
        .where(RouteAssessment.carrier_case_id == case.id)
        .order_by(RouteAssessment.route_number_snapshot)
    ).all()
    return run, case, carrier, assessments


def schedule_run_cases(
    session: Session,
    run_id: int,
    *,
    approval_date: date,
    start_date: date,
    end_date: date,
    case_ids: list[int] | None = None,
    start_seq: int | None = None,
) -> list[CarrierCase]:
    """Распределяет даты проведения наблюдения строго по рабочим дням (Пн–Пт) и нумерует задания (089НР+)."""
    if end_date < start_date:
        raise ValueError("Конечная дата периода не может быть раньше начальной.")

    workdays: list[date] = []
    cur = start_date
    while cur <= end_date:
        if cur.weekday() < 5:  # Пн..Пт (исключаем Сб=5, Вс=6)
            workdays.append(cur)
        cur += timedelta(days=1)

    if not workdays:
        raise ValueError("В выбранном диапазоне нет рабочих дней (Пн–Пт).")

    stmt = (
        select(CarrierCase)
        .where(CarrierCase.run_id == run_id)
        .order_by(CarrierCase.journal_seq, CarrierCase.id)
    )
    cases = session.exec(stmt).all()
    if case_ids is not None:
        allowed = set(case_ids)
        cases = [c for c in cases if c.id in allowed]

    if not cases:
        return []

    seq_cursor = start_seq
    if seq_cursor is None:
        existing_seqs = [c.journal_seq for c in cases if c.journal_seq is not None]
        seq_cursor = min(existing_seqs) if existing_seqs else 1

    total = len(cases)
    num_days = len(workdays)
    for idx, case in enumerate(cases):
        day_index = min(num_days - 1, (idx * num_days) // total)
        case.approval_date = approval_date
        case.inspection_date = workdays[day_index]
        case.journal_seq = seq_cursor + idx
        case.task_number = f"{seq_cursor + idx:03d}НР"
        session.add(case)

    session.commit()
    for case in cases:
        session.refresh(case)
    return cases


def build_erknm_excerpt_text(
    run: InspectionRun,
    case: CarrierCase,
    assessments: list[RouteAssessment],
) -> str:
    """Формирует готовый текст выдержки нарушений для копирования в ЕРКНМ и Журнал заданий."""
    if not case.has_violations:
        return "Нарушения обязательных требований не выявлены"

    blocks: list[str] = []
    clean_routes: list[str] = []
    period_title = _quarter_label_ru(run)
    month_prep = f"{MONTH_PREPOSITIONAL_RU.get(run.report_month, '')} {run.report_year} года"

    for a in assessments:
        violations: list[str] = []
        if a.violation_b and a.q_fail_pct is not None:
            pct_ru = _fmt_pct_ru(a.q_fail_pct)
            excused_note = (
                f" (с учётом исключённых по уважительным причинам {a.excused_trips_hitl} рейс.: {a.excused_reason})"
                if a.excused_trips_hitl > 0 and a.excused_reason
                else ""
            )
            violations.append(
                f'пп. "б", п. 1, ст. 12.3 Закона края от 16.03.2017 № 3-502 — за {period_title} '
                f"количество невыполненных рейсов составляет {a.unfulfilled_effective}{excused_note}, "
                f"количество рейсов, предусмотренных расписанием, составляет {a.planned_total}. "
                f"Максимально допустимое соотношение (10 %) превышено и составляет {pct_ru}."
            )
        if a.violation_v:
            days = parse_day_list(a.glonass_missing_days)
            days_str = ",".join(str(d) for d in days)
            violations.append(
                f'пп. "в", п. 1, ст. 12.3 Закона края от 16.03.2017 № 3-502 — {days_str} числа '
                f"в {month_prep} не осуществлялась передача мониторинговой информации в КГКУ «КТУ»."
            )
        if a.violation_d:
            text_d = (
                a.tariff_violation_text
                or 'пп. "д", п. 1, ст. 12.3 Закона края от 16.03.2017 № 3-502 — нарушен порядок/срок уведомления об изменении тарифа.'
            )
            violations.append(text_d)

        if violations:
            numbered = "\n".join(f"{idx}) {line}" for idx, line in enumerate(violations, start=1))
            blocks.append(f"Нарушение на маршруте № {a.route_number_snapshot}\n{numbered}")
        else:
            clean_routes.append(a.route_number_snapshot)

    if clean_routes and blocks:
        blocks.append(f"Нарушения на маршрутах №№ {', '.join(clean_routes)} — не выявлены")

    return "\n".join(blocks)


def _build_warning_sections(
    run: InspectionRun,
    case: CarrierCase,
    assessments: list[RouteAssessment],
) -> tuple[list[str], list[str], list[tuple[str, str]]]:
    """Собирает точные юридические блоки Предостережения: (действия, принятые меры, нарушенные нормы)."""
    b_routes = [a for a in assessments if a.violation_b]
    v_routes = [a for a in assessments if a.violation_v]
    d_routes = [a for a in assessments if a.violation_d]

    month_prep = f"{MONTH_PREPOSITIONAL_RU.get(run.report_month, '')} {run.report_year} года"
    actions: list[str] = []
    measures: list[str] = []
    norms: list[tuple[str, str]] = []

    if b_routes:
        sentences = []
        for a in b_routes:
            route_label = (
                f"№ {a.route_number_snapshot} ({a.route_name_snapshot})"
                if a.route_name_snapshot
                else f"№ {a.route_number_snapshot}"
            )
            sentences.append(
                f"За {_quarter_label_ru(run)} по маршруту регулярных перевозок {route_label} "
                f"соотношение между количеством не выполненных в течение одного квартала рейсов "
                f"({a.unfulfilled_effective}) и количеством рейсов, предусмотренных для выполнения "
                f"в течение данного квартала установленным расписанием ({a.planned_total}), "
                f"составило {_fmt_pct_ru(a.q_fail_pct)}."
            )
        actions.append(" ".join(sentences))
        measures.append(
            f"Организовать выполнение рейсов по маршрутам регулярных перевозок "
            f"{_format_routes_inline(b_routes)} в соответствии с расписанием."
        )
        norms.append(
            (
                'Подпункт «б», пункт 1, статья 12.3 Закона Красноярского края от 16.03.2017 № 3-502',
                "Соблюдать максимально допустимое соотношение между количеством рейсов, не выполненных "
                "в течение одного квартала, и количеством рейсов, предусмотренных для выполнения "
                "в течение данного квартала установленным расписанием, составляющее 10 процентов.",
            )
        )

    if v_routes:
        sentences = []
        for a in v_routes:
            days = ",".join(str(d) for d in parse_day_list(a.glonass_missing_days))
            route_label = (
                f"№ {a.route_number_snapshot} ({a.route_name_snapshot})"
                if a.route_name_snapshot
                else f"№ {a.route_number_snapshot}"
            )
            sentences.append(
                f"В {month_prep} по маршруту регулярных перевозок {route_label} {days} числа "
                f"не передавалась информация о месте нахождения транспортных средств, используемых "
                f"для регулярных перевозок (о географической широте и долготе местоположения "
                f"транспортного средства, его путевом угле и скорости движения, времени и дате "
                f"фиксации местоположения транспортного средства) в краевое государственное "
                f"казенное учреждение «Краевое транспортное управление»."
            )
        actions.append(" ".join(sentences))
        measures.append(
            f"На транспортных средствах, выполняющих перевозки по маршрутам регулярных перевозок "
            f"{_format_routes_inline(v_routes)}, обеспечить работоспособность навигационных блоков "
            f"системы ГЛОНАСС (ГЛОНАСС/GPS) и передачу информации о месте нахождения транспортных "
            f"средств в краевое государственное казенное учреждение «Краевое транспортное управление»."
        )
        norms.append(
            (
                'Подпункт «в», пункт 1, статья 12.3 Закона Красноярского края от 16.03.2017 № 3-502',
                "Передавать информацию о месте нахождения транспортных средств, используемых для "
                "регулярных перевозок, в региональную информационную систему навигации, при ее "
                "отсутствии — в КГКУ «Краевое транспортное управление».",
            )
        )

    if d_routes:
        sentences = [
            a.tariff_violation_text
            or f"По маршруту регулярных перевозок № {a.route_number_snapshot} нарушены форма или 15-дневный срок уведомления об изменении тарифа (Приказ от 20.03.2025 № 83-9н)."
            for a in d_routes
        ]
        actions.append(" ".join(sentences))
        measures.append(
            f"В случае принятия решения об изменении тарифов на маршрутах регулярных перевозок "
            f"{_format_routes_inline(d_routes)} представлять информацию об изменении тарифов "
            f"не позднее чем за пятнадцать календарных дней до дня начала применения измененных "
            f"тарифов в министерство транспорта Красноярского края по установленной форме (Приказ № 83-9н)."
        )
        norms.append(
            (
                'Подпункт «д», пункт 1, статья 12.3 Закона Красноярского края от 16.03.2017 № 3-502',
                "Представлять информацию об изменении тарифов на регулярные перевозки не позднее чем "
                "за пятнадцать календарных дней до дня начала применения измененных тарифов по "
                "установленной уполномоченным органом форме.",
            )
        )

    return actions, measures, norms


def build_warning_text(session: Session, case_id: int) -> str:
    """Собирает готовый текст проекта Предостережения для копирования в ЕРКНМ / Госуслуги."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    if not case.has_violations:
        return "Оснований для объявления предостережения не выявлено (нарушения отсутствуют)."

    actions, measures, _ = _build_warning_sections(run, case, assessments)
    lines = [
        f"ПРОЕКТ ПРЕДОСТЕРЕЖЕНИЯ о недопустимости нарушения обязательных требований (к Заданию № {case.task_number or 'б/н'})",
        f"Контролируемое лицо: {_carrier_display_name(carrier)}, ИНН: {carrier.inn}"
        + (f", ОГРН(ИП): {carrier.ogrn}" if carrier.ogrn else ""),
        "",
        "Действия или бездействия, которые приводят или могут привести к нарушениям:",
    ]
    for idx, item in enumerate(actions, start=1):
        lines.append(f"{idx}) {item}")
    lines.append("")
    lines.append("Предлагаемые меры по обеспечению соблюдения обязательных требований:")
    for idx, item in enumerate(measures, start=1):
        lines.append(f"{idx}. {item}")
    lines.append("")
    lines.append(
        "Возражение на предостережение может быть подано в соответствии с Положением о региональном "
        "государственном контроле (надзоре), утверждённым постановлением Правительства Красноярского "
        "края от 21.12.2021 № 911-П, и ст. 49 Федерального закона от 31.07.2020 № 248-ФЗ через "
        "Единый портал государственных и муниципальных услуг (https://knd.gosuslugi.ru/)."
    )
    return "\n".join(lines)


def _setup_docx_base() -> Document:
    """Настраивает базовый стиль официального документа Минтранса (Times New Roman 12pt, поля ГОСТ)."""
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(1.8)
        section.bottom_margin = Cm(1.8)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(1.5)
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(11.5)
    return doc


def _add_note_paragraph(doc: Document, text: str) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(8)
    run.italic = True


def _set_paragraph_runs(
    paragraph: Paragraph,
    segments: list[tuple[str, float, bool, bool]],
) -> None:
    """Заменяет текст абзаца с сохранением всех его оригинальных свойств (<w:pPr>).

    segments: список кортежей (text, size_pt, bold, underline).
    """
    p_el = paragraph._p
    for child in list(p_el):
        if child.tag.endswith("}r") or child.tag.endswith("}hyperlink"):
            p_el.remove(child)
    for text, size_pt, is_bold, is_underline in segments:
        if not text:
            continue
        r = paragraph.add_run(text)
        r.font.name = "Times New Roman"
        r.font.size = Pt(size_pt)
        r.bold = is_bold
        r.underline = is_underline


def _insert_paragraph_after(
    ref_paragraph: Paragraph,
    segments: list[tuple[str, float, bool, bool]],
) -> Paragraph:
    """Вставляет новый абзац сразу после ref_paragraph, клонируя его <w:pPr>."""
    new_p = OxmlElement("w:p")
    ref_pPr = ref_paragraph._p.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr")
    if ref_pPr is not None:
        new_p.append(copy.deepcopy(ref_pPr))
    ref_paragraph._p.addnext(new_p)
    p = Paragraph(new_p, ref_paragraph._parent)
    _set_paragraph_runs(p, segments)
    return p


def _remove_paragraph(paragraph: Paragraph) -> None:
    """Безопасно удаляет абзац из XML документа."""
    parent = paragraph._p.getparent()
    if parent is not None:
        parent.remove(paragraph._p)


def render_task_docx(session: Session, case_id: int) -> bytes:
    """Генерирует Задание (.docx) 1-в-1 на основе официального бланка Минтранса (с гербом, полями и подчёркиваниями)."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)

    carrier_str = f"{_carrier_display_name(carrier)}, ИНН: {carrier.inn}"
    if carrier.ogrn:
        carrier_str += f", ОГРН(ИП): {carrier.ogrn}"
    if carrier.address:
        carrier_str += f", {carrier.address}"

    if TASK_TEMPLATE_PATH.is_file():
        doc = Document(TASK_TEMPLATE_PATH)
        paras = doc.paragraphs

        # P[00]: Задание № ___
        task_num_str = f"  {case.task_number}  " if case.task_number else "        "
        _set_paragraph_runs(
            paras[0],
            [("Задание № ", 14.0, False, False), (task_num_str, 14.0, False, True)],
        )

        # P[01]: от «__» ______ 20__ г.
        if case.approval_date:
            _set_paragraph_runs(
                paras[1],
                [
                    ("от «", 12.0, False, False),
                    (f"{case.approval_date.day:02d}", 12.0, False, True),
                    ("» ", 12.0, False, False),
                    (MONTH_GENITIVE_RU[case.approval_date.month], 12.0, False, True),
                    (" ", 12.0, False, False),
                    (f"{case.approval_date.year}", 12.0, False, True),
                    (" г.", 12.0, False, False),
                ],
            )
        else:
            _set_paragraph_runs(
                paras[1],
                [
                    ("от «", 12.0, False, False),
                    ("    ", 12.0, False, True),
                    ("» ", 12.0, False, False),
                    ("              ", 12.0, False, True),
                    (" 20", 12.0, False, False),
                    ("   ", 12.0, False, True),
                    (" г.", 12.0, False, False),
                ],
            )

        # P[06]: 1. Контролируемое лицо
        _set_paragraph_runs(
            paras[6],
            [
                (
                    "1. Контролируемое лицо, в отношении которого проведено контрольное "
                    "(надзорное) мероприятие без взаимодействия: ",
                    12.0,
                    False,
                    False,
                ),
                (f"{carrier_str}   ", 12.0, False, True),
            ],
        )

        # P[08]: 2. Уполномочены
        _set_paragraph_runs(
            paras[8],
            [
                (
                    "2. На проведение контрольного (надзорного) мероприятия без взаимодействия "
                    "с контролируемым лицом уполномочены: ",
                    12.0,
                    False,
                    False,
                ),
                (f"{run.inspector_title} {run.inspector_name}   ", 12.0, False, True),
            ],
        )

        # P[10..12]: 3. Обязательные требования (если не квартальный — убираем пп. «б» 10%)
        if not run.is_quarterly:
            _set_paragraph_runs(
                paras[10],
                [
                    (
                        "3. Контрольное (надзорное) мероприятие без взаимодействия с контролируемым "
                        "лицом проводится в целях оценки соблюдения следующих обязательных требований: ",
                        12.0,
                        False,
                        False,
                    ),
                    (
                        "1) передавать информацию о месте нахождения транспортных средств, используемых "
                        "для регулярных перевозок (о географической широте и долготе местоположения "
                        "транспортного средства, его путевом угле и скорости движения, времени и дате "
                        "фиксации местоположения транспортного средства), в региональную информационную "
                        "систему навигации, при ее отсутствии - в краевое государственное казенное "
                        "учреждение «Краевое транспортное управление» (пп. «в» п. 1 ст. 12.3 Закона "
                        "Красноярского края от 16.03.2017 № 3-502 «Об организации транспортного "
                        "обслуживания населения в Красноярском крае»).   ",
                        12.0,
                        False,
                        True,
                    ),
                    (
                        "(указываются обязательные требования, нормативные правовые акты и их "
                        "структурные единицы, которыми установлены обязательные требования)",
                        10.0,
                        False,
                        False,
                    ),
                ],
            )
            _remove_paragraph(paras[12])
            _remove_paragraph(paras[11])

        # Перечитываем список абзацев после возможного удаления
        for p in doc.paragraphs:
            txt = p.text
            if txt.startswith("4. Объекты контроля:"):
                _set_paragraph_runs(
                    p,
                    [
                        ("4. Объекты контроля: ", 12.0, False, False),
                        (
                            "деятельность по перевозке пассажиров и багажа автомобильным транспортом "
                            "по межмуниципальным маршрутам регулярных перевозок "
                            f"{_format_routes_inline(assessments)}   ",
                            12.0,
                            False,
                            True,
                        ),
                    ],
                )
            elif txt.startswith("5. Место проведения"):
                _set_paragraph_runs(
                    p,
                    [
                        (
                            "5. Место проведения контрольного (надзорного) мероприятия без "
                            "взаимодействия с контролируемым лицом: ",
                            12.0,
                            False,
                            False,
                        ),
                        (f"{run.inspection_place}   ", 12.0, False, True),
                    ],
                )
            elif txt.startswith("6. Срок проведения"):
                _set_paragraph_runs(
                    p,
                    [
                        (
                            "6. Срок проведения контрольного (надзорного) мероприятия без "
                            "взаимодействия с контролируемым лицом: ",
                            12.0,
                            False,
                            False,
                        ),
                        (f"  {_fmt_date_ru(case.inspection_date)}  ", 12.0, False, True),
                    ],
                )
            elif txt.startswith("7. Иные сведения:"):
                _set_paragraph_runs(
                    p,
                    [
                        ("7. Иные сведения: ", 12.0, False, False),
                        (f"{_format_ktu_letters_clause(run)}   ", 12.0, False, True),
                    ],
                )

        # Обновляем блок «Утверждаю» в нижней таблице TBL[1], если изменился утверждающий
        if len(doc.tables) >= 2:
            approver_cell = doc.tables[1].cell(0, 0)
            for ap in approver_cell.paragraphs:
                if "Первый заместитель" in ap.text or "Черных" in ap.text:
                    _set_paragraph_runs(
                        ap,
                        [(f"{run.approver_title} {run.approver_name}", 12.0, False, True)],
                    )
                    break

        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()

    # Fallback если шаблон не найден
    doc = _setup_docx_base()
    doc.add_paragraph(f"Задание № {case.task_number or '______'}")
    doc.add_paragraph(f"1. Контролируемое лицо: {carrier_str}")
    doc.add_paragraph(f"4. Объекты контроля: {_format_routes_inline(assessments)}")
    doc.add_paragraph(f"7. Иные сведения: {_format_ktu_letters_clause(run)}")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _typst_mintrans_header() -> str:
    """Формирует официальный бланк Министерства транспорта Красноярского края с гербом для Typst PDF."""
    coat = '#image("coat_of_arms.jpg", width: 1.45cm)' if COAT_OF_ARMS_PATH.is_file() else ""
    return f"""
#grid(
  columns: (7.8cm, 1fr),
  align: (center, left),
  [
    {coat}
    #v(0.08cm)
    #text(size: 10pt, weight: "bold")[МИНИСТЕРСТВО ТРАНСПОРТА\\ КРАСНОЯРСКОГО КРАЯ] \\
    #v(0.08cm)
    #text(size: 7.5pt)[
      Мира пр-кт, д. 10, г. Красноярск, 660049 \\
      Телефон: (391) 263-55-00, факс: (391) 263-55-15 \\
      E-mail: info\\@mintrans24.ru \\
      ОКПО 48155481, ОГРН 1082468036679 \\
      ИНН/КПП 2466213301/246601001
    ]
  ],
  []
)
#v(0.15cm)
#line(length: 100%, stroke: 0.6pt)
"""


def render_task_pdf(session: Session, case_id: int) -> bytes:
    """Компилирует PDF-превью Задания на проведение наблюдения 1-в-1 по официальному бланку Минтранса."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)

    carrier_str = f"{_carrier_display_name(carrier)}, ИНН: {carrier.inn}"
    if carrier.ogrn:
        carrier_str += f", ОГРН(ИП): {carrier.ogrn}"
    if carrier.address:
        carrier_str += f", {carrier.address}"

    if case.approval_date:
        date_typst = (
            f"от «#underline[{case.approval_date.day:02d}]» "
            f"#underline[{_typst_escape(MONTH_GENITIVE_RU[case.approval_date.month])}] "
            f"#underline[{case.approval_date.year}] г."
        )
    else:
        date_typst = "от «#underline[    ]» #underline[              ] 20#underline[   ] г."

    req_items: list[str] = []
    if run.is_quarterly:
        req_items.append(
            "1) соблюдать максимально допустимое соотношение между количеством рейсов, не выполненных "
            "в течение одного квартала, и количеством рейсов, предусмотренных для выполнения в течение "
            "данного квартала установленным расписанием, составляющее 10 процентов (в случае, если контроль "
            "за соблюдением расписания осуществляется с использованием региональной информационной системы "
            "навигации) (пп. «б» п. 1 ст. 12.3 Закона края от 16.03.2017 № 3-502 «Об организации транспортного "
            "обслуживания населения в Красноярском крае» (далее – Закон края));"
        )
    idx_v = 2 if run.is_quarterly else 1
    idx_d = 3 if run.is_quarterly else 2
    req_items.append(
        f"{idx_v}) передавать информацию о месте нахождения транспортных средств, используемых для регулярных "
        f"перевозок (о географической широте и долготе местоположения транспортного средства, его путевом угле "
        f"и скорости движения, времени и дате фиксации местоположения транспортного средства), в региональную "
        f"информационную систему навигации, при ее отсутствии – в краевое государственное казенное учреждение "
        f"«Краевое транспортное управление» (пп. «в» п. 1 ст. 12.3 Закона края);"
    )
    req_items.append(
        f"{idx_d}) представлять информацию об изменении тарифов на регулярные перевозки в уполномоченный "
        f"исполнительный орган края не позднее чем за пятнадцать календарных дней до дня начала применения "
        f"измененных тарифов по установленной уполномоченным органом форме (пп. «д» п. 1 ст. 12.3 Закона края)."
    )
    req_typst = "\n\n".join(f"#underline[{_typst_escape(item)}]" for item in req_items)

    header = _typst_mintrans_header()
    src = f"""
#set page(paper: "a4", margin: (top: 1.5cm, bottom: 1.5cm, left: 2.5cm, right: 1.5cm))
#set text(font: "Times New Roman", size: 11.5pt, lang: "ru")
#set par(justify: true, leading: 0.58em)

{header}

#v(0.25cm)
#align(center)[
  #text(size: 12pt)[Задание № #underline[{_typst_escape(case.task_number or "          ")}]] \\
  {date_typst} \\
  #v(0.12cm)
  #underline[на проведение наблюдения за соблюдением обязательных требований (статья 74)] \\
  #text(size: 8.5pt)[(указывается наименование контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом (со ссылкой на статью Федерального закона от 31.07.2020 № 248-ФЗ «О государственном контроле (надзоре) и муниципальном контроле в Российской Федерации»))] \\
  #v(0.12cm)
  при осуществлении #underline[регионального государственного контроля (надзора) на автомобильном транспорте, городском наземном электрическом транспорте и в дорожном хозяйстве] \\
  #text(size: 8.5pt)[(указывается наименование вида контроля)]
]

#v(0.25cm)
1. Контролируемое лицо (при наличии): #underline[{_typst_escape(carrier_str)}] \\
#align(center)[#text(size: 8.5pt)[(фамилия, имя, отчество (при наличии) гражданина, индивидуального предпринимателя или наименование организации, ИНН, ОГРН (ОГРНИП), адрес регистрации)]]

2. Уполномочены на проведение контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом: #underline[{_typst_escape(run.inspector_title)} {_typst_escape(run.inspector_name)}] \\
#align(center)[#text(size: 8.5pt)[(фамилия, имя, отчество (при наличии), должность должностного лица (должностных лиц), уполномоченного (уполномоченных) на проведение контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом)]]

3. Обязательные требования, подлежащие оценке в рамках контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом:

{req_typst}

4. Объекты контроля: деятельность по перевозке пассажиров и багажа автомобильным транспортом по межмуниципальным маршрутам регулярных перевозок #underline[{_typst_escape(_format_routes_inline(assessments))}]

5. Место проведения контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом: #underline[{_typst_escape(run.inspection_place)}]

6. Срок проведения контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом: #underline[{_typst_escape(_fmt_date_ru(case.inspection_date))}]

7. Иные сведения: #underline[{_typst_escape(_format_ktu_letters_clause(run))}]

#v(0.5cm)
#table(
  columns: (1fr, 4.2cm),
  stroke: none,
  inset: 2pt,
  [
    Утверждаю: \\
    #underline[{_typst_escape(run.approver_title)} {_typst_escape(run.approver_name)}] \\
    #text(size: 8.5pt)[(должность, фамилия, имя, отчество (при наличии) руководителя, заместителя руководителя контрольного (надзорного) органа, утвердившего задание)]
  ],
  [
    #v(0.95cm)
    #align(center)[
      #line(length: 100%, stroke: 0.5pt)
      #text(size: 8.5pt)[(подпись)]
    ]
  ]
)
"""
    return _compile_typst(src)


def render_act_excerpt_pdf(session: Session, case_id: int) -> bytes:
    """Компилирует PDF-свод «Сводные данные и Выдержка из сведений для Акта ЕРКНМ» через Typst."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    month_labels: list[str] = json.loads(run.month_labels_json or "[]")
    m1_lbl = month_labels[0].split()[0] if len(month_labels) > 0 else "М1"
    m2_lbl = month_labels[1].split()[0] if len(month_labels) > 1 else "М2"
    m3_lbl = month_labels[2].split()[0] if len(month_labels) > 2 else "М3"

    rows_typst: list[str] = []
    for a in assessments:
        status_parts: list[str] = []
        if a.violation_b:
            status_parts.append("пп. «б»")
        if a.violation_v:
            status_parts.append("пп. «в»")
        if a.violation_d:
            status_parts.append("пп. «д»")
        verdict = ", ".join(status_parts) if status_parts else "Норма"
        glonass = ",".join(str(d) for d in parse_day_list(a.glonass_missing_days)) or "—"
        excused = f" (-{a.excused_trips_hitl})" if a.excused_trips_hitl > 0 else ""

        rows_typst.append(
            f"  [{_typst_escape(a.route_number_snapshot)}], "
            f"[{a.unfulfilled_m1}/{a.planned_m1}], "
            f"[{a.unfulfilled_m2}/{a.planned_m2}], "
            f"[{a.unfulfilled_m3}/{a.planned_m3}], "
            f"[{a.unfulfilled_effective}{_typst_escape(excused)}/{a.planned_total}], "
            f"[{_typst_escape(_fmt_pct_ru(a.q_fail_pct))}], "
            f"[{_typst_escape(glonass)}], "
            f"[*{_typst_escape(verdict)}*],"
        )

    excerpt_text = build_erknm_excerpt_text(run, case, assessments)
    excerpt_typst = "\n\n".join(
        _typst_escape(line) for line in excerpt_text.splitlines() if line.strip()
    )

    hitl_block = ""
    excused_notes = [
        f"Маршрут № {a.route_number_snapshot}: снято {a.excused_trips_hitl} рейс. ({a.excused_reason or 'уважительная причина по ст. 12.3'})"
        for a in assessments
        if a.excused_trips_hitl > 0
    ]
    if excused_notes or case.hitl_note:
        items_str = "\n".join(f"- {_typst_escape(x)}" for x in excused_notes)
        note_str = f"\nКомментарий инспектора: {_typst_escape(case.hitl_note)}" if case.hitl_note else ""
        hitl_block = f"""
#v(0.25cm)
*Учёт обстоятельств инспектором (Human-in-the-Loop, ст. 12.3):*
{items_str}
{note_str}
"""

    src = f"""
#set page(paper: "a4", margin: (top: 1.6cm, bottom: 1.6cm, left: 1.8cm, right: 1.5cm))
#set text(font: "Times New Roman", size: 10.5pt, lang: "ru")

#align(center)[
  #text(size: 12pt, weight: "bold")[СВОДНЫЕ ДАННЫЕ И ВЫДЕРЖКА ИЗ СВЕДЕНИЙ КГКУ «КТУ»] \\
  #text(size: 10pt)[к Акту наблюдения за соблюдением обязательных требований (Задание № {_typst_escape(case.task_number or "б/н")})]
]
#line(length: 100%, stroke: 0.6pt)

*Период проверки:* {_typst_escape(run.period_label)} #h(1cm) *Дата наблюдения:* {_typst_escape(_fmt_date_ru(case.inspection_date))} \\
*Контролируемое лицо:* {_typst_escape(_carrier_display_name(carrier))} \\
*ИНН:* {_typst_escape(carrier.inn)} #h(0.8cm) *ОГРН(ИП):* {_typst_escape(carrier.ogrn or "—")}

#v(0.25cm)
*Детализация по маршрутам (невыполнено / план):*
#table(
  columns: (auto, auto, auto, auto, auto, auto, 1fr, auto),
  inset: 5pt,
  align: center,
  stroke: 0.5pt,
  fill: (x, y) => if y == 0 {{ luma(235) }},
  [*№ м-та*], [*{_typst_escape(m1_lbl)}*], [*{_typst_escape(m2_lbl)}*], [*{_typst_escape(m3_lbl)}*], [*Итого*], [*Срыв %*], [*Нет ГЛОНАСС*], [*Вывод*],
{chr(10).join(rows_typst)}
)

#v(0.25cm)
*Итоговая формулировка для внесения в Акт ЕРКНМ и Журнал заданий:*
#block(inset: 8pt, stroke: 0.5pt, radius: 3pt, width: 100%)[
  {excerpt_typst}
]
{hitl_block}

#v(0.5cm)
#grid(
  columns: (2fr, 1fr),
  [Подготовил: {_typst_escape(run.inspector_title)}],
  [#align(right)[{_typst_escape(run.inspector_name)}]]
)
"""
    return _compile_typst(src)


def render_act_excerpt_xlsx(session: Session, case_id: int) -> bytes:
    """Генерирует Excel-выдержку КТУ (.xlsx) 1-в-1 по официальному шаблону Минтранса + лист расчёта с формулами."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    month_labels: list[str] = json.loads(run.month_labels_json or "[]")
    ktu_letters: list[dict[str, str]] = json.loads(run.ktu_letters_json or "[]")
    m1 = month_labels[0] if len(month_labels) > 0 else "Месяц 1"
    m2 = month_labels[1] if len(month_labels) > 1 else "Месяц 2"
    m3 = month_labels[2] if len(month_labels) > 2 else "Месяц 3"

    letters_clause = ""
    if ktu_letters:
        refs = ", ".join(
            f"от {item.get('date', '___')} № {item.get('number', '___')}"
            for item in ktu_letters
        )
        letters_clause = f", поступивших от КГКУ «Краевое транспортное управление» {refs}"
    months_title = ", ".join(m.lower() for m in month_labels) if month_labels else run.period_label
    title_text = (
        "Выдержка из сведений о юридических лицах, индивидуальных предпринимателях, уполномоченных "
        "участниках договора простого товарищества, осуществляющих регулярные перевозки пассажиров "
        "и багажа по нерегулируемым тарифам по межмуниципальным маршрутам регулярных перевозок за "
        f"{months_title}{letters_clause}"
    )

    # Группируем исходные строки КТУ по месяцам из source_trace_json
    rows_by_month: dict[str, list[tuple[str, dict[str, Any]]]] = {m: [] for m in month_labels}
    for a in assessments:
        trace = json.loads(a.source_trace_json or "{}")
        for krow in trace.get("ktu_rows", []):
            m_lbl = krow.get("month") or (month_labels[-1] if month_labels else run.period_label)
            rows_by_month.setdefault(m_lbl, []).append((a.route_number_snapshot, krow))
    ordered_months = list(month_labels) + [m for m in rows_by_month if m not in month_labels]

    bold = Font(name="Times New Roman", size=10.5, bold=True)
    regular = Font(name="Times New Roman", size=10)
    header_fill = PatternFill("solid", fgColor="DCE6F1")
    violation_fill = PatternFill("solid", fgColor="FCE4D6")
    thin = Side(style="thin", color="888888")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- Лист 1: Выдержка КТУ (1-в-1 клон оригинального файла Дениса со всеми стилями, ширинами и сноской) ---
    if EXCERPT_TEMPLATE_PATH.is_file():
        wb = openpyxl.load_workbook(EXCERPT_TEMPLATE_PATH)
        # Удаляем пустые Лист2 / Лист3 из шаблона
        for extra_name in list(wb.sheetnames[1:]):
            del wb[extra_name]
        ws1 = wb.active
        ws1.title = "Выдержка КТУ"

        # Сохраняем эталонные стили из шаблона Коваля до очистки строк
        month_row_styles = [copy.copy(ws1.cell(4, c)._style) for c in range(1, 9)]
        month_row_height = ws1.row_dimensions[4].height or 15.75
        data_row_styles = [copy.copy(ws1.cell(5, c)._style) for c in range(1, 9)]
        data_row_height = ws1.row_dimensions[5].height or 15.75
        footnote_style = copy.copy(ws1.cell(14, 1)._style)
        footnote_height = ws1.row_dimensions[14].height or 81.0
        footnote_text = ws1.cell(14, 1).value or (
            "* - К невыполненным рейсам не относятся рейсы, не выполненные вследствие дорожно-транспортных "
            "происшествий, произошедших по вине иных участников дорожного движения, снижения скорости движения "
            "транспортных средств, вызванного неблагоприятными погодными условиями или образовавшимися заторами "
            "на автомобильных дорогах, временных ограничений или прекращения движения транспортных средств, а "
            "также рейсы, не учтенные вследствие технических сбоев в региональной информационной системе навигации."
        )

        # Обновляем шапку A1, сохраняя её оригинальный стиль
        ws1["A1"].value = title_text

        # Снимаем старые объединения ячеек начиная со строки 4 и очищаем старые данные шаблона
        for rng in list(ws1.merged_cells.ranges):
            if rng.min_row >= 4:
                ws1.unmerge_cells(str(rng))
        if ws1.max_row >= 4:
            ws1.delete_rows(4, ws1.max_row - 3)

        cur_row = 4
        for m_lbl in ordered_months:
            items = rows_by_month.get(m_lbl, [])
            if not items:
                continue
            ws1.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=8)
            ws1.cell(cur_row, 1, m_lbl)
            for col_idx in range(1, 9):
                ws1.cell(cur_row, col_idx)._style = copy.copy(month_row_styles[col_idx - 1])
            ws1.row_dimensions[cur_row].height = month_row_height
            cur_row += 1

            for seq_idx, (rnum, krow) in enumerate(items, start=1):
                orig_seq = max(1, int(krow.get("row", 5 + seq_idx)) - 5)
                vals = [
                    orig_seq,
                    krow.get("ktu_carrier_raw") or carrier.name,
                    rnum,
                    krow.get("glonass_missing_days") or "",
                    int(krow.get("planned", 0)),
                    int(krow.get("unfulfilled", 0)),
                    krow.get("full_day_miss_days") or "",
                    int(krow.get("delayed_trips_gt10m", 0)),
                ]
                for col_idx, val in enumerate(vals, start=1):
                    c = ws1.cell(cur_row, col_idx, val)
                    c._style = copy.copy(data_row_styles[col_idx - 1])
                # Автоувеличение высоты если длинный список дат в колонках D/G
                max_len = max(len(str(vals[3])), len(str(vals[6])))
                ws1.row_dimensions[cur_row].height = max(data_row_height, 31.5 if max_len > 22 else data_row_height)
                cur_row += 1

        cur_row += 1
        ws1.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=8)
        fn = ws1.cell(cur_row, 1, footnote_text)
        fn._style = copy.copy(footnote_style)
        ws1.row_dimensions[cur_row].height = footnote_height
    else:
        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "Выдержка КТУ"
        ws1.merge_cells("A1:H1")
        ws1["A1"] = title_text
        ws1["A1"].font = bold

    # --- Лист 2: Квартальный расчёт (сводка с живыми Excel-формулами) ---
    ws2 = wb.create_sheet(title="Квартальный расчёт")

    ws2.merge_cells("A1:M1")
    ws2["A1"] = f"Квартальный расчёт соблюдения ст. 12.3 Закона № 3-502 (Задание № {case.task_number or 'б/н'})"
    ws2["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    ws2["A1"].alignment = Alignment(horizontal="center")

    ws2.merge_cells("A2:M2")
    ws2["A2"] = f"Перевозчик: {_carrier_display_name(carrier)} | ИНН: {carrier.inn} | Период: {run.period_label}"
    ws2["A2"].font = bold

    headers = [
        "№ маршрута",
        "Наименование маршрута",
        f"План ({m1})",
        f"Срывы ({m1})",
        f"План ({m2})",
        f"Срывы ({m2})",
        f"План ({m3})",
        f"Срывы ({m3})",
        "Уважит. (HITL)",
        "Итого план",
        "Итого срывов",
        "Доля срывов, %",
        "Дни без ГЛОНАСС (отч. мес.)",
    ]
    for col_idx, text in enumerate(headers, start=1):
        cell = ws2.cell(4, col_idx, text)
        cell.font = bold
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, a in enumerate(assessments, start=5):
        ws2.cell(idx, 1, a.route_number_snapshot)
        ws2.cell(idx, 2, a.route_name_snapshot or "")
        ws2.cell(idx, 3, a.planned_m1)
        ws2.cell(idx, 4, a.unfulfilled_m1)
        ws2.cell(idx, 5, a.planned_m2)
        ws2.cell(idx, 6, a.unfulfilled_m2)
        ws2.cell(idx, 7, a.planned_m3)
        ws2.cell(idx, 8, a.unfulfilled_m3)
        ws2.cell(idx, 9, a.excused_trips_hitl)
        ws2.cell(idx, 10, f"=C{idx}+E{idx}+G{idx}")
        ws2.cell(idx, 11, f"=MAX(0,D{idx}+F{idx}+H{idx}-I{idx})")
        ws2.cell(idx, 12, f"=IF(J{idx}>0,ROUND(K{idx}/J{idx}*100,1),0)")
        ws2.cell(idx, 13, ",".join(str(d) for d in parse_day_list(a.glonass_missing_days)))

        row_has_viol = a.violation_b or a.violation_v or a.violation_d
        for col_idx in range(1, 14):
            c = ws2.cell(idx, col_idx)
            c.font = regular
            c.border = border
            if 3 <= col_idx <= 12:
                c.alignment = Alignment(horizontal="center")
            if row_has_viol:
                c.fill = violation_fill

    widths = [13, 38, 12, 12, 12, 12, 12, 12, 14, 12, 13, 14, 24]
    for idx, w in enumerate(widths, start=1):
        ws2.column_dimensions[get_column_letter(idx)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def render_run_summary_docx(
    session: Session,
    run_id: int,
    *,
    case_ids: list[int] | None = None,
) -> bytes:
    """Генерирует 'Сводные данные о выявленных нарушениях' (.docx) 1-в-1 по форме Минтранса (Times New Roman 14pt)."""
    run = session.get(InspectionRun, run_id)
    if run is None:
        raise ValueError(f"Прогон id={run_id} не найден.")

    cases = session.exec(
        select(CarrierCase)
        .where(CarrierCase.run_id == run_id)
        .order_by(CarrierCase.journal_seq, CarrierCase.id)
    ).all()
    if case_ids is not None:
        allowed = set(case_ids)
        cases = [c for c in cases if c.id in allowed]

    quarter_ru = _quarter_label_ru(run)
    month_prep = f"{MONTH_PREPOSITIONAL_RU.get(run.report_month, '')} {run.report_year} года"

    if SUMMARY_TEMPLATE_PATH.is_file():
        doc = Document(SUMMARY_TEMPLATE_PATH)
        # Сохраняем заголовок P[0] и пустую строку P[1], удаляем старые примеры
        for old_p in list(doc.paragraphs[2:]):
            _remove_paragraph(old_p)
        base_style = doc.paragraphs[0].style
    else:
        doc = _setup_docx_base()
        p_title = doc.add_paragraph("Сводные данные о выявленных нарушениях")
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("")
        base_style = None

    def _add_summary_p(text: str = "", *, bold: bool = False) -> None:
        p = doc.add_paragraph(style=base_style) if base_style is not None else doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if text:
            r = p.add_run(text)
            r.font.name = "Times New Roman"
            r.font.size = Pt(14)
            r.bold = bold

    total_cases = len(cases)
    for idx, case in enumerate(cases, start=1):
        carrier = session.get(Carrier, case.carrier_id)
        assert carrier is not None
        assessments = session.exec(
            select(RouteAssessment)
            .where(RouteAssessment.carrier_case_id == case.id)
            .order_by(RouteAssessment.route_number_snapshot)
        ).all()

        punct = "." if idx == total_cases else ";"
        display_name = _carrier_display_name(carrier)
        if display_name.startswith("Индивидуальный предприниматель "):
            short_name = "ИП " + display_name[len("Индивидуальный предприниматель ") :]
        else:
            short_name = display_name
        _add_summary_p(f"{idx}. {short_name}, ИНН: {carrier.inn}{punct}", bold=False)

        if not case.has_violations:
            _add_summary_p("Нарушений не выявлено.", bold=True)
            _add_summary_p("")
            continue

        b_routes = [a for a in assessments if a.violation_b]
        v_routes = [a for a in assessments if a.violation_v]
        d_routes = [a for a in assessments if a.violation_d]

        _add_summary_p("Выявлено нарушение", bold=True)

        if b_routes:
            _add_summary_p("пп. «Б» п. 1 ст. 12.3 Закона края от 16.03.2017 № 3-502", bold=True)
            for a in b_routes:
                _add_summary_p(
                    f"По маршруту № {a.route_number_snapshot} количество рейсов предусмотренных "
                    f"расписанием за {quarter_ru} составляет {a.planned_total}, количество "
                    f"не выполненных рейсов за {quarter_ru} составляет {a.unfulfilled_effective}, "
                    f"соответственно соотношение составляет {_fmt_pct_ru(a.q_fail_pct)}"
                )
                _add_summary_p("")

        if v_routes:
            _add_summary_p("пп. «В» п. 1 ст. 12.3 Закона края от 16.03.2017 № 3-502", bold=True)
            for a in v_routes:
                days = ",".join(str(d) for d in parse_day_list(a.glonass_missing_days))
                _add_summary_p(
                    f"По маршруту № {a.route_number_snapshot} – {days} числа в {month_prep} "
                    f"не осуществлялась передача мониторинговой информации в КГКУ «КТУ»."
                )
                _add_summary_p("")

        if d_routes:
            _add_summary_p("пп. «Д» п. 1 ст. 12.3 Закона края от 16.03.2017 № 3-502", bold=True)
            for a in d_routes:
                _add_summary_p(
                    a.tariff_violation_text
                    or f"По маршруту № {a.route_number_snapshot} нарушены порядок или срок уведомления об изменении тарифа."
                )
                _add_summary_p("")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def render_warning_docx(session: Session, case_id: int) -> bytes:
    """Генерирует проект Предостережения (.docx) 1-в-1 на основе официального бланка Минтранса с гербом и рамкой ЕРКНМ."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    quarter_ru = _quarter_label_ru(run)
    month_prep = f"{MONTH_PREPOSITIONAL_RU.get(run.report_month, '')} {run.report_year} года"

    b_routes = [a for a in assessments if a.violation_b]
    v_routes = [a for a in assessments if a.violation_v]
    d_routes = [a for a in assessments if a.violation_d]

    carrier_str = f"{_carrier_display_name(carrier)}, ИНН: {carrier.inn}"
    if carrier.address:
        carrier_str += f", {carrier.address}"

    # Собираем абзацы действий (п. 2), норм (п. 3) и мер (п. 4) строго в формулировках официального бланка
    action_paragraphs: list[str] = []
    norm_paragraphs: list[str] = []
    measure_paragraphs: list[str] = []
    item_idx = 1

    if b_routes:
        for i, a in enumerate(b_routes):
            r_lbl = (
                f"№ {a.route_number_snapshot} ({a.route_name_snapshot})"
                if a.route_name_snapshot
                else f"№ {a.route_number_snapshot}"
            )
            prefix = f"{item_idx}) " if i == 0 else ""
            action_paragraphs.append(
                f"{prefix}За {quarter_ru} по маршруту регулярных перевозок {r_lbl} "
                f"соотношение между количеством не выполненных в течение одного квартала рейсов "
                f"({a.unfulfilled_effective}) и количеством рейсов, предусмотренных для выполнения "
                f"в течение данного квартала установленным расписанием ({a.planned_total}), "
                f"составило {_fmt_pct_ru(a.q_fail_pct)}."
            )
        norm_paragraphs.append(
            "соблюдать максимально допустимое соотношение между количеством рейсов, не выполненных "
            "в течение одного квартала, и количеством рейсов, предусмотренных для выполнения в течение "
            "данного квартала установленным расписанием, составляющее 10 процентов (в случае, если контроль "
            "за соблюдением расписания осуществляется с использованием региональной информационной системы "
            "навигации) (пп. «б» п. 1 ст. 12.3 Закона Красноярского края от 16.03.2017 № 3-502 "
            "«Об организации транспортного обслуживания населения в Красноярском крае» (далее – Закон края)."
        )
        measure_paragraphs.append(
            f"{item_idx}) Организовать выполнение рейсов по маршрутам регулярных перевозок "
            f"{_format_routes_inline(b_routes)} в соответствии с расписанием."
        )
        item_idx += 1

    if v_routes:
        for i, a in enumerate(v_routes):
            days = ",".join(str(d) for d in parse_day_list(a.glonass_missing_days))
            r_lbl = (
                f"№ {a.route_number_snapshot} ({a.route_name_snapshot})"
                if a.route_name_snapshot
                else f"№ {a.route_number_snapshot}"
            )
            prefix = f"{item_idx}) " if i == 0 else ""
            action_paragraphs.append(
                f"{prefix}В {month_prep} по маршруту регулярных перевозок {r_lbl} {days} числа "
                f"не передавалась информация о месте нахождения транспортных средств, используемых "
                f"для регулярных перевозок (о географической широте и долготе местоположения "
                f"транспортного средства, его путевом угле и скорости движения, времени и дате "
                f"фиксации местоположения транспортного средства) в краевое государственное казенное "
                f"учреждение «Краевое транспортное управление»."
            )
        norm_paragraphs.append(
            "передавать информацию о месте нахождения транспортных средств, используемых для регулярных "
            "перевозок (о географической широте и долготе местоположения транспортного средства, его "
            "путевом угле и скорости движения, времени и дате фиксации местоположения транспортного "
            "средства), в региональную информационную систему навигации, при ее отсутствии - в краевое "
            "государственное казенное учреждение «Краевое транспортное управление» "
            "(пп. «в» п. 1 ст. 12.3 Закона края)."
        )
        measure_paragraphs.append(
            f"{item_idx}) На транспортных средствах, выполняющих перевозки по маршрутам регулярных перевозок "
            f"{_format_routes_inline(v_routes)}, обеспечить работоспособность навигационных блоков системы "
            f"ГЛОНАСС (ГЛОНАСС/GPS) и передачу информации о месте нахождения транспортных средств "
            f"(о географической широте и долготе местоположения транспортного средства, его путевом угле и "
            f"скорости движения, времени и дате фиксации местоположения транспортного средства) в краевое "
            f"государственное казенное учреждение «Краевое транспортное управление»."
        )
        item_idx += 1

    if d_routes:
        for i, a in enumerate(d_routes):
            prefix = f"{item_idx}) " if i == 0 else ""
            action_paragraphs.append(
                prefix
                + (
                    a.tariff_violation_text
                    or f"По маршруту регулярных перевозок № {a.route_number_snapshot} нарушены форма или 15-дневный срок уведомления об изменении тарифа."
                )
            )
        norm_paragraphs.append(
            "представлять информацию об изменении тарифов на регулярные перевозки не позднее чем за "
            "пятнадцать календарных дней до дня начала применения измененных тарифов по установленной "
            "уполномоченным органом форме (пп. «д» п. 1 ст. 12.3 Закона края)."
        )
        measure_paragraphs.append(
            f"{item_idx}) При изменении тарифов по маршрутам регулярных перевозок "
            f"{_format_routes_inline(d_routes)} представлять уведомление не позднее чем за 15 календарных "
            f"дней до начала применения тарифов по установленной форме (Приказ № 83-9н)."
        )

    if not action_paragraphs:
        action_paragraphs.append("Нарушения обязательных требований не выявлены.")
        norm_paragraphs.append("Нарушения обязательных требований не выявлены.")
        measure_paragraphs.append("Принятие профилактических мер не требуется.")

    if WARNING_TEMPLATE_PATH.is_file():
        doc = Document(WARNING_TEMPLATE_PATH)
        paras = doc.paragraphs

        # P[02]: от «__» ______ 20__ № ____
        w_date = case.warning_date or case.inspection_date
        if w_date:
            date_segs: list[tuple[str, float, bool, bool]] = [
                ("от «", 12.0, False, False),
                (f"{w_date.day:02d}", 12.0, False, True),
                ("» ", 12.0, False, False),
                (MONTH_GENITIVE_RU[w_date.month], 12.0, False, True),
                (" ", 12.0, False, False),
                (f"{w_date.year}", 12.0, False, True),
                (" г. № ", 12.0, False, False),
                (case.warning_number or "        ", 12.0, False, True),
            ]
        else:
            date_segs = [
                ("от «", 12.0, False, False),
                ("    ", 12.0, False, True),
                ("» ", 12.0, False, False),
                ("            ", 12.0, False, True),
                (" 20", 12.0, False, False),
                ("   ", 12.0, False, True),
                (" № ", 12.0, False, False),
                (case.warning_number or "        ", 12.0, False, True),
            ]
        _set_paragraph_runs(paras[2], date_segs)

        # P[05]: 1. Контролируемое лицо
        _set_paragraph_runs(
            paras[5],
            [("1. ", 12.0, False, False), (f"{carrier_str}   ", 12.0, False, True)],
        )

        # P[10..12]: действия (в шаблоне Коваля 3 абзаца: 10, 11, 12)
        hint_actions = (
            "   (приводится описание, включая адрес (место) (при наличии), действий (бездействия), "
            "организации, ее должностных лиц и (или) работников, индивидуального предпринимателя и (или) "
            "его работников, которые могут привести/приводят к нарушениям обязательных требований)"
        )
        # P[14..15]: нормы (в шаблоне 2 абзаца: 14, 15)
        hint_norms = (
            "  (указываются обязательные требования, нормативные правовые акты, включая их "
            "структурные единицы, предусматривающие указанные требования)"
        )
        # P[20..21]: меры (в шаблоне 2 абзаца: 20, 21)
        hint_measures = (
            "   (указываются меры, которые необходимо принять контролируемому лицу для обеспечения "
            "соблюдения обязательных требований, а также при необходимости сроки их принятия "
            "(не может быть указано требование о предоставлении контролируемым лицом сведений и документов))"
        )

        # Фиксируем ссылки на опорные абзацы до модификации дерева
        p_act_anchor, p_act_extra1, p_act_extra2 = paras[10], paras[11], paras[12]
        p_norm_anchor, p_norm_extra = paras[14], paras[15]
        p_meas_anchor, p_meas_extra = paras[20], paras[21]
        p_objection = paras[22]

        # Заполняем блок 2 (действия)
        _remove_paragraph(p_act_extra2)
        _remove_paragraph(p_act_extra1)
        last_ref = p_act_anchor
        for idx, text in enumerate(action_paragraphs):
            is_last = idx == len(action_paragraphs) - 1
            segs = [(f"{text}  ", 12.0, False, True)]
            if is_last:
                segs.append((hint_actions, 10.0, False, False))
            if idx == 0:
                _set_paragraph_runs(p_act_anchor, segs)
            else:
                last_ref = _insert_paragraph_after(last_ref, segs)

        # Заполняем блок 3 (нормы)
        _remove_paragraph(p_norm_extra)
        last_ref = p_norm_anchor
        for idx, text in enumerate(norm_paragraphs):
            is_last = idx == len(norm_paragraphs) - 1
            segs = [(f"{text} ", 12.0, False, True)]
            if is_last:
                segs.append((hint_norms, 10.0, False, False))
            if idx == 0:
                _set_paragraph_runs(p_norm_anchor, segs)
            else:
                last_ref = _insert_paragraph_after(last_ref, segs)

        # Заполняем блок 4 (меры)
        _remove_paragraph(p_meas_extra)
        last_ref = p_meas_anchor
        for idx, text in enumerate(measure_paragraphs):
            is_last = idx == len(measure_paragraphs) - 1
            segs = [(f"{text}  ", 12.0, False, True)]
            if is_last:
                segs.append((hint_measures, 10.0, False, False))
            if idx == 0:
                _set_paragraph_runs(p_meas_anchor, segs)
            else:
                last_ref = _insert_paragraph_after(last_ref, segs)

        # P[22]: пункт 5 (возражение по 911-П)
        _set_paragraph_runs(
            p_objection,
            [
                ("5. Вы в праве подать возражение на данное предостережение в порядке установленном ", 12.0, False, False),
                (
                    "п. 3.4 раздела 3 Положения о региональном государственном контроле (надзоре) "
                    "на автомобильном транспорте, городском наземном электрическом транспорте и в "
                    "дорожном хозяйстве, утвержденного постановлением Правительства Красноярского края "
                    "от 21.12.2021 № 911-П   ",
                    12.0,
                    False,
                    True,
                ),
                (
                    "(указывается положение о виде контроля, которым установлен порядок подачи и "
                    "рассмотрения возражения в отношении предостережения)",
                    10.0,
                    False,
                    False,
                ),
            ],
        )

        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()

    # Fallback если шаблон не найден
    doc = _setup_docx_base()
    doc.add_paragraph(f"Предостережение: {carrier_str}")
    for t in action_paragraphs:
        doc.add_paragraph(t)
    doc.add_paragraph("Постановление Правительства Красноярского края от 21.12.2021 № 911-П")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def render_warning_pdf(session: Session, case_id: int) -> bytes:
    """Компилирует PDF-превью Предостережения 1-в-1 по официальному бланку Минтранса с гербом и рамкой ЕРКНМ."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    actions, measures, norms = _build_warning_sections(run, case, assessments)

    carrier_str = f"{_carrier_display_name(carrier)}, ИНН: {carrier.inn}"
    if carrier.address:
        carrier_str += f", {carrier.address}"

    w_date = case.warning_date or case.inspection_date
    if w_date:
        date_typst = (
            f"от «#underline[{w_date.day:02d}]» "
            f"#underline[{_typst_escape(MONTH_GENITIVE_RU[w_date.month])}] "
            f"#underline[{w_date.year}] г. № #underline[{_typst_escape(case.warning_number or '        ')}]"
        )
    else:
        date_typst = f"от «#underline[    ]» #underline[            ] 20#underline[   ] № #underline[{_typst_escape(case.warning_number or '        ')}]"

    actions_typst = "\n\n".join(
        f"#underline[{idx}) {_typst_escape(x)}]" for idx, x in enumerate(actions, start=1)
    ) or "#underline[Нарушения обязательных требований не выявлены.]"

    norms_typst = "\n\n".join(
        f"#underline[{_typst_escape(body)} ({_typst_escape(title)})]" for title, body in norms
    ) or "#underline[Нарушения обязательных требований не выявлены.]"

    measures_typst = "\n\n".join(
        f"#underline[{idx}) {_typst_escape(x)}]" for idx, x in enumerate(measures, start=1)
    ) or "#underline[Принятие профилактических мер не требуется.]"

    coat = '#image("coat_of_arms.jpg", width: 1.45cm)' if COAT_OF_ARMS_PATH.is_file() else ""

    src = f"""
#set page(paper: "a4", margin: (top: 1.5cm, bottom: 1.5cm, left: 2.5cm, right: 1.5cm))
#set text(font: "Times New Roman", size: 11.5pt, lang: "ru")
#set par(justify: true, leading: 0.56em)

#grid(
  columns: (7.8cm, 1fr),
  align: (center, right),
  [
    {coat}
    #v(0.08cm)
    #text(size: 10pt, weight: "bold")[МИНИСТЕРСТВО ТРАНСПОРТА\\ КРАСНОЯРСКОГО КРАЯ] \\
    #v(0.08cm)
    #text(size: 7.5pt)[
      Мира пр-кт, д. 10, г. Красноярск, 660049 \\
      Телефон: (391) 263-55-00, факс: (391) 263-55-15 \\
      E-mail: info\\@mintrans24.ru \\
      ОКПО 48155481, ОГРН 1082468036679 \\
      ИНН/КПП 2466213301/246601001
    ]
  ],
  [
    #v(0.8cm)
    #box(stroke: 0.6pt, inset: 6pt, width: 6.2cm)[
      #align(center)[
        #text(size: 8.5pt)[
          Место нанесения двухмерного штрихового кода (QR-кода), обеспечивающего переход на страницу в информационно-телекоммуникационной сети «Интернет», содержащую запись о предостережении в ЕРКНМ
        ]
      ]
    ]
  ]
)
#v(0.15cm)
#line(length: 100%, stroke: 0.6pt)

#v(0.2cm)
#align(center)[
  #text(size: 12pt, weight: "bold")[Предостережение о недопустимости нарушения обязательных требований] \\
  #v(0.1cm)
  {date_typst}
]

#v(0.2cm)
1. #underline[{_typst_escape(carrier_str)}] \\
#text(size: 8.5pt)[(указывается фамилия, имя, отчество (при наличии) гражданина или наименование организации (в родительном падеже), их индивидуальные номера налогоплательщика, адрес места нахождения/регистрации)]

2. В министерство транспорта Красноярского края (далее – Министерство) поступили сведения о готовящихся нарушениях обязательных требований или признаках нарушений обязательных требований, а именно:

{actions_typst} \\
#text(size: 8.5pt)[(приводится описание действий (бездействия), которые могут привести/приводят к нарушениям обязательных требований)]

3. Указанные действия (бездействие) могут привести/приводят к нарушениям следующих обязательных требований:

{norms_typst} \\
#text(size: 8.5pt)[(указываются обязательные требования, нормативные правовые акты, включая их структурные единицы)]

4. В соответствии с частью 1 статьи 49 Федерального закона от 31 июля 2020 г. № 248-ФЗ «О государственном контроле (надзоре) и муниципальном контроле в Российской Федерации»

#align(center)[
  *ОБЪЯВЛЯЮ ПРЕДОСТЕРЕЖЕНИЕ* \\
  *о недопустимости нарушения обязательных требований* \\
  *и предлагаю:*
]

{measures_typst} \\
#text(size: 8.5pt)[(указываются меры, которые необходимо принять контролируемому лицу для обеспечения соблюдения обязательных требований)]

5. Вы в праве подать возражение на данное предостережение в порядке установленном #underline[п. 3.4 раздела 3 Положения о региональном государственном контроле (надзоре) на автомобильном транспорте, городском наземном электрическом транспорте и в дорожном хозяйстве, утвержденного постановлением Правительства Красноярского края от 21.12.2021 № 911-П] #text(size: 8.5pt)[(указывается положение о виде контроля, которым установлен порядок подачи и рассмотрения возражения в отношении предостережения)].

#v(0.45cm)
#table(
  columns: (1fr, 4.2cm),
  stroke: none,
  inset: 3pt,
  [
    #underline[{_typst_escape(run.approver_title)}] \\
    #text(size: 8.5pt)[(должность лица, уполномоченного на объявление предостережения)]
  ],
  [
    #align(center)[
      #underline[{_typst_escape(run.approver_name)}] \\
      #text(size: 8.5pt)[(фамилия, инициалы)]
    ]
  ],
  [
    #v(0.35cm)
    #text(size: 9pt)[Исполнитель: {_typst_escape(run.inspector_name)}]
  ],
  [
    #v(0.35cm)
    #align(center)[
      #line(length: 100%, stroke: 0.5pt)
      #text(size: 8.5pt)[(подпись)]
    ]
  ]
)
"""
    return _compile_typst(src)


def render_analytics_pdf(session: Session, run_id: int) -> bytes:
    """Компилирует управленческий аналитический отчёт / досье по прогону через Typst."""
    analytics = compute_run_analytics(session, run_id, persist=True)
    kpis = analytics["kpis"]
    rd = analytics["risk_distribution"]

    trend_rows = "\n".join(
        f"  [{_typst_escape(m['month_label'])}], [{m['planned']}], [{m['unfulfilled']}], [{_typst_escape(_fmt_pct_ru(m['fail_pct']))}], [{m['routes_over_10pct']}],"
        for m in analytics["monthly_trend"]
    )
    top_rows = "\n".join(
        f"  [{_typst_escape(item['carrier_name'])}], [{_typst_escape(item['inn'])}], [{item['risk_score']}], [{_typst_escape(item['risk_level'])}], [{_typst_escape(_fmt_pct_ru(item['max_fail_pct']))}], [{item['max_glonass_days']}],"
        for item in analytics["top_violators"][:10]
    )
    anomalies_typst = "\n".join(
        f"- *{_typst_escape(a['carrier_name'])} (№ {_typst_escape(a['route_number'])}):* {_typst_escape(a['explanation'])}"
        for a in analytics["anomalies"][:10]
    ) or "- Аномалий не обнаружено."

    summary_typst = "\n\n".join(
        _typst_escape(line) for line in analytics["executive_summary"].splitlines() if line.strip()
    )

    src = f"""
#set page(paper: "a4", margin: (top: 1.6cm, bottom: 1.6cm, left: 1.8cm, right: 1.5cm))
#set text(font: "Times New Roman", size: 10.5pt, lang: "ru")

#align(center)[
  #text(size: 13pt, weight: "bold")[УПРАВЛЕНЧЕСКИЙ АНАЛИТИЧЕСКИЙ ОТЧЁТ КНД] \\
  #text(size: 10pt)[Министерство транспорта Красноярского края — {_typst_escape(analytics['period_label'])}]
]
#line(length: 100%, stroke: 0.7pt)

*Ключевые показатели прогона:*
- Проверено перевозчиков: *{kpis['total_cases']}* (маршрутов НР: *{kpis['total_routes']}*)
- Перевозчиков с нарушениями: *{kpis['cases_with_violations']}* (пп. «б»: *{kpis['routes_violation_b']}* маршр., пп. «в»: *{kpis['routes_violation_v']}* маршр.)
- Требуют внимания инспектора (HITL): *{kpis['cases_needing_attention']}*
- Распределение рисков: критический — *{rd.get('critical', 0)}*, высокий — *{rd.get('high', 0)}*, средний — *{rd.get('medium', 0)}*, низкий — *{rd.get('low', 0)}*

#v(0.2cm)
*Динамика по месяцам:*
#table(
  columns: (1fr, auto, auto, auto, auto),
  inset: 5pt,
  align: center,
  stroke: 0.5pt,
  fill: (x, y) => if y == 0 {{ luma(235) }},
  [*Месяц*], [*План рейсов*], [*Невыполнено*], [*Доля срывов*], [*Маршрутов >10%*],
{trend_rows}
)

#v(0.2cm)
*Топ-10 перевозчиков по индексу риска (досье для руководства):*
#table(
  columns: (1fr, auto, auto, auto, auto, auto),
  inset: 5pt,
  align: center,
  stroke: 0.5pt,
  fill: (x, y) => if y == 0 {{ luma(235) }},
  [*Перевозчик*], [*ИНН*], [*Риск*], [*Уровень*], [*Макс. срыв*], [*Дн. ГЛОНАСС*],
{top_rows}
)

#v(0.2cm)
*Аномалии (ML IsolationForest + доменные индикаторы):*
{anomalies_typst}

#v(0.2cm)
*Резюме для руководителя:*
#block(inset: 8pt, stroke: 0.5pt, radius: 3pt, width: 100%)[
  {summary_typst}
]
"""
    return _compile_typst(src)


def render_updated_journal_xlsx(
    session: Session,
    run_id: int,
    *,
    case_ids: list[int] | None = None,
    template_journal_path: Path | str | None = None,
) -> bytes:
    """Дописывает дела прогона в копию 'Журнал заданий.xlsx' (или создаёт новый Журнал с нуля)."""
    run = session.get(InspectionRun, run_id)
    if run is None:
        raise ValueError(f"Прогон id={run_id} не найден.")

    cases = session.exec(
        select(CarrierCase)
        .where(CarrierCase.run_id == run_id)
        .order_by(CarrierCase.journal_seq, CarrierCase.id)
    ).all()
    if case_ids is not None:
        allowed = set(case_ids)
        cases = [c for c in cases if c.id in allowed]

    # Ищем исходный шаблон Журнала: явный путь -> путь из прогона -> новый файл
    source_path: Path | None = Path(template_journal_path) if template_journal_path else None
    if source_path is None:
        source_files = json.loads(run.source_files_json or "{}")
        jp = source_files.get("journal_path")
        if jp and Path(jp).is_file():
            source_path = Path(jp)

    row_template_styles: list[Any] | None = None
    if source_path is not None and source_path.is_file():
        wb = openpyxl.load_workbook(source_path)
        ws = wb.active
        if ws.max_row >= 4:
            row_template_styles = [copy.copy(ws.cell(4, c)._style) for c in range(1, 11)]
        # Находим первую строку начиная с 4-й, где колонка C (номер задания) пуста
        next_row = 4
        while next_row <= ws.max_row and ws.cell(next_row, 3).value is not None:
            next_row += 1
    elif JOURNAL_TEMPLATE_PATH.is_file():
        wb = openpyxl.load_workbook(JOURNAL_TEMPLATE_PATH)
        ws = wb.active
        row_template_styles = [copy.copy(ws.cell(4, c)._style) for c in range(1, 11)]
        if ws.max_row >= 4:
            ws.delete_rows(4, ws.max_row - 3)
        next_row = 4
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Журнал заданий"
        headers = [
            "№ п/п",
            "Дата выдачи задания",
            "Номер задания",
            "Вид КНМ",
            "Контролируемое лицо и ИНН",
            "Объекты контроля",
            "Срок проведения КНМ",
            "Итог проведения наблюдения",
            "Акт (дата и № ЕРКНМ)",
            "Предостережение (дата и №)",
        ]
        for col_idx, h in enumerate(headers, start=1):
            cell = ws.cell(3, col_idx, h)
            cell.font = Font(name="Times New Roman", size=10, bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        next_row = 4

    font_cell = Font(name="Times New Roman", size=10)
    wrap_align = Alignment(vertical="top", wrap_text=True)

    for case in cases:
        carrier = session.get(Carrier, case.carrier_id)
        assert carrier is not None
        assessments = session.exec(
            select(RouteAssessment)
            .where(RouteAssessment.carrier_case_id == case.id)
            .order_by(RouteAssessment.route_number_snapshot)
        ).all()

        routes_short = ", ".join(f"№ {a.route_number_snapshot}" for a in assessments)
        objects_text = (
            "деятельности по перевозке пассажиров и багажа автомобильным транспортом "
            f"по межмуниципальному маршруту регулярных перевозок ({routes_short})"
        )
        result_text = build_erknm_excerpt_text(run, case, assessments)
        act_text = (
            f"{case.act_date.strftime('%d.%m.%Y')} № {case.act_number}"
            if case.act_date and case.act_number
            else (case.act_number or "")
        )
        if not case.has_violations:
            warning_text = "Нет"
        elif case.warning_date and case.warning_number:
            warning_text = f"{case.warning_date.strftime('%d.%m.%Y')} № {case.warning_number}"
        elif case.warning_date:
            warning_text = f"{case.warning_date.strftime('%d.%m.%Y')} №"
        else:
            warning_text = "Проект сформирован"

        values = [
            case.journal_seq,
            case.approval_date,
            case.task_number,
            "Наблюдение за соблюдением обязательных требований",
            f"{_carrier_display_name(carrier)}, ИНН: {carrier.inn}",
            objects_text,
            case.inspection_date,
            result_text,
            act_text,
            warning_text,
        ]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(next_row, col_idx, val)
            if row_template_styles is not None:
                cell._style = copy.copy(row_template_styles[col_idx - 1])
            else:
                cell.font = font_cell
                cell.alignment = wrap_align
            if isinstance(val, date):
                cell.number_format = "DD.MM.YYYY"
        next_row += 1

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def build_run_export_zip(
    session: Session,
    run_id: int,
    *,
    case_ids: list[int] | None = None,
) -> bytes:
    """Упаковывает полный пакет документов прогона в один .zip-архив."""
    cases = session.exec(
        select(CarrierCase)
        .where(CarrierCase.run_id == run_id)
        .order_by(CarrierCase.journal_seq, CarrierCase.id)
    ).all()
    if case_ids is not None:
        allowed = set(case_ids)
        cases = [c for c in cases if c.id in allowed]

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "00_Журнал_заданий.xlsx",
            render_updated_journal_xlsx(session, run_id, case_ids=case_ids),
        )
        zf.writestr(
            "00_Сводные_данные_о_нарушениях.docx",
            render_run_summary_docx(session, run_id, case_ids=case_ids),
        )
        zf.writestr(
            "00_Управленческий_отчёт.pdf",
            render_analytics_pdf(session, run_id),
        )

        for case in cases:
            carrier = session.get(Carrier, case.carrier_id)
            assert carrier is not None
            prefix = case.task_number or f"case_{case.id}"
            slug = _safe_slug(carrier.name)
            folder = f"Дела/{prefix}_{slug}"

            zf.writestr(f"{folder}/Задание_{prefix}.docx", render_task_docx(session, case.id))
            zf.writestr(f"{folder}/Задание_{prefix}.pdf", render_task_pdf(session, case.id))
            zf.writestr(f"{folder}/Свод_для_Акта_{prefix}.pdf", render_act_excerpt_pdf(session, case.id))
            zf.writestr(f"{folder}/Выдержка_КТУ_{prefix}.xlsx", render_act_excerpt_xlsx(session, case.id))

            if case.has_violations:
                zf.writestr(
                    f"{folder}/Предостережение_{prefix}.docx",
                    render_warning_docx(session, case.id),
                )
                zf.writestr(
                    f"{folder}/Предостережение_{prefix}.pdf",
                    render_warning_pdf(session, case.id),
                )

    return buf.getvalue()
