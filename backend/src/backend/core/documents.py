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
from docx.shared import Cm, Pt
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


def _typst_escape(text: Any) -> str:
    """Экранирует спецсимволы разметки Typst в пользовательском тексте."""
    s = "" if text is None else str(text)
    for ch in ("\\", "#", "*", "_", "[", "]", "$", "@", "<", ">", "`", "~"):
        s = s.replace(ch, f"\\{ch}")
    return s


def _compile_typst(source: str) -> bytes:
    """Компилирует исходник Typst в PDF-байты с кириллическими шрифтами Times New Roman."""
    font_paths = [str(FONT_DIR)] if FONT_DIR.is_dir() else []
    return typst.compile(source.encode("utf-8"), font_paths=font_paths)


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
    period_title = run.period_label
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
                f"За {run.period_label} по маршруту регулярных перевозок {route_label} "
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


def render_task_docx(session: Session, case_id: int) -> bytes:
    """Генерирует редактируемое Задание на проведение наблюдения (.docx) 1-в-1 по форме Минтранса."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    doc = _setup_docx_base()

    # Шапка бланка Министерства
    header_p = doc.add_paragraph()
    header_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    header_p.paragraph_format.space_after = Pt(2)
    r_org = header_p.add_run("МИНИСТЕРСТВО ТРАНСПОРТА КРАСНОЯРСКОГО КРАЯ\n")
    r_org.bold = True
    r_org.font.size = Pt(11)
    r_req = header_p.add_run(
        "Мира пр-кт, д. 10, г. Красноярск, 660049, телефон: (391) 263-55-00, "
        "http://mintrans.krskstate.ru, e-mail: info@mintrans24.ru"
    )
    r_req.font.size = Pt(8.5)

    # Блок «Утверждаю» (справа)
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.cell(0, 0).text = ""
    right_cell = tbl.cell(0, 1)
    rp = right_cell.paragraphs[0]
    rp.paragraph_format.space_after = Pt(2)
    r1 = rp.add_run("Утверждаю:\n")
    r1.bold = True
    r1.font.size = Pt(10.5)
    r2 = rp.add_run(f"{run.approver_title}\n{run.approver_name}\n\n____________________ (подпись)")
    r2.font.size = Pt(10)

    # Заголовок Задания
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(8)
    title.paragraph_format.space_after = Pt(2)
    rt = title.add_run(f"Задание № {case.task_number or '______'}")
    rt.bold = True
    rt.font.size = Pt(13)

    if case.approval_date:
        date_str = f"от «{case.approval_date.day:02d}» {MONTH_GENITIVE_RU[case.approval_date.month]} {case.approval_date.year} г."
    else:
        date_str = "от «____» ______________ 20___ г."
    p_date = doc.add_paragraph(date_str)
    p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_date.paragraph_format.space_after = Pt(4)

    p_kind = doc.add_paragraph(
        "на проведение наблюдения за соблюдением обязательных требований (статья 74)"
    )
    p_kind.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_kind.runs[0].bold = True
    _add_note_paragraph(
        doc,
        "(вид контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом, "
        "ст. 74 Федерального закона от 31.07.2020 № 248-ФЗ)",
    )

    p_ctrl = doc.add_paragraph(
        "при осуществлении регионального государственного контроля (надзора) на автомобильном "
        "транспорте, городском наземном электрическом транспорте и в дорожном хозяйстве"
    )
    p_ctrl.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Пункты 1..7
    carrier_str = f"{_carrier_display_name(carrier)}, ИНН: {carrier.inn}"
    if carrier.ogrn:
        carrier_str += f", ОГРН(ИП): {carrier.ogrn}"
    if carrier.address:
        carrier_str += f", {carrier.address}"

    p1 = doc.add_paragraph()
    p1.add_run("1. Контролируемое лицо, в отношении которого проводится контрольное (надзорное) мероприятие без взаимодействия: ").bold = True
    p1.add_run(carrier_str)

    p2 = doc.add_paragraph()
    p2.add_run("2. На проведение контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом уполномочен: ").bold = True
    p2.add_run(f"{run.inspector_title} {run.inspector_name}")

    p3 = doc.add_paragraph()
    p3.add_run("3. Контрольное (надзорное) мероприятие без взаимодействия проводится в целях оценки соблюдения следующих обязательных требований:").bold = True

    req_items: list[str] = []
    if run.is_quarterly:
        req_items.append(
            "соблюдать максимально допустимое соотношение между количеством рейсов, не выполненных "
            "в течение одного квартала, и количеством рейсов, предусмотренных для выполнения в течение "
            "данного квартала установленным расписанием, составляющее 10 процентов "
            "(пп. «б» п. 1 ст. 12.3 Закона Красноярского края от 16.03.2017 № 3-502);"
        )
    req_items.append(
        "передавать информацию о месте нахождения транспортных средств, используемых для "
        "регулярных перевозок, в региональную информационную систему навигации, при ее отсутствии — "
        "в КГКУ «Краевое транспортное управление» (пп. «в» п. 1 ст. 12.3 Закона края);"
    )
    req_items.append(
        "представлять информацию об изменении тарифов на регулярные перевозки не позднее чем за "
        "пятнадцать календарных дней до дня начала применения измененных тарифов по установленной "
        "форме (пп. «д» п. 1 ст. 12.3 Закона края)."
    )
    for idx, req_text in enumerate(req_items, start=1):
        pr = doc.add_paragraph(f"{idx}) {req_text}")
        pr.paragraph_format.left_indent = Cm(0.6)
        pr.paragraph_format.space_after = Pt(2)

    p4 = doc.add_paragraph()
    p4.add_run("4. Объекты контроля: ").bold = True
    p4.add_run(
        "деятельность по перевозке пассажиров и багажа автомобильным транспортом по "
        f"межмуниципальным маршрутам регулярных перевозок {_format_routes_inline(assessments)}"
    )

    p5 = doc.add_paragraph()
    p5.add_run("5. Место проведения контрольного (надзорного) мероприятия без взаимодействия: ").bold = True
    p5.add_run(run.inspection_place)

    p6 = doc.add_paragraph()
    p6.add_run("6. Срок проведения контрольного (надзорного) мероприятия без взаимодействия: ").bold = True
    p6.add_run(_fmt_date_ru(case.inspection_date))

    p7 = doc.add_paragraph()
    p7.add_run("7. Иные сведения: ").bold = True
    p7.add_run(_format_ktu_letters_clause(run))

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def render_task_pdf(session: Session, case_id: int) -> bytes:
    """Компилирует PDF-превью Задания на проведение наблюдения через Typst."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)

    carrier_str = f"{_carrier_display_name(carrier)}, ИНН: {carrier.inn}"
    if carrier.ogrn:
        carrier_str += f", ОГРН(ИП): {carrier.ogrn}"
    if carrier.address:
        carrier_str += f", {carrier.address}"

    if case.approval_date:
        date_str = f"от «{case.approval_date.day:02d}» {MONTH_GENITIVE_RU[case.approval_date.month]} {case.approval_date.year} г."
    else:
        date_str = "от «____» ______________ 20___ г."

    req_lines: list[str] = []
    if run.is_quarterly:
        req_lines.append(
            "соблюдать максимально допустимое соотношение невыполненных рейсов за квартал (не более 10 %) "
            "(пп. «б» п. 1 ст. 12.3 Закона Красноярского края от 16.03.2017 № 3-502);"
        )
    req_lines.append(
        "передавать информацию о месте нахождения транспортных средств в КГКУ «КТУ» "
        "(пп. «в» п. 1 ст. 12.3 Закона края);"
    )
    req_lines.append(
        "представлять информацию об изменении тарифов не позднее чем за 15 календарных дней "
        "по установленной форме (пп. «д» п. 1 ст. 12.3 Закона края)."
    )
    req_typst = "\n".join(
        f"+ {_typst_escape(item)}" for item in req_lines
    )

    src = f"""
#set page(paper: "a4", margin: (top: 1.8cm, bottom: 1.8cm, left: 2.4cm, right: 1.5cm))
#set text(font: "Times New Roman", size: 11pt, lang: "ru")
#set par(justify: true, leading: 0.65em)

#align(center)[
  *МИНИСТЕРСТВО ТРАНСПОРТА КРАСНОЯРСКОГО КРАЯ* \\
  #text(size: 8.5pt)[Мира пр-кт, д. 10, г. Красноярск, 660049, тел.: (391) 263-55-00, e-mail: info\\@mintrans24.ru]
]
#line(length: 100%, stroke: 0.6pt)

#grid(
  columns: (1fr, 1fr),
  [],
  [
    *Утверждаю:* \\
    {_typst_escape(run.approver_title)} \\
    {_typst_escape(run.approver_name)} \\
    #v(0.6cm)
    #line(length: 55%, stroke: 0.5pt) #text(size: 8.5pt)[(подпись)]
  ]
)

#v(0.4cm)
#align(center)[
  #text(size: 13pt, weight: "bold")[Задание № {_typst_escape(case.task_number or "______")}] \\
  {_typst_escape(date_str)} \\
  #v(0.15cm)
  *на проведение наблюдения за соблюдением обязательных требований (статья 74)* \\
  #text(size: 8.5pt, style: "italic")[(Федеральный закон от 31.07.2020 № 248-ФЗ «О государственном контроле (надзоре) и муниципальном контроле в РФ»)] \\
  #v(0.15cm)
  при осуществлении регионального государственного контроля (надзора) на автомобильном транспорте, городском наземном электрическом транспорте и в дорожном хозяйстве
]

#v(0.3cm)
*1. Контролируемое лицо:* {_typst_escape(carrier_str)}

*2. Уполномоченное лицо:* {_typst_escape(run.inspector_title)} {_typst_escape(run.inspector_name)}

*3. Обязательные требования, подлежащие оценке:*
{req_typst}

*4. Объекты контроля:* деятельность по перевозке пассажиров и багажа автомобильным транспортом по межмуниципальным маршрутам регулярных перевозок {_typst_escape(_format_routes_inline(assessments))}

*5. Место проведения наблюдения:* {_typst_escape(run.inspection_place)}

*6. Срок проведения наблюдения:* {_typst_escape(_fmt_date_ru(case.inspection_date))}

*7. Иные сведения:* {_typst_escape(_format_ktu_letters_clause(run))}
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
    """Генерирует 2-листовой Excel к Акту ЕРКНМ: Лист 1 — выдержка КТУ 1-в-1 с форматом Минтранса, Лист 2 — расчёт с формулами."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    month_labels: list[str] = json.loads(run.month_labels_json or "[]")
    ktu_letters: list[dict[str, str]] = json.loads(run.ktu_letters_json or "[]")
    m1 = month_labels[0] if len(month_labels) > 0 else "Месяц 1"
    m2 = month_labels[1] if len(month_labels) > 1 else "Месяц 2"
    m3 = month_labels[2] if len(month_labels) > 2 else "Месяц 3"

    wb = openpyxl.Workbook()

    bold = Font(name="Times New Roman", size=10.5, bold=True)
    regular = Font(name="Times New Roman", size=10)
    italic_small = Font(name="Times New Roman", size=9, italic=True)
    header_fill = PatternFill("solid", fgColor="DCE6F1")
    month_fill = PatternFill("solid", fgColor="EDEDED")
    violation_fill = PatternFill("solid", fgColor="FCE4D6")
    thin = Side(style="thin", color="888888")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- Лист 1: Выдержка КТУ (1-в-1 в формате Дениса, помесячные блоки исходных строк) ---
    ws1 = wb.active
    ws1.title = "Выдержка КТУ"

    letters_clause = ""
    if ktu_letters:
        refs = ", ".join(
            f"от {item.get('date', '___')} № {item.get('number', '___')}"
            for item in ktu_letters
        )
        letters_clause = f", поступивших от КГКУ «Краевое транспортное управление» {refs}"
    months_title = ", ".join(m.lower() for m in month_labels) if month_labels else run.period_label

    ws1.merge_cells("A1:H1")
    ws1["A1"] = (
        "Выдержка из сведений о юридических лицах, индивидуальных предпринимателях, уполномоченных "
        "участниках договора простого товарищества, осуществляющих регулярные перевозки пассажиров "
        "и багажа по нерегулируемым тарифам по межмуниципальным маршрутам регулярных перевозок за "
        f"{months_title}{letters_clause}"
    )
    ws1["A1"].font = Font(name="Times New Roman", size=10.5, bold=True)
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws1.row_dimensions[1].height = 48

    ktu_headers = [
        "№ п/п",
        "Наименование организации, Ф.И.О. индивидуального предпринимателя",
        "Порядковый номер маршрута",
        'Дата(ы) не осуществления перевозчиком передачи мониторинговой информации в КГКУ "КТУ"',
        "Количество рейсов, предусмотренных для выполнения установленным расписанием",
        "Количество не выполненных рейсов*",
        "Дата(ы) не выполнения в отсутствие ЧС в течение дня ни одного рейса, предусмотренного расписанием",
        "Количество рейсов, выполненных с отклонением свыше 10 минут от расписания",
    ]
    for col_idx, text in enumerate(ktu_headers, start=1):
        c = ws1.cell(2, col_idx, text)
        c.font = bold
        c.fill = header_fill
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws1.row_dimensions[2].height = 46

    # Группируем исходные строки КТУ по месяцам из source_trace_json
    rows_by_month: dict[str, list[tuple[str, dict[str, Any]]]] = {m: [] for m in month_labels}
    for a in assessments:
        trace = json.loads(a.source_trace_json or "{}")
        for krow in trace.get("ktu_rows", []):
            m_lbl = krow.get("month") or (month_labels[-1] if month_labels else run.period_label)
            rows_by_month.setdefault(m_lbl, []).append((a.route_number_snapshot, krow))

    cur_row = 4
    ordered_months = list(month_labels) + [m for m in rows_by_month if m not in month_labels]
    for m_lbl in ordered_months:
        items = rows_by_month.get(m_lbl, [])
        if not items:
            continue
        ws1.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=8)
        mc = ws1.cell(cur_row, 1, m_lbl)
        mc.font = bold
        mc.fill = month_fill
        mc.alignment = Alignment(horizontal="left", vertical="center")
        for col_idx in range(1, 9):
            ws1.cell(cur_row, col_idx).border = border
        cur_row += 1

        for seq_idx, (rnum, krow) in enumerate(items, start=1):
            # Исходный порядковый номер строки в листе Отчёт = source_row - 5 (данные со строки 6)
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
                c.font = regular
                c.border = border
                c.alignment = Alignment(
                    horizontal="left" if col_idx == 2 else "center",
                    vertical="center",
                    wrap_text=True,
                )
            cur_row += 1

    cur_row += 1
    ws1.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=8)
    fn = ws1.cell(
        cur_row,
        1,
        "* - К невыполненным рейсам не относятся рейсы, не выполненные вследствие дорожно-транспортных "
        "происшествий, произошедших по вине иных участников дорожного движения, снижения скорости движения "
        "транспортных средств, вызванного неблагоприятными погодными условиями или образовавшимися заторами "
        "на автомобильных дорогах, временных ограничений или прекращения движения транспортных средств, а "
        "также рейсы, не учтенные вследствие технических сбоев в региональной информационной системе навигации.",
    )
    fn.font = italic_small
    fn.alignment = Alignment(wrap_text=True, vertical="top")
    ws1.row_dimensions[cur_row].height = 42

    for idx, w in enumerate([8, 34, 14, 24, 14, 14, 22, 14], start=1):
        ws1.column_dimensions[get_column_letter(idx)].width = w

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
    case_ids: Optional[list[int]] = None,
) -> bytes:
    """Генерирует единый документ 'Сводные данные о выявленных нарушениях' (.docx, Приложение №5) по всему прогону."""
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

    month_prep = f"{MONTH_PREPOSITIONAL_RU.get(run.report_month, '')} {run.report_year} года"
    doc = _setup_docx_base()

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rt = p_title.add_run("Сводные данные о выявленных нарушениях")
    rt.bold = True
    rt.font.size = Pt(13)

    p_sub = doc.add_paragraph(f"Период: {run.period_label}")
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for idx, case in enumerate(cases, start=1):
        carrier = session.get(Carrier, case.carrier_id)
        assert carrier is not None
        assessments = session.exec(
            select(RouteAssessment)
            .where(RouteAssessment.carrier_case_id == case.id)
            .order_by(RouteAssessment.route_number_snapshot)
        ).all()

        p_car = doc.add_paragraph()
        p_car.paragraph_format.space_before = Pt(8)
        r_car = p_car.add_run(f"{idx}. {_carrier_display_name(carrier)}, ИНН: {carrier.inn};")
        r_car.bold = True

        if not case.has_violations:
            doc.add_paragraph("Нарушений не выявлено.")
            continue

        b_routes = [a for a in assessments if a.violation_b]
        v_routes = [a for a in assessments if a.violation_v]
        d_routes = [a for a in assessments if a.violation_d]

        p_flag = doc.add_paragraph()
        p_flag.add_run("Выявлено нарушение").bold = True

        if b_routes:
            pb_h = doc.add_paragraph()
            pb_h.add_run("пп. «б» п. 1 ст. 12.3 Закона края от 16.03.2017 № 3-502").bold = True
            for a in b_routes:
                doc.add_paragraph(
                    f"По маршруту № {a.route_number_snapshot} количество рейсов, предусмотренных "
                    f"расписанием за {run.period_label}, составляет {a.planned_total}, количество "
                    f"не выполненных рейсов составляет {a.unfulfilled_effective}, соответственно "
                    f"соотношение составляет {_fmt_pct_ru(a.q_fail_pct)}."
                )

        if v_routes:
            pv_h = doc.add_paragraph()
            pv_h.add_run("пп. «в» п. 1 ст. 12.3 Закона края от 16.03.2017 № 3-502").bold = True
            for a in v_routes:
                days = ",".join(str(d) for d in parse_day_list(a.glonass_missing_days))
                doc.add_paragraph(
                    f"По маршруту № {a.route_number_snapshot} – {days} числа в {month_prep} "
                    f"не осуществлялась передача мониторинговой информации в КГКУ «КТУ»."
                )

        if d_routes:
            pd_h = doc.add_paragraph()
            pd_h.add_run("пп. «д» п. 1 ст. 12.3 Закона края от 16.03.2017 № 3-502").bold = True
            for a in d_routes:
                doc.add_paragraph(
                    a.tariff_violation_text
                    or f"По маршруту № {a.route_number_snapshot} нарушены порядок или срок уведомления об изменении тарифа."
                )

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def render_warning_docx(session: Session, case_id: int) -> bytes:
    """Генерирует редактируемый проект Предостережения (.docx) по форме Минтранса / ЕРКНМ."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    actions, measures, norms = _build_warning_sections(run, case, assessments)
    doc = _setup_docx_base()

    p_hdr = doc.add_paragraph()
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_h = p_hdr.add_run("МИНИСТЕРСТВО ТРАНСПОРТА КРАСНОЯРСКОГО КРАЯ\n")
    r_h.bold = True
    r_h.font.size = Pt(11.5)
    r_sub = p_hdr.add_run("г. Красноярск, пр-кт Мира, д. 10\n\n")
    r_sub.font.size = Pt(9.5)
    r_t = p_hdr.add_run("ПРЕДОСТЕРЕЖЕНИЕ\nо недопустимости нарушения обязательных требований")
    r_t.bold = True
    r_t.font.size = Pt(13)

    p_meta = doc.add_paragraph(
        f"К Заданию № {case.task_number or 'б/н'} | Дата формирования: {_fmt_date_ru(case.warning_date or case.inspection_date)}"
    )
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_who = doc.add_paragraph()
    p_who.add_run("Контролируемое лицо: ").bold = True
    p_who.add_run(
        f"{_carrier_display_name(carrier)}, ИНН: {carrier.inn}"
        + (f", ОГРН(ИП): {carrier.ogrn}" if carrier.ogrn else "")
        + (f", адрес: {carrier.address}" if carrier.address else "")
    )

    p_act_h = doc.add_paragraph()
    p_act_h.add_run("Действия или бездействия, которые приводят или могут привести к нарушениям:").bold = True
    for idx, text in enumerate(actions, start=1):
        doc.add_paragraph(f"{idx}) {text}")

    p_m_h = doc.add_paragraph()
    p_m_h.add_run("Принятые меры (предложения по обеспечению соблюдения обязательных требований):").bold = True
    for idx, text in enumerate(measures, start=1):
        doc.add_paragraph(f"{idx}. {text}")

    p_n_h = doc.add_paragraph()
    p_n_h.add_run("Обязательные требования с риском нарушения:").bold = True
    for norm_title, norm_body in norms:
        pn = doc.add_paragraph()
        pn.add_run(f"{norm_title}: ").bold = True
        pn.add_run(norm_body)

    doc.add_paragraph(
        "Возражение: в случае несогласия с настоящим предостережением Вы вправе подать возражение "
        "в соответствии с Положением о виде контроля, утверждённым постановлением Правительства "
        "Красноярского края от 21.12.2021 № 911-П, и ст. 49 Федерального закона от 31.07.2020 № 248-ФЗ "
        "с использованием Единого портала государственных и муниципальных услуг (https://knd.gosuslugi.ru/)."
    )

    p_sig = doc.add_paragraph(
        f"\nЛицо, сформировавшее предостережение: {run.inspector_title} — {run.inspector_name}"
    )
    p_sig.runs[0].bold = True

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def render_warning_pdf(session: Session, case_id: int) -> bytes:
    """Компилирует PDF-превью проекта Предостережения через Typst."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    actions, measures, norms = _build_warning_sections(run, case, assessments)

    actions_typst = "\n".join(f"+ {_typst_escape(x)}" for x in actions) or "Нарушений не выявлено."
    measures_typst = "\n".join(f"+ {_typst_escape(x)}" for x in measures) or "Меры не требуются."
    norms_typst = "\n".join(
        f"- *{_typst_escape(title)}:* {_typst_escape(body)}" for title, body in norms
    )

    src = f"""
#set page(paper: "a4", margin: (top: 1.8cm, bottom: 1.8cm, left: 2.2cm, right: 1.5cm))
#set text(font: "Times New Roman", size: 11pt, lang: "ru")
#set par(justify: true, leading: 0.65em)

#block(fill: luma(242), inset: 10pt, radius: 4pt, width: 100%)[
  #text(size: 13pt, weight: "bold")[Предостережение о недопустимости нарушения обязательных требований] \\
  #text(size: 9.5pt)[Проект документа к Заданию № {_typst_escape(case.task_number or "б/н")} от {_typst_escape(_fmt_date_ru(case.approval_date))}]
]

#v(0.25cm)
*Контрольный (надзорный) орган:* МИНИСТЕРСТВО ТРАНСПОРТА КРАСНОЯРСКОГО КРАЯ (г. Красноярск, пр-кт Мира, д. 10) \\
*Вид контроля:* Региональный государственный контроль (надзор) на автомобильном транспорте, городском наземном электрическом транспорте и в дорожном хозяйстве

#v(0.2cm)
#block(fill: luma(246), inset: 8pt, radius: 3pt, width: 100%)[
  *Сведения о контролируемом лице* \\
  *Наименование / ФИО:* {_typst_escape(_carrier_display_name(carrier))} \\
  *ИНН:* {_typst_escape(carrier.inn)} #h(0.8cm) *ОГРН(ИП):* {_typst_escape(carrier.ogrn or "—")} \\
  *Адрес:* {_typst_escape(carrier.address or "—")}
]

#v(0.25cm)
*Действия или бездействия, которые приводят или могут привести к нарушениям:*
{actions_typst}

#v(0.2cm)
*Принятые меры (предложения контролируемому лицу):*
{measures_typst}

#v(0.2cm)
*Обязательные требования с риском нарушения:*
{norms_typst}

#v(0.25cm)
#block(stroke: 0.5pt, inset: 8pt, radius: 3pt, width: 100%)[
  *Возражение:* в случае несогласия с настоящим предостережением Вы можете подать возражение в соответствии с постановлением Правительства Красноярского края от 21.12.2021 № 911-П и Федеральным законом от 31.07.2020 № 248-ФЗ через Единый портал государственных услуг (https://knd.gosuslugi.ru/).
]

#v(0.4cm)
*Лицо, сформировавшее предостережение:* {_typst_escape(run.inspector_name)} ({_typst_escape(run.inspector_title)})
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

    if source_path is not None and source_path.is_file():
        wb = openpyxl.load_workbook(source_path)
        ws = wb.active
        # Находим первую строку начиная с 4-й, где колонка C (номер задания) пуста
        next_row = 4
        while next_row <= ws.max_row and ws.cell(next_row, 3).value is not None:
            next_row += 1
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
