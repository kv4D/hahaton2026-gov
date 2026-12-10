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

MONTH_NOMINATIVE_RU: dict[int, str] = {
    1: "январь",
    2: "февраль",
    3: "март",
    4: "апрель",
    5: "май",
    6: "июнь",
    7: "июль",
    8: "август",
    9: "сентябрь",
    10: "октябрь",
    11: "ноябрь",
    12: "декабрь",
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
        return "–"
    return f"{val:.1f}%".replace(".", ",")


def _workdays_between(start_date: date, end_date: date) -> list[date]:
    """Возвращает список всех рабочих дней (Пн–Пт) в диапазоне [start_date, end_date]."""
    workdays: list[date] = []
    cur = start_date
    while cur <= end_date:
        if cur.weekday() < 5:
            workdays.append(cur)
        cur += timedelta(days=1)
    return workdays


def _default_inspection_window(report_year: int, report_month: int) -> tuple[date, date, date]:
    """Вычисляет дефолтное рабочее окно наблюдения (approval_date, start_date, end_date) на следующий месяц после отчётного."""
    next_year = report_year + (1 if report_month == 12 else 0)
    next_month = 1 if report_month == 12 else report_month + 1
    start = date(next_year, next_month, 15)
    while start.weekday() >= 5:
        start += timedelta(days=1)
    end = start
    workdays_count = 1
    while workdays_count < 10:
        end += timedelta(days=1)
        if end.weekday() < 5:
            workdays_count += 1
    return start, start, end


def _resolve_run_plan_meta(run: InspectionRun) -> dict[str, Any]:
    """Извлекает сохранённые метаданные Приложения № 1 (перечень контролируемых лиц и требований) из прогона."""
    try:
        source_files = json.loads(run.source_files_json or "{}")
    except ValueError:
        return {}
    plan = source_files.get("plan")
    return plan if isinstance(plan, dict) else {}


def _resolve_run_plan_case_ids(run: InspectionRun) -> list[int] | None:
    """Возвращает сохранённый список case_ids из Приложения № 1, если план применялся к прогону."""
    plan = _resolve_run_plan_meta(run)
    raw_ids = plan.get("matched_case_ids")
    if isinstance(raw_ids, list) and raw_ids:
        return [int(x) for x in raw_ids if isinstance(x, int) or str(x).isdigit()]
    return None


LEGAL_FORM_EXPANSIONS: tuple[tuple[str, str], ...] = (
    ("МУТП", "Муниципальное унитарное транспортное предприятие"),
    ("МУП", "Муниципальное унитарное предприятие"),
    ("ГУП", "Государственное унитарное предприятие"),
    ("ООО", "Общество с ограниченной ответственностью"),
    ("ОАО", "Открытое акционерное общество"),
    ("ЗАО", "Закрытое акционерное общество"),
    ("ПАО", "Публичное акционерное общество"),
    ("АО", "Акционерное общество"),
)

_STREET_KEYWORDS = (
    "улица ",
    "проспект ",
    "переулок ",
    "шоссе ",
    "бульвар ",
    "площадь ",
    "проезд ",
    "тракт ",
    "микрорайон ",
)


def _to_russian_guillemets(text: str) -> str:
    """Заменяет парные прямые кавычки "..." на русские кавычки-ёлочки «...»."""
    return re.sub(r'"([^"]+)"', r"«\1»", text)


def _format_official_address(address: str | None, *, is_ip: bool = False) -> str:
    """Разворачивает сокращения в адресе для официальных бланков (край, район, город, улица, здание/дом, строение)."""
    if not address or not address.strip():
        return ""

    # 1. Очищаем переносы/пробелы и делим на адресные компоненты по запятым
    cleaned = re.sub(r"\s+", " ", address.replace("\xa0", " ")).strip()
    raw_parts = [p.strip() for p in cleaned.split(",") if p.strip()]
    if not raw_parts:
        return ""

    # 2. Разворачиваем стандартные сокращения в каждом компоненте
    expanded_parts: list[str] = []
    for part in raw_parts:
        # Исправляем слипшиеся сокращения вроде 'ул.Спандаряна' -> 'ул. Спандаряна'
        p = re.sub(
            r"(?<!\w)(пгт|гп|рп|пос|ул|пр-кт|пр-т|пр|пер|мкр|б-р|зд|стр|корп|кв|оф|пом|г|с|п|д|ш|к)\.(?=[А-Яа-яЁёA-Za-z0-9])",
            r"\1. ",
            part,
            flags=re.IGNORECASE,
        )
        p = re.sub(r"\s+", " ", p).strip()

        # В порядке от более длинных/специфичных сокращений к коротким
        p = re.sub(r"(?<!\w)пгт\.?\s+", "поселок городского типа ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)гп\.?\s+", "городской поселок ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)рп\.?\s+", "рабочий поселок ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)пос\.?\s+", "поселок ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)п\.\s+", "поселок ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)г\.\s+", "город ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)с\.\s+", "село ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)ул\.?\s+", "улица ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)(?:пр-кт|пр-т)\.?(\s+)", r"проспект\1", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)пр\.\s+", "проспект ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)пер\.?\s+", "переулок ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)мкр\.?\s+", "микрорайон ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)б-р\.?\s+", "бульвар ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)ш\.\s+", "шоссе ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)р-(?:он|н)(?!\w)", "район", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)зд\.?\s+", "здание ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)стр\.?\s+", "строение ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)корп\.?\s+", "корпус ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)к\.\s+(?=\d)", "корпус ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)д\.\s+(?=\d)", "дом ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)д\.\s+(?=[А-ЯЁA-Z])", "деревня ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)кв\.?\s+", "квартира ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)оф\.?\s+", "офис ", p, flags=re.IGNORECASE)
        p = re.sub(r"(?<!\w)пом\.?\s+", "помещение ", p, flags=re.IGNORECASE)
        p = re.sub(r"\s+", " ", p).strip()
        expanded_parts.append(p)

    # 3. Если после улицы указан голый номер дома/здания ('90', '60А', '6') – подставляем 'здание' / 'дом'
    has_apartment = any("квартира " in p.lower() for p in expanded_parts)
    seen_street = False
    seen_building = False
    for idx, p in enumerate(expanded_parts):
        low = p.lower()
        if any(low.startswith(sk) for sk in _STREET_KEYWORDS):
            seen_street = True
            continue
        if any(low.startswith(bk) for bk in ("дом ", "здание ", "строение ", "корпус ")):
            seen_building = True
            continue
        if (
            seen_street
            and not seen_building
            and re.fullmatch(r"\d+[А-Яа-яA-Za-z]?(?:[/-]\d+[А-Яа-яA-Za-z]?)?", p)
            and not re.fullmatch(r"\d{6}", p)
        ):
            prefix = "дом" if (is_ip or has_apartment) else "здание"
            expanded_parts[idx] = f"{prefix} {p}"
            seen_building = True

    # 4. Если не указан регион, но индекс 66xxxx или город Красноярск – добавляем «Красноярский край»
    joined_low = " ".join(expanded_parts).lower()
    has_region = any(
        kw in joined_low for kw in ("край", "область", "республика", "автономный округ")
    )
    if not has_region:
        has_krasnoyarsk_postal = bool(re.fullmatch(r"66\d{4}", expanded_parts[0]))
        if has_krasnoyarsk_postal or "красноярск" in joined_low:
            insert_at = 1 if re.fullmatch(r"\d{6}", expanded_parts[0]) else 0
            expanded_parts.insert(insert_at, "Красноярский край")

    return ", ".join(expanded_parts)


def _carrier_display_name(
    carrier: Carrier,
    *,
    expand_ip: bool = False,
    expand_legal_form: bool = False,
) -> str:
    """Возвращает официальное наименование контролируемого лица.

    При expand_legal_form=True (для бланков Задания и Предостережения) разворачивает
    все сокращения ОПФ (ИП, АО, ООО, ОАО, ЗАО, ПАО, МУТП, МУП, ГУП) в полную форму
    и нормализует кавычки в «ёлочки».
    """
    if carrier.full_name:
        base = carrier.full_name.strip()
    elif carrier.carrier_type == CarrierType.IP and carrier.director:
        base = f"Индивидуальный предприниматель {carrier.director.strip()}"
    else:
        base = carrier.name.strip()

    # Исправляем известную опечатку из текста Приложения № 1 («предприяте» -> «предприятие»)
    base = re.sub(
        r"автотранспортное\s+предприяте\b",
        "автотранспортное предприятие",
        base,
        flags=re.IGNORECASE,
    )

    should_expand_ip = expand_ip or expand_legal_form
    if should_expand_ip and carrier.carrier_type == CarrierType.IP:
        ip_short = re.match(r"^ИП\s+(.+)$", base, flags=re.IGNORECASE)
        if ip_short:
            rest = ip_short.group(1).strip()
            # Если в коротком имени только инициалы, а есть полное ФИО в director – используем director
            if carrier.director and "." in rest and len(carrier.director.split()) >= 2:
                return f"Индивидуальный предприниматель {carrier.director.strip()}"
            return f"Индивидуальный предприниматель {rest}"

    if expand_legal_form:
        base = _to_russian_guillemets(base)
        for abbr, full_form in LEGAL_FORM_EXPANSIONS:
            m = re.match(rf"^{abbr}(?=\s|[«\"])(.*)$", base, flags=re.IGNORECASE)
            if m:
                rest = m.group(1).strip()
                return f"{full_form} {rest}".strip()

    return base


def _format_official_carrier_clause(carrier: Carrier) -> str:
    """Формирует полную строку п. 1 Задания / Предостережения без сокращений ОПФ и адреса."""
    name = _carrier_display_name(carrier, expand_legal_form=True)
    result = f"{name}, ИНН: {carrier.inn}"
    addr = _format_official_address(
        carrier.address,
        is_ip=(carrier.carrier_type == CarrierType.IP),
    )
    if addr:
        result += f", {addr}"
    return result


def _format_routes_inline(assessments: list[RouteAssessment]) -> str:
    """Формирует перечень маршрутов вида '№ 567/1 (город Красноярск – поселок Абан), № 618 (...)'."""
    items: list[str] = []
    for a in assessments:
        if a.route_name_snapshot:
            items.append(f"№ {a.route_number_snapshot} ({a.route_name_snapshot})")
        else:
            items.append(f"№ {a.route_number_snapshot}")
    return ", ".join(items)


def _format_objects_clause(assessments: list[RouteAssessment]) -> str:
    """Формирует формулировку п. 4 Задания с согласованием единственного/множественного числа маршрутов."""
    if len(assessments) == 1:
        route_phrase = "по межмуниципальному маршруту регулярных перевозок"
    else:
        route_phrase = "по межмуниципальным маршрутам регулярных перевозок"
    return (
        "деятельность по перевозке пассажиров и багажа автомобильным транспортом "
        f"{route_phrase} {_format_routes_inline(assessments)}"
    )


def _build_task_requirements(
    run: InspectionRun,
    case: CarrierCase,
    assessments: list[RouteAssessment],
) -> tuple[list[str], bool, bool]:
    """Собирает точный перечень обязательных требований п. 3 Задания (единый для DOCX и PDF).

    Возвращает (список_пунктов, include_b, include_d).
    """
    plan = _resolve_run_plan_meta(run)
    include_b = bool(run.is_quarterly) and bool(plan.get("check_quarterly", True))
    include_v = bool(plan.get("check_glonass", True))
    include_d = (
        bool(plan.get("check_tariffs", False))
        or any(a.violation_d for a in assessments)
        or bool(case.tariff_violation_json)
    )

    # На случай если в плане ничего не распозналось – всегда проверяем хотя бы пп. «в»
    if not (include_b or include_v or include_d):
        include_v = True

    full_law = (
        "Закона Красноярского края от 16.03.2017 № 3-502 "
        "«Об организации транспортного обслуживания населения в Красноярском крае» (далее – Закон края)"
    )
    short_law = "Закона края"

    raw_items: list[tuple[str, str]] = []
    if include_b:
        raw_items.append(
            (
                "б",
                "соблюдать максимально допустимое соотношение между количеством рейсов, не выполненных "
                "в течение одного квартала, и количеством рейсов, предусмотренных для выполнения в течение "
                "данного квартала установленным расписанием, составляющее 10 процентов (в случае, если контроль "
                "за соблюдением расписания осуществляется с использованием региональной информационной системы "
                "навигации) (пп. «б» п. 1 ст. 12.3 {law})",
            )
        )
    if include_v:
        raw_items.append(
            (
                "в",
                "передавать информацию о месте нахождения транспортных средств, используемых для регулярных "
                "перевозок (о географической широте и долготе местоположения транспортного средства, его путевом "
                "угле и скорости движения, времени и дате фиксации местоположения транспортного средства), "
                "в региональную информационную систему навигации, при ее отсутствии - в краевое государственное "
                "казенное учреждение «Краевое транспортное управление» (пп. «в» п. 1 ст. 12.3 {law})",
            )
        )
    if include_d:
        raw_items.append(
            (
                "д",
                "представлять информацию об изменении тарифов на регулярные перевозки не позднее чем за "
                "пятнадцать календарных дней до дня начала применения измененных тарифов в уполномоченный орган, "
                "уполномоченный орган местного самоуправления и владельцам автовокзалов или автостанций "
                "в случае нахождения остановочного пункта на их территории по форме, установленной "
                "уполномоченным органом (пп. «д» п. 1 ст. 12.3 {law})",
            )
        )

    formatted: list[str] = []
    total = len(raw_items)
    for idx, (_, template) in enumerate(raw_items, start=1):
        law_ref = full_law if idx == 1 else short_law
        ending = "." if idx == total else ";"
        formatted.append(f"{idx}) {template.format(law=law_ref)}{ending}")

    return formatted, include_b, include_d


def _format_ktu_letters_clause(
    run: InspectionRun,
    *,
    include_b: bool | None = None,
    include_tariffs: bool = False,
) -> str:
    """Формирует формулировку п. 7 Задания с реквизитами писем КГКУ «КТУ»."""
    letters: list[dict[str, str]] = json.loads(run.ktu_letters_json or "[]")
    month_labels: list[str] = json.loads(run.month_labels_json or "[]")
    if month_labels:
        last_month_label = month_labels[-1].strip().lower()
        if not last_month_label.endswith("года"):
            last_month_label = f"{last_month_label} года"
    else:
        last_month_label = f"{MONTH_NOMINATIVE_RU.get(run.report_month, '')} {run.report_year} года"

    eff_include_b = run.is_quarterly if include_b is None else include_b

    if letters:
        main_letter = letters[-1]
        other_letters = letters[:-1]
        main_ref = f"от {main_letter.get('date', '___')} № {main_letter.get('number', '___')}"
        extra = ""
        if other_letters and eff_include_b:
            extra_refs = ", ".join(
                f"от {item.get('date', '___')} № {item.get('number', '___')}"
                for item in other_letters
            )
            extra = (
                f", в том числе {extra_refs} "
                f"(необходимые для оценки соблюдения обязательного требования, указанного в пп. 1 п. 3 задания)"
            )
    else:
        main_ref = "от «\u00a0\u00a0\u00a0\u00a0» \u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0 20\u00a0\u00a0\u00a0 г. № \u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0"
        extra = ""

    base = (
        f"сведения, поступившие от КГКУ «Краевое транспортное управление» {main_ref} "
        f"о юридических лицах, индивидуальных предпринимателях, уполномоченных участниках договора "
        f"простого товарищества, осуществляющих регулярные перевозки пассажиров и багажа по нерегулируемым "
        f"тарифам по межмуниципальным маршрутам регулярных перевозок за {last_month_label}{extra}"
    )
    if include_tariffs:
        return (
            f"{base}; информация о действующих на маршрутах регулярных перевозок тарифах "
            f"и уведомления об изменении тарифов, поступившие в министерство транспорта Красноярского края."
        )
    return f"{base}."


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
    """Распределяет даты проведения наблюдения строго по рабочим дням (Пн–Пт) и нумерует задания без коллизий (089НР+)."""
    if end_date < start_date:
        raise ValueError("Конечная дата периода не может быть раньше начальной.")

    workdays = _workdays_between(start_date, end_date)
    if not workdays:
        raise ValueError("В выбранном диапазоне нет рабочих дней (Пн–Пт).")

    stmt = (
        select(CarrierCase)
        .where(CarrierCase.run_id == run_id)
        .order_by(CarrierCase.journal_seq, CarrierCase.id)
    )
    all_cases = list(session.exec(stmt).all())
    if not all_cases:
        return []

    if case_ids is not None:
        by_id = {c.id: c for c in all_cases if c.id is not None}
        # Сохраняем явный порядок переданных case_ids (например, порядок Приложения № 1)
        seen_ids: set[int] = set()
        selected_cases: list[CarrierCase] = []
        for cid in case_ids:
            if cid in by_id and cid not in seen_ids:
                selected_cases.append(by_id[cid])
                seen_ids.add(cid)
        remaining_cases = [c for c in all_cases if c.id not in seen_ids]
    else:
        selected_cases = all_cases
        remaining_cases = []

    if not selected_cases:
        return []

    seq_cursor = start_seq
    if seq_cursor is None:
        existing_seqs = [c.journal_seq for c in all_cases if c.journal_seq is not None]
        seq_cursor = min(existing_seqs) if existing_seqs else 1

    total = len(selected_cases)
    num_days = len(workdays)
    for idx, case in enumerate(selected_cases):
        day_index = min(num_days - 1, (idx * num_days) // total)
        case.approval_date = approval_date
        case.inspection_date = workdays[day_index]
        case.journal_seq = seq_cursor + idx
        case.task_number = f"{seq_cursor + idx:03d}НР"
        session.add(case)

    # Перенумеровываем оставшиеся дела прогона сразу следом, чтобы исключить дубликаты номеров (например, 096НР)
    next_seq = seq_cursor + total
    for rem_case in remaining_cases:
        rem_case.journal_seq = next_seq
        rem_case.task_number = f"{next_seq:03d}НР"
        if rem_case.approval_date is None:
            rem_case.approval_date = approval_date
        if rem_case.inspection_date is None:
            rem_case.inspection_date = workdays[-1]
        next_seq += 1
        session.add(rem_case)

    session.commit()
    for case in selected_cases:
        session.refresh(case)
    return selected_cases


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
                f'пп. "б", п. 1, ст. 12.3 Закона края от 16.03.2017 № 3-502 – за {period_title} '
                f"количество невыполненных рейсов составляет {a.unfulfilled_effective}{excused_note}, "
                f"количество рейсов, предусмотренных расписанием, составляет {a.planned_total}. "
                f"Максимально допустимое соотношение (10 %) превышено и составляет {pct_ru}."
            )
        if a.violation_v:
            days = parse_day_list(a.glonass_missing_days)
            days_str = ",".join(str(d) for d in days)
            violations.append(
                f'пп. "в", п. 1, ст. 12.3 Закона края от 16.03.2017 № 3-502 – {days_str} числа '
                f"в {month_prep} не осуществлялась передача мониторинговой информации в КГКУ «КТУ»."
            )
        if a.violation_d:
            text_d = (
                a.tariff_violation_text
                or 'пп. "д", п. 1, ст. 12.3 Закона края от 16.03.2017 № 3-502 – нарушен порядок/срок уведомления об изменении тарифа.'
            )
            violations.append(text_d)

        if violations:
            numbered = "\n".join(f"{idx}) {line}" for idx, line in enumerate(violations, start=1))
            blocks.append(f"Нарушение на маршруте № {a.route_number_snapshot}\n{numbered}")
        else:
            clean_routes.append(a.route_number_snapshot)

    if clean_routes and blocks:
        blocks.append(f"Нарушения на маршрутах №№ {', '.join(clean_routes)} – не выявлены")

    return "\n".join(blocks)


def _route_phrase_dative(routes: list[RouteAssessment]) -> str:
    """Возвращает 'по маршруту регулярных перевозок' (ед. ч.) или 'по маршрутам регулярных перевозок' (мн. ч.)."""
    return (
        "по маршруту регулярных перевозок"
        if len(routes) == 1
        else "по маршрутам регулярных перевозок"
    )


def _route_phrase_prepositional(routes: list[RouteAssessment]) -> str:
    """Возвращает 'на маршруте регулярных перевозок' (ед. ч.) или 'на маршрутах регулярных перевозок' (мн. ч.)."""
    return (
        "на маршруте регулярных перевозок"
        if len(routes) == 1
        else "на маршрутах регулярных перевозок"
    )


def _build_warning_official_clauses(
    run: InspectionRun,
    case: CarrierCase,
    assessments: list[RouteAssessment],
) -> tuple[list[str], list[str], list[str]]:
    """Единый источник официальных формулировок Предостережения (п. 2 действия, п. 3 нормы, п. 4 меры).

    Гарантирует 1-в-1 совпадение DOCX, PDF и текстовой выдержки:
    - единственное/множественное число ('по маршруту' / 'по маршрутам');
    - нумерация 1)/2)/3) только при 2+ типах нарушений (как в эталоне Минтранса);
    - полное наименование Закона края № 3-502 в первом пункте норм и сбалансированные скобки.
    """
    quarter_ru = _quarter_label_ru(run)
    month_prep = f"{MONTH_PREPOSITIONAL_RU.get(run.report_month, '')} {run.report_year} года"

    b_routes = [a for a in assessments if a.violation_b]
    v_routes = [a for a in assessments if a.violation_v]
    d_routes = [a for a in assessments if a.violation_d]

    num_groups = sum(1 for grp in (b_routes, v_routes, d_routes) if grp)
    use_numbering = num_groups > 1

    law_full_intro = (
        "Закона Красноярского края от 16.03.2017 № 3-502 "
        "«Об организации транспортного обслуживания населения в Красноярском крае» (далее – Закон края)"
    )
    law_full_only = (
        "Закона Красноярского края от 16.03.2017 № 3-502 "
        "«Об организации транспортного обслуживания населения в Красноярском крае»"
    )

    def _law_ref(group_idx: int) -> str:
        if group_idx == 1:
            return law_full_intro if num_groups > 1 else law_full_only
        return "Закона края"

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
            prefix = f"{item_idx}) " if (use_numbering and i == 0) else ""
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
            f"навигации) (пп. «б» п. 1 ст. 12.3 {_law_ref(item_idx)})."
        )
        m_prefix = f"{item_idx}) " if use_numbering else ""
        measure_paragraphs.append(
            f"{m_prefix}Организовать выполнение рейсов {_route_phrase_dative(b_routes)} "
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
            prefix = f"{item_idx}) " if (use_numbering and i == 0) else ""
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
            f"(пп. «в» п. 1 ст. 12.3 {_law_ref(item_idx)})."
        )
        m_prefix = f"{item_idx}) " if use_numbering else ""
        measure_paragraphs.append(
            f"{m_prefix}На транспортных средствах, выполняющих перевозки {_route_phrase_dative(v_routes)} "
            f"{_format_routes_inline(v_routes)}, обеспечить работоспособность навигационных блоков системы "
            f"ГЛОНАСС (ГЛОНАСС/GPS) и передачу информации о месте нахождения транспортных средств "
            f"(о географической широте и долготе местоположения транспортного средства, его путевом угле и "
            f"скорости движения, времени и дате фиксации местоположения транспортного средства) в краевое "
            f"государственное казенное учреждение «Краевое транспортное управление»."
        )
        item_idx += 1

    if d_routes:
        for i, a in enumerate(d_routes):
            prefix = f"{item_idx}) " if (use_numbering and i == 0) else ""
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
            f"уполномоченным органом форме (пп. «д» п. 1 ст. 12.3 {_law_ref(item_idx)})."
        )
        m_prefix = f"{item_idx}) " if use_numbering else ""
        measure_paragraphs.append(
            f"{m_prefix}В случае принятия решения об изменении тарифов {_route_phrase_prepositional(d_routes)} "
            f"{_format_routes_inline(d_routes)} представлять информацию об изменении тарифов не позднее чем за "
            f"пятнадцать календарных дней до дня начала применения измененных тарифов в министерство "
            f"транспорта Красноярского края по установленной форме (Приказ № 83-9н)."
        )

    return action_paragraphs, norm_paragraphs, measure_paragraphs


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
            f"Организовать выполнение рейсов {_route_phrase_dative(b_routes)} "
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
            f"На транспортных средствах, выполняющих перевозки {_route_phrase_dative(v_routes)} "
            f"{_format_routes_inline(v_routes)}, обеспечить работоспособность навигационных блоков "
            f"системы ГЛОНАСС (ГЛОНАСС/GPS) и передачу информации о месте нахождения транспортных "
            f"средств в краевое государственное казенное учреждение «Краевое транспортное управление»."
        )
        norms.append(
            (
                'Подпункт «в», пункт 1, статья 12.3 Закона Красноярского края от 16.03.2017 № 3-502',
                "Передавать информацию о месте нахождения транспортных средств, используемых для "
                "регулярных перевозок, в региональную информационную систему навигации, при ее "
                "отсутствии – в КГКУ «Краевое транспортное управление».",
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
            f"В случае принятия решения об изменении тарифов {_route_phrase_prepositional(d_routes)} "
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


W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
TASK_RIGHT_TAB_POS_DXA = 9498
WARNING_RIGHT_TAB_POS_DXA = 9355


def _add_right_underline_tab(paragraph: Paragraph, pos_dxa: int = TASK_RIGHT_TAB_POS_DXA) -> None:
    """Добавляет правую позицию табуляции на правом поле страницы, чтобы подчёркнутый \\t тянул линию ровно до края."""
    p_el = paragraph._p
    pPr = p_el.find(f"{W_NS}pPr")
    if pPr is None:
        pPr = OxmlElement("w:pPr")
        p_el.insert(0, pPr)
    tabs = pPr.find(f"{W_NS}tabs")
    if tabs is None:
        tabs = OxmlElement("w:tabs")
        pPr.append(tabs)
    for existing in list(tabs):
        if existing.attrib.get(f"{W_NS}val") == "right":
            tabs.remove(existing)
    tab = OxmlElement("w:tab")
    tab.set(f"{W_NS}val", "right")
    tab.set(f"{W_NS}pos", str(pos_dxa))
    tabs.append(tab)


def _insert_paragraph_after(
    ref_paragraph: Paragraph,
    segments: list[tuple[str, float, bool, bool]],
    *,
    style_source: Paragraph | None = None,
) -> Paragraph:
    """Вставляет новый абзац сразу после ref_paragraph, клонируя <w:pPr> из style_source (или ref_paragraph)."""
    new_p = OxmlElement("w:p")
    src_p = style_source if style_source is not None else ref_paragraph
    ref_pPr = src_p._p.find(f"{W_NS}pPr")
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

    carrier_str = _format_official_carrier_clause(carrier)

    req_items, include_b, include_d = _build_task_requirements(run, case, assessments)
    objects_clause = _format_objects_clause(assessments)
    ktu_clause = _format_ktu_letters_clause(
        run,
        include_b=include_b,
        include_tariffs=include_d,
    )

    if TASK_TEMPLATE_PATH.is_file():
        doc = Document(TASK_TEMPLATE_PATH)
        paras = doc.paragraphs

        # P[00]: Задание № ___
        task_num_str = f"  {case.task_number}  " if case.task_number else "\t       "
        _set_paragraph_runs(
            paras[0],
            [("Задание № ", 14.0, False, False), (task_num_str, 14.0, False, True)],
        )

        # P[01]: от «__» ______ 20__ г. + перенос строки (\n) для отступа перед «на проведение» как в оригинале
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
                    (" г.\n", 12.0, False, False),
                ],
            )
        else:
            _set_paragraph_runs(
                paras[1],
                [
                    ("от «", 12.0, False, False),
                    ("\t", 12.0, False, True),
                    ("»", 12.0, False, False),
                    ("\t\t", 12.0, False, True),
                    (" 20", 12.0, False, False),
                    ("\t", 12.0, False, True),
                    (" \n", 12.0, False, False),
                ],
            )

        # P[02] и P[04]: точный текст и непрерывное подчёркивание до правого края через правую табуляцию
        _add_right_underline_tab(paras[2])
        _set_paragraph_runs(
            paras[2],
            [
                ("на проведение ", 12.0, False, False),
                ("наблюдения за соблюдением обязательных требований (статья 74)\t", 12.0, False, True),
            ],
        )
        _add_right_underline_tab(paras[4])
        _set_paragraph_runs(
            paras[4],
            [
                ("при осуществлении ", 12.0, False, False),
                (
                    "регионального государственного контроля (надзора) на автомобильном транспорте, "
                    "городском наземном электрическом транспорте и в дорожном хозяйстве\t",
                    12.0,
                    False,
                    True,
                ),
            ],
        )

        # P[06]: 1. Контролируемое лицо (формулировка официальной формы «осуществляется» + линия до правого края)
        _add_right_underline_tab(paras[6])
        _set_paragraph_runs(
            paras[6],
            [
                (
                    "1. Контролируемое лицо, в отношении которого осуществляется контрольное "
                    "(надзорное) мероприятие без взаимодействия: ",
                    12.0,
                    False,
                    False,
                ),
                (f"{carrier_str}\t", 12.0, False, True),
            ],
        )

        # P[08]: 2. Уполномочены (перенос перед «с контролируемым лицом» и линия до правого края как в оригинале)
        _add_right_underline_tab(paras[8])
        _set_paragraph_runs(
            paras[8],
            [
                (
                    "2. На проведение контрольного (надзорного) мероприятия без взаимодействия\n"
                    "с контролируемым лицом уполномочены: ",
                    12.0,
                    False,
                    False,
                ),
                (f"{run.inspector_title} {run.inspector_name}\t", 12.0, False, True),
            ],
        )

        # P[10..12]: 3. Обязательные требования (всегда пересобираем чисто, без лишней красной строки у п. 2..3 и подсказки)
        p_hint_style_src = paras[9]
        p_req_anchor, p_req_extra1, p_req_extra2 = paras[10], paras[11], paras[12]
        _add_right_underline_tab(p_req_anchor)
        _set_paragraph_runs(
            p_req_anchor,
            [
                (
                    "3. Контрольное (надзорное) мероприятие без взаимодействия с контролируемым "
                    "лицом проводится в целях оценки соблюдения следующих обязательных требований:\n",
                    12.0,
                    False,
                    False,
                ),
                (f"{req_items[0]}\t", 12.0, False, True),
            ],
        )
        last_req_p = p_req_anchor
        for extra_item in req_items[1:]:
            last_req_p = _insert_paragraph_after(
                last_req_p,
                [(f"{extra_item}\t", 12.0, False, True)],
                style_source=p_req_extra1,
            )
            _add_right_underline_tab(last_req_p)
        # Подсказка к п. 3 – отдельный абзац без красной строки (стиль P[09], 9pt)
        _insert_paragraph_after(
            last_req_p,
            [
                (
                    "(указываются обязательные требования, нормативные правовые акты и их "
                    "структурные единицы, которыми установлены обязательные требования)",
                    9.0,
                    False,
                    False,
                )
            ],
            style_source=p_hint_style_src,
        )
        _remove_paragraph(p_req_extra2)
        _remove_paragraph(p_req_extra1)

        # Перечитываем список абзацев после перестройки блока п. 3
        for p in doc.paragraphs:
            txt = p.text
            if txt.startswith("4. Объекты контроля:"):
                _add_right_underline_tab(p)
                _set_paragraph_runs(
                    p,
                    [
                        ("4. Объекты контроля: ", 12.0, False, False),
                        (f"{objects_clause}\t", 12.0, False, True),
                    ],
                )
            elif txt.startswith("5. Место проведения"):
                _add_right_underline_tab(p)
                _set_paragraph_runs(
                    p,
                    [
                        (
                            "5. Место проведения контрольного (надзорного) мероприятия без взаимодействия\n"
                            "с контролируемым лицом: ",
                            12.0,
                            False,
                            False,
                        ),
                        (f"{run.inspection_place}\t", 12.0, False, True),
                    ],
                )
            elif txt.startswith("6. Срок проведения"):
                _add_right_underline_tab(p)
                _set_paragraph_runs(
                    p,
                    [
                        (
                            "6. Срок проведения контрольного (надзорного) мероприятия без взаимодействия\n"
                            "с контролируемым лицом: ",
                            12.0,
                            False,
                            False,
                        ),
                        (f" {_fmt_date_ru(case.inspection_date)}\t", 12.0, False, True),
                    ],
                )
            elif txt.startswith("7. Иные сведения:"):
                _add_right_underline_tab(p)
                _set_paragraph_runs(
                    p,
                    [
                        ("7. Иные сведения: ", 12.0, False, False),
                        (f"{ktu_clause}\t", 12.0, False, True),
                    ],
                )
            elif txt.strip().startswith("(указываются иные сведения") and not txt.strip().endswith("))"):
                _set_paragraph_runs(
                    p,
                    [("(указываются иные сведения (при необходимости))", 9.0, False, False)],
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
    doc.add_paragraph(f"4. Объекты контроля: {objects_clause}")
    doc.add_paragraph(f"7. Иные сведения: {ktu_clause}")
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _typst_mintrans_header() -> str:
    """Формирует официальный бланк Министерства транспорта Красноярского края с гербом по центру (как в Задание (форма).docx)."""
    coat = '#image("coat_of_arms.jpg", width: 1.55cm)' if COAT_OF_ARMS_PATH.is_file() else ""
    return f"""
#align(center)[
  {coat}
  #v(0.08cm)
  #text(size: 12pt, weight: "bold")[МИНИСТЕРСТВО ТРАНСПОРТА] \\
  #text(size: 12pt, weight: "bold")[КРАСНОЯРСКОГО КРАЯ] \\
  #v(0.06cm)
  #text(size: 9.5pt)[
    Мира пр-кт, д. 10, г. Красноярск, 660049, телефон: (391) 263-55-00, http://mintrans.krskstate.ru, \\
    e-mail: info\\@mintrans24.ru
  ]
]
"""


def _build_task_typst_source(session: Session, case_id: int) -> str:
    """Собирает исходник Typst для PDF-превью Задания 1-в-1 по официальному бланку Минтранса."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)

    carrier_str = _format_official_carrier_clause(carrier)

    if case.approval_date:
        date_typst = (
            f"от «#underline[{case.approval_date.day:02d}]» "
            f"#underline[{_typst_escape(MONTH_GENITIVE_RU[case.approval_date.month])}] "
            f"#underline[{case.approval_date.year}] г."
        )
    else:
        date_typst = "от «#underline[\u00a0\u00a0\u00a0\u00a0]» #underline[\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0] 20#underline[\u00a0\u00a0\u00a0] г."

    if case.inspection_date:
        insp_date_typst = f"#underline[ {_typst_escape(case.inspection_date.strftime('%d.%m.%Y'))} ]"
    else:
        insp_date_typst = "«#underline[\u00a0\u00a0\u00a0\u00a0]» #underline[\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0] 20#underline[\u00a0\u00a0\u00a0] г."

    req_items, include_b, include_d = _build_task_requirements(run, case, assessments)
    req_typst = "\n\n".join(f"#underline[{_typst_escape(item)}]" for item in req_items)
    objects_clause = _format_objects_clause(assessments)
    ktu_clause = _format_ktu_letters_clause(
        run,
        include_b=include_b,
        include_tariffs=include_d,
    )

    header = _typst_mintrans_header()
    return f"""
#set page(
  paper: "a4",
  margin: (top: 1.8cm, bottom: 2.0cm, left: 3.0cm, right: 1.5cm),
  header: context {{
    if counter(page).get().first() > 1 {{
      align(center)[#text(size: 12pt)[#counter(page).display()]]
    }}
  }},
  footer: align(left)[
    #text(size: 9pt)[
      {_typst_escape(run.inspector_name)} \\
      263-55-73
    ]
  ],
)
#set text(font: "Times New Roman", size: 11.5pt, lang: "ru")
#set par(justify: true, leading: 0.56em)

{header}

#v(0.35cm)
#align(center)[
  #text(size: 13pt)[Задание № #underline[\u00a0\u00a0{_typst_escape(case.task_number or "\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0")}\u00a0\u00a0]] \\
  #v(0.08cm)
  #text(size: 12pt)[{date_typst}]
]

#v(0.25cm)
на проведение #underline[наблюдения за соблюдением обязательных требований (статья 74)]
#par(justify: true)[#text(size: 9pt)[(указывается вид контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом, статья Федерального закона от 31.07.2020 № 248-ФЗ «О государственном контроле (надзоре) и муниципальном контроле в Российской Федерации» в соответствии с которой проводится мероприятие)]]

#v(0.12cm)
при осуществлении #underline[регионального государственного контроля (надзора) на автомобильном транспорте, городском наземном электрическом транспорте и в дорожном хозяйстве]
#par(justify: true)[#text(size: 9pt)[(указывается наименование вида государственного контроля (надзора))]]

#v(0.2cm)
1\\. Контролируемое лицо, в отношении которого осуществляется контрольное (надзорное) мероприятие без взаимодействия: #underline[{_typst_escape(carrier_str)}]
#par(justify: true)[#text(size: 9pt)[(указывается фамилия, имя, отчество (при наличии) гражданина, индивидуального предпринимателя, адрес регистрации по месту жительства (пребывания) гражданина, индивидуального предпринимателя или наименование организации, адрес организации (ее филиалов, представительств, обособленных структурных подразделений), их индивидуальные номера налогоплательщика)]]

#v(0.12cm)
2\\. На проведение контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом уполномочены: #underline[{_typst_escape(run.inspector_title)} {_typst_escape(run.inspector_name)}]
#par(justify: true)[#text(size: 9pt)[(указывается должность, фамилия, имя, отчество (при наличии), уполномоченного на проведение контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом)]]

#v(0.12cm)
3\\. Контрольное (надзорное) мероприятие без взаимодействия с контролируемым лицом проводится в целях оценки соблюдения следующих обязательных требований:

{req_typst}

#par(justify: true)[#text(size: 9pt)[(указываются обязательные требования, нормативные правовые акты и их структурные единицы, которыми установлены обязательные требования)]]

#v(0.12cm)
4\\. Объекты контроля: #underline[{_typst_escape(objects_clause)}]
#par(justify: true)[#text(size: 9pt)[(указываются деятельность, действия граждан и организаций, в рамках которых должны соблюдаться обязательные требования; результаты деятельности граждан и организаций, в том числе работы и услуги, к которым предъявляются обязательные требования)]]

#v(0.12cm)
5\\. Место проведения контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом: #underline[{_typst_escape(run.inspection_place)}]
#par(justify: true)[#text(size: 9pt)[(указывается место проведения контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом)]]

#v(0.12cm)
6\\. Срок проведения контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом: {insp_date_typst}
#par(justify: true)[#text(size: 9pt)[(указываются дата или период времени проведения контрольного (надзорного) мероприятия без взаимодействия с контролируемым лицом)]]

#v(0.12cm)
7\\. Иные сведения: #underline[{_typst_escape(ktu_clause)}]
#par(justify: true)[#text(size: 9pt)[(указываются иные сведения (при необходимости))]]

#v(0.45cm)
#table(
  columns: (1fr, 4.4cm),
  stroke: none,
  inset: 2pt,
  [
    Утверждаю: \\
    #v(0.15cm)
    #underline[{_typst_escape(run.approver_title)} {_typst_escape(run.approver_name)}] \\
    #text(size: 9pt)[(должность, фамилия, имя, отчество (при наличии) лица, уполномоченного должностного лица министерства транспорта Красноярского края, утвердившего задание)]
  ],
  [
    #v(1.05cm)
    #align(center)[
      #line(length: 100%, stroke: 0.5pt)
      #text(size: 9pt)[(подпись)]
    ]
  ]
)
"""


def render_task_pdf(session: Session, case_id: int) -> bytes:
    """Компилирует PDF-превью Задания на проведение наблюдения 1-в-1 по официальному бланку Минтранса."""
    return _compile_typst(_build_task_typst_source(session, case_id))


def _build_act_excerpt_typst_source(session: Session, case_id: int) -> str:
    """Собирает исходник Typst для PDF-свода «Сводные данные и Выдержка из сведений для Акта ЕРКНМ»."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    month_labels: list[str] = json.loads(run.month_labels_json or "[]")
    active_months = 3 if run.is_quarterly else max(1, min(3, len(month_labels)))
    m_short = [
        month_labels[i].split()[0] if i < len(month_labels) else f"М{i + 1}"
        for i in range(active_months)
    ]

    if run.is_quarterly:
        col_spec = "(auto, auto, auto, auto, auto, auto, 1fr, auto)"
        header_cells = (
            f"[*№ м-та*], [*{_typst_escape(m_short[0])}*], [*{_typst_escape(m_short[1])}*], "
            f"[*{_typst_escape(m_short[2])}*], [*Итого*], [*Срыв %*], [*Нет ГЛОНАСС*], [*Вывод*],"
        )
        period_note = ""
    elif active_months == 1:
        col_spec = "(auto, auto, 1fr, auto)"
        header_cells = (
            f"[*№ м-та*], [*{_typst_escape(m_short[0])} (невып./план)*], [*Нет ГЛОНАСС*], [*Вывод*],"
        )
        period_note = (
            "\n#v(0.1cm)\n#text(size: 9pt, style: \"italic\")"
            "[Ежемесячное наблюдение: оценивается передача данных ГЛОНАСС (пп. «в» п. 1 ст. 12.3); "
            "соотношение невыполненных рейсов (пп. «б») оценивается по итогам квартала.]\n"
        )
    else:
        col_spec = "(auto, auto, auto, auto, 1fr, auto)"
        header_cells = (
            f"[*№ м-та*], [*{_typst_escape(m_short[0])}*], [*{_typst_escape(m_short[1])}*], "
            "[*Итого*], [*Нет ГЛОНАСС*], [*Вывод*],"
        )
        period_note = (
            "\n#v(0.1cm)\n#text(size: 9pt, style: \"italic\")"
            "[Неполный квартал: соотношение невыполненных рейсов (пп. «б» п. 1 ст. 12.3) "
            "оценивается по итогам полных 3 месяцев квартала.]\n"
        )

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
        glonass = ",".join(str(d) for d in parse_day_list(a.glonass_missing_days)) or "–"
        excused = f" (-{a.excused_trips_hitl})" if a.excused_trips_hitl > 0 else ""

        if run.is_quarterly:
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
        elif active_months == 1:
            rows_typst.append(
                f"  [{_typst_escape(a.route_number_snapshot)}], "
                f"[{a.unfulfilled_m1}/{a.planned_m1}], "
                f"[{_typst_escape(glonass)}], "
                f"[*{_typst_escape(verdict)}*],"
            )
        else:
            rows_typst.append(
                f"  [{_typst_escape(a.route_number_snapshot)}], "
                f"[{a.unfulfilled_m1}/{a.planned_m1}], "
                f"[{a.unfulfilled_m2}/{a.planned_m2}], "
                f"[{a.unfulfilled_effective}{_typst_escape(excused)}/{a.planned_total}], "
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

    return f"""
#set page(paper: "a4", margin: (top: 1.6cm, bottom: 1.6cm, left: 1.8cm, right: 1.5cm))
#set text(font: "Times New Roman", size: 10.5pt, lang: "ru")

#align(center)[
  #text(size: 12pt, weight: "bold")[СВОДНЫЕ ДАННЫЕ И ВЫДЕРЖКА ИЗ СВЕДЕНИЙ КГКУ «КТУ»] \\
  #text(size: 10pt)[к Акту наблюдения за соблюдением обязательных требований (Задание № {_typst_escape(case.task_number or "б/н")})]
]
#line(length: 100%, stroke: 0.6pt)

*Период проверки:* {_typst_escape(run.period_label)} #h(1cm) *Дата наблюдения:* {_typst_escape(_fmt_date_ru(case.inspection_date))} \\
*Контролируемое лицо:* {_typst_escape(_carrier_display_name(carrier))} \\
*ИНН:* {_typst_escape(carrier.inn)} #h(0.8cm) *ОГРН(ИП):* {_typst_escape(carrier.ogrn or "–")}

#v(0.25cm)
*Детализация по маршрутам (невыполнено / план):*
#table(
  columns: {col_spec},
  inset: 5pt,
  align: center,
  stroke: 0.5pt,
  fill: (x, y) => if y == 0 {{ luma(235) }},
  {header_cells}
{chr(10).join(rows_typst)}
)
{period_note}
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


def render_act_excerpt_pdf(session: Session, case_id: int) -> bytes:
    """Компилирует PDF-свод «Сводные данные и Выдержка из сведений для Акта ЕРКНМ» через Typst."""
    return _compile_typst(_build_act_excerpt_typst_source(session, case_id))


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

    # --- Лист 2: Расчётный свод (квартальный с формулами для 3 мес. или ежемесячный без фиктивных колонок) ---
    active_months = 3 if run.is_quarterly else max(1, min(3, len(month_labels)))
    if run.is_quarterly:
        ws2 = wb.create_sheet(title="Квартальный расчёт")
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
        widths = [13, 38, 12, 12, 12, 12, 12, 12, 14, 12, 13, 14, 24]
        title_ws2 = f"Квартальный расчёт соблюдения ст. 12.3 Закона № 3-502 (Задание № {case.task_number or 'б/н'})"
        subtitle_ws2 = f"Перевозчик: {_carrier_display_name(carrier)} | ИНН: {carrier.inn} | Период: {run.period_label}"
    elif active_months == 1:
        ws2 = wb.create_sheet(title="Ежемесячный свод")
        headers = [
            "№ маршрута",
            "Наименование маршрута",
            f"План ({m1})",
            f"Срывы ({m1})",
            f"Дни без ГЛОНАСС ({m1})",
            "Вывод (пп. «в» / пп. «д»)",
        ]
        widths = [13, 42, 16, 16, 26, 22]
        title_ws2 = f"Ежемесячный свод соблюдения ст. 12.3 Закона № 3-502 (Задание № {case.task_number or 'б/н'})"
        subtitle_ws2 = (
            f"Перевозчик: {_carrier_display_name(carrier)} | ИНН: {carrier.inn} | "
            f"Период: {run.period_label} (пп. «б» оценивается по итогам квартала)"
        )
    else:
        ws2 = wb.create_sheet(title="Свод за период")
        headers = [
            "№ маршрута",
            "Наименование маршрута",
            f"План ({m1})",
            f"Срывы ({m1})",
            f"План ({m2})",
            f"Срывы ({m2})",
            "Итого план",
            "Итого срывов",
            "Дни без ГЛОНАСС (отч. мес.)",
            "Вывод (пп. «в» / пп. «д»)",
        ]
        widths = [13, 40, 14, 14, 14, 14, 13, 14, 26, 22]
        title_ws2 = f"Свод соблюдения ст. 12.3 Закона № 3-502 (Задание № {case.task_number or 'б/н'})"
        subtitle_ws2 = (
            f"Перевозчик: {_carrier_display_name(carrier)} | ИНН: {carrier.inn} | "
            f"Период: {run.period_label} (пп. «б» оценивается по итогам квартала)"
        )

    last_col_letter = get_column_letter(len(headers))
    ws2.merge_cells(f"A1:{last_col_letter}1")
    ws2["A1"] = title_ws2
    ws2["A1"].font = Font(name="Times New Roman", size=12, bold=True)
    ws2["A1"].alignment = Alignment(horizontal="center")

    ws2.merge_cells(f"A2:{last_col_letter}2")
    ws2["A2"] = subtitle_ws2
    ws2["A2"].font = bold

    for col_idx, text in enumerate(headers, start=1):
        cell = ws2.cell(4, col_idx, text)
        cell.font = bold
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, a in enumerate(assessments, start=5):
        glonass_str = ",".join(str(d) for d in parse_day_list(a.glonass_missing_days))
        status_parts: list[str] = []
        if a.violation_b:
            status_parts.append("пп. «б»")
        if a.violation_v:
            status_parts.append("пп. «в»")
        if a.violation_d:
            status_parts.append("пп. «д»")
        verdict = ", ".join(status_parts) if status_parts else "Норма"

        if run.is_quarterly:
            row_vals = [
                a.route_number_snapshot,
                a.route_name_snapshot or "",
                a.planned_m1,
                a.unfulfilled_m1,
                a.planned_m2,
                a.unfulfilled_m2,
                a.planned_m3,
                a.unfulfilled_m3,
                a.excused_trips_hitl,
                f"=C{idx}+E{idx}+G{idx}",
                f"=MAX(0,D{idx}+F{idx}+H{idx}-I{idx})",
                f"=IF(J{idx}>0,ROUND(K{idx}/J{idx}*100,1),0)",
                glonass_str,
            ]
        elif active_months == 1:
            row_vals = [
                a.route_number_snapshot,
                a.route_name_snapshot or "",
                a.planned_m1,
                a.unfulfilled_m1,
                glonass_str,
                verdict,
            ]
        else:
            row_vals = [
                a.route_number_snapshot,
                a.route_name_snapshot or "",
                a.planned_m1,
                a.unfulfilled_m1,
                a.planned_m2,
                a.unfulfilled_m2,
                f"=C{idx}+E{idx}",
                f"=D{idx}+F{idx}",
                glonass_str,
                verdict,
            ]

        row_has_viol = a.violation_b or a.violation_v or a.violation_d
        for col_idx, val in enumerate(row_vals, start=1):
            c = ws2.cell(idx, col_idx, val)
            c.font = regular
            c.border = border
            if col_idx >= 3 or col_idx == 1:
                c.alignment = Alignment(horizontal="center")
            if row_has_viol:
                c.fill = violation_fill

    for idx, w in enumerate(widths, start=1):
        ws2.column_dimensions[get_column_letter(idx)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def _select_cases_for_export(
    session: Session,
    run: InspectionRun,
    case_ids: list[int] | None = None,
) -> list[CarrierCase]:
    """Возвращает дела прогона для экспорта: явные case_ids -> сохранённый план Приложения № 1 -> все дела."""
    all_cases = list(
        session.exec(
            select(CarrierCase)
            .where(CarrierCase.run_id == run.id)
            .order_by(CarrierCase.journal_seq, CarrierCase.id)
        ).all()
    )
    effective_ids = case_ids if case_ids is not None else _resolve_run_plan_case_ids(run)
    if effective_ids:
        by_id = {c.id: c for c in all_cases if c.id is not None}
        ordered: list[CarrierCase] = []
        seen: set[int] = set()
        for cid in effective_ids:
            if cid in by_id and cid not in seen:
                ordered.append(by_id[cid])
                seen.add(cid)
        return ordered
    return all_cases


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

    cases = _select_cases_for_export(session, run, case_ids)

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
    carrier_str = _format_official_carrier_clause(carrier)
    action_paragraphs, norm_paragraphs, measure_paragraphs = _build_warning_official_clauses(
        run, case, assessments
    )

    if not action_paragraphs:
        action_paragraphs.append("Нарушения обязательных требований не выявлены.")
        norm_paragraphs.append("Нарушения обязательных требований не выявлены.")
        measure_paragraphs.append("Принятие профилактических мер не требуется.")

    if WARNING_TEMPLATE_PATH.is_file():
        doc = Document(WARNING_TEMPLATE_PATH)
        paras = doc.paragraphs

        # P[02]: от «__» ______ 20__ г. № ____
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
                (" г. № ", 12.0, False, False),
                (case.warning_number or "        ", 12.0, False, True),
            ]
        _set_paragraph_runs(paras[2], date_segs)

        # P[05]: 1. Контролируемое лицо (непрерывное подчёркивание до правого края)
        _add_right_underline_tab(paras[5], WARNING_RIGHT_TAB_POS_DXA)
        _set_paragraph_runs(
            paras[5],
            [("1. ", 12.0, False, False), (f"{carrier_str}\t", 12.0, False, True)],
        )

        # P[07]: 2. При осуществлении ... (чистим старые табы и тянем подчёркивание ровно до края)
        _add_right_underline_tab(paras[7], WARNING_RIGHT_TAB_POS_DXA)
        _set_paragraph_runs(
            paras[7],
            [
                ("2. При осуществлении ", 12.0, False, False),
                (
                    "регионального государственного контроля (надзора) на автомобильном транспорте, "
                    "городском наземном электрическом транспорте и в дорожном хозяйстве\t",
                    12.0,
                    False,
                    True,
                ),
            ],
        )

        # Официальные поясняющие подсказки (отдельными абзацами 10pt без подчёркивания, как в бланке)
        hint_style_p = paras[6]
        hint_actions = (
            "(приводится описание, включая адрес (место) (при наличии), действий (бездействия), "
            "организации, ее должностных лиц и (или) работников, индивидуального предпринимателя и (или) "
            "его работников, которые могут привести/приводят к нарушениям обязательных требований)"
        )
        hint_norms = (
            "(указываются обязательные требования, нормативные правовые акты, включая их "
            "структурные единицы, предусматривающие указанные требования)"
        )
        hint_measures = (
            "(указываются меры, которые необходимо принять контролируемому лицу для обеспечения "
            "соблюдения обязательных требований, а также при необходимости сроки их принятия "
            "(не может быть указано требование о предоставлении контролируемым лицом сведений и документов))"
        )
        hint_objection = (
            "(указывается положение о виде контроля, которым установлен порядок подачи и "
            "рассмотрения возражения в отношении предостережения)"
        )

        # Фиксируем ссылки на опорные абзацы до модификации дерева
        p_act_anchor, p_act_extra1, p_act_extra2 = paras[10], paras[11], paras[12]
        p_norm_anchor, p_norm_extra = paras[14], paras[15]
        p_meas_anchor, p_meas_extra = paras[20], paras[21]
        p_objection = paras[22]

        # Заполняем блок 2 (действия) + отдельный абзац подсказки
        _remove_paragraph(p_act_extra2)
        _remove_paragraph(p_act_extra1)
        last_ref = p_act_anchor
        for idx, text in enumerate(action_paragraphs):
            segs = [(f"{text}\t", 12.0, False, True)]
            if idx == 0:
                _add_right_underline_tab(p_act_anchor, WARNING_RIGHT_TAB_POS_DXA)
                _set_paragraph_runs(p_act_anchor, segs)
            else:
                last_ref = _insert_paragraph_after(last_ref, segs, style_source=p_act_anchor)
                _add_right_underline_tab(last_ref, WARNING_RIGHT_TAB_POS_DXA)
        _insert_paragraph_after(
            last_ref,
            [(hint_actions, 10.0, False, False)],
            style_source=hint_style_p,
        )

        # Заполняем блок 3 (нормы) + отдельный абзац подсказки
        _remove_paragraph(p_norm_extra)
        last_ref = p_norm_anchor
        for idx, text in enumerate(norm_paragraphs):
            segs = [(f"{text}\t", 12.0, False, True)]
            if idx == 0:
                _add_right_underline_tab(p_norm_anchor, WARNING_RIGHT_TAB_POS_DXA)
                _set_paragraph_runs(p_norm_anchor, segs)
            else:
                last_ref = _insert_paragraph_after(last_ref, segs, style_source=p_norm_anchor)
                _add_right_underline_tab(last_ref, WARNING_RIGHT_TAB_POS_DXA)
        _insert_paragraph_after(
            last_ref,
            [(hint_norms, 10.0, False, False)],
            style_source=hint_style_p,
        )

        # Заполняем блок 4 (меры) + отдельный абзац подсказки
        _remove_paragraph(p_meas_extra)
        last_ref = p_meas_anchor
        for idx, text in enumerate(measure_paragraphs):
            segs = [(f"{text}\t", 12.0, False, True)]
            if idx == 0:
                _add_right_underline_tab(p_meas_anchor, WARNING_RIGHT_TAB_POS_DXA)
                _set_paragraph_runs(p_meas_anchor, segs)
            else:
                last_ref = _insert_paragraph_after(last_ref, segs, style_source=p_meas_anchor)
                _add_right_underline_tab(last_ref, WARNING_RIGHT_TAB_POS_DXA)
        _insert_paragraph_after(
            last_ref,
            [(hint_measures, 10.0, False, False)],
            style_source=hint_style_p,
        )

        # P[22]: пункт 5 (возражение по 911-П) + отдельный абзац подсказки
        _add_right_underline_tab(p_objection, WARNING_RIGHT_TAB_POS_DXA)
        _set_paragraph_runs(
            p_objection,
            [
                ("5. Вы в праве подать возражение на данное предостережение в порядке установленном ", 12.0, False, False),
                (
                    "п. 3.4 раздела 3 Положения о региональном государственном контроле (надзоре) "
                    "на автомобильном транспорте, городском наземном электрическом транспорте и в "
                    "дорожном хозяйстве, утвержденного постановлением Правительства Красноярского края "
                    "от 21.12.2021 № 911-П\t",
                    12.0,
                    False,
                    True,
                ),
            ],
        )
        _insert_paragraph_after(
            p_objection,
            [(hint_objection, 10.0, False, False)],
            style_source=hint_style_p,
        )

        # Заполняем нижнюю таблицу подписей T2 (утверждающий руководитель + исполнитель)
        if len(doc.tables) >= 3:
            sig_table = doc.tables[2]
            if len(sig_table.rows) >= 2 and len(sig_table.columns) >= 2:
                # R0C0: руководитель (утверждающий)
                approver_cell = sig_table.rows[0].cells[0]
                ap0 = approver_cell.paragraphs[0]
                _add_right_underline_tab(ap0, 6250)
                _set_paragraph_runs(
                    ap0,
                    [(f"{run.approver_title} {run.approver_name}\t", 12.0, False, True)],
                )
                approver_hint = (
                    "(должность, фамилия, имя, отчество (при наличии) министра (заместителя министра) "
                    "транспорта Красноярского края, уполномоченного в соответствии с положением о "
                    "региональном государственном контроле (надзоре) на принятие решений об объявлении предостережения)"
                )
                if len(approver_cell.paragraphs) >= 2:
                    _set_paragraph_runs(approver_cell.paragraphs[1], [(approver_hint, 10.0, False, False)])
                else:
                    _insert_paragraph_after(ap0, [(approver_hint, 10.0, False, False)], style_source=hint_style_p)

                # R0C1: линия подписи + (подпись)
                sign_cell = sig_table.rows[0].cells[1]
                sp0 = sign_cell.paragraphs[0]
                sp0.alignment = WD_ALIGN_PARAGRAPH.CENTER
                _add_right_underline_tab(sp0, 2780)
                _set_paragraph_runs(
                    sp0,
                    [("\t", 12.0, False, True), ("\n(подпись)", 10.0, False, False)],
                )

                # R1C0 (объединённая): исполнитель
                exec_cell = sig_table.rows[1].cells[0]
                ep0 = exec_cell.paragraphs[0]
                _add_right_underline_tab(ep0, 9260)
                _set_paragraph_runs(
                    ep0,
                    [(f"{run.inspector_name}, {run.inspector_title}\t", 12.0, False, True)],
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


def _build_warning_typst_source(session: Session, case_id: int) -> str:
    """Собирает исходник Typst для PDF-превью Предостережения 1-в-1 по официальному бланку Минтранса."""
    run, case, carrier, assessments = _load_case_bundle(session, case_id)
    carrier_str = _format_official_carrier_clause(carrier)
    action_paragraphs, norm_paragraphs, measure_paragraphs = _build_warning_official_clauses(
        run, case, assessments
    )

    if not action_paragraphs:
        action_paragraphs = ["Нарушения обязательных требований не выявлены."]
        norm_paragraphs = ["Нарушения обязательных требований не выявлены."]
        measure_paragraphs = ["Принятие профилактических мер не требуется."]

    w_date = case.warning_date or case.inspection_date
    if w_date:
        date_typst = (
            f"от «#underline[{w_date.day:02d}]» "
            f"#underline[{_typst_escape(MONTH_GENITIVE_RU[w_date.month])}] "
            f"#underline[{w_date.year}] г. № #underline[{_typst_escape(case.warning_number or '\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0')}]"
        )
    else:
        date_typst = (
            "от «#underline[\u00a0\u00a0\u00a0\u00a0]» "
            "#underline[\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0] "
            "20#underline[\u00a0\u00a0\u00a0] г. № "
            f"#underline[{_typst_escape(case.warning_number or '\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0\u00a0')}]"
        )

    actions_typst = "\n\n".join(
        f"#underline[{_typst_escape(x)}]" for x in action_paragraphs
    )
    norms_typst = "\n\n".join(
        f"#underline[{_typst_escape(x)}]" for x in norm_paragraphs
    )
    measures_typst = "\n\n".join(
        f"#underline[{_typst_escape(x)}]" for x in measure_paragraphs
    )

    header_block = _typst_mintrans_header()

    return f"""
#set page(paper: "a4", margin: (top: 1.5cm, bottom: 1.5cm, left: 2.5cm, right: 1.5cm))
#set text(font: "Times New Roman", size: 11.5pt, lang: "ru")
#set par(justify: true, leading: 0.56em)

{header_block}

#v(0.2cm)
#align(center)[
  #text(size: 12pt, weight: "bold")[Предостережение] \\
  #text(size: 12pt, weight: "bold")[о недопустимости нарушения обязательных требований] \\
  #v(0.08cm)
  {date_typst}
]

#v(0.15cm)
#box(stroke: 0.6pt, inset: 6pt, width: 100%)[
  #text(size: 9.5pt)[
    Отметка о размещении (дата и учетный номер) сведений о предостережении в едином реестре контрольных (надзорных) мероприятий
  ]
]

#v(0.2cm)
1\\. #underline[{_typst_escape(carrier_str)}]
#par(justify: true)[#text(size: 9pt)[(указываются фамилия, имя, отчество (при наличии) гражданина или наименование организации, их индивидуальные номера налогоплательщика, адрес организации (ее филиалов, представительств, обособленных структурных подразделений), в отношении которого объявляется предостережение)]]

#v(0.12cm)
2\\. При осуществлении #underline[регионального государственного контроля (надзора) на автомобильном транспорте, городском наземном электрическом транспорте и в дорожном хозяйстве]
#par(justify: true)[#text(size: 9pt)[(указывается наименование вида государственного контроля (надзора))]]

поступили сведения о следующих действиях (бездействии):

{actions_typst}
#par(justify: true)[#text(size: 9pt)[(приводится описание, включая адрес (место) (при наличии), действий (бездействия), организации, ее должностных лиц и (или) работников, индивидуального предпринимателя и (или) его работников, которые могут привести/приводят к нарушениям обязательных требований)]]

#v(0.12cm)
3\\. Указанные действия (бездействие) могут привести/приводят к нарушениям следующих обязательных требований:

{norms_typst}
#par(justify: true)[#text(size: 9pt)[(указываются обязательные требования, нормативные правовые акты, включая их структурные единицы, предусматривающие указанные требования)]]

#v(0.12cm)
4\\. В соответствии с частью 1 статьи 49 Федерального закона от 31 июля 2020 г. № 248-ФЗ «О государственном контроле (надзоре) и муниципальном контроле в Российской Федерации»

#align(center)[
  *ОБЪЯВЛЯЮ ПРЕДОСТЕРЕЖЕНИЕ* \\
  *о недопустимости нарушения обязательных требований* \\
  *и предлагаю:*
]

{measures_typst}
#par(justify: true)[#text(size: 9pt)[(указываются меры, которые необходимо принять контролируемому лицу для обеспечения соблюдения обязательных требований, а также при необходимости сроки их принятия (не может быть указано требование о предоставлении контролируемым лицом сведений и документов))]]

#v(0.12cm)
5\\. Вы в праве подать возражение на данное предостережение в порядке установленном #underline[п. 3.4 раздела 3 Положения о региональном государственном контроле (надзоре) на автомобильном транспорте, городском наземном электрическом транспорте и в дорожном хозяйстве, утвержденного постановлением Правительства Красноярского края от 21.12.2021 № 911-П]
#par(justify: true)[#text(size: 9pt)[(указывается положение о виде контроля, которым установлен порядок подачи и рассмотрения возражения в отношении предостережения)]]

#v(0.35cm)
#table(
  columns: (1fr, 4.4cm),
  stroke: none,
  inset: 2pt,
  [
    #underline[{_typst_escape(run.approver_title)} {_typst_escape(run.approver_name)}] \\
    #text(size: 8.5pt)[(должность, фамилия, имя, отчество (при наличии) министра (заместителя министра) транспорта Красноярского края, уполномоченного в соответствии с положением о региональном государственном контроле (надзоре) на принятие решений об объявлении предостережения)]
  ],
  [
    #v(0.85cm)
    #align(center)[
      #line(length: 100%, stroke: 0.5pt)
      #text(size: 8.5pt)[(подпись)]
    ]
  ],
  table.cell(colspan: 2)[
    #v(0.25cm)
    #underline[{_typst_escape(run.inspector_name)}, {_typst_escape(run.inspector_title)}] \\
    #text(size: 8.5pt)[(фамилия, имя, отчество (при наличии) и должность должностного лица, непосредственно подготовившего проект решения, контактный телефон, электронный адрес (при наличии))]
  ],
)
"""


def render_warning_pdf(session: Session, case_id: int) -> bytes:
    """Компилирует PDF-превью Предостережения 1-в-1 по официальному бланку Минтранса с гербом и рамкой ЕРКНМ."""
    return _compile_typst(_build_warning_typst_source(session, case_id))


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
  #text(size: 10pt)[Министерство транспорта Красноярского края – {_typst_escape(analytics['period_label'])}]
]
#line(length: 100%, stroke: 0.7pt)

*Ключевые показатели прогона:*
- Проверено перевозчиков: *{kpis['total_cases']}* (маршрутов НР: *{kpis['total_routes']}*)
- Перевозчиков с нарушениями: *{kpis['cases_with_violations']}* (пп. «б»: *{kpis['routes_violation_b']}* маршр., пп. «в»: *{kpis['routes_violation_v']}* маршр.)
- Требуют внимания инспектора (HITL): *{kpis['cases_needing_attention']}*
- Распределение рисков: критический – *{rd.get('critical', 0)}*, высокий – *{rd.get('high', 0)}*, средний – *{rd.get('medium', 0)}*, низкий – *{rd.get('low', 0)}*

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


DEFAULT_JOURNAL_COL_WIDTHS: tuple[float, ...] = (
    6.5,
    13.0,
    9.0,
    26.0,
    51.3,
    50.7,
    18.0,
    58.7,
    34.3,
    25.5,
)


def _count_wrapped_lines(text: str, max_chars: int) -> int:
    """Оценивает количество визуальных строк при переносе по словам в ячейке Excel."""
    if not text:
        return 1
    total_lines = 0
    limit = max(6, max_chars)
    for paragraph in text.splitlines():
        para = paragraph.strip()
        if not para:
            total_lines += 1
            continue
        cur_len = 0
        para_lines = 1
        for word in para.split():
            wlen = len(word)
            if cur_len == 0:
                if wlen <= limit:
                    cur_len = wlen
                else:
                    # Длинное слово без пробелов переносится принудительно
                    extra = (wlen - 1) // limit
                    para_lines += extra
                    cur_len = wlen - extra * limit
            elif cur_len + 1 + wlen <= limit:
                cur_len += 1 + wlen
            else:
                para_lines += 1
                if wlen <= limit:
                    cur_len = wlen
                else:
                    extra = (wlen - 1) // limit
                    para_lines += extra
                    cur_len = wlen - extra * limit
        total_lines += para_lines
    return max(1, total_lines)


def _estimate_journal_row_height(ws: Any, values: list[Any], font_sizes: list[float]) -> float:
    """Рассчитывает достаточную высоту строки Журнала (pt), чтобы текст ни в одной ячейке не обрезался."""
    max_height = 63.0  # Минимальная высота из эталонного журнала (строки 086НР–088НР)
    for idx, val in enumerate(values):
        if val is None or isinstance(val, date):
            continue
        text = str(val)
        if not text:
            continue
        col_letter = get_column_letter(idx + 1)
        dim = ws.column_dimensions.get(col_letter)
        col_w = (
            float(dim.width)
            if dim is not None and dim.width
            else DEFAULT_JOURNAL_COL_WIDTHS[idx]
        )
        font_pt = font_sizes[idx] if idx < len(font_sizes) else 11.0
        # Консервативная оценка ширины символов для пропорционального Times New Roman
        chars_per_line = max(6, int(col_w * (10.5 / font_pt) * 0.84))
        lines = _count_wrapped_lines(text, chars_per_line)
        line_pt = font_pt * 1.42
        needed = lines * line_pt + 12.0
        if needed > max_height:
            max_height = needed
    return round(max_height, 1)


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

    cases = _select_cases_for_export(session, run, case_ids)

    # Ищем исходный шаблон Журнала: явный путь -> путь из прогона -> новый файл
    source_path: Path | None = Path(template_journal_path) if template_journal_path else None
    if source_path is None:
        source_files = json.loads(run.source_files_json or "{}")
        jp = source_files.get("journal_path")
        if jp and Path(jp).is_file():
            source_path = Path(jp)

    row_template_styles: list[Any] | None = None
    template_font_sizes: list[float] = [12.0, 12.0, 12.0, 12.0, 12.0, 12.0, 12.0, 11.0, 11.0, 11.0]
    existing_seqs: set[int] = set()

    if source_path is not None and source_path.is_file():
        wb = openpyxl.load_workbook(source_path)
        ws = wb.active
        if ws.max_row >= 4:
            row_template_styles = [copy.copy(ws.cell(4, c)._style) for c in range(1, 11)]
            template_font_sizes = [
                float(ws.cell(4, c).font.size or template_font_sizes[c - 1])
                for c in range(1, 11)
            ]
        # Находим первую строку начиная с 4-й, где колонка C (номер задания) пуста
        next_row = 4
        while next_row <= ws.max_row and ws.cell(next_row, 3).value is not None:
            raw_seq = ws.cell(next_row, 1).value
            if isinstance(raw_seq, (int, float)):
                existing_seqs.add(int(raw_seq))
            else:
                m_seq = re.search(r"(\d+)", str(ws.cell(next_row, 3).value or ""))
                if m_seq:
                    existing_seqs.add(int(m_seq.group(1)))
            next_row += 1
    elif JOURNAL_TEMPLATE_PATH.is_file():
        wb = openpyxl.load_workbook(JOURNAL_TEMPLATE_PATH)
        ws = wb.active
        row_template_styles = [copy.copy(ws.cell(4, c)._style) for c in range(1, 11)]
        template_font_sizes = [
            float(ws.cell(4, c).font.size or template_font_sizes[c - 1])
            for c in range(1, 11)
        ]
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
            ws.column_dimensions[get_column_letter(col_idx)].width = DEFAULT_JOURNAL_COL_WIDTHS[col_idx - 1]
        next_row = 4

    font_cell = Font(name="Times New Roman", size=11)
    wrap_align = Alignment(vertical="top", wrap_text=True)
    # Резервное рабочее окно на случай незапланированных / исторических записей в БД без дат
    fallback_approval, fb_start, fb_end = _default_inspection_window(run.report_year, run.report_month)
    fallback_workdays = _workdays_between(fb_start, fb_end)
    total_cases = max(1, len(cases))

    used_seqs: set[int] = set(existing_seqs)
    wrap_cols = {4, 5, 6, 8, 9, 10}

    for idx, case in enumerate(cases):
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

        # Исключаем дубликаты номеров заданий и пустые даты при выгрузке
        seq_val = case.journal_seq
        task_num_val = case.task_number
        if seq_val is None or seq_val in used_seqs:
            seq_val = (max(used_seqs) + 1) if used_seqs else 1
            task_num_val = f"{seq_val:03d}НР"
        elif not task_num_val:
            task_num_val = f"{seq_val:03d}НР"
        used_seqs.add(seq_val)

        eff_approval_date = case.approval_date or fallback_approval
        if case.inspection_date is not None:
            eff_inspection_date = case.inspection_date
        else:
            day_idx = min(len(fallback_workdays) - 1, (idx * len(fallback_workdays)) // total_cases)
            eff_inspection_date = fallback_workdays[day_idx]

        values = [
            seq_val,
            eff_approval_date,
            task_num_val,
            "Наблюдение за соблюдением обязательных требований",
            f"{_carrier_display_name(carrier)}, ИНН: {carrier.inn}",
            objects_text,
            eff_inspection_date,
            result_text,
            act_text,
            warning_text,
        ]
        for col_idx, val in enumerate(values, start=1):
            cell = ws.cell(next_row, col_idx, val)
            if row_template_styles is not None:
                cell._style = copy.copy(row_template_styles[col_idx - 1])
                if col_idx in wrap_cols:
                    orig_al = cell.alignment
                    cell.alignment = Alignment(
                        horizontal=orig_al.horizontal,
                        vertical=orig_al.vertical or "top",
                        wrap_text=True,
                    )
            else:
                cell.font = font_cell
                cell.alignment = Alignment(
                    horizontal="center" if col_idx <= 7 else "left",
                    vertical="top",
                    wrap_text=col_idx in wrap_cols,
                )
            if isinstance(val, date):
                cell.number_format = "DD.MM.YYYY"

        # Перезаписываем фиксированную высоту пустых строк шаблона (15.75pt) на расчётную
        ws.row_dimensions[next_row].height = _estimate_journal_row_height(
            ws,
            values,
            template_font_sizes,
        )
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
    run = session.get(InspectionRun, run_id)
    if run is None:
        raise ValueError(f"Прогон id={run_id} не найден.")
    cases = _select_cases_for_export(session, run, case_ids)
    eff_case_ids = [c.id for c in cases if c.id is not None]

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "00_Журнал_заданий.xlsx",
            render_updated_journal_xlsx(session, run_id, case_ids=eff_case_ids),
        )
        zf.writestr(
            "00_Сводные_данные_о_нарушениях.docx",
            render_run_summary_docx(session, run_id, case_ids=eff_case_ids),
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
