import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
from docx import Document
from rapidfuzz import fuzz
from sqlmodel import Session, select

from ..models import (
    Carrier,
    CarrierCase,
    CarrierType,
    InspectionRun,
    Route,
    RouteAssessment,
    RunStatus,
    utcnow,
)

MONTH_PATTERNS_RU: list[tuple[str, int, str]] = [
    (r"\bянвар[ьяюе]?\b", 1, "Январь"),
    (r"\bфеврал[ьяюе]?\b", 2, "Февраль"),
    (r"\bмарт[ауе]?\b", 3, "Март"),
    (r"\bапрел[ьяюе]?\b", 4, "Апрель"),
    (r"\bма[йяюе]\b", 5, "Май"),
    (r"\bиюн[ьяюе]?\b", 6, "Июнь"),
    (r"\bиюл[ьяюе]?\b", 7, "Июль"),
    (r"\bавгуст[ауе]?\b", 8, "Август"),
    (r"\bсентябр[ьяюе]?\b", 9, "Сентябрь"),
    (r"\bоктябр[ьяюе]?\b", 10, "Октябрь"),
    (r"\bноябр[ьяюе]?\b", 11, "Ноябрь"),
    (r"\bдекабр[ьяюе]?\b", 12, "Декабрь"),
]

LEGAL_FORMS = (
    "индивидуальный предприниматель",
    "мутп",
    "ооо",
    "оао",
    "зао",
    "пао",
    "ао",
    "ип",
)


@dataclass
class ParsedRegistryRow:
    """Строка маршрута, извлечённая из листа 'Реестр' файла reestr_mezhmun_marshrut_24.xlsx."""

    registry_number: str | None
    route_number_raw: str
    route_number_norm: str
    route_name: str
    tariff_type: str
    is_unregulated: bool
    carrier_name: str | None
    carrier_full_name: str | None
    director: str | None
    ogrn: str | None
    inn: str | None
    phone: str | None
    address: str | None
    email: str | None
    carrier_type: CarrierType
    permit_valid_text: str | None
    permit_valid_until: date | None
    is_suspended: bool
    suspension_info: str | None
    stops_raw: str | None = None
    roads_raw: str | None = None
    length_km: float | None = None
    source_row: int = 0


@dataclass
class ParsedKtuRow:
    """Строка сведений по одному маршруту из листа 'Отчёт' файла КГКУ 'КТУ'."""

    month_label: str
    source_file: str
    source_row: int
    ktu_carrier_raw: str
    route_number_raw: str
    route_number_norm: str
    glonass_missing_days: str
    planned: int
    unfulfilled: int
    full_day_miss_days: str
    delayed_trips_gt10m: int


@dataclass
class ParsedKtuMonth:
    """Выгрузка КТУ за один календарный месяц."""

    month_label: str
    report_year: int
    report_month: int
    source_file: str
    rows: list[ParsedKtuRow] = field(default_factory=list)


@dataclass
class ParsedJournalEntry:
    """Заполненная строка из файла 'Журнал заданий.xlsx'."""

    seq: int | None
    approval_date: date | None
    task_number: str
    knm_type: str
    carrier_raw: str
    inn: str | None
    objects_raw: str
    inspection_date: date | None
    result_raw: str | None
    act_raw: str | None
    warning_raw: str | None
    source_row: int


@dataclass
class ParsedJournal:
    """Разобранный Журнал заданий и вычисленный следующий номер задания."""

    entries: list[ParsedJournalEntry]
    last_seq: int
    next_seq: int
    next_task_number: str


@dataclass
class ParsedControlPlan:
    """Разобранное 'Приложение 1. Перечень контролируемых лиц' (.docx): период проверки, ИНН и требования."""

    start_date: date | None
    end_date: date | None
    carriers: list[dict[str, str]]
    inns: list[str]
    check_quarterly: bool
    check_glonass: bool
    check_tariffs: bool
    source_file: str


def parse_control_plan_docx(path: Path | str) -> ParsedControlPlan:
    """Парсит 'Приложение 1 Перечень контролируемых лиц.docx' (период с ДД.ММ.ГГГГ по ДД.ММ.ГГГГ, список ИНН и требования)."""
    file_path = Path(path)
    doc = Document(file_path)
    lines = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    full_text = "\n".join(lines)

    start_date: date | None = None
    end_date: date | None = None
    period_match = re.search(
        r"с\s+(\d{2}\.\d{2}\.\d{4})\s+по\s+(\d{2}\.\d{2}\.\d{4})",
        full_text,
        flags=re.IGNORECASE,
    )
    if period_match:
        start_date = _to_date(period_match.group(1))
        end_date = _to_date(period_match.group(2))

    carriers: list[dict[str, str]] = []
    inns: list[str] = []
    for line in lines:
        inn_match = re.search(r"ИНН[:\s]*(\d{10,12})", line, flags=re.IGNORECASE)
        if not inn_match:
            continue
        inn = inn_match.group(1)
        # Извлекаем официальное имя до ', ИНН' и убираем ведущую нумерацию '1. '
        name_part = line[: inn_match.start()].strip().rstrip(",").strip()
        name_part = re.sub(r"^\d+[.)]\s*", "", name_part).strip()
        if inn not in inns:
            inns.append(inn)
            carriers.append({"name": name_part, "inn": inn})

    low_text = full_text.lower()
    check_quarterly = bool(re.search(r"пп\.?\s*[«\"']?б[»\"']?|10\s*процент", low_text))
    check_glonass = bool(re.search(r"пп\.?\s*[«\"']?в[»\"']?|месте\s+нахождения\s+транспортных", low_text))
    check_tariffs = bool(re.search(r"пп\.?\s*[«\"']?д[»\"']?|изменении\s+тарифов", low_text))

    return ParsedControlPlan(
        start_date=start_date,
        end_date=end_date,
        carriers=carriers,
        inns=inns,
        check_quarterly=check_quarterly,
        check_glonass=check_glonass,
        check_tariffs=check_tariffs,
        source_file=file_path.name,
    )


@dataclass
class CarrierMatchResult:
    """Результат сопоставления строки КТУ с перевозчиком и маршрутом из Реестра."""

    carrier_inn: str | None
    route_number_norm: str
    confidence: float
    method: str
    note: str | None = None


@dataclass
class IngestRunResult:
    """Итог загрузки и расчёта прогона в базе данных."""

    run: InspectionRun
    cases_created: int
    assessments_created: int
    unmatched_rows: list[dict[str, Any]]


def _clean_text(value: Any) -> str | None:
    """Очищает ячейку Excel от лишних пробелов и переносов строк."""
    if value is None:
        return None
    text = re.sub(r"\s+", " ", str(value).replace("\xa0", " ")).strip()
    return text or None


def _to_int(value: Any, default: int = 0) -> int:
    """Безопасно преобразует числовую ячейку Excel в целое число."""
    if value is None or value == "":
        return default
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return int(round(value))
    text = str(value).strip().replace(",", ".")
    if not text or text.startswith("#"):
        return default
    try:
        return int(round(float(text)))
    except ValueError:
        return default


def _to_date(value: Any) -> date | None:
    """Преобразует значение ячейки Excel (datetime/date/строка ДД.ММ.ГГГГ) в date."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    match = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", text)
    if match:
        day, month, year = map(int, match.groups())
        try:
            return date(year, month, day)
        except ValueError:
            return None
    return None


def normalize_route_number(raw: Any) -> str:
    """Нормализует порядковый номер маршрута (например, ' 567 / 1 ' -> '567/1', 567.0 -> '567')."""
    if raw is None:
        return ""
    if isinstance(raw, float) and raw.is_integer():
        text = str(int(raw))
    else:
        text = str(raw)
    text = text.replace("№", "").replace("\xa0", " ").strip()
    text = re.sub(r"\s*/\s*", "/", text)
    text = re.sub(r"\s+", "", text)
    return text.upper()


def normalize_inn(raw: Any) -> str | None:
    """Нормализует ИНН как строку, сохраняя ведущие нули (например, '032101531434')."""
    if raw is None:
        return None
    if isinstance(raw, float) and raw.is_integer():
        text = str(int(raw))
    else:
        text = str(raw).strip()
    digits = re.sub(r"\D+", "", text)
    if len(digits) in (10, 12):
        return digits
    return digits or None


def normalize_ogrn(raw: Any) -> str | None:
    """Нормализует ОГРН / ОГРНИП как строку цифр."""
    if raw is None:
        return None
    if isinstance(raw, float) and raw.is_integer():
        text = str(int(raw))
    else:
        text = str(raw).strip()
    digits = re.sub(r"\D+", "", text)
    return digits or None


def normalize_carrier_name(raw: str | None) -> str:
    """Нормализует наименование перевозчика: удаляет филиалы в скобках, кавычки, лишние точки и пробелы."""
    if not raw:
        return ""
    text = str(raw).replace("\xa0", " ").lower()
    # Удаляем наименования филиалов в скобках: '(ирбейский филиал)'
    text = re.sub(r"\([^)]*\)", " ", text)
    # Унифицируем кавычки и дефисы
    text = re.sub(r"[«»\"'„“”]", " ", text)
    text = re.sub(r"\s*[-––]\s*", "-", text)
    # Убираем хвостовые точки и лишнюю пунктуацию (сохраняя точки внутри инициалов)
    text = re.sub(r"[,;]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    text = text.rstrip(".")
    return text.strip()


def _detect_carrier_type(name: str | None, inn: str | None) -> CarrierType:
    """Определяет тип контролируемого лица (ИП или юридическое лицо)."""
    if name:
        low = name.strip().lower()
        if low.startswith("ип ") or low.startswith("индивидуальный предприниматель"):
            return CarrierType.IP
    if inn and len(inn) == 12:
        return CarrierType.IP
    return CarrierType.LEGAL_ENTITY


def build_carrier_full_name(
    name: str | None,
    director: str | None,
    carrier_type: CarrierType,
) -> str | None:
    """Формирует полное официальное наименование перевозчика для Задания и Предостережения."""
    clean_name = _clean_text(name)
    clean_dir = _clean_text(director)
    if carrier_type == CarrierType.IP and clean_dir:
        return f"Индивидуальный предприниматель {clean_dir}"
    return clean_name


def parse_permit_valid_until(text: str | None) -> date | None:
    """Извлекает конечную дату действия свидетельства из строки вида 'с 01.12.2025 до 01.12.2030'."""
    if not text:
        return None
    dates = re.findall(r"(\d{2})\.(\d{2})\.(\d{4})", str(text))
    if not dates:
        return None
    day, month, year = map(int, dates[-1])
    try:
        return date(year, month, day)
    except ValueError:
        return None


def _extract_legal_form_and_core(norm_name: str) -> tuple[str | None, str]:
    """Отделяет организационно-правовую форму от смыслового ядра названия."""
    for form in LEGAL_FORMS:
        if norm_name == form or norm_name.startswith(f"{form} "):
            core = norm_name[len(form) :].strip()
            canonical = "ип" if form == "индивидуальный предприниматель" else form
            return canonical, core
    return None, norm_name


def _extract_ip_signature(norm_name: str) -> tuple[str, str, str] | None:
    """Извлекает (фамилия, инициал_имени, инициал_отчества) для сопоставления 'ИП Креков Ю.И.' и 'ИП Креков Юрий Иванович'."""
    form, core = _extract_legal_form_and_core(norm_name)
    if form != "ип":
        return None
    tokens = [t for t in re.split(r"[\s.]+", core) if t]
    if len(tokens) < 3:
        return None
    surname = tokens[0].replace("ё", "е")
    i1 = tokens[1][0].replace("ё", "е")
    i2 = tokens[2][0].replace("ё", "е")
    return (surname, i1, i2)


def _score_carrier_against_candidate(
    ktu_raw: str,
    cand_name: str | None,
    cand_full_name: str | None,
    cand_director: str | None,
) -> float:
    """Оценивает сходство строки перевозчика из КТУ с записью из Реестра в диапазоне [0.0, 1.0]."""
    ktu_norm = normalize_carrier_name(ktu_raw)
    if not ktu_norm:
        return 0.0

    variants = [
        normalize_carrier_name(cand_name),
        normalize_carrier_name(cand_full_name),
    ]
    if cand_director:
        variants.append(normalize_carrier_name(f"ИП {cand_director}"))
    variants = [v for v in variants if v]
    if not variants:
        return 0.0

    # 1. Точное совпадение после очистки филиалов, кавычек и пробелов
    if ktu_norm in variants:
        return 1.0

    # 2. Сопоставление ИП по фамилии и инициалам
    ktu_ip = _extract_ip_signature(ktu_norm)
    if ktu_ip is not None:
        best_ip = 0.0
        for v in variants:
            cand_ip = _extract_ip_signature(v)
            if cand_ip is not None:
                if ktu_ip == cand_ip:
                    return 0.97
                if ktu_ip[0] == cand_ip[0]:
                    best_ip = max(best_ip, 0.80)
                else:
                    # Разные фамилии ИП не должны давать высокий скор из-за общего префикса "ип"
                    best_ip = max(best_ip, fuzz.ratio(ktu_ip[0], cand_ip[0]) / 100.0 * 0.65)
        return round(best_ip, 3)

    # 3. Нечёткое сравнение организаций через rapidfuzz по ядру названия + штраф за расхождение ОПФ
    ktu_form, ktu_core = _extract_legal_form_and_core(ktu_norm)
    best_score = 0.0
    for v in variants:
        cand_form, cand_core = _extract_legal_form_and_core(v)
        if cand_form == "ип" and ktu_form not in (None, "ип"):
            continue
        core_score = fuzz.token_sort_ratio(ktu_core, cand_core) / 100.0
        full_score = fuzz.token_sort_ratio(ktu_norm, v) / 100.0
        score = max(core_score, full_score)
        if ktu_form and cand_form and ktu_form != cand_form:
            score = max(0.0, score - 0.10)
        best_score = max(best_score, score)

    return round(min(best_score, 1.0), 3)


def parse_registry_xlsx(
    path: Path | str,
    *,
    only_unregulated: bool = True,
) -> list[ParsedRegistryRow]:
    """Парсит лист 'Реестр' из файла reestr_mezhmun_marshrut_24.xlsx."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        sheet_name = "Реестр" if "Реестр" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]
        rows: list[ParsedRegistryRow] = []

        for row_idx, row in enumerate(ws.iter_rows(min_row=4, max_col=24, values_only=True), start=4):
            route_num_raw_val = row[1] if len(row) > 1 else None
            tariff_type = _clean_text(row[7] if len(row) > 7 else None) or ""
            if route_num_raw_val is None and not tariff_type:
                continue

            is_unregulated = "нерегулируем" in tariff_type.lower()
            if only_unregulated and not is_unregulated:
                continue

            route_number_norm = normalize_route_number(route_num_raw_val)
            if not route_number_norm:
                continue

            carrier_name = _clean_text(row[13] if len(row) > 13 else None)
            director = _clean_text(row[14] if len(row) > 14 else None)
            ogrn = normalize_ogrn(row[15] if len(row) > 15 else None)
            inn = normalize_inn(row[16] if len(row) > 16 else None)
            carrier_type = _detect_carrier_type(carrier_name, inn)
            carrier_full_name = build_carrier_full_name(carrier_name, director, carrier_type)

            permit_valid_text = _clean_text(row[20] if len(row) > 20 else None)
            suspension_info = _clean_text(row[22] if len(row) > 22 else None)
            stops_raw_val = str(row[3]).strip() if len(row) > 3 and row[3] is not None else None
            roads_raw_val = _clean_text(row[4] if len(row) > 4 else None)
            length_raw = row[5] if len(row) > 5 else None
            length_km_val: float | None = None
            if isinstance(length_raw, (int, float)):
                length_km_val = round(float(length_raw), 1)
            elif length_raw is not None:
                lm = re.search(r"(\d+(?:[.,]\d+)?)", str(length_raw))
                if lm:
                    try:
                        length_km_val = round(float(lm.group(1).replace(",", ".")), 1)
                    except ValueError:
                        length_km_val = None

            rows.append(
                ParsedRegistryRow(
                    registry_number=_clean_text(row[0] if len(row) > 0 else None),
                    route_number_raw=str(route_num_raw_val).strip(),
                    route_number_norm=route_number_norm,
                    route_name=_clean_text(row[2] if len(row) > 2 else None) or "",
                    tariff_type=tariff_type,
                    is_unregulated=is_unregulated,
                    carrier_name=carrier_name,
                    carrier_full_name=carrier_full_name,
                    director=director,
                    ogrn=ogrn,
                    inn=inn,
                    phone=_clean_text(row[17] if len(row) > 17 else None),
                    address=_clean_text(row[18] if len(row) > 18 else None),
                    email=_clean_text(row[19] if len(row) > 19 else None),
                    carrier_type=carrier_type,
                    permit_valid_text=permit_valid_text,
                    permit_valid_until=parse_permit_valid_until(permit_valid_text),
                    is_suspended=bool(suspension_info),
                    suspension_info=suspension_info,
                    stops_raw=stops_raw_val,
                    roads_raw=roads_raw_val,
                    length_km=length_km_val,
                    source_row=row_idx,
                )
            )
        return rows
    finally:
        wb.close()


def _detect_ktu_period(header_text: str, filename: str) -> tuple[str, int, int]:
    """Определяет (название_месяца, год, номер_месяца) из шапки листа 'Отчёт' или имени файла."""
    search_space = f"{header_text} {filename}".lower()
    year_match = re.search(r"(20\d{2})", search_space)
    report_year = int(year_match.group(1)) if year_match else date.today().year

    for pattern, month_num, display_name in MONTH_PATTERNS_RU:
        if re.search(pattern, search_space):
            return f"{display_name} {report_year}", report_year, month_num

    return f"Месяц {report_year}", report_year, 1


def parse_ktu_xlsm(path: Path | str) -> ParsedKtuMonth:
    """Парсит строго итоговый лист 'Отчёт' файла КТУ с data_only=True (обход сломанных формул #REF!)."""
    file_path = Path(path)
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    try:
        sheet_name = "Отчёт" if "Отчёт" in wb.sheetnames else wb.sheetnames[-1]
        ws = wb[sheet_name]

        header_lines: list[str] = []
        parsed_rows: list[ParsedKtuRow] = []

        for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_col=8, values_only=True), start=1):
            if row_idx <= 3:
                cell_a = _clean_text(row[0] if len(row) > 0 else None)
                if cell_a:
                    header_lines.append(cell_a)
                continue
            if row_idx < 6:
                continue

            col_a = _clean_text(row[0] if len(row) > 0 else None)
            col_b = _clean_text(row[1] if len(row) > 1 else None)
            col_c = row[2] if len(row) > 2 else None

            # Пропускаем пустые строки и текстовые сноски внизу листа ('* - К невыполненным...')
            if not col_b or col_c is None:
                continue
            if (col_a and col_a.startswith("*")) or col_b.startswith("*"):
                continue

            route_norm = normalize_route_number(col_c)
            if not route_norm:
                continue

            glonass_raw = _clean_text(row[3] if len(row) > 3 else None) or ""
            planned = max(0, _to_int(row[4] if len(row) > 4 else 0))
            unfulfilled = max(0, _to_int(row[5] if len(row) > 5 else 0))
            full_day_miss = _clean_text(row[6] if len(row) > 6 else None) or ""
            delayed = max(0, _to_int(row[7] if len(row) > 7 else 0))

            parsed_rows.append(
                ParsedKtuRow(
                    month_label="",  # заполним сразу после определения периода
                    source_file=file_path.name,
                    source_row=row_idx,
                    ktu_carrier_raw=col_b,
                    route_number_raw=str(col_c).strip(),
                    route_number_norm=route_norm,
                    glonass_missing_days=glonass_raw,
                    planned=planned,
                    unfulfilled=unfulfilled,
                    full_day_miss_days=full_day_miss,
                    delayed_trips_gt10m=delayed,
                )
            )

        month_label, report_year, report_month = _detect_ktu_period(
            " ".join(header_lines),
            file_path.name,
        )
        for item in parsed_rows:
            item.month_label = month_label

        return ParsedKtuMonth(
            month_label=month_label,
            report_year=report_year,
            report_month=report_month,
            source_file=file_path.name,
            rows=parsed_rows,
        )
    finally:
        wb.close()


def parse_journal_xlsx(path: Path | str) -> ParsedJournal:
    """Парсит 'Журнал заданий.xlsx' и вычисляет следующий свободный номер задания (например, '089НР')."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb.active
        entries: list[ParsedJournalEntry] = []
        last_seq = 0

        for row_idx, row in enumerate(ws.iter_rows(min_row=4, max_col=10, values_only=True), start=4):
            seq_val = _to_int(row[0] if len(row) > 0 else None, default=0)
            task_num = _clean_text(row[2] if len(row) > 2 else None)
            if not task_num:
                continue

            carrier_raw = _clean_text(row[4] if len(row) > 4 else None) or ""
            inn_match = re.search(r"\b(\d{10,12})\b", carrier_raw)
            inn = inn_match.group(1) if inn_match else None

            if seq_val > last_seq:
                last_seq = seq_val
            else:
                num_match = re.search(r"(\d+)", task_num)
                if num_match:
                    last_seq = max(last_seq, int(num_match.group(1)))

            entries.append(
                ParsedJournalEntry(
                    seq=seq_val or None,
                    approval_date=_to_date(row[1] if len(row) > 1 else None),
                    task_number=task_num,
                    knm_type=_clean_text(row[3] if len(row) > 3 else None) or "",
                    carrier_raw=carrier_raw,
                    inn=inn,
                    objects_raw=_clean_text(row[5] if len(row) > 5 else None) or "",
                    inspection_date=_to_date(row[6] if len(row) > 6 else None),
                    result_raw=_clean_text(row[7] if len(row) > 7 else None),
                    act_raw=_clean_text(row[8] if len(row) > 8 else None),
                    warning_raw=_clean_text(row[9] if len(row) > 9 else None),
                    source_row=row_idx,
                )
            )

        next_seq = last_seq + 1
        return ParsedJournal(
            entries=entries,
            last_seq=last_seq,
            next_seq=next_seq,
            next_task_number=f"{next_seq:03d}НР",
        )
    finally:
        wb.close()


def match_ktu_carrier(
    ktu_carrier_raw: str,
    route_number_norm: str,
    routes_by_num: dict[str, ParsedRegistryRow],
    carriers_by_inn: dict[str, dict[str, str | None]],
) -> CarrierMatchResult:
    """Сопоставляет строку КТУ с перевозчиком Реестра (точный ключ маршрута + rapidfuzz-проверка имени)."""
    reg_route = routes_by_num.get(route_number_norm)

    def _find_best_global_carrier() -> tuple[str | None, float]:
        best_inn: str | None = None
        best_score = 0.0
        for inn, info in carriers_by_inn.items():
            score = _score_carrier_against_candidate(
                ktu_carrier_raw,
                info.get("name"),
                info.get("full_name"),
                info.get("director"),
            )
            if score > best_score:
                best_score = score
                best_inn = inn
        return best_inn, best_score

    # Случай A: маршрут есть в Реестре и закреплён за перевозчиком с ИНН
    if reg_route and reg_route.inn:
        owner = carriers_by_inn.get(reg_route.inn, {})
        owner_score = _score_carrier_against_candidate(
            ktu_carrier_raw,
            owner.get("name") or reg_route.carrier_name,
            owner.get("full_name") or reg_route.carrier_full_name,
            owner.get("director") or reg_route.director,
        )
        if owner_score >= 0.90:
            return CarrierMatchResult(
                carrier_inn=reg_route.inn,
                route_number_norm=route_number_norm,
                confidence=owner_score,
                method="exact_route",
            )
        if owner_score >= 0.72:
            return CarrierMatchResult(
                carrier_inn=reg_route.inn,
                route_number_norm=route_number_norm,
                confidence=owner_score,
                method="fuzzy_route_carrier",
                note=f"Частичное совпадение названия: КТУ '{ktu_carrier_raw}' vs Реестр '{reg_route.carrier_name}'",
            )

        # Перевозчик на маршруте в КТУ явно отличается от владельца в Реестре (например, 503/1 ИП Бондарев)
        alt_inn, alt_score = _find_best_global_carrier()
        if alt_inn and alt_inn != reg_route.inn and alt_score >= 0.88:
            return CarrierMatchResult(
                carrier_inn=alt_inn,
                route_number_norm=route_number_norm,
                confidence=0.75,
                method="reassigned_carrier_conflict",
                note=f"Маршрут {route_number_norm} в Реестре за '{reg_route.carrier_name}', но в КТУ указан '{ktu_carrier_raw}'",
            )
        return CarrierMatchResult(
            carrier_inn=None,
            route_number_norm=route_number_norm,
            confidence=owner_score,
            method="unmatched_carrier_conflict",
            note=f"Конфликт владельца на маршруте {route_number_norm}: КТУ '{ktu_carrier_raw}' отсутствует в Реестре НР (в Реестре: '{reg_route.carrier_name}')",
        )

    # Случай B: маршрут есть в Реестре НР, но владелец не заполнен (например, маршрут 514)
    if reg_route and not reg_route.inn:
        best_inn, best_score = _find_best_global_carrier()
        if best_inn and best_score >= 0.85:
            return CarrierMatchResult(
                carrier_inn=best_inn,
                route_number_norm=route_number_norm,
                confidence=min(best_score, 0.85),
                method="fuzzy_carrier_no_reestr_owner",
                note=f"В Реестре у маршрута {route_number_norm} не указан перевозчик; сопоставлено по ФИО/названию с КТУ '{ktu_carrier_raw}'",
            )
        return CarrierMatchResult(
            carrier_inn=None,
            route_number_norm=route_number_norm,
            confidence=best_score,
            method="unmatched",
            note=f"У маршрута {route_number_norm} в Реестре нет владельца и не найден перевозчик '{ktu_carrier_raw}'",
        )

    # Случай C: маршрута вообще нет в Реестре НР
    best_inn, best_score = _find_best_global_carrier()
    if best_inn and best_score >= 0.88:
        return CarrierMatchResult(
            carrier_inn=best_inn,
            route_number_norm=route_number_norm,
            confidence=min(best_score, 0.82),
            method="fuzzy_carrier_only",
            note=f"Маршрут {route_number_norm} отсутствует в Реестре НР; сопоставлено по перевозчику '{ktu_carrier_raw}'",
        )
    return CarrierMatchResult(
        carrier_inn=None,
        route_number_norm=route_number_norm,
        confidence=best_score,
        method="unmatched",
        note=f"Маршрут {route_number_norm} и перевозчик '{ktu_carrier_raw}' не найдены в Реестре НР",
    )


def _upsert_registry_to_db(
    session: Session,
    registry_rows: list[ParsedRegistryRow],
) -> tuple[dict[str, Carrier], dict[str, Route], dict[str, dict[str, str | None]]]:
    """Обновляет справочники Carrier и Route в БД из разобранного Реестра НР."""
    carriers_by_inn: dict[str, Carrier] = {}
    carriers_meta: dict[str, dict[str, str | None]] = {}

    for row in registry_rows:
        if not row.inn:
            continue
        if row.inn not in carriers_by_inn:
            carrier = session.exec(select(Carrier).where(Carrier.inn == row.inn)).first()
            if carrier is None:
                carrier = Carrier(
                    inn=row.inn,
                    ogrn=row.ogrn,
                    name=row.carrier_name or row.inn,
                    full_name=row.carrier_full_name,
                    director=row.director,
                    address=row.address,
                    email=row.email,
                    phone=row.phone,
                    carrier_type=row.carrier_type,
                )
                session.add(carrier)
                session.flush()
            else:
                carrier.ogrn = row.ogrn or carrier.ogrn
                carrier.name = row.carrier_name or carrier.name
                carrier.full_name = row.carrier_full_name or carrier.full_name
                carrier.director = row.director or carrier.director
                carrier.address = row.address or carrier.address
                carrier.email = row.email or carrier.email
                carrier.phone = row.phone or carrier.phone
                carrier.carrier_type = row.carrier_type
                carrier.updated_at = utcnow()
                session.add(carrier)
            carriers_by_inn[row.inn] = carrier
            carriers_meta[row.inn] = {
                "name": carrier.name,
                "full_name": carrier.full_name,
                "director": carrier.director,
            }

    routes_by_num: dict[str, Route] = {}
    for row in registry_rows:
        carrier_id = carriers_by_inn[row.inn].id if row.inn and row.inn in carriers_by_inn else None
        route = session.exec(
            select(Route).where(Route.route_number_norm == row.route_number_norm)
        ).first()
        if route is None:
            route = Route(
                carrier_id=carrier_id,
                registry_number=row.registry_number,
                route_number_raw=row.route_number_raw,
                route_number_norm=row.route_number_norm,
                route_name=row.route_name,
                tariff_type=row.tariff_type,
                is_unregulated=row.is_unregulated,
                permit_valid_text=row.permit_valid_text,
                permit_valid_until=row.permit_valid_until,
                is_suspended=row.is_suspended,
                suspension_info=row.suspension_info,
                stops_raw=row.stops_raw,
                roads_raw=row.roads_raw,
                length_km=row.length_km,
                source_row=row.source_row,
            )
            session.add(route)
            session.flush()
        else:
            route.carrier_id = carrier_id
            route.registry_number = row.registry_number
            route.route_number_raw = row.route_number_raw
            route.route_name = row.route_name
            route.tariff_type = row.tariff_type
            route.is_unregulated = row.is_unregulated
            route.permit_valid_text = row.permit_valid_text
            route.permit_valid_until = row.permit_valid_until
            route.is_suspended = row.is_suspended
            route.suspension_info = row.suspension_info
            route.stops_raw = row.stops_raw
            route.roads_raw = row.roads_raw
            route.length_km = row.length_km
            route.source_row = row.source_row
            session.add(route)
        from .geo import ensure_route_geometry

        ensure_route_geometry(route, allow_network=False, force=False)
        session.add(route)
        routes_by_num[row.route_number_norm] = route

    return carriers_by_inn, routes_by_num, carriers_meta


def _load_registry_state_from_db(
    session: Session,
) -> tuple[
    dict[str, ParsedRegistryRow],
    dict[str, Carrier],
    dict[str, Route],
    dict[str, dict[str, str | None]],
]:
    """Загружает актуальный Реестр НР прямо из таблиц Carrier и Route (без повторного чтения Excel)."""
    carriers = session.exec(select(Carrier)).all()
    routes = session.exec(
        select(Route).where(Route.is_unregulated == True)  # noqa: E712
    ).all()
    if not routes:
        raise ValueError(
            "Реестр маршрутов пуст. Сначала загрузите или обновите Реестр (.xlsx)."
        )

    carriers_by_id = {c.id: c for c in carriers if c.id is not None}
    carriers_by_inn = {c.inn: c for c in carriers}
    carriers_meta: dict[str, dict[str, str | None]] = {
        c.inn: {"name": c.name, "full_name": c.full_name, "director": c.director}
        for c in carriers
    }

    reg_by_num: dict[str, ParsedRegistryRow] = {}
    db_routes_by_num: dict[str, Route] = {}
    for route in routes:
        owner = carriers_by_id.get(route.carrier_id) if route.carrier_id is not None else None
        db_routes_by_num[route.route_number_norm] = route
        reg_by_num[route.route_number_norm] = ParsedRegistryRow(
            registry_number=route.registry_number,
            route_number_raw=route.route_number_raw,
            route_number_norm=route.route_number_norm,
            route_name=route.route_name,
            tariff_type=route.tariff_type,
            is_unregulated=route.is_unregulated,
            carrier_name=owner.name if owner else None,
            carrier_full_name=owner.full_name if owner else None,
            director=owner.director if owner else None,
            ogrn=owner.ogrn if owner else None,
            inn=owner.inn if owner else None,
            phone=owner.phone if owner else None,
            address=owner.address if owner else None,
            email=owner.email if owner else None,
            carrier_type=owner.carrier_type if owner else CarrierType.LEGAL_ENTITY,
            permit_valid_text=route.permit_valid_text,
            permit_valid_until=route.permit_valid_until,
            is_suspended=route.is_suspended,
            suspension_info=route.suspension_info,
            source_row=route.source_row or 0,
        )

    return reg_by_num, carriers_by_inn, db_routes_by_num, carriers_meta


def ingest_inspection_run(
    session: Session,
    registry_path: Path | str | None,
    ktu_paths: list[Path | str],
    *,
    journal_path: Path | str | None = None,
    ktu_letters: list[dict[str, str]] | None = None,
    period_label: str | None = None,
    is_quarterly: bool | None = None,
) -> IngestRunResult:
    """Загружает Реестр (или берёт актуальный из БД), 1..3 файла КТУ и (опционально) Журнал, выполняет Entity Resolution и расчёт ст. 12.3."""
    if not ktu_paths or len(ktu_paths) > 3:
        raise ValueError("Необходимо передать от 1 до 3 файлов КТУ (.xlsm).")

    if registry_path is not None:
        registry_rows = parse_registry_xlsx(registry_path, only_unregulated=True)
        reg_by_num = {r.route_number_norm: r for r in registry_rows}
        carriers_by_inn, db_routes_by_num, carriers_meta = _upsert_registry_to_db(
            session, registry_rows
        )
        registry_file_label = Path(registry_path).name
    else:
        reg_by_num, carriers_by_inn, db_routes_by_num, carriers_meta = _load_registry_state_from_db(
            session
        )
        registry_file_label = "db_registry"

    ktu_months = [parse_ktu_xlsm(p) for p in ktu_paths]
    ktu_months.sort(key=lambda m: (m.report_year, m.report_month))

    parsed_journal = parse_journal_xlsx(journal_path) if journal_path else None

    last_month = ktu_months[-1]
    effective_quarterly = is_quarterly if is_quarterly is not None else (len(ktu_months) == 3)
    month_labels = [m.month_label for m in ktu_months]
    effective_period_label = period_label or (
        f"{month_labels[0]} – {month_labels[-1]}" if len(month_labels) > 1 else last_month.month_label
    )

    # Агрегируем строки КТУ по ключу (carrier_inn, route_number_norm)
    # и фиксируем нераспознанные/конфликтные строки отдельно
    grouped: dict[str, dict[str, dict[str, Any]]] = {}
    unmatched_by_key: dict[tuple[str, str], dict[str, Any]] = {}
    aliases_collected: dict[str, set[str]] = {}

    for month_idx, ktu_month in enumerate(ktu_months):
        for row in ktu_month.rows:
            match = match_ktu_carrier(
                row.ktu_carrier_raw,
                row.route_number_norm,
                reg_by_num,
                carriers_meta,
            )
            if not match.carrier_inn:
                ukey = (row.route_number_norm, normalize_carrier_name(row.ktu_carrier_raw))
                entry = unmatched_by_key.setdefault(
                    ukey,
                    {
                        "route_number_norm": row.route_number_norm,
                        "ktu_carrier_raw": row.ktu_carrier_raw,
                        "method": match.method,
                        "confidence": match.confidence,
                        "note": match.note,
                        "months": [],
                    },
                )
                entry["months"].append(
                    {
                        "month": ktu_month.month_label,
                        "file": row.source_file,
                        "row": row.source_row,
                        "planned": row.planned,
                        "unfulfilled": row.unfulfilled,
                        "glonass": row.glonass_missing_days,
                    }
                )
                continue

            aliases_collected.setdefault(match.carrier_inn, set()).add(row.ktu_carrier_raw)
            carrier_bucket = grouped.setdefault(match.carrier_inn, {})
            route_bucket = carrier_bucket.setdefault(
                row.route_number_norm,
                {
                    "planned": [0, 0, 0],
                    "unfulfilled": [0, 0, 0],
                    "glonass_last": "",
                    "full_day_miss_last": "",
                    "delayed_last": 0,
                    "ktu_carrier_raw": row.ktu_carrier_raw,
                    "confidence": match.confidence,
                    "method": match.method,
                    "note": match.note,
                    "ktu_rows": [],
                },
            )
            route_bucket["planned"][month_idx] += row.planned
            route_bucket["unfulfilled"][month_idx] += row.unfulfilled
            route_bucket["confidence"] = min(route_bucket["confidence"], match.confidence)
            if match.method != "exact_route":
                route_bucket["method"] = match.method
                route_bucket["note"] = match.note
            route_bucket["ktu_carrier_raw"] = row.ktu_carrier_raw
            if month_idx == len(ktu_months) - 1:
                route_bucket["glonass_last"] = row.glonass_missing_days
                route_bucket["full_day_miss_last"] = row.full_day_miss_days
                route_bucket["delayed_last"] = row.delayed_trips_gt10m

            route_bucket["ktu_rows"].append(
                {
                    "month": ktu_month.month_label,
                    "file": row.source_file,
                    "row": row.source_row,
                    "ktu_carrier_raw": row.ktu_carrier_raw,
                    "planned": row.planned,
                    "unfulfilled": row.unfulfilled,
                    "glonass_missing_days": row.glonass_missing_days,
                    "full_day_miss_days": row.full_day_miss_days,
                    "delayed_trips_gt10m": row.delayed_trips_gt10m,
                }
            )

    # Обновляем накопленные алиасы перевозчиков
    for inn, new_aliases in aliases_collected.items():
        carrier = carriers_by_inn[inn]
        existing = set(json.loads(carrier.aliases_json or "[]"))
        merged = sorted(existing | new_aliases)
        carrier.aliases_json = json.dumps(merged, ensure_ascii=False)
        session.add(carrier)

    unmatched_list = list(unmatched_by_key.values())
    source_files_payload = {
        "registry_file": registry_file_label,
        "ktu_files": [m.source_file for m in ktu_months],
        "ktu_paths": [str(Path(p)) for p in ktu_paths],
        "journal_file": Path(journal_path).name if journal_path else None,
        "journal_path": str(Path(journal_path)) if journal_path else None,
        "unmatched_rows": unmatched_list,
    }

    run = InspectionRun(
        period_label=effective_period_label,
        report_year=last_month.report_year,
        report_month=last_month.report_month,
        is_quarterly=effective_quarterly,
        month_labels_json=json.dumps(month_labels, ensure_ascii=False),
        ktu_letters_json=json.dumps(ktu_letters or [], ensure_ascii=False),
        source_files_json=json.dumps(source_files_payload, ensure_ascii=False),
        status=RunStatus.REVIEW,
    )
    session.add(run)
    session.flush()

    from .documents import _default_inspection_window, _workdays_between

    default_approval, def_start, def_end = _default_inspection_window(
        last_month.report_year,
        last_month.report_month,
    )
    default_workdays = _workdays_between(def_start, def_end)

    next_seq = parsed_journal.next_seq if parsed_journal else 1
    cases_created = 0
    assessments_created = 0

    # Создаём дела в стабильном алфавитном порядке по имени перевозчика
    sorted_inns = sorted(grouped.keys(), key=lambda i: carriers_by_inn[i].name.lower())
    total_carriers = max(1, len(sorted_inns))
    for idx, inn in enumerate(sorted_inns):
        carrier = carriers_by_inn[inn]
        day_idx = min(len(default_workdays) - 1, (idx * len(default_workdays)) // total_carriers)
        case = CarrierCase(
            run_id=run.id,
            carrier_id=carrier.id,
            journal_seq=next_seq,
            task_number=f"{next_seq:03d}НР",
            approval_date=default_approval,
            inspection_date=default_workdays[day_idx],
        )
        next_seq += 1
        session.add(case)
        session.flush()
        cases_created += 1

        route_assessments: list[RouteAssessment] = []
        for route_norm in sorted(grouped[inn].keys()):
            data = grouped[inn][route_norm]
            db_route = db_routes_by_num.get(route_norm)
            reg_row = reg_by_num.get(route_norm)

            trace_payload = {
                "reestr_row": reg_row.source_row if reg_row else None,
                "match_note": data["note"],
                "ktu_rows": data["ktu_rows"],
            }

            assessment = RouteAssessment(
                carrier_case_id=case.id,
                route_id=db_route.id if db_route else None,
                route_number_snapshot=route_norm,
                route_name_snapshot=db_route.route_name if db_route else None,
                ktu_carrier_raw=data["ktu_carrier_raw"],
                match_confidence=data["confidence"],
                match_method=data["method"],
                planned_m1=data["planned"][0],
                planned_m2=data["planned"][1],
                planned_m3=data["planned"][2],
                unfulfilled_m1=data["unfulfilled"][0],
                unfulfilled_m2=data["unfulfilled"][1],
                unfulfilled_m3=data["unfulfilled"][2],
                glonass_missing_days=data["glonass_last"] or None,
                full_day_miss_days=data["full_day_miss_last"] or None,
                delayed_trips_gt10m=data["delayed_last"],
                source_trace_json=json.dumps(trace_payload, ensure_ascii=False),
            )
            assessment.recalculate(is_quarterly=effective_quarterly)
            session.add(assessment)
            route_assessments.append(assessment)
            assessments_created += 1

        case.recalculate_summary(route_assessments)
        session.add(case)

    session.commit()
    session.refresh(run)

    return IngestRunResult(
        run=run,
        cases_created=cases_created,
        assessments_created=assessments_created,
        unmatched_rows=unmatched_list,
    )
