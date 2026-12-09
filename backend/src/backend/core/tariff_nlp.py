import json
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Callable, Optional

from docx import Document

from .parser import MONTH_PATTERNS_RU, normalize_route_number
from .pii import mask_and_call

MIN_TARIFF_NOTICE_DAYS = 15


@dataclass
class TariffNotificationAnalysis:
    """Результат разбора уведомления об изменении тарифов и проверки пп. 'д' п. 1 ст. 12.3."""

    route_numbers: list[str] = field(default_factory=list)
    submission_date: Optional[date] = None
    effective_date: Optional[date] = None
    notice_days: Optional[int] = None
    shortfall_days: int = 0
    violation_d: bool = False
    form_compliant_hint: bool = False
    old_tariff_rub: Optional[float] = None
    new_tariff_rub: Optional[float] = None
    legal_summary: str = ""
    used_llm_fallback: bool = False
    pii_masked_count: int = 0
    raw_excerpt: str = ""


def _parse_date_string(raw: str) -> Optional[date]:
    """Парсит дату форматов 'ДД.ММ.ГГГГ', 'ГГГГ-ММ-ДД' и '18 мая 2026 года'."""
    text = raw.strip()
    m_dmy = re.fullmatch(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", text)
    if m_dmy:
        d, m, y = map(int, m_dmy.groups())
        try:
            return date(y, m, d)
        except ValueError:
            return None

    m_iso = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if m_iso:
        y, m, d = map(int, m_iso.groups())
        try:
            return date(y, m, d)
        except ValueError:
            return None

    m_ru = re.search(r"(\d{1,2})\s+([а-яё]+)\s+(20\d{2})", text.lower())
    if m_ru:
        day = int(m_ru.group(1))
        month_word = m_ru.group(2)
        year = int(m_ru.group(3))
        for pattern, month_num, _ in MONTH_PATTERNS_RU:
            if re.search(pattern, month_word):
                try:
                    return date(year, month_num, day)
                except ValueError:
                    return None
    return None


def _extract_route_numbers(text: str) -> list[str]:
    """Извлекает уникальные номера маршрутов из текста уведомления."""
    routes: list[str] = []
    # Ищем перечисления после слов 'маршрут...' или символов '№'
    for match in re.finditer(
        r"(?:маршрут[а-яё]*\s*)?№+\s*(\d{2,4}(?:\s*/\s*\d{1,2})?)",
        text,
        flags=re.IGNORECASE,
    ):
        # Исключаем номера входящих писем и приказов вроде 'Вх. № 83-1024' и 'Приказ № 83-9н'
        # (проверяем только в пределах текущей фразы/строки)
        prefix_start = max(0, match.start() - 25)
        prefix = re.split(r"[\n.;]", text[prefix_start : match.start()].lower())[-1]
        if any(bad in prefix for bad in ("приказ", "закон", "вх", "исх", "письм", "договор")):
            continue
        suffix = text[match.end() : match.end() + 4]
        if suffix.startswith("-") or suffix.startswith("н"):
            continue
        norm = normalize_route_number(match.group(1))
        if norm and norm not in routes:
            routes.append(norm)
    return routes


def _extract_dates_local(
    text: str,
) -> tuple[Optional[date], Optional[date]]:
    """Локально извлекает (дата_подачи, дата_вступления_в_силу) по юридическим маркерам."""
    date_token = r"(\d{1,2}\.\d{1,2}\.\d{4}|\d{1,2}\s+[а-яё]+\s+20\d{2})"

    submission_date: Optional[date] = None
    for pat in (
        rf"(?:вх\.?\s*№?\s*[\w\-/]+\s+от|поступил[оа]?\s+|подан[оа]?\s+|уведомлени[ея]\s+от|от)\s+{date_token}",
    ):
        m = re.search(pat, text, flags=re.IGNORECASE)
        if m:
            submission_date = _parse_date_string(m.group(1))
            if submission_date:
                break

    effective_date: Optional[date] = None
    for pat in (
        rf"(?:ввод[яи]тся\s+в\s+действие\s+с|вступа[ею]т\s+в\s+силу\s+с|применя[ею]тся\s+с|действ[а-яё]+\s+с|начина[ею]т\s+действовать\s+с|меня[ею]тся\s+с|тариф[а-яё]*\s+с)\s+{date_token}",
        rf"(?:новый|измененн\w+|установленн\w+)\s+тариф[^\n.]*?\bс\s+{date_token}",
        rf"\bс\s+{date_token}",
    ):
        m = re.search(pat, text, flags=re.IGNORECASE)
        if m:
            candidate = _parse_date_string(m.group(1))
            if candidate and candidate != submission_date:
                effective_date = candidate
                break

    return submission_date, effective_date


def _extract_tariff_prices(text: str) -> tuple[Optional[float], Optional[float]]:
    """Извлекает старый и новый тариф в рублях, если указаны в тексте (например, 'с 450 руб. до 520 руб.')."""
    m = re.search(
        r"с\s+(\d+(?:[.,]\d+)?)\s*(?:руб\.?|р\.?)\s+до\s+(\d+(?:[.,]\d+)?)\s*(?:руб\.?|р\.?)",
        text,
        flags=re.IGNORECASE,
    )
    if not m:
        return None, None
    return float(m.group(1).replace(",", ".")), float(m.group(2).replace(",", "."))


def _build_legal_summary(analysis: TariffNotificationAnalysis) -> str:
    """Формирует юридическую формулировку для Журнала и Акта ЕРКНМ."""
    routes_str = (
        ", ".join(f"№ {r}" for r in analysis.route_numbers)
        if analysis.route_numbers
        else "маршрут не указан"
    )
    if analysis.submission_date is None or analysis.effective_date is None:
        return (
            f"Недостаточно данных для автоматической проверки 15-дневного срока "
            f"({routes_str}): требуется проверка инспектором."
        )
    if analysis.violation_d:
        return (
            f'пп. "д", п. 1, ст. 12.3 Закона края от 16.03.2017 № 3-502 — '
            f"уведомление об изменении тарифа на маршруте ({routes_str}) представлено "
            f"в министерство с нарушением срока на {analysis.shortfall_days} дн. "
            f"(подано {analysis.submission_date.strftime('%d.%m.%Y')} при вступлении в силу "
            f"{analysis.effective_date.strftime('%d.%m.%Y')}, за {analysis.notice_days} кал. дн. при норме >= {MIN_TARIFF_NOTICE_DAYS} кал. дн.)."
        )
    return (
        f"Нарушений срока уведомления об изменении тарифа ({routes_str}) не выявлено: "
        f"подано за {analysis.notice_days} кал. дн. до начала применения тарифа "
        f"(норма >= {MIN_TARIFF_NOTICE_DAYS} кал. дн.)."
    )


def analyze_tariff_notification_text(
    text: str,
    *,
    submission_date_override: Optional[date] = None,
    known_names: Optional[list[str]] = None,
    llm_extractor: Optional[Callable[[str], str]] = None,
) -> TariffNotificationAnalysis:
    """Разбирает текст уведомления о тарифе (локально + опциональный LLM строго через маскирование ПДн)."""
    routes = _extract_route_numbers(text)
    sub_date, eff_date = _extract_dates_local(text)
    if submission_date_override is not None:
        sub_date = submission_date_override

    old_rub, new_rub = _extract_tariff_prices(text)
    form_hint = bool(re.search(r"83-9н|установленной\s+форм|приказ[ауе]?\s+министерства", text, flags=re.IGNORECASE))

    used_llm = False
    pii_masked_count = 0

    # Если локальный парсер не нашёл обе даты и передан LLM-экстрактор — вызываем строго с маскированием ПДн
    if (sub_date is None or eff_date is None) and llm_extractor is not None:
        llm_raw, mask_res = mask_and_call(text, llm_extractor, known_names=known_names)
        used_llm = True
        pii_masked_count = mask_res.stats.get("total", 0)
        try:
            json_match = re.search(r"\{.*\}", llm_raw, flags=re.DOTALL)
            payload = json.loads(json_match.group(0) if json_match else llm_raw)
            if sub_date is None and payload.get("submission_date"):
                sub_date = _parse_date_string(str(payload["submission_date"]))
            if eff_date is None and payload.get("effective_date"):
                eff_date = _parse_date_string(str(payload["effective_date"]))
            if not routes and isinstance(payload.get("route_numbers"), list):
                routes = [normalize_route_number(r) for r in payload["route_numbers"] if r]
        except (ValueError, TypeError, AttributeError):
            pass

    notice_days: Optional[int] = None
    shortfall_days = 0
    violation_d = False
    if sub_date is not None and eff_date is not None:
        notice_days = (eff_date - sub_date).days
        if notice_days < MIN_TARIFF_NOTICE_DAYS:
            violation_d = True
            shortfall_days = MIN_TARIFF_NOTICE_DAYS - notice_days

    analysis = TariffNotificationAnalysis(
        route_numbers=routes,
        submission_date=sub_date,
        effective_date=eff_date,
        notice_days=notice_days,
        shortfall_days=shortfall_days,
        violation_d=violation_d,
        form_compliant_hint=form_hint,
        old_tariff_rub=old_rub,
        new_tariff_rub=new_rub,
        used_llm_fallback=used_llm,
        pii_masked_count=pii_masked_count,
        raw_excerpt=text[:300].strip(),
    )
    analysis.legal_summary = _build_legal_summary(analysis)
    return analysis


def extract_text_from_document(path: Path | str) -> str:
    """Извлекает текст из файла .docx, .txt или .pdf (при наличии установленного PDF-ридера)."""
    file_path = Path(path)
    ext = file_path.suffix.lower()
    if ext == ".txt":
        return file_path.read_text(encoding="utf-8", errors="ignore")
    if ext == ".docx":
        doc = Document(file_path)
        parts = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                if row_text:
                    parts.append(row_text)
        return "\n".join(parts)
    if ext == ".pdf":
        try:
            import pypdf  # type: ignore[import-not-found]

            reader = pypdf.PdfReader(str(file_path))
            return "\n".join((page.extract_text() or "") for page in reader.pages)
        except ImportError as exc:
            raise RuntimeError(
                "Для разбора PDF установите pypdf (например, 'uv add pypdf')."
            ) from exc
    raise ValueError(f"Неподдерживаемый формат уведомления о тарифе: {ext}")


def analyze_tariff_notification_file(
    path: Path | str,
    *,
    submission_date_override: Optional[date] = None,
    known_names: Optional[list[str]] = None,
    llm_extractor: Optional[Callable[[str], str]] = None,
) -> TariffNotificationAnalysis:
    """Извлекает текст из файла уведомления (DOCX/PDF/TXT) и проверяет правило 15 календарных дней."""
    text = extract_text_from_document(path)
    return analyze_tariff_notification_text(
        text,
        submission_date_override=submission_date_override,
        known_names=known_names,
        llm_extractor=llm_extractor,
    )
