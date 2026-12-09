import re
from datetime import UTC, date, datetime
from enum import StrEnum
from typing import Optional

from sqlalchemy import UniqueConstraint
from sqlmodel import Field, Relationship, SQLModel

BORDERLINE_MIN_PCT = 9.0
BORDERLINE_MAX_PCT = 11.0
QUARTERLY_VIOLATION_THRESHOLD_PCT = 10.0
LOW_MATCH_CONFIDENCE_THRESHOLD = 0.90


def utcnow() -> datetime:
    """Возвращает текущее время в UTC."""
    return datetime.now(UTC)


def parse_day_list(raw: Optional[str]) -> list[int]:
    """Разбирает дни месяца из ячеек КТУ вида '3,16,' или '1-5, 10' в отсортированный список чисел."""
    if not raw:
        return []

    days: set[int] = set()
    for token in re.split(r"[,;\s]+", str(raw).strip()):
        if not token:
            continue
        range_match = re.fullmatch(r"(\d{1,2})\s*[-–—]\s*(\d{1,2})", token)
        if range_match:
            start, end = int(range_match.group(1)), int(range_match.group(2))
            if 1 <= start <= end <= 31:
                days.update(range(start, end + 1))
            continue
        if token.isdigit():
            day = int(token)
            if 1 <= day <= 31:
                days.add(day)
    return sorted(days)


class RunStatus(StrEnum):
    DRAFT = "draft"
    PROCESSING = "processing"
    REVIEW = "review"
    COMPLETED = "completed"
    ARCHIVED = "archived"


class CarrierType(StrEnum):
    IP = "ip"
    LEGAL_ENTITY = "legal_entity"


class HitlStatus(StrEnum):
    PENDING = "pending"
    CONFIRMED = "confirmed"
    OVERRIDDEN = "overridden"


class RiskLevel(StrEnum):
    LOW = "low"
    MEDIUM = "medium"
    HIGH = "high"
    CRITICAL = "critical"


class DocumentType(StrEnum):
    TASK_DOCX = "task_docx"
    TASK_PDF = "task_pdf"
    ACT_EXCERPT_PDF = "act_excerpt_pdf"
    WARNING_PDF = "warning_pdf"
    WARNING_DOCX = "warning_docx"
    JOURNAL_XLSX = "journal_xlsx"
    ANALYTICS_PDF = "analytics_pdf"


class InspectionRun(SQLModel, table=True):
    """Цикл наблюдения за соблюдением обязательных требований (месячный или квартальный прогон)."""

    __tablename__ = "inspection_runs"

    id: Optional[int] = Field(default=None, primary_key=True)
    period_label: str = Field(index=True)
    report_year: int = Field(index=True)
    report_month: int = Field(ge=1, le=12, index=True)
    is_quarterly: bool = Field(default=False)

    month_labels_json: str = Field(default="[]")
    ktu_letters_json: str = Field(default="[]")
    source_files_json: str = Field(default="{}")

    inspector_name: str = Field(default="Романчук Денис Петрович")
    inspector_title: str = Field(
        default="главный специалист отдела контрольно-надзорной и разрешительной работы министерства транспорта Красноярского края"
    )
    approver_name: str = Field(default="Черных Артем Владимирович")
    approver_title: str = Field(default="Первый заместитель министра")
    inspection_place: str = Field(
        default="Красноярский край, город Красноярск, улица Сурикова, дом 47"
    )

    status: RunStatus = Field(default=RunStatus.DRAFT, index=True)
    created_at: datetime = Field(default_factory=utcnow)
    updated_at: datetime = Field(default_factory=utcnow)

    carrier_cases: list["CarrierCase"] = Relationship(
        back_populates="run",
        cascade_delete=True,
    )
    documents: list["GeneratedDocument"] = Relationship(
        back_populates="run",
        cascade_delete=True,
    )


class Carrier(SQLModel, table=True):
    """Справочник контролируемых лиц (ИП и юрлица), уникальный ключ — ИНН."""

    __tablename__ = "carriers"

    id: Optional[int] = Field(default=None, primary_key=True)
    inn: str = Field(unique=True, index=True)
    ogrn: Optional[str] = Field(default=None, index=True)
    name: str = Field(index=True)
    full_name: Optional[str] = Field(default=None)
    director: Optional[str] = Field(default=None)
    address: Optional[str] = Field(default=None)
    email: Optional[str] = Field(default=None)
    phone: Optional[str] = Field(default=None)
    carrier_type: CarrierType = Field(default=CarrierType.LEGAL_ENTITY)
    aliases_json: str = Field(default="[]")

    created_at: datetime = Field(default_factory=utcnow)
    updated_at: datetime = Field(default_factory=utcnow)

    routes: list["Route"] = Relationship(back_populates="carrier")
    cases: list["CarrierCase"] = Relationship(back_populates="carrier")


class Route(SQLModel, table=True):
    """Межмуниципальный маршрут из регионального реестра (reestr_mezhmun_marshrut_24.xlsx)."""

    __tablename__ = "routes"

    id: Optional[int] = Field(default=None, primary_key=True)
    carrier_id: Optional[int] = Field(
        default=None,
        foreign_key="carriers.id",
        index=True,
        ondelete="SET NULL",
    )
    registry_number: Optional[str] = Field(default=None)
    route_number_raw: str
    route_number_norm: str = Field(index=True)
    route_name: str
    tariff_type: str
    is_unregulated: bool = Field(default=True, index=True)

    permit_valid_text: Optional[str] = Field(default=None)
    permit_valid_until: Optional[date] = Field(default=None)
    is_suspended: bool = Field(default=False)
    suspension_info: Optional[str] = Field(default=None)
    stops_raw: Optional[str] = Field(default=None)
    roads_raw: Optional[str] = Field(default=None)
    length_km: Optional[float] = Field(default=None)
    stops_hash: Optional[str] = Field(default=None, index=True)
    geometry_json: Optional[str] = Field(default=None)
    waypoints_json: Optional[str] = Field(default=None)
    routed_distance_km: Optional[float] = Field(default=None)
    source_row: Optional[int] = Field(default=None)

    carrier: Optional[Carrier] = Relationship(back_populates="routes")
    assessments: list["RouteAssessment"] = Relationship(back_populates="route")


class CarrierCase(SQLModel, table=True):
    """Дело наблюдения по одному перевозчику в прогоне (1 ИНН = 1 Задание / 1 Акт / 1 Предостережение / 1 строка Журнала)."""

    __tablename__ = "carrier_cases"
    __table_args__ = (
        UniqueConstraint("run_id", "carrier_id", name="uq_carrier_case_run_carrier"),
    )

    id: Optional[int] = Field(default=None, primary_key=True)
    run_id: int = Field(
        foreign_key="inspection_runs.id",
        index=True,
        ondelete="CASCADE",
    )
    carrier_id: int = Field(
        foreign_key="carriers.id",
        index=True,
        ondelete="RESTRICT",
    )

    journal_seq: Optional[int] = Field(default=None)
    task_number: Optional[str] = Field(default=None, index=True)
    approval_date: Optional[date] = Field(default=None)
    inspection_date: Optional[date] = Field(default=None)

    act_date: Optional[date] = Field(default=None)
    act_number: Optional[str] = Field(default=None)
    warning_date: Optional[date] = Field(default=None)
    warning_number: Optional[str] = Field(default=None)

    match_confidence: float = Field(default=1.0)
    needs_attention: bool = Field(default=False, index=True)

    has_violations: bool = Field(default=False, index=True)
    violation_b_count: int = Field(default=0)
    violation_v_count: int = Field(default=0)
    violation_d_count: int = Field(default=0)

    hitl_status: HitlStatus = Field(default=HitlStatus.PENDING, index=True)
    hitl_note: Optional[str] = Field(default=None)
    hitl_updated_at: Optional[datetime] = Field(default=None)

    tariff_violation_json: Optional[str] = Field(default=None)
    risk_score: Optional[float] = Field(default=None)
    risk_level: Optional[RiskLevel] = Field(default=None)
    ai_summary: Optional[str] = Field(default=None)

    run: InspectionRun = Relationship(back_populates="carrier_cases")
    carrier: Carrier = Relationship(back_populates="cases")
    route_assessments: list["RouteAssessment"] = Relationship(
        back_populates="carrier_case",
        cascade_delete=True,
    )
    documents: list["GeneratedDocument"] = Relationship(
        back_populates="carrier_case",
        cascade_delete=True,
    )

    def recalculate_summary(self, assessments: list["RouteAssessment"]) -> None:
        """Детерминированно пересчитывает счётчики нарушений и флаги внимания по делу."""
        self.violation_b_count = sum(1 for a in assessments if a.violation_b)
        self.violation_v_count = sum(1 for a in assessments if a.violation_v)
        self.violation_d_count = sum(1 for a in assessments if a.violation_d)
        self.has_violations = (
            self.violation_b_count > 0
            or self.violation_v_count > 0
            or self.violation_d_count > 0
        )

        if assessments:
            self.match_confidence = min(a.match_confidence for a in assessments)
        else:
            self.match_confidence = 1.0

        has_borderline = any(a.is_borderline for a in assessments)
        has_unmatched = any(a.match_method == "unmatched" for a in assessments)
        self.needs_attention = (
            has_borderline
            or has_unmatched
            or self.match_confidence < LOW_MATCH_CONFIDENCE_THRESHOLD
        )


class RouteAssessment(SQLModel, table=True):
    """Оценка соблюдения требований по конкретному маршруту в рамках дела и трассировка до строк Excel."""

    __tablename__ = "route_assessments"

    id: Optional[int] = Field(default=None, primary_key=True)
    carrier_case_id: int = Field(
        foreign_key="carrier_cases.id",
        index=True,
        ondelete="CASCADE",
    )
    route_id: Optional[int] = Field(
        default=None,
        foreign_key="routes.id",
        index=True,
        ondelete="SET NULL",
    )

    route_number_snapshot: str = Field(index=True)
    route_name_snapshot: Optional[str] = Field(default=None)
    ktu_carrier_raw: Optional[str] = Field(default=None)
    match_confidence: float = Field(default=1.0)
    match_method: str = Field(default="exact_route")

    planned_m1: int = Field(default=0, ge=0)
    planned_m2: int = Field(default=0, ge=0)
    planned_m3: int = Field(default=0, ge=0)
    unfulfilled_m1: int = Field(default=0, ge=0)
    unfulfilled_m2: int = Field(default=0, ge=0)
    unfulfilled_m3: int = Field(default=0, ge=0)

    excused_trips_hitl: int = Field(default=0, ge=0)
    excused_reason: Optional[str] = Field(default=None)

    planned_total: int = Field(default=0, ge=0)
    unfulfilled_effective: int = Field(default=0, ge=0)
    q_fail_pct: Optional[float] = Field(default=None)
    is_borderline: bool = Field(default=False)
    violation_b: bool = Field(default=False)

    glonass_missing_days: Optional[str] = Field(default=None)
    glonass_missing_days_count: int = Field(default=0, ge=0)
    violation_v: bool = Field(default=False)

    violation_d: bool = Field(default=False)
    tariff_violation_text: Optional[str] = Field(default=None)

    full_day_miss_days: Optional[str] = Field(default=None)
    delayed_trips_gt10m: int = Field(default=0, ge=0)
    source_trace_json: str = Field(default="{}")

    carrier_case: CarrierCase = Relationship(back_populates="route_assessments")
    route: Optional[Route] = Relationship(back_populates="assessments")

    def recalculate(self, *, is_quarterly: bool) -> None:
        """Детерминированно рассчитывает нарушения ст. 12.3 (пп. 'б' и 'в') с учётом правок HITL."""
        self.planned_total = self.planned_m1 + self.planned_m2 + self.planned_m3
        raw_unfulfilled = self.unfulfilled_m1 + self.unfulfilled_m2 + self.unfulfilled_m3
        self.unfulfilled_effective = max(0, raw_unfulfilled - self.excused_trips_hitl)

        if is_quarterly and self.planned_total > 0:
            pct = round((self.unfulfilled_effective / self.planned_total) * 100.0, 1)
            self.q_fail_pct = pct
            self.violation_b = pct > QUARTERLY_VIOLATION_THRESHOLD_PCT
            self.is_borderline = BORDERLINE_MIN_PCT <= pct <= BORDERLINE_MAX_PCT
        else:
            self.q_fail_pct = None
            self.violation_b = False
            self.is_borderline = False

        missing_days = parse_day_list(self.glonass_missing_days)
        self.glonass_missing_days_count = len(missing_days)
        self.violation_v = self.glonass_missing_days_count > 0


class GeneratedDocument(SQLModel, table=True):
    """Сгенерированный артефакт (PDF/DOCX/XLSX), привязанный к прогону и опционально к конкретному делу."""

    __tablename__ = "generated_documents"

    id: Optional[int] = Field(default=None, primary_key=True)
    run_id: int = Field(
        foreign_key="inspection_runs.id",
        index=True,
        ondelete="CASCADE",
    )
    carrier_case_id: Optional[int] = Field(
        default=None,
        foreign_key="carrier_cases.id",
        index=True,
        ondelete="CASCADE",
    )
    doc_type: DocumentType = Field(index=True)
    file_name: str
    file_path: str
    version: int = Field(default=1, ge=1)
    created_at: datetime = Field(default_factory=utcnow)

    run: InspectionRun = Relationship(back_populates="documents")
    carrier_case: Optional[CarrierCase] = Relationship(back_populates="documents")


class RegistrySyncLog(SQLModel, table=True):
    """Служебный журнал обновлений Реестра маршрутов (хэш файла, статистика и diff изменений)."""

    __tablename__ = "registry_sync_logs"

    id: Optional[int] = Field(default=None, primary_key=True)
    source_name: str
    file_hash: str = Field(index=True)
    status: str = Field(default="updated", index=True)

    routes_total: int = Field(default=0)
    routes_added: int = Field(default=0)
    routes_updated: int = Field(default=0)
    routes_owner_changed: int = Field(default=0)
    routes_unassigned: int = Field(default=0)
    carriers_added: int = Field(default=0)
    carriers_updated: int = Field(default=0)

    diff_json: str = Field(default="{}")
    synced_at: datetime = Field(default_factory=utcnow, index=True)

