import asyncio
import json
import logging
import os
import shutil
import uuid
from contextlib import asynccontextmanager, suppress
from datetime import date
from pathlib import Path
from typing import Any
from urllib.parse import quote

from fastapi import Depends, FastAPI, File, Form, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from sqlalchemy import Engine
from sqlmodel import Session, delete, select

from .core.analytics import analyze_daily_krai_sheet, compare_runs, compute_run_analytics
from .core.geo import build_map_payload, rebuild_all_route_geometries
from .core.documents import (
    build_erknm_excerpt_text,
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
from .core.parser import (
    ingest_inspection_run,
    normalize_route_number,
    parse_control_plan_docx,
    parse_journal_xlsx,
)
from .core.registry import (
    bootstrap_registry_if_empty,
    get_registry_snapshot,
    resolve_default_registry_path,
    sync_registry_from_file,
    sync_registry_from_official_url,
)
from .core.tariff_nlp import (
    analyze_tariff_notification_file,
    analyze_tariff_notification_text,
)
from .db import create_db_and_tables
from .db import engine as default_engine
from .models import (
    Carrier,
    CarrierCase,
    GeneratedDocument,
    HitlStatus,
    InspectionRun,
    RegistrySyncLog,
    RiskLevel,
    Route,
    RouteAssessment,
    parse_day_list,
    utcnow,
)

logger = logging.getLogger(__name__)

DEMO_KTU_LETTERS = [
    {"month": "Апрель 2026", "date": "14.05.2026", "number": "83-83/1-302"},
    {"month": "Май 2026", "date": "16.06.2026", "number": "83-83/1-388"},
    {"month": "Июнь 2026", "date": "14.07.2026", "number": "83-83/1-464"},
]


class CarrierUpdatePayload(BaseModel):
    """Запрос на уточнение реквизитов перевозчика в Реестре."""

    name: str | None = None
    full_name: str | None = None
    director: str | None = None
    address: str | None = None
    email: str | None = None
    phone: str | None = None
    aliases: list[str] | None = None


class RouteHitlUpdate(BaseModel):
    """Правка инспектора по конкретному маршруту дела (уважительные рейсы или пп. 'д')."""

    assessment_id: int
    excused_trips_hitl: int | None = Field(default=None, ge=0)
    excused_reason: str | None = None
    violation_d: bool | None = None
    tariff_violation_text: str | None = None
    glonass_missing_days: str | None = None
    confirm_match: bool | None = None


class CaseHitlUpdatePayload(BaseModel):
    """Запрос на сохранение HITL-решения инспектора по делу перевозчика."""

    hitl_status: HitlStatus | None = None
    hitl_note: str | None = None
    task_number: str | None = None
    approval_date: date | None = None
    inspection_date: date | None = None
    act_date: date | None = None
    act_number: str | None = None
    warning_date: date | None = None
    warning_number: str | None = None
    route_updates: list[RouteHitlUpdate] = Field(default_factory=list)


class ScheduleRunPayload(BaseModel):
    """Запрос на автораспределение рабочих дат (Пн–Пт) и номеров заданий по прогону."""

    approval_date: date
    start_date: date
    end_date: date
    case_ids: list[int] | None = None
    start_seq: int | None = Field(default=None, ge=1)


def _content_disposition(disposition: str, filename: str) -> str:
    """Формирует корректный RFC 5987 заголовок Content-Disposition с поддержкой кириллицы."""
    encoded = quote(filename)
    return f"{disposition}; filename*=UTF-8''{encoded}"


def _safe_filename(original: str | None, fallback: str) -> str:
    """Очищает имя загружаемого файла от путей и опасных символов."""
    raw = Path(original or fallback).name
    return raw or fallback


def _save_upload_file(upload: UploadFile, dest_dir: Path, fallback_name: str) -> Path:
    """Сохраняет UploadFile на диск в заданную директорию."""
    dest_dir.mkdir(parents=True, exist_ok=True)
    target = dest_dir / _safe_filename(upload.filename, fallback_name)
    with target.open("wb") as out:
        shutil.copyfileobj(upload.file, out)
    return target


def _serialize_carrier(carrier: Carrier) -> dict[str, Any]:
    return {
        "id": carrier.id,
        "inn": carrier.inn,
        "ogrn": carrier.ogrn,
        "name": carrier.name,
        "full_name": carrier.full_name,
        "director": carrier.director,
        "address": carrier.address,
        "email": carrier.email,
        "phone": carrier.phone,
        "carrier_type": carrier.carrier_type.value,
        "aliases": json.loads(carrier.aliases_json or "[]"),
    }


def _serialize_assessment(a: RouteAssessment) -> dict[str, Any]:
    return {
        "id": a.id,
        "route_id": a.route_id,
        "route_number": a.route_number_snapshot,
        "route_name": a.route_name_snapshot,
        "ktu_carrier_raw": a.ktu_carrier_raw,
        "match_confidence": a.match_confidence,
        "match_method": a.match_method,
        "planned_m1": a.planned_m1,
        "planned_m2": a.planned_m2,
        "planned_m3": a.planned_m3,
        "unfulfilled_m1": a.unfulfilled_m1,
        "unfulfilled_m2": a.unfulfilled_m2,
        "unfulfilled_m3": a.unfulfilled_m3,
        "excused_trips_hitl": a.excused_trips_hitl,
        "excused_reason": a.excused_reason,
        "planned_total": a.planned_total,
        "unfulfilled_effective": a.unfulfilled_effective,
        "q_fail_pct": a.q_fail_pct,
        "is_borderline": a.is_borderline,
        "violation_b": a.violation_b,
        "glonass_missing_days": a.glonass_missing_days,
        "glonass_missing_days_list": parse_day_list(a.glonass_missing_days),
        "glonass_missing_days_count": a.glonass_missing_days_count,
        "violation_v": a.violation_v,
        "violation_d": a.violation_d,
        "tariff_violation_text": a.tariff_violation_text,
        "full_day_miss_days": a.full_day_miss_days,
        "delayed_trips_gt10m": a.delayed_trips_gt10m,
        "source_trace": json.loads(a.source_trace_json or "{}"),
    }


def _serialize_case_card(
    session: Session,
    case: CarrierCase,
    *,
    include_routes: bool = True,
) -> dict[str, Any]:
    run = session.get(InspectionRun, case.run_id)
    carrier = session.get(Carrier, case.carrier_id)
    assert run is not None and carrier is not None

    assessments = session.exec(
        select(RouteAssessment)
        .where(RouteAssessment.carrier_case_id == case.id)
        .order_by(RouteAssessment.route_number_snapshot)
    ).all()

    payload: dict[str, Any] = {
        "id": case.id,
        "run_id": case.run_id,
        "journal_seq": case.journal_seq,
        "task_number": case.task_number,
        "approval_date": case.approval_date.isoformat() if case.approval_date else None,
        "inspection_date": case.inspection_date.isoformat()
        if case.inspection_date
        else None,
        "act_date": case.act_date.isoformat() if case.act_date else None,
        "act_number": case.act_number,
        "warning_date": case.warning_date.isoformat() if case.warning_date else None,
        "warning_number": case.warning_number,
        "match_confidence": case.match_confidence,
        "needs_attention": case.needs_attention,
        "has_violations": case.has_violations,
        "violation_b_count": case.violation_b_count,
        "violation_v_count": case.violation_v_count,
        "violation_d_count": case.violation_d_count,
        "hitl_status": case.hitl_status.value,
        "hitl_note": case.hitl_note,
        "hitl_updated_at": case.hitl_updated_at.isoformat()
        if case.hitl_updated_at
        else None,
        "tariff_violation": json.loads(case.tariff_violation_json)
        if case.tariff_violation_json
        else None,
        "risk_score": case.risk_score,
        "risk_level": case.risk_level.value if case.risk_level else None,
        "ai_summary": case.ai_summary,
        "routes_count": len(assessments),
        "borderline_routes": [
            a.route_number_snapshot for a in assessments if a.is_borderline
        ],
        "carrier": _serialize_carrier(carrier),
    }
    if include_routes:
        payload["month_labels"] = json.loads(run.month_labels_json or "[]")
        payload["is_quarterly"] = run.is_quarterly
        payload["period_label"] = run.period_label
        payload["routes"] = [_serialize_assessment(a) for a in assessments]
        payload["erknm_excerpt_text"] = build_erknm_excerpt_text(run, case, assessments)
        payload["warning_text"] = (
            build_warning_text(session, case.id) if case.id is not None else ""
        )
    return payload


def _serialize_run(session: Session, run: InspectionRun) -> dict[str, Any]:
    cases = session.exec(select(CarrierCase).where(CarrierCase.run_id == run.id)).all()
    source_files = json.loads(run.source_files_json or "{}")
    plan_meta = source_files.get("plan") if isinstance(source_files.get("plan"), dict) else None
    plan_case_ids = (
        plan_meta.get("matched_case_ids", [])
        if plan_meta and isinstance(plan_meta.get("matched_case_ids"), list)
        else []
    )
    return {
        "id": run.id,
        "period_label": run.period_label,
        "report_year": run.report_year,
        "report_month": run.report_month,
        "is_quarterly": run.is_quarterly,
        "month_labels": json.loads(run.month_labels_json or "[]"),
        "ktu_letters": json.loads(run.ktu_letters_json or "[]"),
        "status": run.status.value,
        "created_at": run.created_at.isoformat(),
        "cases_total": len(cases),
        "cases_with_violations": sum(1 for c in cases if c.has_violations),
        "cases_needing_attention": sum(1 for c in cases if c.needs_attention),
        "unmatched_count": len(source_files.get("unmatched_rows", [])),
        "unmatched_rows": source_files.get("unmatched_rows", []),
        "plan_case_ids": plan_case_ids,
        "plan": plan_meta,
    }


def _find_demo_docs_dir() -> Path:
    """Находит папку с эталонными файлами кейса для 1-клик демо Q2/Q3 2026 (локально и в Docker)."""
    parents = Path(__file__).resolve().parents
    for idx in (3, 2):
        if idx < len(parents):
            candidate = parents[idx] / "docs" / "Министерство транспорта кейс2"
            if candidate.is_dir():
                return candidate
    return parents[min(3, len(parents) - 1)] / "docs" / "Министерство транспорта кейс2"


def create_app(
    *,
    db_engine: Engine | None = None,
    files_dir: Path | None = None,
    default_registry_path: Path | None = None,
    auto_load_registry: bool | None = None,
    registry_sync_interval_seconds: int | None = None,
) -> FastAPI:
    """Фабрика FastAPI-приложения с поддержкой DI для тестов и фонового обновления Реестра."""
    target_engine = db_engine or default_engine
    repo_root = Path(__file__).resolve().parents[3]
    target_files_dir = files_dir or Path(
        os.getenv("FILES_DIR", str(repo_root / "storage" / "files"))
    )
    target_files_dir.mkdir(parents=True, exist_ok=True)

    should_autoload = (
        auto_load_registry
        if auto_load_registry is not None
        else os.getenv("AUTO_LOAD_REGISTRY", "1") != "0"
    )
    sync_interval = (
        registry_sync_interval_seconds
        if registry_sync_interval_seconds is not None
        else int(os.getenv("REGISTRY_SYNC_INTERVAL_SECONDS", "0"))
    )

    def _get_session():
        with Session(target_engine) as session:
            yield session

    def _resolve_registry_source() -> Path | None:
        if default_registry_path is not None and default_registry_path.is_file():
            return default_registry_path
        # Сначала проверяем последнюю загруженную через API копию в storage/files/registry/
        latest_uploaded = target_files_dir / "registry" / "latest_registry.xlsx"
        if latest_uploaded.is_file():
            return latest_uploaded
        return resolve_default_registry_path()

    auto_sync_online = os.getenv("REGISTRY_AUTO_SYNC_ONLINE", "0") == "1"

    def _run_background_registry_sync() -> None:
        with Session(target_engine) as session:
            if auto_sync_online:
                try:
                    res, url = sync_registry_from_official_url(
                        session,
                        target_files_dir / "registry",
                        force=False,
                    )
                    if res.status == "updated":
                        logger.info(
                            "Онлайн-синхронизация с %s обновила Реестр: +%d маршр., смена владельца: %d",
                            url,
                            res.routes_added,
                            res.routes_owner_changed,
                        )
                    return
                except Exception as exc:
                    logger.warning("Не удалось скачать Реестр с сайта Минтранса: %s", exc)
            source = _resolve_registry_source()
            if source is None:
                return
            res = sync_registry_from_file(session, source, force=False)
            if res.status == "updated":
                logger.info(
                    "Фоновая синхронизация обновила Реестр: +%d маршр., смена владельца: %d",
                    res.routes_added,
                    res.routes_owner_changed,
                )

    async def _periodic_registry_sync_loop(interval_sec: int) -> None:
        """Фоновая периодическая проверка обновления файла Реестра (с сайта Минтранса или локально) по SHA-256."""
        while True:
            await asyncio.sleep(interval_sec)
            try:
                await asyncio.to_thread(_run_background_registry_sync)
            except Exception:
                logger.exception("Ошибка фоновой синхронизации Реестра")

    @asynccontextmanager
    async def lifespan(_app: FastAPI):
        create_db_and_tables(target_engine)
        if should_autoload:
            source = _resolve_registry_source()
            if source is not None:
                with Session(target_engine) as session:
                    bootstrap_registry_if_empty(session, source)
                    # Если БД была создана до добавления stops_raw / дорожной геометрии – разово дозаполним
                    missing_geo = session.exec(
                        select(Route.id).where(
                            Route.is_unregulated == True,  # noqa: E712
                            Route.geometry_json.is_(None),
                        )
                    ).first()
                    if missing_geo is not None:
                        sync_registry_from_file(session, source, force=True)

        bg_task: asyncio.Task[None] | None = None
        if sync_interval > 0:
            bg_task = asyncio.create_task(_periodic_registry_sync_loop(sync_interval))
        try:
            yield
        finally:
            if bg_task is not None:
                bg_task.cancel()
                with suppress(asyncio.CancelledError):
                    await bg_task

    app = FastAPI(
        title="АРМ инспектора КНД Минтранса",
        version="0.1.0",
        lifespan=lifespan,
    )

    app.add_middleware(
        CORSMiddleware,
        allow_origins=["*"],
        allow_credentials=True,
        allow_methods=["*"],
        allow_headers=["*"],
    )

    # --- Healthcheck ---

    @app.get("/health")
    @app.get("/api/health")
    def health() -> dict[str, str]:
        return {"status": "ok"}

    # --- Реестр маршрутов и перевозчиков ---

    def _saved_journal_path() -> Path:
        return target_files_dir / "journal" / "latest_journal.xlsx"

    def _saved_journal_meta_path() -> Path:
        return target_files_dir / "journal" / "meta.json"

    def _get_saved_journal_info() -> dict[str, Any]:
        jpath = _saved_journal_path()
        if not jpath.is_file():
            return {
                "exists": False,
                "filename": None,
                "entries_count": 0,
                "last_seq": 0,
                "next_task_number": "001НР",
            }
        filename = jpath.name
        mpath = _saved_journal_meta_path()
        if mpath.is_file():
            try:
                meta = json.loads(mpath.read_text(encoding="utf-8"))
                filename = meta.get("filename") or filename
            except Exception:
                pass
        try:
            parsed = parse_journal_xlsx(jpath)
            return {
                "exists": True,
                "filename": filename,
                "entries_count": len(parsed.entries),
                "last_seq": parsed.last_seq,
                "next_task_number": parsed.next_task_number,
            }
        except Exception:
            return {
                "exists": True,
                "filename": filename,
                "entries_count": 0,
                "last_seq": 0,
                "next_task_number": "001НР",
            }

    def _persist_saved_journal(source_path: Path, original_filename: str | None) -> None:
        jdir = target_files_dir / "journal"
        jdir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source_path, _saved_journal_path())
        _saved_journal_meta_path().write_text(
            json.dumps(
                {"filename": original_filename or source_path.name},
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

    @app.get("/api/registry")
    def get_registry(session: Session = Depends(_get_session)) -> dict[str, Any]:
        snap = get_registry_snapshot(session)
        snap["saved_journal"] = _get_saved_journal_info()
        return snap

    @app.get("/api/registry/map")
    def get_registry_map(session: Session = Depends(_get_session)) -> dict[str, Any]:
        """Возвращает геометрию и актуальных перевозчиков всех маршрутов НР для интерактивной карты."""
        return build_map_payload(session, run_id=None)

    @app.post("/api/registry/rebuild-geometry")
    def rebuild_registry_geometry(
        force: bool = Query(default=False),
        session: Session = Depends(_get_session),
    ) -> dict[str, int]:
        """Строит и верифицирует реальную дорожную геометрию (Nominatim + FOSSGIS OSRM) для маршрутов НР."""
        return rebuild_all_route_geometries(session, allow_network=True, force=force)

    @app.post("/api/registry/upload")
    def upload_registry(
        file: UploadFile = File(...),
        force: bool = Form(default=False),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        reg_dir = target_files_dir / "registry"
        saved_path = _save_upload_file(file, reg_dir, "reestr.xlsx")
        latest_copy = reg_dir / "latest_registry.xlsx"
        shutil.copy2(saved_path, latest_copy)

        try:
            res = sync_registry_from_file(
                session,
                saved_path,
                force=force,
                source_name=file.filename or saved_path.name,
            )
        except Exception as exc:
            raise HTTPException(
                status_code=400, detail=f"Ошибка разбора файла Реестра: {exc}"
            ) from exc

        return {
            "log_id": res.log_id,
            "source_name": res.source_name,
            "file_hash": res.file_hash,
            "status": res.status,
            "routes_total": res.routes_total,
            "routes_added": res.routes_added,
            "routes_updated": res.routes_updated,
            "routes_owner_changed": res.routes_owner_changed,
            "routes_unassigned": res.routes_unassigned,
            "carriers_added": res.carriers_added,
            "carriers_updated": res.carriers_updated,
            "diff": res.diff,
        }

    @app.post("/api/registry/sync")
    def sync_registry_now(
        force: bool = Query(default=False),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        source = _resolve_registry_source()
        if source is None:
            raise HTTPException(
                status_code=404,
                detail="Файл Реестра не найден. Загрузите его через POST /api/registry/upload или задайте REGISTRY_FILE_PATH.",
            )
        res = sync_registry_from_file(session, source, force=force)
        return {
            "log_id": res.log_id,
            "source_name": res.source_name,
            "file_hash": res.file_hash,
            "status": res.status,
            "routes_total": res.routes_total,
            "routes_added": res.routes_added,
            "routes_updated": res.routes_updated,
            "routes_owner_changed": res.routes_owner_changed,
            "routes_unassigned": res.routes_unassigned,
            "carriers_added": res.carriers_added,
            "carriers_updated": res.carriers_updated,
            "diff": res.diff,
        }

    @app.post("/api/registry/sync-online")
    def sync_registry_online(
        force: bool = Query(default=False),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        """Скачивает актуальный Реестр с официального сайта Минтранса (mintrans.krskstate.ru) и синхронизирует БД."""
        try:
            res, resolved_url = sync_registry_from_official_url(
                session,
                target_files_dir / "registry",
                force=force,
            )
        except Exception as exc:
            raise HTTPException(
                status_code=502,
                detail=f"Не удалось скачать или разобрать Реестр с сайта Минтранса: {exc}",
            ) from exc

        return {
            "log_id": res.log_id,
            "source_name": res.source_name,
            "source_url": resolved_url,
            "file_hash": res.file_hash,
            "status": res.status,
            "routes_total": res.routes_total,
            "routes_added": res.routes_added,
            "routes_updated": res.routes_updated,
            "routes_owner_changed": res.routes_owner_changed,
            "routes_unassigned": res.routes_unassigned,
            "carriers_added": res.carriers_added,
            "carriers_updated": res.carriers_updated,
            "diff": res.diff,
        }

    @app.post("/api/admin/reset")
    def reset_all_data(
        include_registry: bool = Query(default=False),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        """Удаляет проверки и загруженные файлы (или всю базу целиком при include_registry=true) для чистого старта."""
        runs_count = len(session.exec(select(InspectionRun.id)).all())
        cases_count = len(session.exec(select(CarrierCase.id)).all())
        routes_count = 0
        carriers_count = 0

        # Удаляем в порядке внешних ключей (carrier_cases ссылается на carriers с ON DELETE RESTRICT)
        session.exec(delete(GeneratedDocument))
        session.exec(delete(RouteAssessment))
        session.exec(delete(CarrierCase))
        session.exec(delete(InspectionRun))

        runs_dir = target_files_dir / "runs"
        if runs_dir.is_dir():
            shutil.rmtree(runs_dir, ignore_errors=True)
            runs_dir.mkdir(parents=True, exist_ok=True)

        if include_registry:
            routes_count = len(session.exec(select(Route.id)).all())
            carriers_count = len(session.exec(select(Carrier.id)).all())
            session.exec(delete(Route))
            session.exec(delete(Carrier))
            session.exec(delete(RegistrySyncLog))

            reg_dir = target_files_dir / "registry"
            if reg_dir.is_dir():
                shutil.rmtree(reg_dir, ignore_errors=True)
                reg_dir.mkdir(parents=True, exist_ok=True)

            j_dir = target_files_dir / "journal"
            if j_dir.is_dir():
                shutil.rmtree(j_dir, ignore_errors=True)
                j_dir.mkdir(parents=True, exist_ok=True)

        session.commit()
        return {
            "status": "ok",
            "include_registry": include_registry,
            "deleted_runs": runs_count,
            "deleted_cases": cases_count,
            "deleted_routes": routes_count,
            "deleted_carriers": carriers_count,
        }

    @app.patch("/api/carriers/{carrier_id}")
    def update_carrier(
        carrier_id: int,
        payload: CarrierUpdatePayload,
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        carrier = session.get(Carrier, carrier_id)
        if carrier is None:
            raise HTTPException(status_code=404, detail="Перевозчик не найден.")

        data = payload.model_dump(exclude_unset=True)
        if "aliases" in data and data["aliases"] is not None:
            carrier.aliases_json = json.dumps(data.pop("aliases"), ensure_ascii=False)
        for field_name, val in data.items():
            setattr(carrier, field_name, val)
        carrier.updated_at = utcnow()
        session.add(carrier)
        session.commit()
        session.refresh(carrier)
        return _serialize_carrier(carrier)

    # --- Прогоны наблюдения ---

    @app.get("/api/runs")
    def list_runs(session: Session = Depends(_get_session)) -> dict[str, Any]:
        runs = session.exec(
            select(InspectionRun).order_by(InspectionRun.id.desc())
        ).all()
        return {"items": [_serialize_run(session, r) for r in runs]}

    @app.post("/api/runs/upload")
    def upload_run(
        ktu_files: list[UploadFile] = File(...),
        registry_file: UploadFile | None = File(default=None),
        journal_file: UploadFile | None = File(default=None),
        use_saved_journal: bool = Form(default=True),
        period_label: str | None = Form(default=None),
        ktu_letters_json: str | None = Form(default=None),
        is_quarterly: bool | None = Form(default=None),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        if not ktu_files or len(ktu_files) > 3:
            raise HTTPException(
                status_code=400, detail="Загрузите от 1 до 3 файлов КТУ (.xlsm)."
            )

        run_dir = target_files_dir / "runs" / uuid.uuid4().hex[:12]
        saved_ktu = [
            _save_upload_file(f, run_dir, f"ktu_{idx + 1}.xlsm")
            for idx, f in enumerate(ktu_files)
        ]

        saved_registry: Path | None = None
        if registry_file is not None and registry_file.filename:
            saved_registry = _save_upload_file(registry_file, run_dir, "reestr.xlsx")
            # Одновременно фиксируем обновление в журнале синхронизации Реестра
            sync_registry_from_file(
                session,
                saved_registry,
                force=False,
                source_name=registry_file.filename,
            )

        saved_journal: Path | None = None
        if journal_file is not None and journal_file.filename:
            saved_journal = _save_upload_file(journal_file, run_dir, "journal.xlsx")
            # Сохраняем Журнал в системе, чтобы при следующих проверках его можно было не загружать заново
            _persist_saved_journal(saved_journal, journal_file.filename)
        elif use_saved_journal and _saved_journal_path().is_file():
            saved_journal = run_dir / "saved_journal.xlsx"
            shutil.copy2(_saved_journal_path(), saved_journal)

        ktu_letters: list[dict[str, str]] | None = None
        if ktu_letters_json:
            try:
                ktu_letters = json.loads(ktu_letters_json)
            except ValueError as exc:
                raise HTTPException(
                    status_code=400, detail="Некорректный JSON в ktu_letters_json."
                ) from exc

        try:
            ingest = ingest_inspection_run(
                session=session,
                registry_path=saved_registry,
                ktu_paths=saved_ktu,
                journal_path=saved_journal,
                ktu_letters=ktu_letters,
                period_label=period_label,
                is_quarterly=is_quarterly,
            )
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        analytics = compute_run_analytics(session, ingest.run.id, persist=True)
        return {
            "run": _serialize_run(session, ingest.run),
            "cases_created": ingest.cases_created,
            "assessments_created": ingest.assessments_created,
            "unmatched_rows": ingest.unmatched_rows,
            "analytics_summary": {
                "kpis": analytics["kpis"],
                "risk_distribution": analytics["risk_distribution"],
                "executive_summary": analytics["executive_summary"],
            },
        }

    @app.post("/api/runs/demo-q2")
    def create_demo_q2_run(session: Session = Depends(_get_session)) -> dict[str, Any]:
        """Создаёт демонстрационный квартальный прогон Q2 2026 по реальным файлам кейса в один клик."""
        docs_dir = _find_demo_docs_dir()
        reg_path = docs_dir / "reestr_mezhmun_marshrut_24.xlsx"
        ktu_dir = docs_dir / "Сведения о перевозчиках" / "месячные"
        if not ktu_dir.is_dir():
            ktu_dir = docs_dir / "Сведения о перевозчиках"
        ktu_paths = [
            ktu_dir / "за месяц (Апрель).xlsm",
            ktu_dir / "за месяц (Май).xlsm",
            ktu_dir / "за месяц (Июнь).xlsm",
        ]
        journal_path = docs_dir / "К кейсу 2 — Журнал заданий.xlsx"

        if not reg_path.is_file() or not all(p.is_file() for p in ktu_paths):
            raise HTTPException(
                status_code=404,
                detail="Демо-файлы кейса не найдены в docs/Министерство транспорта кейс2/.",
            )

        sync_registry_from_file(session, reg_path, force=False)
        ingest = ingest_inspection_run(
            session=session,
            registry_path=None,
            ktu_paths=ktu_paths,
            journal_path=journal_path if journal_path.is_file() else None,
            ktu_letters=DEMO_KTU_LETTERS,
            period_label="Q2 2026 (Апрель–Июнь)",
            is_quarterly=True,
        )
        analytics = compute_run_analytics(session, ingest.run.id, persist=True)
        return {
            "run": _serialize_run(session, ingest.run),
            "cases_created": ingest.cases_created,
            "assessments_created": ingest.assessments_created,
            "unmatched_rows": ingest.unmatched_rows,
            "analytics_summary": {
                "kpis": analytics["kpis"],
                "risk_distribution": analytics["risk_distribution"],
                "executive_summary": analytics["executive_summary"],
            },
        }

    @app.post("/api/runs/demo-q3")
    def create_demo_q3_run(session: Session = Depends(_get_session)) -> dict[str, Any]:
        """Создаёт демонстрационный квартальный прогон Q3 2026 (Июль–Сентябрь) по реальным файлам кейса."""
        docs_dir = _find_demo_docs_dir()
        reg_path = docs_dir / "reestr_mezhmun_marshrut_24.xlsx"
        ktu_dir = docs_dir / "Сведения о перевозчиках" / "месячные"
        ktu_paths = [
            ktu_dir / "за месяц (Июль).xlsm",
            ktu_dir / "за месяц (Август).xlsm",
            ktu_dir / "за месяц (Сентябрь).xlsm",
        ]

        if not reg_path.is_file() or not all(p.is_file() for p in ktu_paths):
            raise HTTPException(
                status_code=404,
                detail="Файлы Q3 2026 (Июль–Сентябрь) не найдены в docs/Министерство транспорта кейс2/Сведения о перевозчиках/месячные/.",
            )

        sync_registry_from_file(session, reg_path, force=False)
        ingest = ingest_inspection_run(
            session=session,
            registry_path=None,
            ktu_paths=ktu_paths,
            period_label="Q3 2026 (Июль–Сентябрь)",
            is_quarterly=True,
        )
        analytics = compute_run_analytics(session, ingest.run.id, persist=True)
        return {
            "run": _serialize_run(session, ingest.run),
            "cases_created": ingest.cases_created,
            "assessments_created": ingest.assessments_created,
            "unmatched_rows": ingest.unmatched_rows,
            "analytics_summary": {
                "kpis": analytics["kpis"],
                "risk_distribution": analytics["risk_distribution"],
                "executive_summary": analytics["executive_summary"],
            },
        }

    @app.get("/api/runs/compare")
    def compare_two_runs(
        run_a: int = Query(...),
        run_b: int = Query(...),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        """Сравнивает два прогона (например, Q2 и Q3) – кто исправился после предостережения, а кто ухудшил показатели."""
        try:
            return compare_runs(session, run_a, run_b)
        except ValueError as exc:
            raise HTTPException(status_code=404, detail=str(exc)) from exc

    @app.get("/api/runs/{run_id}/cases")
    def get_run_cases(
        run_id: int,
        only_violations: bool = Query(default=False),
        only_attention: bool = Query(default=False),
        risk_level: RiskLevel | None = Query(default=None),
        search: str | None = Query(default=None),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        run = session.get(InspectionRun, run_id)
        if run is None:
            raise HTTPException(status_code=404, detail="Прогон не найден.")

        cases = session.exec(
            select(CarrierCase)
            .where(CarrierCase.run_id == run_id)
            .order_by(CarrierCase.journal_seq, CarrierCase.id)
        ).all()

        items: list[dict[str, Any]] = []
        search_low = search.strip().lower() if search else None

        for case in cases:
            if only_violations and not case.has_violations:
                continue
            if only_attention and not case.needs_attention:
                continue
            if risk_level is not None and case.risk_level != risk_level:
                continue

            serialized = _serialize_case_card(session, case, include_routes=False)
            route_nums = session.exec(
                select(RouteAssessment.route_number_snapshot).where(
                    RouteAssessment.carrier_case_id == case.id
                )
            ).all()
            serialized["route_numbers"] = list(route_nums)
            if search_low:
                haystack = " ".join(
                    filter(
                        None,
                        [
                            serialized["carrier"]["name"],
                            serialized["carrier"]["full_name"],
                            serialized["carrier"]["inn"],
                            serialized["task_number"],
                            *route_nums,
                        ],
                    )
                ).lower()
                if search_low not in haystack:
                    continue
            items.append(serialized)

        return {
            "run": _serialize_run(session, run),
            "total": len(items),
            "items": items,
        }

    @app.get("/api/runs/{run_id}/map")
    def get_run_map(
        run_id: int,
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        """Возвращает интерактивную карту прогона: маршруты, сгруппированные коридоры, остановки и нарушения."""
        run = session.get(InspectionRun, run_id)
        if run is None:
            raise HTTPException(status_code=404, detail="Прогон не найден.")
        return build_map_payload(session, run_id=run_id)

    @app.get("/api/runs/{run_id}/analytics")
    def get_run_analytics(
        run_id: int,
        include_daily_krai: bool = Query(default=True),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        run = session.get(InspectionRun, run_id)
        if run is None:
            raise HTTPException(status_code=404, detail="Прогон не найден.")

        analytics = compute_run_analytics(session, run_id, persist=True)

        if include_daily_krai:
            source_files = json.loads(run.source_files_json or "{}")
            for raw_path in source_files.get("ktu_paths", []):
                candidate = Path(raw_path)
                if not candidate.is_file():
                    continue
                try:
                    analytics["daily_krai"] = analyze_daily_krai_sheet(candidate)
                    break
                except ValueError:
                    continue

        return analytics

    # --- Карточка дела, HITL и тарифные письма ---

    @app.get("/api/cases/{case_id}")
    def get_case(
        case_id: int,
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        case = session.get(CarrierCase, case_id)
        if case is None:
            raise HTTPException(status_code=404, detail="Дело перевозчика не найдено.")
        return _serialize_case_card(session, case, include_routes=True)

    @app.patch("/api/cases/{case_id}/hitl")
    def update_case_hitl(
        case_id: int,
        payload: CaseHitlUpdatePayload,
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        case = session.get(CarrierCase, case_id)
        if case is None:
            raise HTTPException(status_code=404, detail="Дело перевозчика не найдено.")
        run = session.get(InspectionRun, case.run_id)
        assert run is not None

        case_fields = payload.model_dump(exclude={"route_updates"}, exclude_unset=True)
        for field_name, val in case_fields.items():
            setattr(case, field_name, val)

        assessments = session.exec(
            select(RouteAssessment).where(RouteAssessment.carrier_case_id == case.id)
        ).all()
        by_id = {a.id: a for a in assessments}

        for upd in payload.route_updates:
            assessment = by_id.get(upd.assessment_id)
            if assessment is None:
                raise HTTPException(
                    status_code=404,
                    detail=f"Маршрут оценки id={upd.assessment_id} не принадлежит делу id={case_id}.",
                )
            if upd.excused_trips_hitl is not None:
                assessment.excused_trips_hitl = upd.excused_trips_hitl
            if upd.excused_reason is not None:
                assessment.excused_reason = upd.excused_reason
            if upd.violation_d is not None:
                assessment.violation_d = upd.violation_d
            if upd.tariff_violation_text is not None:
                assessment.tariff_violation_text = upd.tariff_violation_text
            if upd.glonass_missing_days is not None:
                assessment.glonass_missing_days = upd.glonass_missing_days
            if upd.confirm_match:
                assessment.match_confidence = 1.0
                assessment.match_method = "manual_hitl"

            assessment.recalculate(is_quarterly=run.is_quarterly)
            session.add(assessment)

        case.recalculate_summary(assessments)
        if payload.hitl_status in (HitlStatus.CONFIRMED, HitlStatus.OVERRIDDEN):
            # Если инспектор явно подтвердил/переопределил дело, снимаем тревогу внимания
            case.needs_attention = False
        case.hitl_updated_at = utcnow()
        session.add(case)
        session.commit()

        # Обновляем ML риск-скор и ai_summary после правки инспектора
        compute_run_analytics(session, case.run_id, persist=True)
        session.refresh(case)
        return _serialize_case_card(session, case, include_routes=True)

    @app.post("/api/cases/{case_id}/tariff-letter")
    def analyze_tariff_letter(
        case_id: int,
        file: UploadFile | None = File(default=None),
        text: str | None = Form(default=None),
        submission_date: date | None = Form(default=None),
        apply_to_case: bool = Form(default=True),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        case = session.get(CarrierCase, case_id)
        if case is None:
            raise HTTPException(status_code=404, detail="Дело перевозчика не найдено.")
        carrier = session.get(Carrier, case.carrier_id)
        assert carrier is not None

        known_names = [n for n in (carrier.director, carrier.full_name) if n]

        if file is not None and file.filename:
            tariff_dir = target_files_dir / "tariffs" / f"case_{case_id}"
            saved = _save_upload_file(file, tariff_dir, "tariff_letter.docx")
            try:
                analysis = analyze_tariff_notification_file(
                    saved,
                    submission_date_override=submission_date,
                    known_names=known_names,
                )
            except (ValueError, RuntimeError) as exc:
                raise HTTPException(status_code=400, detail=str(exc)) from exc
        elif text and text.strip():
            analysis = analyze_tariff_notification_text(
                text,
                submission_date_override=submission_date,
                known_names=known_names,
            )
        else:
            raise HTTPException(
                status_code=400,
                detail="Передайте файл уведомления (file) или текст письма (text).",
            )

        analysis_dict = {
            "route_numbers": analysis.route_numbers,
            "submission_date": analysis.submission_date.isoformat()
            if analysis.submission_date
            else None,
            "effective_date": analysis.effective_date.isoformat()
            if analysis.effective_date
            else None,
            "notice_days": analysis.notice_days,
            "shortfall_days": analysis.shortfall_days,
            "violation_d": analysis.violation_d,
            "form_compliant_hint": analysis.form_compliant_hint,
            "old_tariff_rub": analysis.old_tariff_rub,
            "new_tariff_rub": analysis.new_tariff_rub,
            "legal_summary": analysis.legal_summary,
            "used_llm_fallback": analysis.used_llm_fallback,
            "pii_masked_count": analysis.pii_masked_count,
        }

        if apply_to_case:
            case.tariff_violation_json = json.dumps(analysis_dict, ensure_ascii=False)
            assessments = session.exec(
                select(RouteAssessment).where(
                    RouteAssessment.carrier_case_id == case.id
                )
            ).all()
            target_routes = {normalize_route_number(r) for r in analysis.route_numbers}
            for a in assessments:
                if not target_routes or a.route_number_snapshot in target_routes:
                    a.violation_d = analysis.violation_d
                    a.tariff_violation_text = (
                        analysis.legal_summary if analysis.violation_d else None
                    )
                    session.add(a)
            case.recalculate_summary(assessments)
            session.add(case)
            session.commit()
            compute_run_analytics(session, case.run_id, persist=True)
            session.refresh(case)

        return {
            "analysis": analysis_dict,
            "case": _serialize_case_card(session, case, include_routes=True),
        }

    # --- Расписание рабочих дат, живое PDF-превью, скачивание и ZIP-пакет ---

    @app.post("/api/runs/{run_id}/schedule")
    def schedule_run(
        run_id: int,
        payload: ScheduleRunPayload,
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        run = session.get(InspectionRun, run_id)
        if run is None:
            raise HTTPException(status_code=404, detail="Прогон не найден.")
        try:
            cases = schedule_run_cases(
                session,
                run_id,
                approval_date=payload.approval_date,
                start_date=payload.start_date,
                end_date=payload.end_date,
                case_ids=payload.case_ids,
                start_seq=payload.start_seq,
            )
        except ValueError as exc:
            raise HTTPException(status_code=400, detail=str(exc)) from exc

        return {
            "run_id": run_id,
            "scheduled_count": len(cases),
            "items": [
                {
                    "case_id": c.id,
                    "journal_seq": c.journal_seq,
                    "task_number": c.task_number,
                    "approval_date": c.approval_date.isoformat()
                    if c.approval_date
                    else None,
                    "inspection_date": c.inspection_date.isoformat()
                    if c.inspection_date
                    else None,
                }
                for c in cases
            ],
        }

    @app.post("/api/runs/{run_id}/apply-plan")
    def apply_control_plan(
        run_id: int,
        file: UploadFile = File(...),
        approval_date: date | None = Form(default=None),
        start_seq: int | None = Form(default=None),
        update_carrier_names: bool = Form(default=True),
        session: Session = Depends(_get_session),
    ) -> dict[str, Any]:
        """Загружает 'Приложение 1. Перечень контролируемых лиц.docx', выбирает дела по ИНН и раскладывает рабочие даты Пн–Пт."""
        run = session.get(InspectionRun, run_id)
        if run is None:
            raise HTTPException(status_code=404, detail="Прогон не найден.")

        plan_dir = target_files_dir / "plans" / f"run_{run_id}"
        saved = _save_upload_file(file, plan_dir, "control_plan.docx")
        try:
            plan = parse_control_plan_docx(saved)
        except Exception as exc:
            raise HTTPException(status_code=400, detail=f"Ошибка разбора Приложения 1: {exc}") from exc

        cases = session.exec(
            select(CarrierCase).where(CarrierCase.run_id == run_id)
        ).all()
        case_by_inn: dict[str, tuple[CarrierCase, Carrier]] = {}
        for c in cases:
            car = session.get(Carrier, c.carrier_id)
            if car is not None:
                case_by_inn[car.inn] = (c, car)

        matched_case_ids: list[int] = []
        missing_inns: list[str] = []
        for entry in plan.carriers:
            inn = entry["inn"]
            pair = case_by_inn.get(inn)
            if pair is None:
                missing_inns.append(inn)
                continue
            case_obj, carrier_obj = pair
            if case_obj.id is not None:
                matched_case_ids.append(case_obj.id)
            if update_carrier_names and entry.get("name"):
                raw_plan_name = entry["name"].strip()
                # Не затираем полное «Индивидуальный предприниматель ...» сокращением «ИП ...»
                existing_full = (carrier_obj.full_name or "").strip()
                if not (
                    existing_full.lower().startswith("индивидуальный предприниматель ")
                    and raw_plan_name.lower().startswith("ип ")
                ):
                    carrier_obj.full_name = raw_plan_name.replace(
                        "автотранспортное предприяте",
                        "автотранспортное предприятие",
                    )
                    carrier_obj.updated_at = utcnow()
                    session.add(carrier_obj)

        # Сохраняем метаданные применённого Приложения № 1 прямо на прогоне (переживает перезагрузку страницы)
        source_files = json.loads(run.source_files_json or "{}")
        source_files["plan"] = {
            "source_file": plan.source_file,
            "start_date": plan.start_date.isoformat() if plan.start_date else None,
            "end_date": plan.end_date.isoformat() if plan.end_date else None,
            "matched_case_ids": matched_case_ids,
            "check_quarterly": plan.check_quarterly,
            "check_glonass": plan.check_glonass,
            "check_tariffs": plan.check_tariffs,
        }
        run.source_files_json = json.dumps(source_files, ensure_ascii=False)
        run.updated_at = utcnow()
        session.add(run)
        session.commit()

        scheduled_items: list[dict[str, Any]] = []
        if matched_case_ids and plan.start_date and plan.end_date:
            eff_approval = approval_date or plan.start_date
            scheduled = schedule_run_cases(
                session,
                run_id,
                approval_date=eff_approval,
                start_date=plan.start_date,
                end_date=plan.end_date,
                case_ids=matched_case_ids,
                start_seq=start_seq,
            )
            scheduled_items = [
                {
                    "case_id": c.id,
                    "journal_seq": c.journal_seq,
                    "task_number": c.task_number,
                    "approval_date": c.approval_date.isoformat() if c.approval_date else None,
                    "inspection_date": c.inspection_date.isoformat() if c.inspection_date else None,
                }
                for c in scheduled
            ]

        return {
            "run_id": run_id,
            "source_file": plan.source_file,
            "start_date": plan.start_date.isoformat() if plan.start_date else None,
            "end_date": plan.end_date.isoformat() if plan.end_date else None,
            "check_quarterly": plan.check_quarterly,
            "check_glonass": plan.check_glonass,
            "check_tariffs": plan.check_tariffs,
            "matched_case_ids": matched_case_ids,
            "missing_inns": missing_inns,
            "scheduled_items": scheduled_items,
        }

    @app.get("/api/cases/{case_id}/preview/{doc_type}")
    def preview_case_document(
        case_id: int,
        doc_type: str,
        session: Session = Depends(_get_session),
    ) -> Response:
        case = session.get(CarrierCase, case_id)
        if case is None:
            raise HTTPException(status_code=404, detail="Дело перевозчика не найдено.")

        renderers = {
            "task_pdf": (render_task_pdf, f"Задание_{case.task_number or case_id}.pdf"),
            "act_excerpt_pdf": (
                render_act_excerpt_pdf,
                f"Свод_для_Акта_{case.task_number or case_id}.pdf",
            ),
            "warning_pdf": (
                render_warning_pdf,
                f"Предостережение_{case.task_number or case_id}.pdf",
            ),
        }
        entry = renderers.get(doc_type)
        if entry is None:
            raise HTTPException(
                status_code=400,
                detail=f"Неподдерживаемый doc_type для превью: {doc_type}. Доступны: {', '.join(renderers)}.",
            )
        if doc_type == "warning_pdf" and not case.has_violations:
            raise HTTPException(
                status_code=409,
                detail="Для данного перевозчика нарушения не выявлены — основания для объявления предостережения отсутствуют.",
            )
        renderer, filename = entry
        pdf_bytes = renderer(session, case_id)
        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={"Content-Disposition": _content_disposition("inline", filename)},
        )

    @app.get("/api/cases/{case_id}/download/{doc_type}")
    def download_case_document(
        case_id: int,
        doc_type: str,
        session: Session = Depends(_get_session),
    ) -> Response:
        case = session.get(CarrierCase, case_id)
        if case is None:
            raise HTTPException(status_code=404, detail="Дело перевозчика не найдено.")

        prefix = case.task_number or f"case_{case_id}"
        docx_mime = (
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        xlsx_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

        download_map = {
            "task_docx": (render_task_docx, docx_mime, f"Задание_{prefix}.docx"),
            "task_pdf": (render_task_pdf, "application/pdf", f"Задание_{prefix}.pdf"),
            "act_excerpt_pdf": (
                render_act_excerpt_pdf,
                "application/pdf",
                f"Свод_для_Акта_{prefix}.pdf",
            ),
            "act_excerpt_xlsx": (
                render_act_excerpt_xlsx,
                xlsx_mime,
                f"Выдержка_КТУ_{prefix}.xlsx",
            ),
            "warning_docx": (
                render_warning_docx,
                docx_mime,
                f"Предостережение_{prefix}.docx",
            ),
            "warning_pdf": (
                render_warning_pdf,
                "application/pdf",
                f"Предостережение_{prefix}.pdf",
            ),
        }
        entry = download_map.get(doc_type)
        if entry is None:
            raise HTTPException(
                status_code=400,
                detail=f"Неподдерживаемый doc_type: {doc_type}. Доступны: {', '.join(download_map)}.",
            )
        if doc_type in ("warning_docx", "warning_pdf") and not case.has_violations:
            raise HTTPException(
                status_code=409,
                detail="Для данного перевозчика нарушения не выявлены — основания для объявления предостережения отсутствуют.",
            )
        renderer, media_type, filename = entry
        content = renderer(session, case_id)
        return Response(
            content=content,
            media_type=media_type,
            headers={
                "Content-Disposition": _content_disposition("attachment", filename)
            },
        )

    @app.get("/api/runs/{run_id}/journal.xlsx")
    def download_run_journal(
        run_id: int,
        case_ids: list[int] | None = Query(default=None),
        session: Session = Depends(_get_session),
    ) -> Response:
        run = session.get(InspectionRun, run_id)
        if run is None:
            raise HTTPException(status_code=404, detail="Прогон не найден.")
        content = render_updated_journal_xlsx(session, run_id, case_ids=case_ids)
        return Response(
            content=content,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": _content_disposition(
                    "attachment", f"Журнал_заданий_run_{run_id}.xlsx"
                )
            },
        )

    @app.get("/api/runs/{run_id}/summary.docx")
    def download_run_summary(
        run_id: int,
        case_ids: list[int] | None = Query(default=None),
        session: Session = Depends(_get_session),
    ) -> Response:
        """Скачивает единый документ 'Сводные данные о выявленных нарушениях' (.docx, Приложение №5)."""
        run = session.get(InspectionRun, run_id)
        if run is None:
            raise HTTPException(status_code=404, detail="Прогон не найден.")
        content = render_run_summary_docx(session, run_id, case_ids=case_ids)
        return Response(
            content=content,
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={
                "Content-Disposition": _content_disposition(
                    "attachment", f"Сводные_данные_run_{run_id}.docx"
                )
            },
        )

    @app.get("/api/runs/{run_id}/analytics.pdf")
    def download_run_analytics_pdf(
        run_id: int,
        session: Session = Depends(_get_session),
    ) -> Response:
        run = session.get(InspectionRun, run_id)
        if run is None:
            raise HTTPException(status_code=404, detail="Прогон не найден.")
        pdf_bytes = render_analytics_pdf(session, run_id)
        return Response(
            content=pdf_bytes,
            media_type="application/pdf",
            headers={
                "Content-Disposition": _content_disposition(
                    "inline", f"Управленческий_отчёт_run_{run_id}.pdf"
                )
            },
        )

    @app.get("/api/runs/{run_id}/export.zip")
    def export_run_package(
        run_id: int,
        case_ids: list[int] | None = Query(default=None),
        session: Session = Depends(_get_session),
    ) -> Response:
        run = session.get(InspectionRun, run_id)
        if run is None:
            raise HTTPException(status_code=404, detail="Прогон не найден.")
        zip_bytes = build_run_export_zip(session, run_id, case_ids=case_ids)
        return Response(
            content=zip_bytes,
            media_type="application/zip",
            headers={
                "Content-Disposition": _content_disposition(
                    "attachment", f"Пакет_КНД_run_{run_id}.zip"
                )
            },
        )

    # Раздача собранного фронтенда (локально или в Docker /app/frontend/dist)
    api_parents = Path(__file__).resolve().parents
    for p_idx in (3, 2):
        if p_idx < len(api_parents):
            candidate_dist = api_parents[p_idx] / "frontend" / "dist"
            if candidate_dist.is_dir():
                app.mount(
                    "/", StaticFiles(directory=str(candidate_dist), html=True), name="frontend"
                )
                break

    return app


app = create_app()
