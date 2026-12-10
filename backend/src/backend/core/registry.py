import hashlib
import json
import os
import re
import shutil
import tempfile
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path
from typing import Any, Optional

from sqlmodel import Session, select

from ..models import Carrier, RegistrySyncLog, Route, utcnow
from .geo import ensure_route_geometry
from .parser import ParsedRegistryRow, build_carrier_full_name, parse_registry_xlsx

OFFICIAL_REGISTRY_PAGE_URL = os.getenv(
    "OFFICIAL_REGISTRY_PAGE_URL",
    "http://mintrans.krskstate.ru/transport/page8642",
)
OFFICIAL_REGISTRY_FILE_URL = os.getenv(
    "OFFICIAL_REGISTRY_FILE_URL",
    "http://mintrans.krskstate.ru/dat/File/29/reestr_mezhmun_marshrut_24.xlsx",
)
HTTP_USER_AGENT = "MintransKndAssistant/1.0 (+http://mintrans.krskstate.ru/transport/page8642)"


@dataclass
class RegistrySyncResult:
    """Результат синхронизации Реестра маршрутов из файла .xlsx в БД."""

    log_id: Optional[int]
    source_name: str
    file_hash: str
    status: str  # 'updated' | 'unchanged'
    routes_total: int
    routes_added: int
    routes_updated: int
    routes_owner_changed: int
    routes_unassigned: int
    carriers_added: int
    carriers_updated: int
    diff: dict[str, Any] = field(default_factory=dict)


def _compute_file_sha256(path: Path) -> str:
    """Вычисляет контрольную сумму SHA-256 файла реестра."""
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def resolve_default_registry_path() -> Optional[Path]:
    """Ищет путь к актуальному файлу реестра по переменной окружения или стандартным путям проекта."""
    env_path = os.getenv("REGISTRY_FILE_PATH")
    if env_path:
        candidate = Path(env_path)
        if candidate.is_file():
            return candidate

    # Вычисляем корень репозитория относительно backend/src/backend/core/registry.py
    core_parents = Path(__file__).resolve().parents
    repo_root = core_parents[4] if len(core_parents) > 4 else core_parents[-1]
    app_root = core_parents[3] if len(core_parents) > 3 else repo_root
    candidates = [
        Path(os.getenv("FILES_DIR", str(repo_root / "storage" / "files")))
        / "reestr_mezhmun_marshrut_24.xlsx",
        repo_root / "docs" / "Министерство транспорта кейс2" / "reestr_mezhmun_marshrut_24.xlsx",
        app_root / "docs" / "Министерство транспорта кейс2" / "reestr_mezhmun_marshrut_24.xlsx",
    ]
    for path in candidates:
        if path.is_file():
            return path
    return None


def _should_preserve_full_name(existing: Carrier, incoming_row: ParsedRegistryRow) -> bool:
    """Проверяет, было ли full_name вручную уточнено инспектором (чтобы не затереть его при импорте)."""
    if not existing.full_name:
        return False
    auto_from_existing = build_carrier_full_name(
        existing.name,
        existing.director,
        existing.carrier_type,
    )
    auto_from_incoming = incoming_row.carrier_full_name
    # Если текущее full_name отличается от автогенерируемого, считаем его ручной правкой
    return existing.full_name not in {auto_from_existing, auto_from_incoming}


def sync_registry_from_file(
    session: Session,
    path: Path | str,
    *,
    force: bool = False,
    source_name: Optional[str] = None,
) -> RegistrySyncResult:
    """Синхронизирует актуальный Реестр НР из Excel в таблицы Carrier и Route с вычислением diff."""
    file_path = Path(path)
    if not file_path.is_file():
        raise FileNotFoundError(f"Файл реестра не найден: {file_path}")

    display_source = source_name or file_path.name
    file_hash = _compute_file_sha256(file_path)

    existing_routes_count = len(
        session.exec(select(Route).where(Route.is_unregulated == True)).all()  # noqa: E712
    )
    last_updated_log = session.exec(
        select(RegistrySyncLog)
        .where(RegistrySyncLog.status == "updated")
        .order_by(RegistrySyncLog.id.desc())
    ).first()

    # Если файл не изменился по SHA-256 и БД уже содержит маршруты – фиксируем unchanged без перезаписи
    if (
        not force
        and existing_routes_count > 0
        and last_updated_log is not None
        and last_updated_log.file_hash == file_hash
    ):
        unassigned_count = len(
            session.exec(
                select(Route).where(
                    Route.is_unregulated == True,  # noqa: E712
                    Route.carrier_id.is_(None),
                )
            ).all()
        )
        log = RegistrySyncLog(
            source_name=display_source,
            file_hash=file_hash,
            status="unchanged",
            routes_total=existing_routes_count,
            routes_unassigned=unassigned_count,
            diff_json=json.dumps({"message": "Файл не изменился (SHA-256 совпал)."}, ensure_ascii=False),
        )
        session.add(log)
        session.commit()
        session.refresh(log)
        return RegistrySyncResult(
            log_id=log.id,
            source_name=display_source,
            file_hash=file_hash,
            status="unchanged",
            routes_total=existing_routes_count,
            routes_added=0,
            routes_updated=0,
            routes_owner_changed=0,
            routes_unassigned=unassigned_count,
            carriers_added=0,
            carriers_updated=0,
            diff={"message": "Файл не изменился (SHA-256 совпал)."},
        )

    parsed_rows = parse_registry_xlsx(file_path, only_unregulated=True)

    # 1. Upsert перевозчиков по ИНН
    carriers_by_inn: dict[str, Carrier] = {
        c.inn: c for c in session.exec(select(Carrier)).all()
    }
    carriers_by_id: dict[int, Carrier] = {
        c.id: c for c in carriers_by_inn.values() if c.id is not None
    }
    processed_inns: set[str] = set()
    carriers_added = 0
    carriers_updated = 0
    added_carrier_inns: list[str] = []

    for row in parsed_rows:
        if not row.inn or row.inn in processed_inns:
            continue
        processed_inns.add(row.inn)

        existing = carriers_by_inn.get(row.inn)
        if existing is None:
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
            carriers_by_inn[row.inn] = carrier
            if carrier.id is not None:
                carriers_by_id[carrier.id] = carrier
            carriers_added += 1
            added_carrier_inns.append(row.inn)
        else:
            changed = False
            new_full_name = (
                existing.full_name
                if _should_preserve_full_name(existing, row)
                else (row.carrier_full_name or existing.full_name)
            )
            updates = {
                "ogrn": row.ogrn or existing.ogrn,
                "name": row.carrier_name or existing.name,
                "full_name": new_full_name,
                "director": row.director or existing.director,
                "address": row.address or existing.address,
                "email": row.email or existing.email,
                "phone": row.phone or existing.phone,
                "carrier_type": row.carrier_type,
            }
            for field_name, new_val in updates.items():
                if getattr(existing, field_name) != new_val:
                    setattr(existing, field_name, new_val)
                    changed = True
            if changed:
                existing.updated_at = utcnow()
                session.add(existing)
                carriers_updated += 1

    # 2. Upsert маршрутов по нормализованному номеру с отслеживанием смены владельца
    routes_by_num: dict[str, Route] = {
        r.route_number_norm: r for r in session.exec(select(Route)).all()
    }
    routes_added = 0
    routes_updated = 0
    routes_owner_changed = 0
    routes_unassigned = 0

    added_routes: list[str] = []
    owner_changed_list: list[dict[str, Any]] = []
    unassigned_routes: list[str] = []

    for row in parsed_rows:
        new_carrier = carriers_by_inn.get(row.inn) if row.inn else None
        new_carrier_id = new_carrier.id if new_carrier else None
        if new_carrier_id is None:
            routes_unassigned += 1
            unassigned_routes.append(row.route_number_norm)

        existing_route = routes_by_num.get(row.route_number_norm)
        if existing_route is None:
            route = Route(
                carrier_id=new_carrier_id,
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
            ensure_route_geometry(
                route,
                allow_network=os.getenv("GEO_ALLOW_NETWORK", "1") != "0",
                force=False,
            )
            session.add(route)
            session.flush()
            routes_by_num[row.route_number_norm] = route
            routes_added += 1
            added_routes.append(row.route_number_norm)
        else:
            old_carrier = (
                carriers_by_id.get(existing_route.carrier_id)
                if existing_route.carrier_id is not None
                else None
            )
            owner_changed = existing_route.carrier_id != new_carrier_id
            if owner_changed:
                routes_owner_changed += 1
                owner_changed_list.append(
                    {
                        "route_number": row.route_number_norm,
                        "old_inn": old_carrier.inn if old_carrier else None,
                        "old_carrier": old_carrier.name if old_carrier else None,
                        "new_inn": new_carrier.inn if new_carrier else None,
                        "new_carrier": new_carrier.name if new_carrier else None,
                    }
                )

            changed = owner_changed
            route_updates = {
                "carrier_id": new_carrier_id,
                "registry_number": row.registry_number,
                "route_number_raw": row.route_number_raw,
                "route_name": row.route_name,
                "tariff_type": row.tariff_type,
                "is_unregulated": row.is_unregulated,
                "permit_valid_text": row.permit_valid_text,
                "permit_valid_until": row.permit_valid_until,
                "is_suspended": row.is_suspended,
                "suspension_info": row.suspension_info,
                "stops_raw": row.stops_raw,
                "roads_raw": row.roads_raw,
                "length_km": row.length_km,
                "source_row": row.source_row,
            }
            for field_name, new_val in route_updates.items():
                if getattr(existing_route, field_name) != new_val:
                    setattr(existing_route, field_name, new_val)
                    changed = True
            if ensure_route_geometry(
                existing_route,
                allow_network=os.getenv("GEO_ALLOW_NETWORK", "1") != "0",
                force=False,
            ):
                changed = True
            if changed:
                session.add(existing_route)
                routes_updated += 1

    diff_payload = {
        "added_routes": added_routes,
        "added_carriers_inns": added_carrier_inns,
        "owner_changed": owner_changed_list,
        "unassigned_routes": unassigned_routes,
    }

    log = RegistrySyncLog(
        source_name=display_source,
        file_hash=file_hash,
        status="updated",
        routes_total=len(parsed_rows),
        routes_added=routes_added,
        routes_updated=routes_updated,
        routes_owner_changed=routes_owner_changed,
        routes_unassigned=routes_unassigned,
        carriers_added=carriers_added,
        carriers_updated=carriers_updated,
        diff_json=json.dumps(diff_payload, ensure_ascii=False),
    )
    session.add(log)
    session.commit()
    session.refresh(log)

    return RegistrySyncResult(
        log_id=log.id,
        source_name=display_source,
        file_hash=file_hash,
        status="updated",
        routes_total=len(parsed_rows),
        routes_added=routes_added,
        routes_updated=routes_updated,
        routes_owner_changed=routes_owner_changed,
        routes_unassigned=routes_unassigned,
        carriers_added=carriers_added,
        carriers_updated=carriers_updated,
        diff=diff_payload,
    )


def bootstrap_registry_if_empty(
    session: Session,
    path: Optional[Path | str] = None,
) -> Optional[RegistrySyncResult]:
    """Первичная загрузка Реестра при старте приложения, если таблица маршрутов ещё пуста."""
    has_routes = session.exec(select(Route.id)).first() is not None
    if has_routes:
        return None
    target = Path(path) if path is not None else resolve_default_registry_path()
    if target is None or not target.is_file():
        return None
    return sync_registry_from_file(session, target, force=True)


def discover_official_registry_url(
    *,
    page_url: str = OFFICIAL_REGISTRY_PAGE_URL,
    fallback_file_url: str = OFFICIAL_REGISTRY_FILE_URL,
    timeout: float = 15.0,
) -> str:
    """Находит актуальную ссылку на .xlsx Реестра на странице Минтранса, с fallback на прямой URL."""
    try:
        req = urllib.request.Request(page_url, headers={"User-Agent": HTTP_USER_AGENT})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw_html = resp.read()
        html = raw_html.decode("cp1251", errors="ignore")
        # Ищем ссылку на reestr*.xlsx (в приоритете) или любой .xlsx на странице
        for pattern in (
            r'href=["\']([^"\']*reestr[^"\']*\.xlsx(?:\?[^"\']*)?)["\']',
            r'href=["\']([^"\']*\.xlsx(?:\?[^"\']*)?)["\']',
        ):
            m = re.search(pattern, html, flags=re.IGNORECASE)
            if m:
                return urllib.parse.urljoin(page_url, m.group(1).strip())
    except Exception:
        pass
    return fallback_file_url


def download_official_registry(
    dest_dir: Path,
    *,
    page_url: str = OFFICIAL_REGISTRY_PAGE_URL,
    file_url: str = OFFICIAL_REGISTRY_FILE_URL,
    timeout: float = 25.0,
) -> tuple[Path, str]:
    """Скачивает актуальный файл Реестра с сайта Минтранса, валидирует его и сохраняет в dest_dir."""
    resolved_url = discover_official_registry_url(
        page_url=page_url,
        fallback_file_url=file_url,
        timeout=min(timeout, 15.0),
    )
    req = urllib.request.Request(resolved_url, headers={"User-Agent": HTTP_USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = resp.read()

    if not data.startswith(b"PK\x03\x04"):
        raise ValueError(
            f"По адресу {resolved_url} вернулся не Excel-файл (.xlsx)."
        )

    dest_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(data)
        tmp_path = Path(tmp.name)

    try:
        # Проверяем, что файл реально разбирается нашим парсером до замены рабочего файла
        parsed = parse_registry_xlsx(tmp_path, only_unregulated=True)
        if not parsed:
            raise ValueError(
                "В скачанном файле Реестра не найдено ни одного маршрута по нерегулируемым тарифам."
            )
        target_path = dest_dir / "latest_registry.xlsx"
        shutil.copy2(tmp_path, target_path)
    finally:
        tmp_path.unlink(missing_ok=True)

    return target_path, resolved_url


def sync_registry_from_official_url(
    session: Session,
    dest_dir: Path,
    *,
    force: bool = False,
    page_url: str = OFFICIAL_REGISTRY_PAGE_URL,
    file_url: str = OFFICIAL_REGISTRY_FILE_URL,
    timeout: float = 25.0,
) -> tuple[RegistrySyncResult, str]:
    """Скачивает свежий Реестр с сайта Минтранса и синхронизирует его в БД (по SHA-256)."""
    saved_path, resolved_url = download_official_registry(
        dest_dir,
        page_url=page_url,
        file_url=file_url,
        timeout=timeout,
    )
    fname = Path(urllib.parse.urlparse(resolved_url).path).name or "reestr_mezhmun_marshrut_24.xlsx"
    res = sync_registry_from_file(
        session,
        saved_path,
        force=force,
        source_name=f"mintrans.krskstate.ru ({fname})",
    )
    return res, resolved_url


def get_registry_snapshot(session: Session) -> dict[str, Any]:
    """Возвращает текущее состояние Реестра в БД (перевозчики, маршруты, алерты и история обновлений)."""
    carriers = session.exec(select(Carrier).order_by(Carrier.name)).all()
    routes = session.exec(
        select(Route)
        .where(Route.is_unregulated == True)  # noqa: E712
        .order_by(Route.route_number_norm)
    ).all()
    carriers_by_id = {c.id: c for c in carriers if c.id is not None}

    today = date.today()
    expiring_cutoff = today + timedelta(days=180)

    routes_per_carrier: dict[int, int] = {}
    unassigned_routes: list[dict[str, Any]] = []
    expiring_permits: list[dict[str, Any]] = []
    suspended_routes: list[dict[str, Any]] = []
    routes_payload: list[dict[str, Any]] = []

    for r in routes:
        owner = carriers_by_id.get(r.carrier_id) if r.carrier_id is not None else None
        if r.carrier_id is not None:
            routes_per_carrier[r.carrier_id] = routes_per_carrier.get(r.carrier_id, 0) + 1
        item = {
            "id": r.id,
            "registry_number": r.registry_number,
            "route_number": r.route_number_norm,
            "route_name": r.route_name,
            "carrier_id": r.carrier_id,
            "carrier_name": owner.name if owner else None,
            "carrier_inn": owner.inn if owner else None,
            "permit_valid_text": r.permit_valid_text,
            "permit_valid_until": r.permit_valid_until.isoformat() if r.permit_valid_until else None,
            "is_suspended": r.is_suspended,
            "suspension_info": r.suspension_info,
            "length_km": r.length_km,
            "source_row": r.source_row,
        }
        routes_payload.append(item)

        if owner is None:
            unassigned_routes.append(item)
        if r.is_suspended:
            suspended_routes.append(item)
        if r.permit_valid_until is not None and r.permit_valid_until <= expiring_cutoff:
            expiring_permits.append(item)

    carriers_payload = [
        {
            "id": c.id,
            "inn": c.inn,
            "ogrn": c.ogrn,
            "name": c.name,
            "full_name": c.full_name,
            "director": c.director,
            "address": c.address,
            "email": c.email,
            "phone": c.phone,
            "carrier_type": c.carrier_type.value,
            "aliases": json.loads(c.aliases_json or "[]"),
            "routes_count": routes_per_carrier.get(c.id, 0) if c.id is not None else 0,
        }
        for c in carriers
    ]

    last_sync = session.exec(
        select(RegistrySyncLog).order_by(RegistrySyncLog.id.desc())
    ).first()
    recent_logs = session.exec(
        select(RegistrySyncLog).order_by(RegistrySyncLog.id.desc()).limit(10)
    ).all()

    def _serialize_log(log: RegistrySyncLog) -> dict[str, Any]:
        return {
            "id": log.id,
            "source_name": log.source_name,
            "file_hash": log.file_hash,
            "status": log.status,
            "routes_total": log.routes_total,
            "routes_added": log.routes_added,
            "routes_updated": log.routes_updated,
            "routes_owner_changed": log.routes_owner_changed,
            "routes_unassigned": log.routes_unassigned,
            "carriers_added": log.carriers_added,
            "carriers_updated": log.carriers_updated,
            "diff": json.loads(log.diff_json or "{}"),
            "synced_at": log.synced_at.isoformat(),
        }

    return {
        "summary": {
            "carriers_total": len(carriers_payload),
            "routes_total": len(routes_payload),
            "routes_unassigned": len(unassigned_routes),
            "routes_suspended": len(suspended_routes),
            "permits_expiring_180d": len(expiring_permits),
        },
        "last_sync": _serialize_log(last_sync) if last_sync else None,
        "sync_history": [_serialize_log(log) for log in recent_logs],
        "alerts": {
            "unassigned_routes": unassigned_routes,
            "expiring_permits": expiring_permits,
            "suspended_routes": suspended_routes,
        },
        "carriers": carriers_payload,
        "routes": routes_payload,
    }
