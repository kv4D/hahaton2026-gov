"""Скрипт комплексной проверки качества и корректности заполнения всех генерируемых документов.

Запуск внутри контейнера (на уже загруженных в БД прогонах):
    docker exec hahaton2026-gov-backend-1 uv run --no-sync python /app/backend/scripts/verify_documents.py --run-id 1

Проверка всех непустых прогонов в БД + выгрузка файлов на просмотр:
    docker exec hahaton2026-gov-backend-1 uv run --no-sync python /app/backend/scripts/verify_documents.py --all --export-dir /app/storage/files/audit_export
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import shutil
import sqlite3
import sys
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
from docx import Document
from sqlmodel import Session, select

from backend.core import documents as D
from backend.db import create_db_engine
from backend.models import Carrier, CarrierCase, InspectionRun, RouteAssessment, parse_day_list

DEFAULT_DB_URL = os.environ.get("DATABASE_URL", "sqlite:////app/storage/db/app.db")
KOVAL_INN = "240100226524"


@dataclass
class AuditStats:
    checked_runs: int = 0
    checked_cases: int = 0
    checked_docs: int = 0
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def err(self, ctx: str, msg: str) -> None:
        self.errors.append(f"[FAIL] {ctx}: {msg}")

    def warn(self, ctx: str, msg: str) -> None:
        self.warnings.append(f"[WARN] {ctx}: {msg}")


def _docx_all_text(doc: Document) -> str:
    parts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                parts.append(cell.text)
    for sec in doc.sections:
        for p in sec.header.paragraphs:
            parts.append(p.text)
        for p in sec.footer.paragraphs:
            parts.append(p.text)
    return "\n".join(parts)


def _docx_has_media(raw: bytes) -> bool:
    with zipfile.ZipFile(io.BytesIO(raw)) as zf:
        return any(n.startswith("word/media/") for n in zf.namelist())


def _check_unbalanced_parens(text: str) -> list[str]:
    issues: list[str] = []
    for line in text.splitlines():
        s = line.strip()
        if not s:
            continue
        # В оригинальном бланке Минтранса подстрочные пояснения разбиты на 2 абзаца,
        # а в формулировке пп. «б» сам оригинал Минтранса содержит "(далее – Закон края)." без второй скобки
        if (
            s.startswith("(указывают")
            or s.startswith("(указывает")
            or s.startswith("к которым предъявляются")
            or s.startswith("с контролируемым лицом)")
            or "(далее – Закон края)" in s
        ):
            continue
        cleaned = re.sub(r"^\s*\d+\)\s*", "", s)
        if cleaned.count("(") != cleaned.count(")"):
            issues.append(s[:140])
    return issues


def _check_koval_leakage(
    text: str,
    carrier: Carrier,
    route_numbers: set[str],
    ctx: str,
    stats: AuditStats,
) -> None:
    if carrier.inn == KOVAL_INN:
        return
    if "Коваль" in text:
        stats.err(ctx, "Обнаружен хвост шаблона: фамилия 'Коваль' в документе другого перевозчика")
    if KOVAL_INN in text:
        stats.err(ctx, f"Обнаружен хвост шаблона: ИНН Коваля ({KOVAL_INN})")
    for koval_route in ("567/1", "618"):
        if koval_route not in route_numbers and re.search(rf"(?<!\d){re.escape(koval_route)}(?!\d)", text):
            stats.err(ctx, f"Обнаружен хвост шаблона: маршрут Коваля '{koval_route}'")


def _check_pdf(raw: bytes, ctx: str, stats: AuditStats, min_bytes: int = 10_000) -> None:
    stats.checked_docs += 1
    if not raw.startswith(b"%PDF-"):
        stats.err(ctx, "Файл не начинается с сигнатуры %PDF-")
    elif len(raw) < min_bytes:
        stats.err(ctx, f"Подозрительно маленький PDF ({len(raw)} байт)")


def audit_case(
    session: Session,
    run: InspectionRun,
    case: CarrierCase,
    stats: AuditStats,
    export_run_dir: Path | None = None,
) -> None:
    carrier = session.get(Carrier, case.carrier_id)
    assert carrier is not None
    assessments = session.exec(
        select(RouteAssessment)
        .where(RouteAssessment.carrier_case_id == case.id)
        .order_by(RouteAssessment.route_number_snapshot)
    ).all()
    route_numbers = {a.route_number_snapshot for a in assessments}
    case_tag = f"Run#{run.id} Case#{case.id} ({carrier.name}, ИНН {carrier.inn})"
    stats.checked_cases += 1

    if not case.task_number:
        stats.warn(case_tag, "Не присвоен номер задания (task_number пуст — возможно, расписание ещё не сформировано)")
    if not case.approval_date or not case.inspection_date:
        stats.warn(case_tag, "Не заполнены даты утверждения/наблюдения (в бланке будут пустые подчёркивания)")

    case_export_dir: Path | None = None
    if export_run_dir is not None:
        prefix = case.task_number or f"case_{case.id}"
        slug = D._safe_slug(carrier.name)
        case_export_dir = export_run_dir / "Дела" / f"{prefix}_{slug}"
        case_export_dir.mkdir(parents=True, exist_ok=True)

    # ------------------------------------------------------------------
    # 1. Задание (.docx)
    # ------------------------------------------------------------------
    ctx = f"{case_tag} [Задание.docx]"
    try:
        task_docx_bytes = D.render_task_docx(session, case.id)
        stats.checked_docs += 1
        if case_export_dir:
            (case_export_dir / f"Задание_{case.task_number or case.id}.docx").write_bytes(task_docx_bytes)

        doc = Document(io.BytesIO(task_docx_bytes))
        full_text = _docx_all_text(doc)

        if not _docx_has_media(task_docx_bytes):
            stats.err(ctx, "Отсутствует герб (word/media/*) — похоже, сработал fallback вместо шаблона")
        if len(doc.tables) < 2:
            stats.err(ctx, f"Ожидалось >=2 таблиц (шапка + Утверждаю), найдено {len(doc.tables)}")
        if carrier.inn not in full_text:
            stats.err(ctx, f"ИНН перевозчика {carrier.inn} не найден в Задании")
        if D._carrier_display_name(carrier) not in full_text:
            stats.err(ctx, f"Наименование '{D._carrier_display_name(carrier)}' не найдено в Задании")
        if case.task_number and case.task_number not in full_text:
            stats.err(ctx, f"Номер задания '{case.task_number}' не найден в Задании")
        if run.inspector_name not in full_text:
            stats.err(ctx, f"ФИО инспектора '{run.inspector_name}' не найдено в Задании")
        if run.approver_name not in full_text:
            stats.err(ctx, f"ФИО утверждающего '{run.approver_name}' не найдено в Задании")
        for rnum in route_numbers:
            if f"№ {rnum}" not in full_text:
                stats.err(ctx, f"Маршрут № {rnum} не указан в п. 4 Задания")

        if run.is_quarterly:
            if "10 процентов" not in full_text or "пп. «б»" not in full_text:
                stats.err(ctx, "В квартальном Задании отсутствует обязательное требование пп. «б» (10%)")
        else:
            if "10 процентов" in full_text or "пп. «б»" in full_text:
                stats.err(ctx, "В ежемесячном Задании осталось квартальное требование пп. «б» (10%)")

        if "«»" in full_text:
            stats.err(ctx, "Обнаружены пустые кавычки даты «» в Задании")
        _check_koval_leakage(full_text, carrier, route_numbers, ctx, stats)
        for bad_line in _check_unbalanced_parens(full_text):
            stats.warn(ctx, f"Непарные скобки в строке: {bad_line}")
    except Exception as exc:
        stats.err(ctx, f"Исключение при генерации/проверке: {exc}")

    # ------------------------------------------------------------------
    # 2. Задание (.pdf)
    # ------------------------------------------------------------------
    ctx = f"{case_tag} [Задание.pdf]"
    try:
        task_pdf = D.render_task_pdf(session, case.id)
        _check_pdf(task_pdf, ctx, stats)
        if case_export_dir:
            (case_export_dir / f"Задание_{case.task_number or case.id}.pdf").write_bytes(task_pdf)
    except Exception as exc:
        stats.err(ctx, f"Исключение при рендере PDF: {exc}")

    # ------------------------------------------------------------------
    # 3. Выдержка КТУ (.xlsx)
    # ------------------------------------------------------------------
    ctx = f"{case_tag} [Выдержка_КТУ.xlsx]"
    try:
        xlsx_bytes = D.render_act_excerpt_xlsx(session, case.id)
        stats.checked_docs += 1
        if case_export_dir:
            (case_export_dir / f"Выдержка_КТУ_{case.task_number or case.id}.xlsx").write_bytes(xlsx_bytes)

        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
        if wb.sheetnames != ["Выдержка КТУ", "Квартальный расчёт"]:
            stats.err(ctx, f"Неверные листы Excel: {wb.sheetnames}")
        else:
            ws1 = wb["Выдержка КТУ"]
            ws2 = wb["Квартальный расчёт"]

            s1_text = "\n".join(
                str(v) for row in ws1.iter_rows(values_only=True) for v in row if v is not None
            )
            if "К невыполненным рейсам не относятся" not in s1_text:
                stats.err(ctx, "Отсутствует официальная нижняя сноска на листе 'Выдержка КТУ'")
            _check_koval_leakage(s1_text, carrier, route_numbers, ctx, stats)

            # Сверяем суммы плана/невыполненных строк на Листе 1 с БД
            s1_planned = 0
            s1_unfulfilled = 0
            s1_routes: set[str] = set()
            for r_idx in range(4, ws1.max_row + 1):
                c_route = ws1.cell(r_idx, 3).value
                c_plan = ws1.cell(r_idx, 5).value
                c_unful = ws1.cell(r_idx, 6).value
                if c_route is not None and isinstance(c_plan, (int, float)):
                    s1_routes.add(str(c_route).strip())
                    s1_planned += int(c_plan)
                    s1_unfulfilled += int(c_unful or 0)

            db_planned = sum(a.planned_total for a in assessments)
            db_unfulfilled = sum(a.unfulfilled_m1 + a.unfulfilled_m2 + a.unfulfilled_m3 for a in assessments)
            if s1_planned != db_planned:
                stats.err(ctx, f"Сумма плана на Листе 1 ({s1_planned}) != БД ({db_planned})")
            if s1_unfulfilled != db_unfulfilled:
                stats.err(ctx, f"Сумма невыполненных на Листе 1 ({s1_unfulfilled}) != БД ({db_unfulfilled})")

            # Проверяем Лист 2 (живые формулы и все маршруты)
            s2_routes: set[str] = set()
            for r_idx in range(5, 5 + len(assessments)):
                r_val = str(ws2.cell(r_idx, 1).value or "").strip()
                s2_routes.add(r_val)
                f_plan = str(ws2.cell(r_idx, 10).value or "")
                f_unful = str(ws2.cell(r_idx, 11).value or "")
                f_pct = str(ws2.cell(r_idx, 12).value or "")
                if not (f_plan.startswith("=") and f_unful.startswith("=") and f_pct.startswith("=")):
                    stats.err(ctx, f"На Листе 2 в строке {r_idx} отсутствуют Excel-формулы: {f_plan}, {f_unful}, {f_pct}")
            if s2_routes != route_numbers:
                stats.err(ctx, f"Маршруты Листа 2 ({s2_routes}) != БД ({route_numbers})")
        wb.close()
    except Exception as exc:
        stats.err(ctx, f"Исключение при проверке Excel: {exc}")

    # ------------------------------------------------------------------
    # 4. Свод для Акта (.pdf)
    # ------------------------------------------------------------------
    ctx = f"{case_tag} [Свод_для_Акта.pdf]"
    try:
        act_pdf = D.render_act_excerpt_pdf(session, case.id)
        _check_pdf(act_pdf, ctx, stats)
        if case_export_dir:
            (case_export_dir / f"Свод_для_Акта_{case.task_number or case.id}.pdf").write_bytes(act_pdf)
    except Exception as exc:
        stats.err(ctx, f"Исключение при рендере PDF: {exc}")

    # ------------------------------------------------------------------
    # 5. Предостережение (.docx и .pdf) — только при наличии нарушений
    # ------------------------------------------------------------------
    if case.has_violations:
        ctx = f"{case_tag} [Предостережение.docx]"
        try:
            warn_docx = D.render_warning_docx(session, case.id)
            stats.checked_docs += 1
            if case_export_dir:
                (case_export_dir / f"Предостережение_{case.task_number or case.id}.docx").write_bytes(warn_docx)

            wdoc = Document(io.BytesIO(warn_docx))
            wtext = _docx_all_text(wdoc)

            if not _docx_has_media(warn_docx):
                stats.err(ctx, "Отсутствует герб (word/media/*) в Предостережении")
            if len(wdoc.tables) < 3:
                stats.err(ctx, f"Ожидалось 3 таблицы (шапка + ЕРКНМ + подпись), найдено {len(wdoc.tables)}")
            if carrier.inn not in wtext:
                stats.err(ctx, f"ИНН {carrier.inn} отсутствует в Предостережении")
            if D._carrier_display_name(carrier) not in wtext:
                stats.err(ctx, f"Наименование '{D._carrier_display_name(carrier)}' отсутствует в Предостережении")
            if "911-П" not in wtext:
                stats.err(ctx, "Отсутствует ссылка на постановление № 911-П в п. 5")

            b_routes = [a for a in assessments if a.violation_b]
            v_routes = [a for a in assessments if a.violation_v]
            d_routes = [a for a in assessments if a.violation_d]

            if b_routes and "пп. «б»" not in wtext:
                stats.err(ctx, "Есть нарушения пп. «б», но ссылка на пп. «б» отсутствует в Предостережении")
            if not b_routes and "пп. «б»" in wtext:
                stats.err(ctx, "Нет нарушений пп. «б», но ссылка на пп. «б» попала в Предостережение")
            if v_routes and "пп. «в»" not in wtext:
                stats.err(ctx, "Есть нарушения пп. «в», но ссылка на пп. «в» отсутствует в Предостережении")
            if not v_routes and "пп. «в»" in wtext:
                stats.err(ctx, "Нет нарушений пп. «в», но ссылка на пп. «в» попала в Предостережение")
            if d_routes and "пп. «д»" not in wtext:
                stats.err(ctx, "Есть нарушения пп. «д», но ссылка на пп. «д» отсутствует в Предостережении")

            for a in b_routes:
                pct_str = D._fmt_pct_ru(a.q_fail_pct)
                if f"№ {a.route_number_snapshot}" not in wtext:
                    stats.err(ctx, f"Маршрут-нарушитель пп. «б» № {a.route_number_snapshot} не указан")
                if f"({a.unfulfilled_effective})" not in wtext or f"({a.planned_total})" not in wtext:
                    stats.err(
                        ctx,
                        f"Числа рейсов по маршруту № {a.route_number_snapshot} "
                        f"({a.unfulfilled_effective}/{a.planned_total}) не найдены в Предостережении",
                    )
                if pct_str not in wtext:
                    stats.err(ctx, f"Процент срывов {pct_str} по маршруту № {a.route_number_snapshot} не найден")

            for a in v_routes:
                days_str = ",".join(str(d) for d in parse_day_list(a.glonass_missing_days))
                if f"№ {a.route_number_snapshot}" not in wtext:
                    stats.err(ctx, f"Маршрут-нарушитель ГЛОНАСС № {a.route_number_snapshot} не указан")
                if days_str and days_str not in wtext:
                    stats.err(ctx, f"Дни без ГЛОНАСС ({days_str}) по маршруту № {a.route_number_snapshot} не найдены")

            # Проверяем TBL[1] (рамка ЕРКНМ) и TBL[2] (подпись) на хвосты Коваля
            if len(wdoc.tables) >= 2:
                erknm_box = wdoc.tables[1].cell(0, 0).text
                # Если в шаблоне Коваля в рамке ЕРКНМ остался чужой учётный номер/дата — ловим!
                if re.search(r"\d{2}\.\d{2}\.202\d", erknm_box) or re.search(r"\d{10,}", erknm_box):
                    stats.warn(ctx, f"В рамке ЕРКНМ (TBL[1]) обнаружены цифры/дата из шаблона: {erknm_box.strip()!r}")

            _check_koval_leakage(wtext, carrier, route_numbers, ctx, stats)
            for bad_line in _check_unbalanced_parens(wtext):
                stats.warn(ctx, f"Непарные скобки в строке: {bad_line}")
        except Exception as exc:
            stats.err(ctx, f"Исключение при проверке Предостережения: {exc}")

        ctx_pdf = f"{case_tag} [Предостережение.pdf]"
        try:
            warn_pdf = D.render_warning_pdf(session, case.id)
            _check_pdf(warn_pdf, ctx_pdf, stats)
            if case_export_dir:
                (case_export_dir / f"Предостережение_{case.task_number or case.id}.pdf").write_bytes(warn_pdf)
        except Exception as exc:
            stats.err(ctx_pdf, f"Исключение при рендере PDF: {exc}")


def audit_run(
    session: Session,
    run: InspectionRun,
    stats: AuditStats,
    export_root: Path | None = None,
) -> None:
    cases = session.exec(
        select(CarrierCase)
        .where(CarrierCase.run_id == run.id)
        .order_by(CarrierCase.journal_seq, CarrierCase.id)
    ).all()
    if not cases:
        stats.warn(f"Run#{run.id} ({run.period_label})", "Прогон пустой (0 дел) — пропущен")
        return

    stats.checked_runs += 1
    export_run_dir: Path | None = None
    if export_root is not None:
        export_run_dir = export_root / f"run_{run.id}_{D._safe_slug(run.period_label)}"
        export_run_dir.mkdir(parents=True, exist_ok=True)

    for case in cases:
        audit_case(session, run, case, stats, export_run_dir=export_run_dir)

    # ------------------------------------------------------------------
    # 6. Сводные данные о нарушениях (.docx) по всему прогону
    # ------------------------------------------------------------------
    ctx = f"Run#{run.id} [00_Сводные_данные.docx]"
    try:
        sum_bytes = D.render_run_summary_docx(session, run.id)
        stats.checked_docs += 1
        if export_run_dir:
            (export_run_dir / "00_Сводные_данные_о_нарушениях.docx").write_bytes(sum_bytes)

        sdoc = Document(io.BytesIO(sum_bytes))
        stext = _docx_all_text(sdoc)
        if "Сводные данные о выявленных нарушениях" not in stext:
            stats.err(ctx, "Отсутствует заголовок 'Сводные данные о выявленных нарушениях'")

        for idx, case in enumerate(cases, start=1):
            carrier = session.get(Carrier, case.carrier_id)
            assert carrier is not None
            if carrier.inn not in stext:
                stats.err(ctx, f"Перевозчик #{idx} ({carrier.name}, ИНН {carrier.inn}) отсутствует в сводных данных")
            assessments = session.exec(
                select(RouteAssessment)
                .where(RouteAssessment.carrier_case_id == case.id)
                .order_by(RouteAssessment.route_number_snapshot)
            ).all()
            for a in assessments:
                if a.violation_b and D._fmt_pct_ru(a.q_fail_pct) not in stext:
                    stats.err(ctx, f"Процент {D._fmt_pct_ru(a.q_fail_pct)} по м-ту № {a.route_number_snapshot} не найден")
                if a.violation_v:
                    days = ",".join(str(d) for d in parse_day_list(a.glonass_missing_days))
                    if days and f"№ {a.route_number_snapshot} – {days}" not in stext:
                        stats.err(ctx, f"Запись ГЛОНАСС по м-ту № {a.route_number_snapshot} ({days}) не найдена")

        # Проверка шрифта 14pt Times New Roman на абзацах тела
        bad_fonts = []
        for p in sdoc.paragraphs[2:]:
            for r in p.runs:
                if r.text.strip():
                    sz = r.font.size.pt if r.font.size else None
                    if sz != 14.0 or (r.font.name and r.font.name != "Times New Roman"):
                        bad_fonts.append((r.font.name, sz, r.text[:40]))
        if bad_fonts:
            stats.warn(ctx, f"Найдены фрагменты со шрифтом != Times New Roman 14pt: {bad_fonts[:3]}")
    except Exception as exc:
        stats.err(ctx, f"Исключение при проверке Сводных данных: {exc}")

    # ------------------------------------------------------------------
    # 7. Журнал заданий (.xlsx) по всему прогону
    # ------------------------------------------------------------------
    ctx = f"Run#{run.id} [00_Журнал_заданий.xlsx]"
    try:
        j_bytes = D.render_updated_journal_xlsx(session, run.id)
        stats.checked_docs += 1
        if export_run_dir:
            (export_run_dir / "00_Журнал_заданий.xlsx").write_bytes(j_bytes)

        wb = openpyxl.load_workbook(io.BytesIO(j_bytes))
        ws = wb.active
        j_text = "\n".join(
            str(v) for row in ws.iter_rows(values_only=True) for v in row if v is not None
        )
        for case in cases:
            carrier = session.get(Carrier, case.carrier_id)
            assert carrier is not None
            if carrier.inn not in j_text:
                stats.err(ctx, f"Перевозчик {carrier.name} (ИНН {carrier.inn}) отсутствует в Журнале заданий")
        wb.close()
    except Exception as exc:
        stats.err(ctx, f"Исключение при проверке Журнала заданий: {exc}")

    # ------------------------------------------------------------------
    # 8. Управленческий отчёт (.pdf) по всему прогону
    # ------------------------------------------------------------------
    ctx = f"Run#{run.id} [00_Управленческий_отчёт.pdf]"
    try:
        an_pdf = D.render_analytics_pdf(session, run.id)
        _check_pdf(an_pdf, ctx, stats)
        if export_run_dir:
            (export_run_dir / "00_Управленческий_отчёт.pdf").write_bytes(an_pdf)
    except Exception as exc:
        stats.err(ctx, f"Исключение при рендере Управленческого отчёта: {exc}")


def _prepare_safe_db_url(db_url: str, tmp_dir: Path) -> str:
    """Делает временную копию SQLite БД, чтобы аудит не менял рабочую базу и работал с read-only mount."""
    prefix = "sqlite:///"
    if not db_url.startswith(prefix):
        return db_url
    src_path = Path(db_url[len(prefix) :])
    if not src_path.is_file():
        return db_url
    dst_path = tmp_dir / "audit_copy.db"
    # Используем shutil.copy2 (вместе с wal/shm если есть) -> безопасное чтение в read-only томе
    shutil.copy2(src_path, dst_path)
    for suffix in ("-wal", "-shm"):
        sidecar = Path(str(src_path) + suffix)
        if sidecar.is_file():
            shutil.copy2(sidecar, Path(str(dst_path) + suffix))
    return f"sqlite:///{dst_path}"


def main() -> int:
    ap = argparse.ArgumentParser(description="Аудит всех генерируемых документов Минтранса на загруженных прогонах БД")
    ap.add_argument("--db-url", default=DEFAULT_DB_URL, help="SQLite URL базы данных")
    ap.add_argument("--run-id", type=int, default=None, help="Проверить конкретный run_id")
    ap.add_argument("--all", action="store_true", help="Проверить все непустые прогоны в БД")
    ap.add_argument("--export-dir", type=str, default=None, help="Папка для выгрузки файлов на визуальную проверку")
    args = ap.parse_args()

    stats = AuditStats()
    export_root = Path(args.export_dir) if args.export_dir else None

    with tempfile.TemporaryDirectory(prefix="mintrans_audit_") as td:
        safe_url = _prepare_safe_db_url(args.db_url, Path(td))
        engine = create_db_engine(safe_url)

        with Session(engine) as session:
            if args.run_id is not None:
                run = session.get(InspectionRun, args.run_id)
                if run is None:
                    print(f"Прогон id={args.run_id} не найден в БД.")
                    return 2
                runs = [run]
            elif args.all:
                runs = list(session.exec(select(InspectionRun).order_by(InspectionRun.id)).all())
            else:
                all_runs = list(session.exec(select(InspectionRun).order_by(InspectionRun.id)).all())
                runs = []
                for r in all_runs:
                    cnt = len(session.exec(select(CarrierCase).where(CarrierCase.run_id == r.id)).all())
                    if cnt > 0:
                        runs.append(r)

            print(f"БД: {args.db_url}")
            print(f"К проверке прогонов: {len(runs)} -> {[f'#{r.id} ({r.period_label})' for r in runs]}")
            for r in runs:
                audit_run(session, r, stats, export_root=export_root)

        engine.dispose()

    print("=" * 80)
    print(
        f"ИТОГО ПРОВЕРЕНО: прогонов={stats.checked_runs}, дел={stats.checked_cases}, "
        f"документов={stats.checked_docs}"
    )
    print(f"ОШИБКИ (FAIL): {len(stats.errors)}")
    print(f"ПРЕДУПРЕЖДЕНИЯ (WARN): {len(stats.warnings)}")
    if stats.errors:
        print("\n--- ОШИБКИ ---")
        for e in stats.errors:
            print(e)
    if stats.warnings:
        print("\n--- ПРЕДУПРЕЖДЕНИЯ (первые 30) ---")
        for w in stats.warnings[:30]:
            print(w)
        if len(stats.warnings) > 30:
            print(f"... и ещё {len(stats.warnings) - 30} предупреждений")
    if export_root:
        print(f"\nФайлы выгружены для ручной проверки в: {export_root}")

    return 1 if stats.errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
