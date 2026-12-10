import asyncio
import io
import json
import tempfile
import unittest
import zipfile
from pathlib import Path
from typing import Any
from urllib.parse import urlencode

from sqlmodel import Session

from backend.api import create_app
from backend.db import create_db_and_tables, create_db_engine

REPO_ROOT = Path(__file__).resolve().parents[2]
CASE_DOCS_DIR = REPO_ROOT / "docs" / "Министерство транспорта кейс2"
REGISTRY_FILE = CASE_DOCS_DIR / "reestr_mezhmun_marshrut_24.xlsx"
KTU_DIR = CASE_DOCS_DIR / "Сведения о перевозчиках" / "месячные"
KTU_APRIL = KTU_DIR / "за месяц (Апрель).xlsm"
KTU_MAY = KTU_DIR / "за месяц (Май).xlsm"
KTU_JUNE = KTU_DIR / "за месяц (Июнь).xlsm"
JOURNAL_FILE = CASE_DOCS_DIR / "К кейсу 2 — Журнал заданий.xlsx"
CONTROL_PLAN_FILE = CASE_DOCS_DIR / "Приложение 1 Перечень контролируемых лиц.docx"


def _encode_multipart(
    fields: list[tuple[str, str]],
    files: list[tuple[str, str, bytes, str]],
    boundary: str = "----AntigravityBoundary7MA4YWxkTrZu0gW",
) -> tuple[bytes, str]:
    """Собирает multipart/form-data тело для ASGI-тестов без внешних HTTP-зависимостей."""
    parts: list[bytes] = []
    for name, value in fields:
        parts.append(
            f"--{boundary}\r\n"
            f'Content-Disposition: form-data; name="{name}"\r\n\r\n'
            f"{value}\r\n".encode("utf-8")
        )
    for field_name, filename, content, content_type in files:
        header = (
            f"--{boundary}\r\n"
            f'Content-Disposition: form-data; name="{field_name}"; filename="{filename}"\r\n'
            f"Content-Type: {content_type}\r\n\r\n"
        ).encode("utf-8")
        parts.append(header + content + b"\r\n")
    parts.append(f"--{boundary}--\r\n".encode("utf-8"))
    return b"".join(parts), f"multipart/form-data; boundary={boundary}"


class AsgiHelper:
    """Минимальный синхронный ASGI-клиент для прямого тестирования FastAPI-приложения."""

    def __init__(self, app: Any) -> None:
        self.app = app

    def request_raw(
        self,
        method: str,
        path: str,
        *,
        params: dict[str, Any] | None = None,
        json_body: Any = None,
        body: bytes = b"",
        headers: dict[str, str] | None = None,
    ) -> tuple[int, dict[str, str], bytes]:
        req_headers = {k.lower(): v for k, v in (headers or {}).items()}
        if json_body is not None:
            body = json.dumps(json_body, ensure_ascii=False).encode("utf-8")
            req_headers.setdefault("content-type", "application/json")

        query_string = urlencode(params or {}, doseq=True).encode("utf-8")
        raw_headers = [(k.encode("latin-1"), v.encode("latin-1")) for k, v in req_headers.items()]
        raw_headers.append((b"content-length", str(len(body)).encode("latin-1")))

        scope = {
            "type": "http",
            "asgi": {"version": "3.0"},
            "http_version": "1.1",
            "method": method.upper(),
            "scheme": "http",
            "path": path,
            "raw_path": path.encode("utf-8"),
            "query_string": query_string,
            "headers": raw_headers,
            "client": ("127.0.0.1", 12345),
            "server": ("testserver", 80),
        }

        sent = False
        status_code = 500
        resp_chunks: list[bytes] = []
        resp_headers: dict[str, str] = {}

        async def receive() -> dict[str, Any]:
            nonlocal sent
            if not sent:
                sent = True
                return {"type": "http.request", "body": body, "more_body": False}
            return {"type": "http.disconnect"}

        async def send(message: dict[str, Any]) -> None:
            nonlocal status_code
            if message["type"] == "http.response.start":
                status_code = message["status"]
                for hk, hv in message.get("headers", []):
                    resp_headers[hk.decode("latin-1").lower()] = hv.decode("latin-1")
            elif message["type"] == "http.response.body":
                resp_chunks.append(message.get("body", b""))

        asyncio.run(self.app(scope, receive, send))
        return status_code, resp_headers, b"".join(resp_chunks)

    def request(
        self,
        method: str,
        path: str,
        *,
        params: dict[str, Any] | None = None,
        json_body: Any = None,
        body: bytes = b"",
        headers: dict[str, str] | None = None,
    ) -> tuple[int, dict[str, Any] | str]:
        status_code, resp_headers, raw = self.request_raw(
            method,
            path,
            params=params,
            json_body=json_body,
            body=body,
            headers=headers,
        )
        if "application/json" in resp_headers.get("content-type", ""):
            return status_code, json.loads(raw.decode("utf-8"))
        return status_code, raw.decode("utf-8", errors="replace")


class ApiEndToEndTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self._tmpdir = tempfile.TemporaryDirectory()
        self.tmp_path = Path(self._tmpdir.name)
        self.engine = create_db_engine(f"sqlite:///{self.tmp_path / 'api.db'}")
        create_db_and_tables(self.engine)
        self.app = create_app(
            db_engine=self.engine,
            files_dir=self.tmp_path / "files",
            default_registry_path=REGISTRY_FILE,
            auto_load_registry=False,
        )
        self.client = AsgiHelper(self.app)

    def tearDown(self) -> None:
        self.engine.dispose()
        self._tmpdir.cleanup()

    def test_health_and_registry_upload_sync_and_carrier_patch(self) -> None:
        status, data = self.client.request("GET", "/api/health")
        self.assertEqual(status, 200)
        self.assertEqual(data["status"], "ok")

        # 1. Загружаем Реестр через multipart POST /api/registry/upload
        body, ctype = _encode_multipart(
            fields=[],
            files=[
                (
                    "file",
                    REGISTRY_FILE.name,
                    REGISTRY_FILE.read_bytes(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            ],
        )
        status, upload_res = self.client.request(
            "POST",
            "/api/registry/upload",
            body=body,
            headers={"content-type": ctype},
        )
        self.assertEqual(status, 200, upload_res)
        self.assertEqual(upload_res["status"], "updated")
        self.assertEqual(upload_res["routes_total"], 56)
        self.assertEqual(upload_res["carriers_added"], 21)

        # 2. Повторный sync по запросу — статус unchanged (по SHA-256)
        status, sync_res = self.client.request("POST", "/api/registry/sync")
        self.assertEqual(status, 200, sync_res)
        self.assertEqual(sync_res["status"], "unchanged")

        # 3. Проверяем GET /api/registry и правку full_name перевозчика
        status, reg = self.client.request("GET", "/api/registry")
        self.assertEqual(status, 200)
        self.assertEqual(reg["summary"]["routes_total"], 56)
        self.assertEqual(reg["summary"]["routes_unassigned"], 4)

        mintrans = next(c for c in reg["carriers"] if c["inn"] == "2455030482")
        status, patched = self.client.request(
            "PATCH",
            f"/api/carriers/{mintrans['id']}",
            json_body={"full_name": "ООО «Минусинская транспортная компания»"},
        )
        self.assertEqual(status, 200, patched)
        self.assertEqual(patched["full_name"], "ООО «Минусинская транспортная компания»")

    def test_run_upload_without_registry_file_hitl_tariff_and_analytics(self) -> None:
        # Сначала синхронизируем Реестр в БД
        status, _ = self.client.request("POST", "/api/registry/sync")
        self.assertEqual(status, 200)

        # Загружаем 3 файла КТУ + Журнал БЕЗ повторной загрузки Реестра!
        body, ctype = _encode_multipart(
            fields=[("period_label", "Q2 2026 (Апрель–Июнь)")],
            files=[
                ("ktu_files", KTU_APRIL.name, KTU_APRIL.read_bytes(), "application/vnd.ms-excel.sheet.macroEnabled.12"),
                ("ktu_files", KTU_MAY.name, KTU_MAY.read_bytes(), "application/vnd.ms-excel.sheet.macroEnabled.12"),
                ("ktu_files", KTU_JUNE.name, KTU_JUNE.read_bytes(), "application/vnd.ms-excel.sheet.macroEnabled.12"),
                ("journal_file", JOURNAL_FILE.name, JOURNAL_FILE.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
            ],
        )
        status, run_res = self.client.request(
            "POST",
            "/api/runs/upload",
            body=body,
            headers={"content-type": ctype},
        )
        self.assertEqual(status, 200, run_res)
        run_id = run_res["run"]["id"]
        self.assertEqual(run_res["cases_created"], 20)
        self.assertEqual(run_res["assessments_created"], 50)
        self.assertEqual(len(run_res["unmatched_rows"]), 1)

        # Список дел с фильтром only_attention -> ровно 3 дела (Юрьева, Сергеев, Автоколонна 1967)
        status, attn_cases = self.client.request(
            "GET",
            f"/api/runs/{run_id}/cases",
            params={"only_attention": "true"},
        )
        self.assertEqual(status, 200)
        self.assertEqual(len(attn_cases["items"]), 3)

        # Карточка ИП Юрьевой (612: 19/182 = 10.4%)
        yurieva_summary = next(
            c for c in attn_cases["items"] if c["carrier"]["inn"] == "241901869600"
        )
        yurieva_id = yurieva_summary["id"]
        status, card = self.client.request("GET", f"/api/cases/{yurieva_id}")
        self.assertEqual(status, 200)
        self.assertTrue(card["has_violations"])
        self.assertIn("612", card["erknm_excerpt_text"])

        route_612 = next(r for r in card["routes"] if r["route_number"] == "612")
        self.assertEqual(route_612["q_fail_pct"], 10.4)
        self.assertTrue(route_612["is_borderline"])

        # HITL: инспектор снимает 2 рейса по уважительной причине -> 17/182 = 9.3% -> нарушений нет!
        status, updated_card = self.client.request(
            "PATCH",
            f"/api/cases/{yurieva_id}/hitl",
            json_body={
                "hitl_status": "overridden",
                "hitl_note": "Подтверждено перекрытие дороги по справке ГИБДД",
                "route_updates": [
                    {
                        "assessment_id": route_612["id"],
                        "excused_trips_hitl": 2,
                        "excused_reason": "Перекрытие трассы Р-255",
                    }
                ],
            },
        )
        self.assertEqual(status, 200, updated_card)
        self.assertEqual(updated_card["hitl_status"], "overridden")
        self.assertFalse(updated_card["has_violations"])
        updated_612 = next(r for r in updated_card["routes"] if r["route_number"] == "612")
        self.assertEqual(updated_612["q_fail_pct"], 9.3)
        self.assertFalse(updated_612["violation_b"])

        # Проверка тарифного письма (пп. 'д') на деле Куницина (580/1)
        status, all_cases = self.client.request("GET", f"/api/runs/{run_id}/cases")
        kunitsin = next(c for c in all_cases["items"] if c["carrier"]["inn"] == "246111483147")
        t_body, t_ctype = _encode_multipart(
            fields=[
                (
                    "text",
                    "Вх. № 83-1024 от 05.05.2026. Уведомление об изменении тарифа "
                    "по маршруту № 580/1 с 18.05.2026.",
                ),
                ("apply_to_case", "true"),
            ],
            files=[],
        )
        status, tariff_res = self.client.request(
            "POST",
            f"/api/cases/{kunitsin['id']}/tariff-letter",
            body=t_body,
            headers={"content-type": t_ctype},
        )
        self.assertEqual(status, 200, tariff_res)
        self.assertTrue(tariff_res["analysis"]["violation_d"])
        self.assertEqual(tariff_res["analysis"]["shortfall_days"], 2)
        self.assertEqual(tariff_res["case"]["violation_d_count"], 1)

        # Проверка загрузки PDF-уведомления об изменении тарифа (через pypdf)
        from backend.core.documents import _compile_typst

        pdf_notice_bytes = _compile_typst(
            '#set text(font: "Times New Roman", size: 12pt, lang: "ru")\n'
            "Вх. № 83-2048 от 05.05.2026.\n\n"
            "Уведомление об изменении тарифов на регулярные перевозки по маршруту № 580/1 "
            "с 18.05.2026 в соответствии с Приказом от 20.03.2025 № 83-9н."
        )
        pdf_body, pdf_ctype = _encode_multipart(
            fields=[("apply_to_case", "false")],
            files=[("file", "tariff_notice.pdf", pdf_notice_bytes, "application/pdf")],
        )
        status, pdf_tariff_res = self.client.request(
            "POST",
            f"/api/cases/{kunitsin['id']}/tariff-letter",
            body=pdf_body,
            headers={"content-type": pdf_ctype},
        )
        self.assertEqual(status, 200, pdf_tariff_res)
        self.assertTrue(pdf_tariff_res["analysis"]["violation_d"])
        self.assertEqual(pdf_tariff_res["analysis"]["shortfall_days"], 2)
        self.assertIn("580/1", pdf_tariff_res["analysis"]["route_numbers"])

        # Проверка защиты от выдачи Предостережения для перевозчика без нарушений (HTTP 409)
        nikitin_clean = next(c for c in all_cases["items"] if c["carrier"]["inn"] == "246300046600")
        for path in (
            f"/api/cases/{nikitin_clean['id']}/preview/warning_pdf",
            f"/api/cases/{nikitin_clean['id']}/download/warning_docx",
            f"/api/cases/{nikitin_clean['id']}/download/warning_pdf",
        ):
            w_status, _ = self.client.request("GET", path)
            self.assertEqual(w_status, 409, path)

        # Проверка аналитики прогона (включая дневной лист Край!)
        status, analytics = self.client.request("GET", f"/api/runs/{run_id}/analytics")
        self.assertEqual(status, 200, analytics)
        self.assertEqual(analytics["kpis"]["total_cases"], 20)
        self.assertIn("daily_krai", analytics)
        self.assertEqual(len(analytics["daily_krai"]["weekday_profile"]), 7)

    def test_demo_q2_endpoint_and_runs_listing(self) -> None:
        status, demo = self.client.request("POST", "/api/runs/demo-q2")
        self.assertEqual(status, 200, demo)
        self.assertEqual(demo["cases_created"], 20)
        self.assertEqual(demo["assessments_created"], 50)
        self.assertEqual(demo["run"]["period_label"], "Q2 2026 (Апрель–Июнь)")

        status, runs = self.client.request("GET", "/api/runs")
        self.assertEqual(status, 200)
        self.assertEqual(len(runs["items"]), 1)

        run_id = demo["run"]["id"]

        # Авторасписание рабочих дат Пн–Пт
        status, sched = self.client.request(
            "POST",
            f"/api/runs/{run_id}/schedule",
            json_body={
                "approval_date": "2026-08-04",
                "start_date": "2026-08-05",
                "end_date": "2026-08-14",
                "start_seq": 89,
            },
        )
        self.assertEqual(status, 200, sched)
        self.assertEqual(sched["scheduled_count"], 20)

        # Берём дело Коваля и проверяем PDF-превью, скачивание DOCX/XLSX и warning_text
        status, all_cases = self.client.request("GET", f"/api/runs/{run_id}/cases")
        koval = next(c for c in all_cases["items"] if c["carrier"]["inn"] == "240100226524")
        nikitin = next(c for c in all_cases["items"] if c["carrier"]["inn"] == "246300046600")

        status, koval_card = self.client.request("GET", f"/api/cases/{koval['id']}")
        self.assertEqual(status, 200)
        self.assertIn("911-П", koval_card["warning_text"])

        status, hdrs, pdf_bytes = self.client.request_raw("GET", f"/api/cases/{koval['id']}/preview/task_pdf")
        self.assertEqual(status, 200)
        self.assertIn("application/pdf", hdrs["content-type"])
        self.assertTrue(pdf_bytes.startswith(b"%PDF-"))

        status, hdrs, xlsx_bytes = self.client.request_raw("GET", f"/api/cases/{koval['id']}/download/act_excerpt_xlsx")
        self.assertEqual(status, 200)
        self.assertTrue(xlsx_bytes.startswith(b"PK"))

        status, hdrs, an_pdf = self.client.request_raw("GET", f"/api/runs/{run_id}/analytics.pdf")
        self.assertEqual(status, 200)
        self.assertTrue(an_pdf.startswith(b"%PDF-"))

        # Экспорт .zip для 2 выбранных дел
        status, hdrs, zip_bytes = self.client.request_raw(
            "GET",
            f"/api/runs/{run_id}/export.zip",
            params={"case_ids": [koval["id"], nikitin["id"]]},
        )
        self.assertEqual(status, 200)
        self.assertIn("application/zip", hdrs["content-type"])
        with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
            names = zf.namelist()
            self.assertIn("00_Журнал_заданий.xlsx", names)
            self.assertIn("00_Сводные_данные_о_нарушениях.docx", names)
            self.assertIn("00_Управленческий_отчёт.pdf", names)

        # Применение Приложения 1 (.docx) -> выбирает 9 перевозчиков и ставит рабочие даты 04.08–13.08
        p_body, p_ctype = _encode_multipart(
            fields=[("start_seq", "89")],
            files=[
                (
                    "file",
                    CONTROL_PLAN_FILE.name,
                    CONTROL_PLAN_FILE.read_bytes(),
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
            ],
        )
        status, plan_res = self.client.request(
            "POST",
            f"/api/runs/{run_id}/apply-plan",
            body=p_body,
            headers={"content-type": p_ctype},
        )
        self.assertEqual(status, 200, plan_res)
        self.assertEqual(len(plan_res["matched_case_ids"]), 9)
        self.assertEqual(plan_res["missing_inns"], [])
        self.assertEqual(plan_res["start_date"], "2026-08-04")
        self.assertEqual(plan_res["end_date"], "2026-08-13")

        # Скачивание сводного .docx по 9 выбранным делам
        status, _, sum_bytes = self.client.request_raw(
            "GET",
            f"/api/runs/{run_id}/summary.docx",
            params={"case_ids": plan_res["matched_case_ids"]},
        )
        self.assertEqual(status, 200)
        self.assertTrue(sum_bytes.startswith(b"PK"))

        # План сохраняется на прогоне -> GET /api/runs возвращает plan_case_ids,
        # а journal.xlsx БЕЗ case_ids выгружает ровно 9 дел по плану без пустых дат и дублей
        status, runs_after_plan = self.client.request("GET", "/api/runs")
        self.assertEqual(status, 200)
        run_info = next(r for r in runs_after_plan["items"] if r["id"] == run_id)
        self.assertEqual(len(run_info.get("plan_case_ids", [])), 9)

        status, _, journal_bytes = self.client.request_raw(
            "GET", f"/api/runs/{run_id}/journal.xlsx"
        )
        self.assertEqual(status, 200)
        import openpyxl

        wb = openpyxl.load_workbook(io.BytesIO(journal_bytes))
        ws = wb.active
        appended_nums = [ws.cell(r, 3).value for r in range(13, 25) if ws.cell(r, 3).value]
        self.assertEqual(len(appended_nums), 9, appended_nums)
        self.assertEqual(appended_nums[0], "089НР")
        self.assertEqual(appended_nums[-1], "097НР")
        for r in range(13, 22):
            self.assertIsNotNone(ws.cell(r, 2).value)
            self.assertIsNotNone(ws.cell(r, 7).value)
            self.assertGreaterEqual(ws.row_dimensions[r].height or 0, 63.0)
        wb.close()

        # В списке всех 20 дел прогона нет дублей номеров заданий
        status, all_cases_after = self.client.request("GET", f"/api/runs/{run_id}/cases")
        self.assertEqual(status, 200)
        all_tnums = [c["task_number"] for c in all_cases_after["items"]]
        self.assertEqual(len(all_tnums), len(set(all_tnums)), all_tnums)

        # Демо Q3 и сравнение Q2 -> Q3
        status, demo_q3 = self.client.request("POST", "/api/runs/demo-q3")
        self.assertEqual(status, 200, demo_q3)
        q3_id = demo_q3["run"]["id"]

        status, cmp = self.client.request(
            "GET",
            "/api/runs/compare",
            params={"run_a": run_id, "run_b": q3_id},
        )
        self.assertEqual(status, 200, cmp)
        self.assertEqual(cmp["summary"]["carriers_compared"], 20)
        self.assertIn("Сравнение", cmp["narrative"])


if __name__ == "__main__":
    unittest.main()
