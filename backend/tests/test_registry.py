import shutil
import tempfile
import unittest
from pathlib import Path

import openpyxl
from sqlmodel import Session, select

from backend.core.parser import ingest_inspection_run
from backend.core.registry import (
    bootstrap_registry_if_empty,
    get_registry_snapshot,
    sync_registry_from_file,
)
from backend.db import create_db_and_tables, create_db_engine
from backend.models import Carrier, RegistrySyncLog, Route

REPO_ROOT = Path(__file__).resolve().parents[2]
CASE_DOCS_DIR = REPO_ROOT / "docs" / "Министерство транспорта кейс2"
REGISTRY_FILE = CASE_DOCS_DIR / "reestr_mezhmun_marshrut_24.xlsx"
KTU_DIR = CASE_DOCS_DIR / "Сведения о перевозчиках" / "месячные"
KTU_APRIL = KTU_DIR / "за месяц (Апрель).xlsm"
KTU_MAY = KTU_DIR / "за месяц (Май).xlsm"
KTU_JUNE = KTU_DIR / "за месяц (Июнь).xlsm"


class RegistrySyncTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self._tmpdir = tempfile.TemporaryDirectory()
        self.db_path = Path(self._tmpdir.name) / "registry.db"
        self.engine = create_db_engine(f"sqlite:///{self.db_path}")
        create_db_and_tables(self.engine)

    def tearDown(self) -> None:
        self.engine.dispose()
        self._tmpdir.cleanup()

    def test_initial_sync_and_idempotent_hash_skip(self) -> None:
        with Session(self.engine) as session:
            first = sync_registry_from_file(session, REGISTRY_FILE)
            self.assertEqual(first.status, "updated")
            self.assertEqual(first.routes_total, 56)
            self.assertEqual(first.routes_added, 56)
            self.assertEqual(first.carriers_added, 21)
            self.assertEqual(first.routes_unassigned, 4)

            # Повторный вызов с тем же файлом пропускает перезапись по sha256
            second = sync_registry_from_file(session, REGISTRY_FILE)
            self.assertEqual(second.status, "unchanged")
            self.assertEqual(second.routes_added, 0)
            self.assertEqual(second.routes_updated, 0)

            logs = session.exec(select(RegistrySyncLog)).all()
            self.assertEqual(len(logs), 2)

            snapshot = get_registry_snapshot(session)
            self.assertEqual(snapshot["summary"]["routes_total"], 56)
            self.assertEqual(snapshot["summary"]["carriers_total"], 21)
            self.assertEqual(snapshot["summary"]["routes_unassigned"], 4)
            self.assertIsNotNone(snapshot["last_sync"])

    def test_sync_detects_owner_change_new_route_and_preserves_manual_full_name(self) -> None:
        with Session(self.engine) as session:
            sync_registry_from_file(session, REGISTRY_FILE)

            # Инспектор вручную уточнил официальное полное наименование ООО "МИНТРАНСКОМ"
            mintrans = session.exec(
                select(Carrier).where(Carrier.inn == "2455030482")
            ).one()
            mintrans.full_name = "ООО «Минусинская транспортная компания»"
            session.add(mintrans)
            session.commit()

            # Готовим модифицированную копию Реестра: меняем владельца на одном маршруте и добавляем новый маршрут 999
            modified_path = Path(self._tmpdir.name) / "reestr_updated.xlsx"
            shutil.copy(REGISTRY_FILE, modified_path)
            wb = openpyxl.load_workbook(modified_path)
            ws = wb["Реестр"]

            # Находим строку маршрута 514 (сейчас без владельца) и назначаем ему ИП Сергеева (032101531434)
            target_row = None
            for r in range(4, ws.max_row + 1):
                if str(ws.cell(r, 2).value).strip() == "514":
                    target_row = r
                    break
            assert target_row is not None
            ws.cell(target_row, 14).value = "ИП Сергеев М.А."
            ws.cell(target_row, 15).value = "Сергеев Михаил Александрович"
            ws.cell(target_row, 17).value = "032101531434"

            # Добавляем новый маршрут 999 НР на существующего перевозчика 2455030482
            new_row = ws.max_row + 1
            ws.cell(new_row, 1).value = "999"
            ws.cell(new_row, 2).value = "999"
            ws.cell(new_row, 3).value = "город Красноярск – тестовый маршрут"
            ws.cell(new_row, 8).value = "регулярные перевозки по нерегулируемым тарифам"
            ws.cell(new_row, 14).value = 'ООО "МИНТРАНСКОМ"'
            ws.cell(new_row, 17).value = "2455030482"
            wb.save(modified_path)
            wb.close()

            upd = sync_registry_from_file(session, modified_path)
            self.assertEqual(upd.status, "updated")
            self.assertEqual(upd.routes_added, 1)
            self.assertEqual(upd.routes_owner_changed, 1)
            self.assertEqual(upd.routes_unassigned, 3)
            self.assertEqual(upd.diff["added_routes"], ["999"])
            self.assertEqual(upd.diff["owner_changed"][0]["route_number"], "514")

            # Проверяем, что ручное полное наименование сохранилось
            session.refresh(mintrans)
            self.assertEqual(mintrans.full_name, "ООО «Минусинская транспортная компания»")

            # Новый маршрут появился в БД
            route_999 = session.exec(
                select(Route).where(Route.route_number_norm == "999")
            ).first()
            self.assertIsNotNone(route_999)

    def test_bootstrap_loads_only_when_db_empty_and_run_works_without_registry_file(self) -> None:
        with Session(self.engine) as session:
            boot1 = bootstrap_registry_if_empty(session, REGISTRY_FILE)
            self.assertIsNotNone(boot1)
            assert boot1 is not None
            self.assertEqual(boot1.status, "updated")

            # Второй вызов bootstrap ничего не делает, т.к. маршруты уже в БД
            boot2 = bootstrap_registry_if_empty(session, REGISTRY_FILE)
            self.assertIsNone(boot2)

            # Теперь создаём квартальный прогон БЕЗ передачи registry_path — берётся актуальный Реестр из БД
            ingest = ingest_inspection_run(
                session=session,
                registry_path=None,
                ktu_paths=[KTU_APRIL, KTU_MAY, KTU_JUNE],
            )
            self.assertEqual(ingest.cases_created, 20)
            self.assertEqual(ingest.assessments_created, 50)
            self.assertEqual(len(ingest.unmatched_rows), 1)


if __name__ == "__main__":
    unittest.main()
