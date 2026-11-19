from __future__ import annotations

import io
import json
import tempfile
import threading
import unittest
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from horoshop_sets import (
    ArticleMappings,
    CatalogIndex,
    Credentials,
    HoroshopSetsError,
    PRICE_BASE_CURRENT,
    PlanItem,
    STATUS_SCHEDULED,
    STATUS_SCHEDULE_ERROR,
    SetRow,
    Settings,
    StateStore,
    build_state_excel,
    format_iso_datetime,
    local_now,
    parse_excel_sets,
    parse_schedule_datetime,
    prepare_plan,
    validate_schedule_window,
)
from sets_scheduler import SetScheduler
import sets_server


class FakeClock:
    def __init__(self, initial: datetime):
        self.current = initial

    def __call__(self) -> datetime:
        return self.current

    def advance(self, **kwargs: int) -> datetime:
        self.current = self.current + timedelta(**kwargs)
        return self.current


class FakeHoroshopClient:
    instances: list["FakeHoroshopClient"] = []

    def __init__(self, settings: Settings, credentials: Credentials):
        self.settings = settings
        self.credentials = credentials
        self.catalog_products: list[dict] = []
        self.imported_batches: list[list[dict]] = []
        self.removed_batches: list[list[str]] = []
        self.export_calls = 0
        self.fail_import: Exception | None = None
        self.fail_remove: Exception | None = None
        self.fail_catalog: Exception | None = None
        self.remove_not_found_articles: set[str] = set()
        self.import_error_articles: dict[str, str] = {}
        FakeHoroshopClient.instances.append(self)

    def export_catalog(self) -> list[dict]:
        self.export_calls += 1
        if self.fail_catalog is not None:
            raise self.fail_catalog
        return list(self.catalog_products)

    def import_sets(self, items: list[dict]) -> dict:
        self.imported_batches.append(list(items))
        if self.fail_import is not None:
            raise self.fail_import
        log_entries = []
        for item in items:
            art = item["article"]
            if art in self.import_error_articles:
                log_entries.append({"article": art, "info": [{"code": 1, "message": self.import_error_articles[art]}]})
            else:
                log_entries.append({"article": art, "info": [{"code": 0, "message": "Imported OK"}]})
        return {"status": "OK", "response": {"log": log_entries}}

    def remove_sets(self, articles: list[str]) -> dict:
        self.removed_batches.append(list(articles))
        if self.fail_remove is not None:
            raise self.fail_remove
        log_entries = []
        for art in articles:
            if art in self.remove_not_found_articles:
                log_entries.append({"article": art, "deleted": False, "message": "Набор не найден"})
            else:
                log_entries.append({"article": art, "deleted": True, "message": "Removed OK"})
        return {"status": "OK", "response": {"log": log_entries}}


@contextmanager
def isolated_server_env(catalog_products: list[dict], mappings: ArticleMappings | None = None):
    FakeHoroshopClient.instances.clear()
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)
        state_file = tmp_path / "data" / "sets_state.json"
        mappings_file = tmp_path / "data" / "article_mappings.json"
        config_file = tmp_path / "config.json"
        config_file.write_text(
            json.dumps(
                {
                    "server": {"host": "127.0.0.1", "port": 8093, "state_file": str(state_file)},
                    "horoshop": {
                        "domain": "https://shop.example.com",
                        "login": "api_user",
                        "password": "api_password",
                        "currency": "UAH",
                        "title": "Разом дешевше",
                        "batch_size": 50,
                    },
                    "scheduler": {"enabled": True, "poll_seconds": 15},
                }
            ),
            encoding="utf-8",
        )
        store = StateStore(state_file)
        active_mappings = mappings or ArticleMappings.empty()

        def factory(settings: Settings, creds: Credentials) -> FakeHoroshopClient:
            client = FakeHoroshopClient(settings, creds)
            client.catalog_products = list(catalog_products)
            return client

        orig_cfg = sets_server.CONFIG_FILE
        orig_map = sets_server.MAPPINGS_FILE
        orig_settings = sets_server.settings
        orig_store = sets_server.state_store
        orig_mtime = sets_server._last_config_mtime

        sets_server.CONFIG_FILE = config_file
        sets_server.MAPPINGS_FILE = mappings_file
        sets_server.settings = None
        sets_server.state_store = None
        sets_server._last_config_mtime = 0.0

        try:
            with patch.object(sets_server, "HoroshopClient", side_effect=factory), \
                 patch.object(sets_server, "stored_mappings", return_value=active_mappings):
                yield tmp_path, store, factory
        finally:
            sets_server.CONFIG_FILE = orig_cfg
            sets_server.MAPPINGS_FILE = orig_map
            sets_server.settings = orig_settings
            sets_server.state_store = orig_store
            sets_server._last_config_mtime = orig_mtime


class SchedulingTests(unittest.TestCase):
    def excel_bytes(self, rows: list[tuple]) -> bytes:
        wb = Workbook()
        ws = wb.active
        for r in rows:
            ws.append(r)
        buf = io.BytesIO()
        wb.save(buf)
        wb.close()
        return buf.getvalue()

    def test_parse_schedule_datetime_formats_and_date_only_boundaries(self) -> None:
        dt_ua = parse_schedule_datetime("25.11.2026 09:30", is_end=False)
        self.assertIsNotNone(dt_ua)
        self.assertEqual((dt_ua.year, dt_ua.month, dt_ua.day, dt_ua.hour, dt_ua.minute), (2026, 11, 25, 9, 30))
        self.assertIsNotNone(dt_ua.tzinfo)

        dt_iso = parse_schedule_datetime("2026-11-25T14:45", is_end=False)
        self.assertEqual((dt_iso.hour, dt_iso.minute), (14, 45))

        dt_start_date = parse_schedule_datetime("25.11.2026", is_end=False)
        self.assertEqual((dt_start_date.hour, dt_start_date.minute, dt_start_date.second), (0, 0, 0))

        dt_end_date = parse_schedule_datetime("25.11.2026", is_end=True)
        self.assertEqual((dt_end_date.hour, dt_end_date.minute, dt_end_date.second), (23, 59, 59))

        pure_date_end = parse_schedule_datetime(date(2026, 12, 1), is_end=True)
        self.assertEqual((pure_date_end.hour, pure_date_end.minute, pure_date_end.second), (23, 59, 59))

        excel_dt_date_only_fmt = parse_schedule_datetime(
            datetime(2026, 12, 5, 0, 0, 0),
            is_end=True,
            cell_number_format="dd.mm.yyyy",
        )
        self.assertEqual((excel_dt_date_only_fmt.hour, excel_dt_date_only_fmt.minute, excel_dt_date_only_fmt.second), (23, 59, 59))

        excel_dt_with_time = parse_schedule_datetime(
            datetime(2026, 12, 5, 0, 0, 0),
            is_end=True,
            cell_number_format="dd.mm.yyyy hh:mm",
        )
        self.assertEqual((excel_dt_with_time.hour, excel_dt_with_time.minute), (0, 0))

        with self.assertRaisesRegex(ValueError, "некоректний формат дати"):
            parse_schedule_datetime("завтра ввечері")

    def test_validate_schedule_window_rules(self) -> None:
        now = datetime(2026, 11, 20, 12, 0).astimezone()
        past = now - timedelta(hours=1)
        future1 = now + timedelta(days=1)
        future2 = now + timedelta(days=2)

        with self.assertRaisesRegex(ValueError, "пізнішою за дату початку"):
            validate_schedule_window(future2, future1, now=now)

        with self.assertRaisesRegex(ValueError, "не може бути в минулому"):
            validate_schedule_window(None, past, now=now)

        s, e = validate_schedule_window(past, future1, now=now)
        self.assertEqual(s, past)
        self.assertEqual(e, future1)

    def test_excel_schedule_parsing_defaults_delete_header_and_export_roundtrip(self) -> None:
        now = datetime(2026, 11, 20, 10, 0).astimezone()
        def_start = now + timedelta(days=1)
        def_end = now + timedelta(days=5)

        wb = Workbook()
        ws = wb.active
        ws.append([
            "Артикул набору (необов'язково)",
            "Артикули відображення товарів",
            "Кінцева ціна",
            "Видалити (Так)",
            "Знижка %",
            "База розрахунку (Ціна / РРЦ)",
            "Дата початку акції",
            "Дата видалення (завершення)",
        ])
        ws.append(["SET-ROW-DATES", "A; B", None, "", 10, "Ціна", "26.11.2026 09:00", "28.11.2026"])
        ws.append(["SET-DEF-DATES", "A; C", "250", "", None, "", "", ""])
        ws.append(["SET-CELL-DATES", "B; C", "300", "", None, "", datetime(2026, 11, 27, 0, 0), datetime(2026, 11, 29, 0, 0)])
        ws.cell(row=4, column=7).number_format = "dd.mm.yyyy hh:mm"
        ws.cell(row=4, column=8).number_format = "dd.mm.yyyy"
        ws.append(["SET-DEL", None, None, "Так", None, "", "", ""])
        buf = io.BytesIO()
        wb.save(buf)
        wb.close()

        rows = parse_excel_sets(
            buf.getvalue(),
            default_start_at=def_start,
            default_end_at=def_end,
            now=now,
        )
        self.assertEqual(len(rows), 4)
        self.assertEqual(rows[0].action, "upsert")
        self.assertEqual(rows[0].scheduled_start_at, format_iso_datetime(datetime(2026, 11, 26, 9, 0).astimezone()))
        self.assertEqual(rows[0].scheduled_end_at, format_iso_datetime(datetime(2026, 11, 28, 23, 59, 59).astimezone()))
        self.assertEqual(rows[1].scheduled_start_at, format_iso_datetime(def_start))
        self.assertEqual(rows[1].scheduled_end_at, format_iso_datetime(def_end))
        self.assertEqual(rows[2].scheduled_start_at, format_iso_datetime(datetime(2026, 11, 27, 0, 0, 0).astimezone()))
        self.assertEqual(rows[2].scheduled_end_at, format_iso_datetime(datetime(2026, 11, 29, 23, 59, 59).astimezone()))
        self.assertEqual(rows[3].action, "delete")

        # Test export -> re-parse roundtrip preserves dates cleanly
        exported_bytes = build_state_excel([
            {
                "article": "SET-RT",
                "display_articles": ["A", "B"],
                "discounted_price": "300",
                "discount_percent": "10",
                "price_base": "rrc",
                "scheduled_start_at": format_iso_datetime(def_start),
                "scheduled_end_at": format_iso_datetime(def_end),
                "status": STATUS_SCHEDULED,
            }
        ])
        wb2 = load_workbook(io.BytesIO(exported_bytes), read_only=True)
        headers = [c.value for c in next(wb2.active.iter_rows(max_row=1))]
        self.assertEqual(headers[6:], ["Початок акції", "Завершення акції", "Статус"])
        wb2.close()

        rt_rows = parse_excel_sets(exported_bytes, now=now)
        self.assertEqual(len(rt_rows), 1)
        self.assertEqual(rt_rows[0].scheduled_start_at, def_start.replace(second=0, microsecond=0).isoformat(timespec="seconds"))
        self.assertEqual(rt_rows[0].scheduled_end_at, def_end.replace(second=0, microsecond=0).isoformat(timespec="seconds"))

    def test_mappings_variations_inherit_schedule_on_import(self) -> None:
        future_start = (local_now() + timedelta(days=2)).replace(second=0, microsecond=0)
        future_end = future_start + timedelta(days=3)
        catalog_products = [
            {"article": "R-A1", "article_for_display": "S-A1", "price": 200},
            {"article": "R-A2", "article_for_display": "S-A2", "price": 300},
            {"article": "R-B1", "article_for_display": "S-B1", "price": 100},
            {"article": "R-B2", "article_for_display": "S-B2", "price": 150},
        ]
        mappings = ArticleMappings({
            "SUP-A": ("S-A1", "S-A2"),
            "SUP-B": ("S-B1", "S-B2"),
        })
        excel_data = self.excel_bytes([
            (
                "Артикул набору (необов'язково)",
                "Артикули відображення товарів",
                "Кінцева ціна",
                "Знижка %",
                "База розрахунку (Ціна / РРЦ)",
                "Початок акції",
                "Завершення акції",
            ),
            (
                None,
                "SUP-A; SUP-B",
                None,
                10,
                "Ціна",
                future_start.strftime("%d.%m.%Y %H:%M"),
                future_end.strftime("%d.%m.%Y %H:%M"),
            ),
        ])

        with isolated_server_env(catalog_products, mappings):
            res = sets_server.import_excel(excel_data, Credentials(login="u", password="p"))
            self.assertEqual(res["scheduled"], 4)
            self.assertEqual(res["errors"], 0)
            # Only catalog export happened, zero Horoshop productSet/import calls!
            self.assertEqual(len(FakeHoroshopClient.instances), 1)
            self.assertEqual(FakeHoroshopClient.instances[0].imported_batches, [])

            _, store = sets_server.get_runtime()
            self.assertEqual(len(store.sets), 4)
            for art in ["S-A1.S-B1", "S-A1.S-B2", "S-A2.S-B1", "S-A2.S-B2"]:
                entry = store.get(art)
                self.assertIsNotNone(entry)
                self.assertEqual(entry["status"], STATUS_SCHEDULED)
                self.assertFalse(entry["in_horoshop"])
                self.assertFalse(entry["price_is_fixed"])
                self.assertEqual(entry["scheduled_start_at"], format_iso_datetime(future_start))
                self.assertEqual(entry["scheduled_end_at"], format_iso_datetime(future_end))

    def test_import_excel_splits_immediate_and_scheduled_and_local_cancel(self) -> None:
        now = local_now().replace(microsecond=0)
        past_start = now - timedelta(hours=2)
        future_start = now + timedelta(days=1)
        future_end = now + timedelta(days=4)

        catalog_products = [
            {"article": "R-A", "article_for_display": "A", "price": 200},
            {"article": "R-B", "article_for_display": "B", "price": 100},
            {"article": "R-C", "article_for_display": "C", "price": 300},
        ]
        wb1 = self.excel_bytes([
            (
                "Артикул набору",
                "Артикули відображення товарів",
                "Кінцева ціна",
                "Знижка %",
                "База розрахунку (Ціна / РРЦ)",
                "Початок акції",
                "Завершення акції",
            ),
            ("SET-NOW", "A; B", "250", None, "", past_start.strftime("%d.%m.%Y %H:%M"), future_end.strftime("%d.%m.%Y %H:%M")),
            ("SET-FUTURE", "A; C", "450", None, "", future_start.strftime("%d.%m.%Y %H:%M"), future_end.strftime("%d.%m.%Y %H:%M")),
        ])

        with isolated_server_env(catalog_products):
            res = sets_server.import_excel(wb1, Credentials(login="u", password="p"))
            self.assertEqual(res["scheduled"], 1)
            self.assertEqual(res["imported"], 2)
            client = FakeHoroshopClient.instances[0]
            self.assertEqual(len(client.imported_batches), 1)
            self.assertEqual([i["article"] for i in client.imported_batches[0]], ["SET-NOW"])

            _, store = sets_server.get_runtime()
            self.assertTrue(store.get("SET-NOW")["in_horoshop"])
            self.assertEqual(store.get("SET-NOW")["status"], "synced")
            self.assertFalse(store.get("SET-FUTURE")["in_horoshop"])
            self.assertEqual(store.get("SET-FUTURE")["status"], STATUS_SCHEDULED)

            # Now cancel queued SET-FUTURE via delete column -> should NOT call Horoshop remove_sets!
            del_excel = self.excel_bytes([
                ("Артикул набору", "Артикули відображення товарів", "Кінцева ціна", "Видалити (Так)"),
                ("SET-FUTURE", None, None, "Так"),
            ])
            del_res = sets_server.import_excel(del_excel, Credentials(login="u", password="p"))
            self.assertEqual(del_res["errors"], 0)
            client2 = FakeHoroshopClient.instances[1]
            self.assertEqual(client2.removed_batches, [])
            self.assertIsNone(store.get("SET-FUTURE"))
            self.assertEqual(store.history[-1]["action"], "cancel_schedule")

    def test_scheduler_full_lifecycle_fixed_discount_expiry_not_found_and_retry(self) -> None:
        base_now = datetime(2026, 11, 20, 8, 0).astimezone()
        clock = FakeClock(base_now)
        start1 = base_now + timedelta(hours=1)
        end1 = base_now + timedelta(hours=5)

        catalog_v1 = [
            {"article": "R-A", "article_for_display": "A", "price": 200},
            {"article": "R-B", "article_for_display": "B", "price": 100},
            {"article": "R-C", "article_for_display": "C", "price": 400},
        ]
        # Prices rise before start1! Discount set should pick up new sum (250 + 400) * 0.9 = 585
        catalog_v2 = [
            {"article": "R-A", "article_for_display": "A", "price": 250},
            {"article": "R-B", "article_for_display": "B", "price": 100},
            {"article": "R-C", "article_for_display": "C", "price": 400},
        ]
        created_clients: list[FakeHoroshopClient] = []
        current_catalog = catalog_v1

        with isolated_server_env(catalog_v1) as (tmp_path, _, _):
            _, store = sets_server.get_runtime()
            lock = sets_server.state_lock

            def sched_client_factory(settings: Settings, creds: Credentials) -> FakeHoroshopClient:
                c = FakeHoroshopClient(settings, creds)
                c.catalog_products = list(current_catalog)
                created_clients.append(c)
                return c

            sched = SetScheduler(
                sets_server.get_runtime,
                lock,
                sets_server.stored_mappings,
                client_factory=sched_client_factory,
                now_fn=clock,
            )

            # Queue 1 fixed-price set & 1 percentage-discount set starting at 09:00, ending at 13:00
            with lock:
                store.record(
                    PlanItem(
                        article="SET-FIXED",
                        display_articles=("A", "B"),
                        discounted_price=Decimal("260"),
                        products=("R-A", "R-B"),
                        row_number=1,
                        scheduled_start_at=format_iso_datetime(start1),
                        scheduled_end_at=format_iso_datetime(end1),
                        price_is_fixed=True,
                    ),
                    STATUS_SCHEDULED,
                    "Queued fixed",
                    in_horoshop=False,
                )
                store.record(
                    PlanItem(
                        article="SET-DISC",
                        display_articles=("A", "C"),
                        discounted_price=Decimal("540"),
                        products=("R-A", "R-C"),
                        row_number=2,
                        discount_percent=Decimal("10"),
                        price_base=PRICE_BASE_CURRENT,
                        base_price_sum=Decimal("600.00"),
                        scheduled_start_at=format_iso_datetime(start1),
                        scheduled_end_at=format_iso_datetime(end1),
                        price_is_fixed=False,
                    ),
                    STATUS_SCHEDULED,
                    "Queued discount",
                    in_horoshop=False,
                )
                store.save()

            backups_dir = tmp_path / "data" / "backups"
            backup_count_before = len(list(backups_dir.glob("*.json"))) if backups_dir.exists() else 0

            # 1. Idle tick at 08:30 -> zero API calls, zero disk saves/backups
            clock.advance(minutes=30)
            idle_res = sched.run_once()
            self.assertEqual(idle_res, {"expired": 0, "activated": 0, "deleted": 0, "errors": 0})
            self.assertEqual(len(created_clients), 0)
            backup_count_after = len(list(backups_dir.glob("*.json"))) if backups_dir.exists() else 0
            self.assertEqual(backup_count_before, backup_count_after)

            # 2. Fixed-only tick skips export_catalog check + failure retry backoff check
            # First test transient import failure at 09:00
            current_catalog = catalog_v2
            clock.current = start1
            def fail_factory(settings: Settings, creds: Credentials) -> FakeHoroshopClient:
                c = sched_client_factory(settings, creds)
                c.fail_import = HoroshopSetsError("Temporary 502")
                return c

            sched.client_factory = fail_factory
            err_res = sched.run_once()
            self.assertEqual(err_res["errors"], 2)
            self.assertEqual(store.get("SET-FIXED")["status"], STATUS_SCHEDULE_ERROR)
            self.assertEqual(store.get("SET-FIXED")["schedule_attempts"], 1)
            self.assertFalse(store.get("SET-FIXED")["in_horoshop"])

            # Before backoff (60s), non-forced tick skips retries
            sched.client_factory = sched_client_factory
            clock.advance(seconds=30)
            skip_retry = sched.run_once(force=False)
            self.assertEqual(skip_retry, {"expired": 0, "activated": 0, "deleted": 0, "errors": 0})

            # After 60s backoff passes -> activates both!
            clock.advance(seconds=35)
            created_clients.clear()
            ok_res = sched.run_once(force=False)
            self.assertEqual(ok_res, {"expired": 0, "activated": 2, "deleted": 0, "errors": 0})
            self.assertEqual(len(created_clients), 1)
            sent_items = {it["article"]: it for it in created_clients[0].imported_batches[0]}
            self.assertEqual(sent_items["SET-FIXED"]["discountedPrice"], 260.0)
            # Recalculated from live catalog_v2: (250 + 400) * 0.9 = 585
            self.assertEqual(sent_items["SET-DISC"]["discountedPrice"], 585.0)
            self.assertTrue(store.get("SET-FIXED")["in_horoshop"])
            self.assertEqual(store.get("SET-FIXED")["status"], "synced")
            self.assertEqual(store.get("SET-DISC")["discounted_price"], "585")

            # 3. At end1 (13:00) -> auto-delete both; verify "not found" still removes gracefully
            clock.current = end1
            def remove_mixed_factory(settings: Settings, creds: Credentials) -> FakeHoroshopClient:
                c = sched_client_factory(settings, creds)
                c.remove_not_found_articles.add("SET-DISC")
                return c

            sched.client_factory = remove_mixed_factory
            del_res = sched.run_once()
            self.assertEqual(del_res, {"expired": 0, "activated": 0, "deleted": 2, "errors": 0})
            self.assertEqual(store.snapshot(), [])
            self.assertEqual(store.history[-1]["action"], "auto_delete")

            # 4. Fixed-price set alone skips export_catalog completely
            with lock:
                store.record(
                    PlanItem(
                        article="SET-FIXED-ONLY",
                        display_articles=("A", "B"),
                        discounted_price=Decimal("255"),
                        products=("R-A", "R-B"),
                        row_number=1,
                        scheduled_start_at=format_iso_datetime(clock.current - timedelta(minutes=1)),
                        price_is_fixed=True,
                    ),
                    STATUS_SCHEDULED,
                    "Queued",
                    in_horoshop=False,
                )
            created_clients.clear()
            sched.client_factory = sched_client_factory
            fixed_res = sched.run_once()
            self.assertEqual(fixed_res["activated"], 1)
            self.assertEqual(created_clients[0].export_calls, 0)

            # 5. Missed entire window while server offline -> expires locally without API calls
            with lock:
                store.record(
                    PlanItem(
                        article="SET-MISSED",
                        display_articles=("A", "B"),
                        discounted_price=Decimal("210"),
                        products=("R-A", "R-B"),
                        row_number=1,
                        scheduled_start_at=format_iso_datetime(clock.current - timedelta(hours=3)),
                        scheduled_end_at=format_iso_datetime(clock.current - timedelta(minutes=5)),
                        price_is_fixed=True,
                    ),
                    STATUS_SCHEDULED,
                    "Queued",
                    in_horoshop=False,
                )
            created_clients.clear()
            exp_res = sched.run_once()
            self.assertEqual(exp_res, {"expired": 1, "activated": 0, "deleted": 0, "errors": 0})
            self.assertEqual(len(created_clients), 0)
            self.assertIsNone(store.get("SET-MISSED"))
            self.assertEqual(store.history[-1]["action"], "schedule_expired")

    def test_manual_create_update_schedule_cancel_and_activate_now(self) -> None:
        now = local_now().replace(microsecond=0)
        start_future = now + timedelta(days=2)
        end_future = now + timedelta(days=5)
        catalog_products = [
            {"article": "R-A", "article_for_display": "A", "price": 200},
            {"article": "R-B", "article_for_display": "B", "price": 100},
        ]

        with isolated_server_env(catalog_products):
            _, store = sets_server.get_runtime()

            # 1. Manual create scheduled set -> saved locally without calling import_sets
            created = sets_server.create_manual_set({
                "article": "SET-MAN-SCHED",
                "display_articles": "A; B",
                "discounted_price": "240",
                "scheduled_start_at": format_iso_datetime(start_future),
                "scheduled_end_at": format_iso_datetime(end_future),
            })
            self.assertTrue(created["success"])
            self.assertEqual(created["scheduled"], 1)
            self.assertEqual(FakeHoroshopClient.instances[-1].imported_batches, [])
            self.assertFalse(store.get("SET-MAN-SCHED")["in_horoshop"])

            # 2. Schedule-only update via update_tracked_set doesn't export catalog or push to Horoshop
            new_end = end_future + timedelta(days=2)
            client_count_before = len(FakeHoroshopClient.instances)
            upd = sets_server.update_tracked_set({
                "article": "SET-MAN-SCHED",
                "scheduled_start_at": format_iso_datetime(start_future + timedelta(hours=1)),
                "scheduled_end_at": format_iso_datetime(new_end),
            })
            self.assertTrue(upd["success"])
            self.assertEqual(len(FakeHoroshopClient.instances), client_count_before)
            self.assertEqual(store.get("SET-MAN-SCHED")["scheduled_end_at"], format_iso_datetime(new_end))

            # 3. Updating price of a pending scheduled set keeps it scheduled and doesn't push
            upd_price = sets_server.update_tracked_set({
                "article": "SET-MAN-SCHED",
                "discounted_price": "230",
            })
            self.assertTrue(upd_price["success"])
            self.assertEqual(store.get("SET-MAN-SCHED")["status"], STATUS_SCHEDULED)
            self.assertEqual(store.get("SET-MAN-SCHED")["discounted_price"], "230.00")
            self.assertEqual(FakeHoroshopClient.instances[-1].imported_batches, [])

            # 4. Activate now launches immediately and preserves scheduled_end_at
            sched = SetScheduler(sets_server.get_runtime, sets_server.state_lock, sets_server.stored_mappings, client_factory=sets_server.HoroshopClient)
            act = sched.activate_articles_now(["SET-MAN-SCHED"], Credentials(login="u", password="p"))
            self.assertTrue(act["success"])
            self.assertEqual(act["activated"], 1)
            self.assertTrue(store.get("SET-MAN-SCHED")["in_horoshop"])
            self.assertEqual(store.get("SET-MAN-SCHED")["status"], "synced")
            self.assertEqual(store.get("SET-MAN-SCHED")["scheduled_start_at"], "")
            self.assertEqual(store.get("SET-MAN-SCHED")["scheduled_end_at"], format_iso_datetime(new_end))

            # 5. quickPrice (no schedule keys) preserves scheduled_end_at!
            qp = sets_server.update_tracked_set({
                "article": "SET-MAN-SCHED",
                "discounted_price": "225",
            })
            self.assertTrue(qp["success"])
            self.assertEqual(store.get("SET-MAN-SCHED")["scheduled_end_at"], format_iso_datetime(new_end))

            # 6. Cannot set future start date on an already-live Horoshop set
            with self.assertRaisesRegex(HoroshopSetsError, "вже активний"):
                sets_server.update_sets_schedule({
                    "articles": ["SET-MAN-SCHED"],
                    "scheduled_start_at": format_iso_datetime(start_future),
                })

            # 7. Create another scheduled set & cancel locally without API credentials or remove_sets call
            sets_server.create_manual_set({
                "article": "SET-CANCEL-ME",
                "display_articles": "A; B",
                "discounted_price": "215",
                "scheduled_start_at": format_iso_datetime(start_future),
            })
            clients_before_cancel = len(FakeHoroshopClient.instances)
            del_local = sets_server.delete_tracked_sets({"articles": ["SET-CANCEL-ME"]})
            self.assertTrue(del_local["items"][0]["success"])
            self.assertEqual(len(FakeHoroshopClient.instances), clients_before_cancel)
            self.assertIsNone(store.get("SET-CANCEL-ME"))

            # 8. State endpoint returns scheduler telemetry and sanitized history
            sets_server.create_manual_set({
                "article": "SET-STATE-INFO",
                "display_articles": "A; B",
                "discounted_price": "220",
                "scheduled_start_at": format_iso_datetime(start_future),
                "scheduled_end_at": format_iso_datetime(end_future),
            })
            state_res = sets_server.get_state()
            self.assertIn("server_now", state_res)
            self.assertIn("scheduler", state_res)
            self.assertEqual(state_res["scheduler"]["counts"]["scheduled"], 1)
            self.assertEqual(state_res["scheduler"]["counts"]["timed_active"], 1)
            self.assertTrue(len(state_res["history"]) >= 1)
            self.assertNotIn("snapshot", state_res["history"][0])

    def test_rescheduled_live_set_activates_and_auto_deletes(self) -> None:
        base_now = datetime(2026, 11, 20, 8, 0).astimezone()
        clock = FakeClock(base_now)
        start_at = base_now + timedelta(hours=2)
        end_at = base_now + timedelta(hours=6)
        catalog_products = [
            {"article": "R-A", "article_for_display": "A", "price": 200},
            {"article": "R-B", "article_for_display": "B", "price": 100},
        ]

        with isolated_server_env(catalog_products):
            _, store = sets_server.get_runtime()
            lock = sets_server.state_lock
            sched = SetScheduler(
                sets_server.get_runtime,
                lock,
                sets_server.stored_mappings,
                client_factory=sets_server.HoroshopClient,
                now_fn=clock,
            )

            # Live set in Horoshop re-scheduled with future promo price (in_horoshop=True, status=scheduled)
            with lock:
                store.record(
                    PlanItem(
                        article="SET-RESCHED-LIVE",
                        display_articles=("A", "B"),
                        discounted_price=Decimal("210"),
                        products=("R-A", "R-B"),
                        row_number=1,
                        scheduled_start_at=format_iso_datetime(start_at),
                        scheduled_end_at=format_iso_datetime(end_at),
                        price_is_fixed=True,
                    ),
                    STATUS_SCHEDULED,
                    "Rescheduled live promo",
                    in_horoshop=True,
                )
                store.save()

            self.assertEqual(sched.status_dict()["counts"]["scheduled"], 1)

            # At start_at -> activates via import_sets even though in_horoshop was already True
            clock.current = start_at
            act_res = sched.run_once()
            self.assertEqual(act_res, {"expired": 0, "activated": 1, "deleted": 0, "errors": 0})
            self.assertEqual(store.get("SET-RESCHED-LIVE")["status"], "synced")
            self.assertTrue(store.get("SET-RESCHED-LIVE")["in_horoshop"])
            self.assertEqual(FakeHoroshopClient.instances[-1].imported_batches[0][0]["discountedPrice"], 210.0)

            # At end_at -> auto-deletes via remove_sets
            clock.current = end_at
            del_res = sched.run_once()
            self.assertEqual(del_res, {"expired": 0, "activated": 0, "deleted": 1, "errors": 0})
            self.assertEqual(FakeHoroshopClient.instances[-1].removed_batches, [["SET-RESCHED-LIVE"]])
            self.assertIsNone(store.get("SET-RESCHED-LIVE"))


if __name__ == "__main__":
    unittest.main()
