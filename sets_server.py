from __future__ import annotations

import asyncio
import base64
import hashlib
import hmac
import logging
import shutil
import sys
import threading
from contextlib import asynccontextmanager
from dataclasses import replace
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, Response

from images_feed import images_feed

from horoshop_sets import (
    ArticleMappings,
    CatalogIndex,
    Credentials,
    HoroshopClient,
    HoroshopSetsError,
    PRICE_BASE_CURRENT,
    PlanItem,
    STATUS_SCHEDULED,
    STATUS_SCHEDULE_ERROR,
    SetRow,
    SET_TITLE,
    Settings,
    StateStore,
    build_excel_template,
    build_mappings_excel,
    build_set_article,
    build_state_excel,
    entry_in_horoshop,
    format_discount,
    format_excel_datetime,
    format_iso_datetime,
    import_payload,
    import_results,
    is_future_start,
    load_article_mappings,
    load_settings,
    local_now,
    normalize,
    parse_article_mappings,
    parse_discount_percent,
    parse_excel_sets,
    parse_iso_datetime,
    parse_price,
    parse_price_base,
    parse_schedule_datetime,
    prepare_plan,
    remove_results,
    save_article_mappings,
    split_display_articles,
    validate_schedule_window,
)
from sets_scheduler import SetScheduler


PROJECT_DIR = Path(__file__).resolve().parent
CONFIG_FILE = PROJECT_DIR / "config.json"
MAX_UPLOAD_BYTES = 20 * 1024 * 1024
MAPPINGS_FILE = PROJECT_DIR / "data" / "article_mappings.json"

SESSION_COOKIE_NAME = "sets_session"
ALT_COOKIE_NAME = "admin_session"
SESSION_SALT = "sets_horoshop_auth_salt_v1"


def get_session_token(login: str, password: str) -> str:
    key = f"{login}:{password}:{SESSION_SALT}".encode("utf-8")
    return hashlib.sha256(key).hexdigest()


def is_request_authenticated(request: Request, runtime_settings: Settings) -> bool:
    if not runtime_settings.auth_enabled:
        return True

    expected_token = get_session_token(runtime_settings.auth_login, runtime_settings.auth_password)
    cookie_token = request.cookies.get(SESSION_COOKIE_NAME) or request.cookies.get(ALT_COOKIE_NAME)
    if cookie_token and hmac.compare_digest(cookie_token, expected_token):
        return True

    auth_header = request.headers.get("Authorization", "")
    if auth_header.startswith("Basic "):
        try:
            encoded = auth_header.split(" ", 1)[1].strip()
            decoded = base64.b64decode(encoded).decode("utf-8")
            username, password = decoded.split(":", 1)
            if hmac.compare_digest(username, runtime_settings.auth_login) and hmac.compare_digest(password, runtime_settings.auth_password):
                return True
        except Exception:
            pass

    return False

settings: Settings | None = None
state_store: StateStore | None = None
_last_config_mtime: float = 0.0
state_lock = threading.Lock()
mapping_lock = threading.Lock()
logger = logging.getLogger(__name__)
service_output_stream: "PublicLogStream | None" = None


class PublicLogStream:
    def __init__(self, path: Path, fallback_path: Path) -> None:
        self.path = path
        self.fallback_path = fallback_path
        self.encoding = "utf-8"

    def write(self, message: str) -> int:
        if not message:
            return 0
        try:
            self.path.parent.mkdir(parents=True, exist_ok=True)
            with self.path.open("a", encoding=self.encoding) as file:
                file.write(message)
        except OSError:
            try:
                self.fallback_path.parent.mkdir(parents=True, exist_ok=True)
                with self.fallback_path.open("a", encoding=self.encoding) as file:
                    file.write(message)
            except OSError:
                pass
        return len(message)

    def flush(self) -> None:
        return None

    def isatty(self) -> bool:
        return False


def configure_service_output(runtime_settings: Settings) -> None:
    global service_output_stream

    requested_path = runtime_settings.public_log_file
    fallback_path = PROJECT_DIR / "logs" / "horoshop_sets.log"
    selected_path = requested_path
    fallback_message = ""
    try:
        selected_path.parent.mkdir(parents=True, exist_ok=True)
        selected_path.touch(exist_ok=True)
    except OSError as error:
        selected_path = fallback_path
        selected_path.parent.mkdir(parents=True, exist_ok=True)
        selected_path.touch(exist_ok=True)
        fallback_message = f"Public log path was unavailable ({requested_path}): {error}. Using {selected_path}."

    service_output_stream = PublicLogStream(selected_path, fallback_path)
    sys.stdout = service_output_stream
    sys.stderr = service_output_stream
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
        stream=service_output_stream,
        force=True,
    )
    if fallback_message:
        logger.warning(fallback_message)
    logger.info("Service output is writing to %s", selected_path)


def get_runtime() -> tuple[Settings, StateStore]:
    global settings, state_store, _last_config_mtime
    try:
        current_mtime = CONFIG_FILE.stat().st_mtime
    except OSError:
        current_mtime = 0.0

    if settings is None or state_store is None or current_mtime != _last_config_mtime:
        ensure_config_file()
        settings = load_settings(CONFIG_FILE)
        if state_store is None or (settings.state_file != state_store.path):
            state_store = StateStore(settings.state_file)
        _last_config_mtime = current_mtime
    return settings, state_store


def ensure_config_file() -> None:
    if CONFIG_FILE.exists():
        return
    example_file = PROJECT_DIR / "config.example.json"
    if not example_file.exists():
        raise RuntimeError(f"Configuration template was not found: {example_file}")
    shutil.copyfile(example_file, CONFIG_FILE)
    print(f"Created configuration file from template: {CONFIG_FILE}")


def parse_flag(value: Any, default: bool = False) -> bool:
    text = normalize(value).casefold()
    if not text:
        return default
    return text not in {"0", "false", "ні", "нет", "no", "off"}


def stored_mappings() -> ArticleMappings:
    with mapping_lock:
        return load_article_mappings(MAPPINGS_FILE)


def add_to_stored_mappings(uploaded: ArticleMappings) -> ArticleMappings:
    with mapping_lock:
        combined = load_article_mappings(MAPPINGS_FILE).merged_with(uploaded)
        save_article_mappings(MAPPINGS_FILE, combined)
        return combined


async def uploaded_mappings(form: Any) -> ArticleMappings | None:
    mapping_file = form.get("mapping_file")
    if (
        mapping_file is None
        or not hasattr(mapping_file, "read")
        or not normalize(getattr(mapping_file, "filename", ""))
    ):
        return None
    if not str(getattr(mapping_file, "filename", "")).lower().endswith((".xlsx", ".xlsm")):
        raise HoroshopSetsError("Файл сопоставлень має бути .xlsx або .xlsm.")
    mapping_contents = await mapping_file.read()
    if not mapping_contents or len(mapping_contents) > MAX_UPLOAD_BYTES:
        raise HoroshopSetsError("Файл сопоставлень порожній або перевищує 20 МБ.")
    return await asyncio.to_thread(parse_article_mappings, mapping_contents)


def credentials_from_form(form: Any) -> Credentials:
    runtime_settings, _ = get_runtime()
    login = str(form.get("login", "")).strip() or runtime_settings.login
    password = str(form.get("password", "")).strip() or runtime_settings.password
    token = str(form.get("token", "")).strip()
    if not token and (not login or not password):
        raise HoroshopSetsError("Вкажіть логін і пароль API або чинний токен.")
    return Credentials(login=login, password=password, token=token)


async def upload_bytes(
    request: Request,
) -> tuple[bytes, Credentials, Decimal | None, str, bool, ArticleMappings, datetime | None, datetime | None]:
    form = await request.form()
    uploaded = form.get("file")
    if uploaded is None or not hasattr(uploaded, "read"):
        raise HoroshopSetsError("Оберіть Excel-файл .xlsx або .xlsm.")
    filename = str(getattr(uploaded, "filename", "")).lower()
    if not filename.endswith((".xlsx", ".xlsm")):
        raise HoroshopSetsError("Підтримуються лише Excel-файли .xlsx та .xlsm.")
    contents = await uploaded.read()
    if not contents:
        raise HoroshopSetsError("Завантажений Excel-файл порожній.")
    if len(contents) > MAX_UPLOAD_BYTES:
        raise HoroshopSetsError("Excel-файл перевищує обмеження 20 МБ.")
    default_discount = parse_discount_percent(form.get("discount_percent", ""))
    default_price_base = parse_price_base(form.get("price_base", ""), default=PRICE_BASE_CURRENT)
    normalize_articles = parse_flag(form.get("normalize_articles"), True)
    default_start_at = parse_schedule_datetime(form.get("start_at", ""), is_end=False)
    default_end_at = parse_schedule_datetime(form.get("end_at", ""), is_end=True)
    if default_start_at is not None or default_end_at is not None:
        validate_schedule_window(default_start_at, default_end_at)
    mappings = stored_mappings()
    additional_mappings = await uploaded_mappings(form)
    if additional_mappings is not None:
        mappings = await asyncio.to_thread(add_to_stored_mappings, additional_mappings)
    return (
        contents,
        credentials_from_form(form),
        default_discount,
        default_price_base,
        normalize_articles,
        mappings,
        default_start_at,
        default_end_at,
    )


def serialise_item(item: PlanItem) -> dict[str, Any]:
    discount_str = format_discount(item.discount_percent)
    display_arts = list(item.display_articles)
    start_dt = parse_iso_datetime(item.scheduled_start_at)
    if item.action == "upsert" and is_future_start(start_dt):
        schedule_mode = "scheduled"
    elif item.scheduled_end_at:
        schedule_mode = "timed"
    else:
        schedule_mode = "permanent"
    return {
        "article": item.article,
        "display_articles": display_arts,
        "products": list(item.products),
        "products_info": images_feed.enrich_products(display_arts or list(item.products)),
        "discounted_price": str(item.discounted_price) if item.discounted_price is not None else None,
        "row_number": item.row_number,
        "action": item.action,
        "title": item.title,
        "enabled": item.enabled,
        "sort_order": item.sort_order,
        "discount_percent": discount_str or None,
        "price_base": item.price_base if discount_str else "",
        "base_price_sum": str(item.base_price_sum) if item.base_price_sum is not None else None,
        "currency": item.currency,
        "scheduled_start_at": item.scheduled_start_at,
        "scheduled_end_at": item.scheduled_end_at,
        "price_is_fixed": item.price_is_fixed,
        "schedule_mode": schedule_mode,
        "status": "ready" if item.ready else "error",
        "message": item.error,
    }


def create_plan(
    contents: bytes,
    credentials: Credentials,
    default_discount_percent: Decimal | None = None,
    default_price_base: str = PRICE_BASE_CURRENT,
    normalize_articles: bool = True,
    mappings: ArticleMappings | None = None,
    default_start_at: datetime | None = None,
    default_end_at: datetime | None = None,
) -> tuple[list[PlanItem], HoroshopClient]:
    runtime_settings, _ = get_runtime()
    rows = parse_excel_sets(
        contents,
        default_discount_percent=default_discount_percent,
        default_price_base=default_price_base,
        default_start_at=default_start_at,
        default_end_at=default_end_at,
    )
    client = HoroshopClient(runtime_settings, credentials)
    catalog = (
        CatalogIndex.from_raw(client.export_catalog())
        if any(row.action != "delete" for row in rows)
        else CatalogIndex([])
    )
    active_mappings = mappings if mappings is not None else stored_mappings()
    return (
        prepare_plan(
            rows,
            catalog,
            normalize_articles=normalize_articles,
            mappings=active_mappings,
        ),
        client,
    )


def preview_excel(
    contents: bytes,
    credentials: Credentials,
    default_discount_percent: Decimal | None = None,
    default_price_base: str = PRICE_BASE_CURRENT,
    normalize_articles: bool = True,
    mappings: ArticleMappings | None = None,
    default_start_at: datetime | None = None,
    default_end_at: datetime | None = None,
) -> dict[str, Any]:
    plan, _ = create_plan(
        contents,
        credentials,
        default_discount_percent=default_discount_percent,
        default_price_base=default_price_base,
        normalize_articles=normalize_articles,
        mappings=mappings,
        default_start_at=default_start_at,
        default_end_at=default_end_at,
    )
    now = local_now()
    scheduled_count = sum(
        1
        for item in plan
        if item.ready and item.action == "upsert" and is_future_start(parse_iso_datetime(item.scheduled_start_at), now)
    )
    return {
        "items": [serialise_item(item) for item in plan],
        "ready": sum(item.ready for item in plan),
        "scheduled": scheduled_count,
        "errors": sum(not item.ready for item in plan),
    }


def _schedule_queued_message(start_at: datetime | str | None, end_at: datetime | str | None) -> str:
    start_txt = format_excel_datetime(start_at)
    end_txt = format_excel_datetime(end_at)
    base = f"Заплановано запуск на {start_txt}." if start_txt else "Заплановано запуск за розкладом."
    if end_txt:
        return f"{base} Автовидалення: {end_txt}."
    return base


def import_excel(
    contents: bytes,
    credentials: Credentials,
    default_discount_percent: Decimal | None = None,
    default_price_base: str = PRICE_BASE_CURRENT,
    normalize_articles: bool = True,
    mappings: ArticleMappings | None = None,
    default_start_at: datetime | None = None,
    default_end_at: datetime | None = None,
) -> dict[str, Any]:
    runtime_settings, store = get_runtime()
    plan, client = create_plan(
        contents,
        credentials,
        default_discount_percent=default_discount_percent,
        default_price_base=default_price_base,
        normalize_articles=normalize_articles,
        mappings=mappings,
        default_start_at=default_start_at,
        default_end_at=default_end_at,
    )
    now = local_now()
    now_iso = format_iso_datetime(now)
    upsert_items = [item for item in plan if item.ready and item.action == "upsert"]
    immediate_upsert_items = [
        item for item in upsert_items if not is_future_start(parse_iso_datetime(item.scheduled_start_at), now)
    ]
    scheduled_upsert_items = [
        item for item in upsert_items if is_future_start(parse_iso_datetime(item.scheduled_start_at), now)
    ]
    scheduled_articles = {item.article for item in scheduled_upsert_items}

    register_items = [item for item in plan if item.ready and item.action == "register"]
    delete_items = [item for item in plan if item.ready and item.action == "delete"]
    results: dict[str, tuple[bool, str]] = {}

    for start in range(0, len(immediate_upsert_items), runtime_settings.batch_size):
        batch = immediate_upsert_items[start : start + runtime_settings.batch_size]
        response = client.import_sets(import_payload(batch, runtime_settings))
        results.update(import_results(response))

    for item in scheduled_upsert_items:
        results[item.article] = (
            True,
            _schedule_queued_message(item.scheduled_start_at, item.scheduled_end_at),
        )

    for item in register_items:
        results[item.article] = (True, "Набор принят на учет без изменения в Хорошоп.")

    with state_lock:
        known_delete_items = [item for item in delete_items if store.contains(item.article)]
        remote_delete_items = [
            item for item in known_delete_items if entry_in_horoshop(store.get(item.article))
        ]
        local_cancel_items = [
            item for item in known_delete_items if not entry_in_horoshop(store.get(item.article))
        ]
    known_delete_articles = {item.article for item in known_delete_items}
    local_cancel_articles = {item.article for item in local_cancel_items}
    for item in delete_items:
        if item.article not in known_delete_articles:
            results[item.article] = (False, "Видалення заборонено: набору немає в локальному реєстрі.")
    for item in local_cancel_items:
        results[item.article] = (True, "Запланований набір скасовано та видалено з черги.")
    for start in range(0, len(remote_delete_items), runtime_settings.batch_size):
        batch = remote_delete_items[start : start + runtime_settings.batch_size]
        results.update(remove_results(client.remove_sets([item.article for item in batch])))

    with state_lock:
        for item in plan:
            if item.error:
                store.record_failed_attempt(item, item.error)
                continue
            success, message = results.get(
                item.article,
                (False, "API не повернуло результат для цього набору."),
            )
            if item.action == "delete":
                if item.article in local_cancel_articles:
                    store.record_cancellation(item.article, "deleted", message)
                else:
                    store.record_deletion(item.article, "deleted" if success else "delete_error", message)
            elif item.action == "register":
                store.record(
                    item,
                    status="registered" if success else "error",
                    message=message,
                    source="registry",
                    in_horoshop=True if success else None,
                )
            elif item.article in scheduled_articles:
                store.record(item, status=STATUS_SCHEDULED, message=message, source="api")
            else:
                if success:
                    store.record(
                        item,
                        status="synced",
                        message=message,
                        in_horoshop=True,
                        activated_at=now_iso,
                    )
                elif store.contains(item.article):
                    store.record(item, status="error", message=message)
                else:
                    store.record_failed_attempt(item, message)
        store.save()

    response_items = []
    for item in plan:
        response_item = serialise_item(item)
        if item.error:
            response_item["status"] = "invalid"
        else:
            success, message = results.get(
                item.article,
                (False, "API не повернуло результат для цього набору."),
            )
            response_item["status"] = (
                "deleted" if success and item.action == "delete"
                else "registered" if success and item.action == "register"
                else STATUS_SCHEDULED if success and item.article in scheduled_articles
                else "synced" if success else "error"
            )
            response_item["message"] = message
        response_items.append(response_item)

    return {
        "items": response_items,
        "imported": sum(results.get(item.article, (False, ""))[0] for item in plan if item.ready),
        "scheduled": len(scheduled_upsert_items),
        "errors": sum(not item.ready for item in plan)
        + sum(not results.get(item.article, (False, ""))[0] for item in plan if item.ready),
    }


def credentials_from_json(data: dict[str, Any]) -> Credentials:
    runtime_settings, _ = get_runtime()
    login = normalize(data.get("login")) or runtime_settings.login
    password = normalize(data.get("password")) or runtime_settings.password
    token = normalize(data.get("token"))
    if not token and (not login or not password):
        raise HoroshopSetsError("Вкажіть логін і пароль API або чинний токен.")
    return Credentials(login=login, password=password, token=token)


def _resolve_update_schedule(
    data: dict[str, Any],
    existing: dict[str, Any],
    existing_live: bool,
    now: datetime,
) -> tuple[bool, bool, datetime | None, datetime | None, str, str]:
    has_start_key = "scheduled_start_at" in data or "start_at" in data
    has_end_key = "scheduled_end_at" in data or "end_at" in data
    raw_start = data.get("scheduled_start_at") if "scheduled_start_at" in data else data.get("start_at")
    raw_end = data.get("scheduled_end_at") if "scheduled_end_at" in data else data.get("end_at")

    start_dt = parse_schedule_datetime(raw_start, is_end=False) if has_start_key else parse_iso_datetime(existing.get("scheduled_start_at"))
    end_dt = parse_schedule_datetime(raw_end, is_end=True) if has_end_key else parse_iso_datetime(existing.get("scheduled_end_at"))

    if has_start_key or has_end_key:
        validate_schedule_window(start_dt, end_dt, now=now)

    if existing_live and has_start_key and is_future_start(start_dt, now):
        raise HoroshopSetsError(
            "Набір вже активний у Хорошоп — майбутню дату початку можна змінити лише для запланованого набору."
        )

    if not existing_live and not is_future_start(start_dt, now) and has_start_key:
        start_iso = ""
    else:
        start_iso = format_iso_datetime(start_dt)
    end_iso = format_iso_datetime(end_dt)
    return has_start_key, has_end_key, start_dt, end_dt, start_iso, end_iso


def editor_plan(
    data: dict[str, Any],
    credentials: Credentials,
    *,
    scheduled_start_at: str | None = None,
    scheduled_end_at: str | None = None,
) -> tuple[list[PlanItem], HoroshopClient]:
    runtime_settings, store = get_runtime()
    article = normalize(data.get("article"))
    with state_lock:
        existing = dict(store.get(article) or {})
    if not existing:
        raise HoroshopSetsError("Редагувати можна лише набір з локального реєстру.")

    existing_display = tuple(
        normalize(value) for value in existing.get("display_articles", []) if normalize(value)
    )
    supplied_display_articles = data.get("display_articles")
    if isinstance(supplied_display_articles, list):
        display_articles = tuple(normalize(value) for value in supplied_display_articles if normalize(value))
    elif supplied_display_articles is None:
        display_articles = existing_display
    else:
        display_articles = split_display_articles(supplied_display_articles)
    if len(display_articles) < 2:
        raise HoroshopSetsError("У наборі має бути щонайменше два товари.")

    raw_price = normalize(data.get("discounted_price")) if "discounted_price" in data else normalize(existing.get("discounted_price"))
    has_discount_arg = "discount_percent" in data and normalize(data.get("discount_percent")) != ""
    discount_percent = (
        parse_discount_percent(data.get("discount_percent"))
        if "discount_percent" in data
        else parse_discount_percent(existing.get("discount_percent"))
    )
    price_base = parse_price_base(
        data.get("price_base") if "price_base" in data else existing.get("price_base"),
        default=PRICE_BASE_CURRENT,
    )

    if raw_price:
        price: Decimal | None = parse_price(raw_price)
        if not has_discount_arg:
            discount_percent = None
    elif discount_percent is not None:
        price = None
    elif "discount_percent" in data or "price_base" in data:
        price = None
        discount_percent = Decimal("0.00")
    else:
        raise ValueError("Вкажіть кінцеву ціну або знижку у відсотках.")

    if scheduled_start_at is None or scheduled_end_at is None:
        _, _, _, _, resolved_start, resolved_end = _resolve_update_schedule(
            data,
            existing,
            entry_in_horoshop(existing),
            local_now(),
        )
        eff_start = resolved_start if scheduled_start_at is None else scheduled_start_at
        eff_end = resolved_end if scheduled_end_at is None else scheduled_end_at
    else:
        eff_start = scheduled_start_at
        eff_end = scheduled_end_at

    title = SET_TITLE
    enabled = bool(existing.get("enabled", True))
    currency = normalize(existing.get("currency")) or runtime_settings.currency
    normalize_articles = parse_flag(data.get("normalize_articles"), True)
    composition_changed = tuple(a.casefold() for a in display_articles) != tuple(
        a.casefold() for a in existing_display
    )

    client = HoroshopClient(runtime_settings, credentials)
    catalog = CatalogIndex.from_raw(client.export_catalog())
    row = SetRow(
        article,
        display_articles,
        price,
        row_number=1,
        title=title,
        enabled=enabled,
        sort_order=None,
        discount_percent=discount_percent,
        currency=currency,
        price_base=price_base,
        scheduled_start_at=eff_start,
        scheduled_end_at=eff_end,
    )
    active_mappings = stored_mappings() if composition_changed else ArticleMappings.empty()
    items = prepare_plan(
        [row],
        catalog,
        normalize_articles=normalize_articles,
        mappings=active_mappings,
    )
    if not composition_changed and len(items) == 1 and items[0].error:
        # Fallback if a previously stored display_article needs mapping resolution
        fallback_items = prepare_plan(
            [row],
            catalog,
            normalize_articles=normalize_articles,
            mappings=stored_mappings(),
        )
        matching = [it for it in fallback_items if it.article.casefold() == article.casefold()]
        items = matching[:1] if matching else fallback_items[:1]
    if len(items) == 1 and not items[0].error and items[0].article != article and not composition_changed:
        items = [replace(items[0], article=article)]
    for item in items:
        if item.error:
            raise HoroshopSetsError(item.error)
    return items, client


def update_tracked_set(data: dict[str, Any]) -> dict[str, Any]:
    runtime_settings, store = get_runtime()
    article = normalize(data.get("article"))
    with state_lock:
        existing = dict(store.get(article) or {})
    if not existing:
        raise HoroshopSetsError("Редагувати можна лише набір з локального реєстру.")

    now = local_now()
    existing_live = entry_in_horoshop(existing)
    has_start_key, has_end_key, start_dt, _, start_iso, end_iso = _resolve_update_schedule(
        data, existing, existing_live, now
    )

    existing_display = tuple(
        normalize(value) for value in existing.get("display_articles", []) if normalize(value)
    )
    if "display_articles" in data and data.get("display_articles") is not None:
        supplied = data.get("display_articles")
        parsed_display = (
            tuple(normalize(value) for value in supplied if normalize(value))
            if isinstance(supplied, list)
            else split_display_articles(supplied)
        )
        composition_changed = tuple(a.casefold() for a in parsed_display) != tuple(
            a.casefold() for a in existing_display
        )
    else:
        composition_changed = False

    price_changed = "discounted_price" in data and normalize(data.get("discounted_price")) != normalize(
        existing.get("discounted_price")
    )
    discount_changed = "discount_percent" in data and normalize(data.get("discount_percent")) != normalize(
        existing.get("discount_percent")
    )
    base_changed = "price_base" in data and normalize(data.get("price_base")) != normalize(existing.get("price_base"))
    launching_pending_now = (not existing_live) and has_start_key and (not is_future_start(start_dt, now))

    # Fast schedule-only path: avoids unnecessary Horoshop catalog export & re-import.
    if (
        (has_start_key or has_end_key)
        and not composition_changed
        and not price_changed
        and not discount_changed
        and not base_changed
        and not launching_pending_now
    ):
        msg = (
            _schedule_queued_message(start_iso, end_iso)
            if not existing_live
            else (
                f"Автовидалення заплановано на {format_excel_datetime(end_iso)}."
                if end_iso
                else "Автовидалення вимкнено (набір зроблено безстроковим)."
            )
        )
        with state_lock:
            updated_entry = store.update_schedule(article, start_iso, end_iso, message=msg)
            store.save()
        arts = updated_entry.get("display_articles") or updated_entry.get("products") or []
        updated_entry["products_info"] = images_feed.enrich_products(arts)
        return {
            "item": updated_entry,
            "items": [updated_entry],
            "imported": 1,
            "scheduled": 1 if not existing_live else 0,
            "errors": 0,
            "success": True,
            "message": msg,
        }

    credentials = credentials_from_json(data)
    items, client = editor_plan(
        data,
        credentials,
        scheduled_start_at=start_iso,
        scheduled_end_at=end_iso,
    )

    if not existing_live and is_future_start(start_dt, now):
        sched_msg = _schedule_queued_message(start_iso, end_iso)
        with state_lock:
            for item in items:
                store.record(item, STATUS_SCHEDULED, sched_msg, source="api", in_horoshop=False)
            store.save()
        serialised = [{**serialise_item(it), "status": STATUS_SCHEDULED, "message": sched_msg} for it in items]
        return {
            "item": serialised[0],
            "items": serialised,
            "imported": len(items),
            "scheduled": len(items),
            "errors": 0,
            "success": True,
            "message": sched_msg,
        }

    now_iso = format_iso_datetime(now)
    results: dict[str, tuple[bool, str]] = {}
    for start in range(0, len(items), runtime_settings.batch_size):
        batch = items[start : start + runtime_settings.batch_size]
        results.update(import_results(client.import_sets(import_payload(batch, runtime_settings))))
    with state_lock:
        for item in items:
            res = results.get(item.article, (False, "API не повернуло результат для цього набору."))
            store.record(
                item,
                "synced" if res[0] else "error",
                res[1],
                in_horoshop=True if res[0] else existing_live,
                activated_at=now_iso if res[0] else None,
            )
        store.save()
    first = items[0]
    first_res = results.get(first.article, (False, "API не повернуло результат для цього набору."))
    all_ok = all(results.get(it.article, (False, ""))[0] for it in items)
    return {
        "item": serialise_item(first),
        "items": [
            {
                **serialise_item(it),
                "status": "synced" if results.get(it.article, (False, ""))[0] else "error",
                "message": results.get(it.article, (False, "API не повернуло результат для цього набору."))[1],
            }
            for it in items
        ],
        "imported": sum(results.get(it.article, (False, ""))[0] for it in items),
        "scheduled": 0,
        "errors": sum(not results.get(it.article, (False, ""))[0] for it in items),
        "success": all_ok,
        "message": (
            first_res[1]
            if len(items) == 1
            else f"Оновлено / створено варіацій наборів: {sum(results.get(it.article, (False, ''))[0] for it in items)} із {len(items)}."
        ),
    }


def create_manual_set(data: dict[str, Any]) -> dict[str, Any]:
    credentials = credentials_from_json(data)
    runtime_settings, store = get_runtime()
    raw_article = normalize(data.get("article"))
    display_articles = split_display_articles(data.get("display_articles", ""))
    article = raw_article or build_set_article(display_articles)

    now = local_now()
    now_iso = format_iso_datetime(now)
    start_raw = data.get("scheduled_start_at") if "scheduled_start_at" in data else data.get("start_at")
    end_raw = data.get("scheduled_end_at") if "scheduled_end_at" in data else data.get("end_at")
    start_dt = parse_schedule_datetime(start_raw, is_end=False)
    end_dt = parse_schedule_datetime(end_raw, is_end=True)
    validate_schedule_window(start_dt, end_dt, now=now)
    start_iso = format_iso_datetime(start_dt)
    end_iso = format_iso_datetime(end_dt)

    raw_price = normalize(data.get("discounted_price"))
    discount_percent = parse_discount_percent(data.get("discount_percent"))
    price_base = parse_price_base(data.get("price_base"), default=PRICE_BASE_CURRENT)
    normalize_articles = parse_flag(data.get("normalize_articles"), True)
    if raw_price:
        price: Decimal | None = parse_price(raw_price)
        discount_percent = None
    else:
        price = None
        if discount_percent is None:
            discount_percent = Decimal("0.00")

    row = SetRow(
        article,
        display_articles,
        price,
        row_number=1,
        discount_percent=discount_percent,
        price_base=price_base,
        scheduled_start_at=start_iso,
        scheduled_end_at=end_iso,
    )
    client = HoroshopClient(runtime_settings, credentials)
    items = prepare_plan(
        [row],
        CatalogIndex.from_raw(client.export_catalog()),
        normalize_articles=normalize_articles,
        mappings=stored_mappings(),
    )
    for item in items:
        if item.error:
            raise HoroshopSetsError(item.error)

    with state_lock:
        if len(items) == 1 and store.contains(items[0].article):
            raise HoroshopSetsError("Цей набір уже є в реєстрі. Скористайтеся редагуванням у таблиці нижче.")

    if is_future_start(start_dt, now):
        sched_msg = _schedule_queued_message(start_iso, end_iso)
        with state_lock:
            for item in items:
                store.record(item, STATUS_SCHEDULED, sched_msg, source="api", in_horoshop=False)
            store.save()
        serialised = [{**serialise_item(it), "status": STATUS_SCHEDULED, "message": sched_msg} for it in items]
        return {
            "item": serialised[0],
            "items": serialised,
            "imported": len(items),
            "scheduled": len(items),
            "errors": 0,
            "success": True,
            "message": (
                sched_msg
                if len(items) == 1
                else f"Заплановано варіацій наборів: {len(items)} ({sched_msg})."
            ),
        }

    results: dict[str, tuple[bool, str]] = {}
    for start in range(0, len(items), runtime_settings.batch_size):
        batch = items[start : start + runtime_settings.batch_size]
        results.update(import_results(client.import_sets(import_payload(batch, runtime_settings))))

    with state_lock:
        for item in items:
            res = results.get(item.article, (False, "API не повернуло результат для цього набору."))
            if res[0]:
                store.record(item, "synced", res[1], in_horoshop=True, activated_at=now_iso)
            elif store.contains(item.article):
                store.record(item, "error", res[1])
            else:
                store.record_failed_attempt(item, res[1])
        store.save()

    first = items[0]
    first_res = results.get(first.article, (False, "API не повернуло результат для цього набору."))
    imported_count = sum(results.get(it.article, (False, ""))[0] for it in items)
    error_count = len(items) - imported_count
    return {
        "item": serialise_item(first),
        "items": [
            {
                **serialise_item(it),
                "status": "synced" if results.get(it.article, (False, ""))[0] else "error",
                "message": results.get(it.article, (False, "API не повернуло результат для цього набору."))[1],
            }
            for it in items
        ],
        "imported": imported_count,
        "scheduled": 0,
        "errors": error_count,
        "success": error_count == 0,
        "message": (
            first_res[1]
            if len(items) == 1
            else f"Створено варіацій наборів: {imported_count} із {len(items)}."
        ),
    }


def delete_tracked_sets(data: dict[str, Any]) -> dict[str, Any]:
    raw_articles = data.get("articles")
    if not isinstance(raw_articles, list):
        raise HoroshopSetsError("Передайте список артикулів наборів для видалення.")
    articles = list(dict.fromkeys(normalize(article) for article in raw_articles if normalize(article)))
    if not articles:
        raise HoroshopSetsError("Виберіть хоча б один набір.")
    runtime_settings, store = get_runtime()
    with state_lock:
        known = [article for article in articles if store.contains(article)]
        remote_known = [article for article in known if entry_in_horoshop(store.get(article))]
        local_known = [article for article in known if not entry_in_horoshop(store.get(article))]
    results: dict[str, tuple[bool, str]] = {
        article: (False, "Видалення заборонено: набору немає в локальному реєстрі.")
        for article in articles if article not in known
    }
    for article in local_known:
        results[article] = (True, "Запланований набір скасовано та видалено з черги.")
    if remote_known:
        credentials = credentials_from_json(data)
        client = HoroshopClient(runtime_settings, credentials)
        for start in range(0, len(remote_known), runtime_settings.batch_size):
            response = client.remove_sets(remote_known[start : start + runtime_settings.batch_size])
            results.update(remove_results(response))
    local_set = set(local_known)
    with state_lock:
        for article in articles:
            success, message = results.get(article, (False, "API не повернуло результат для цього набору."))
            if store.contains(article):
                if article in local_set:
                    store.record_cancellation(article, "deleted", message)
                else:
                    store.record_deletion(article, "deleted" if success else "delete_error", message)
        store.save()
    return {
        "items": [
            {"article": article, "success": results.get(article, (False, ""))[0], "message": results.get(article, (False, ""))[1]}
            for article in articles
        ]
    }


def update_sets_schedule(data: dict[str, Any]) -> dict[str, Any]:
    raw_articles = data.get("articles")
    if not isinstance(raw_articles, list):
        raise HoroshopSetsError("Передайте список артикулів наборів.")
    articles = list(dict.fromkeys(normalize(a) for a in raw_articles if normalize(a)))
    if not articles:
        raise HoroshopSetsError("Виберіть хоча б один набір.")

    has_start_key = "scheduled_start_at" in data or "start_at" in data
    has_end_key = "scheduled_end_at" in data or "end_at" in data
    if not has_start_key and not has_end_key:
        raise HoroshopSetsError("Вкажіть дату початку або завершення акції.")

    raw_start = data.get("scheduled_start_at") if "scheduled_start_at" in data else data.get("start_at")
    raw_end = data.get("scheduled_end_at") if "scheduled_end_at" in data else data.get("end_at")
    parsed_start = parse_schedule_datetime(raw_start, is_end=False) if has_start_key else None
    parsed_end = parse_schedule_datetime(raw_end, is_end=True) if has_end_key else None
    now = local_now()

    _, store = get_runtime()
    with state_lock:
        planned_updates: list[tuple[str, str, str, str]] = []
        for article in articles:
            entry = store.get(article)
            if entry is None:
                raise HoroshopSetsError(f"Набір '{article}' не знайдено в локальному реєстрі.")
            live = entry_in_horoshop(entry)
            eff_start = parsed_start if has_start_key else parse_iso_datetime(entry.get("scheduled_start_at"))
            eff_end = parsed_end if has_end_key else parse_iso_datetime(entry.get("scheduled_end_at"))
            validate_schedule_window(eff_start, eff_end, now=now)
            if live and has_start_key and is_future_start(eff_start, now):
                raise HoroshopSetsError(
                    f"Набір '{article}' вже активний у Хорошоп — не можна призначити майбутній старт."
                )
            start_iso = format_iso_datetime(eff_start) if not (not live and has_start_key and not is_future_start(eff_start, now)) else ""
            end_iso = format_iso_datetime(eff_end)
            if not live:
                msg = (
                    _schedule_queued_message(start_iso, end_iso)
                    if is_future_start(eff_start, now)
                    else "Заплановано негайний запуск на найближчий цикл планувальника."
                )
            else:
                msg = (
                    f"Автовидалення оновлено: {format_excel_datetime(end_iso)}."
                    if end_iso
                    else "Автовидалення знято (набір безстроковий)."
                )
            planned_updates.append((article, start_iso, end_iso, msg))

        updated_items = [
            store.update_schedule(article, start_iso, end_iso, message=msg)
            for article, start_iso, end_iso, msg in planned_updates
        ]
        store.save()

    return {
        "updated": len(updated_items),
        "items": updated_items,
        "success": True,
        "message": f"Розклад оновлено для наборів: {len(updated_items)}.",
    }


def page_html() -> str:
    return (PROJECT_DIR / "web_ui.html").read_text(encoding="utf-8")


def login_html() -> str:
    return (PROJECT_DIR / "login.html").read_text(encoding="utf-8")


scheduler = SetScheduler(get_runtime, state_lock, stored_mappings)


@asynccontextmanager
async def lifespan(_: FastAPI):
    runtime_settings, _ = get_runtime()
    if runtime_settings.scheduler_enabled:
        scheduler.start()
    try:
        yield
    finally:
        scheduler.stop()


app = FastAPI(title="Набори Хорошоп", lifespan=lifespan)


@app.middleware("http")
async def auth_middleware(request: Request, call_next):
    runtime_settings, _ = get_runtime()
    path = request.url.path

    if path in {"/login", "/api/login", "/favicon.ico", "/api/auth/status"}:
        return await call_next(request)

    if not is_request_authenticated(request, runtime_settings):
        if path.startswith("/api/"):
            return JSONResponse(
                status_code=401,
                content={"detail": "Потрібна авторизація (Необхідно увійти у систему)."},
            )
        return RedirectResponse(url=f"/login?next={path}", status_code=303)

    return await call_next(request)


@app.exception_handler(Exception)
async def unexpected_error(_: Request, error: Exception) -> JSONResponse:
    logger.exception("Unhandled web request error", exc_info=error)
    return JSONResponse(
        status_code=500,
        content={"detail": f"Внутрішня помилка сервера: {error}"},
    )


@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request) -> Response:
    runtime_settings, _ = get_runtime()
    if is_request_authenticated(request, runtime_settings):
        return RedirectResponse(url="/", status_code=303)
    return HTMLResponse(
        content=login_html(),
        headers={"Cache-Control": "no-store, no-cache, must-revalidate, max-age=0"},
    )


@app.post("/api/login")
async def login_endpoint(request: Request) -> Response:
    runtime_settings, _ = get_runtime()
    login_val = ""
    password_val = ""

    content_type = request.headers.get("content-type", "")
    if "application/json" in content_type:
        try:
            body = await request.json()
            if isinstance(body, dict):
                login_val = normalize(body.get("login") or body.get("username"))
                password_val = normalize(body.get("password"))
        except Exception:
            pass
    else:
        try:
            form = await request.form()
            login_val = normalize(form.get("login") or form.get("username"))
            password_val = normalize(form.get("password"))
        except Exception:
            pass

    expected_login = runtime_settings.auth_login
    expected_password = runtime_settings.auth_password

    if not (hmac.compare_digest(login_val, expected_login) and hmac.compare_digest(password_val, expected_password)):
        return JSONResponse(
            status_code=401,
            content={"success": False, "detail": "Невірний логін або пароль."},
        )

    token = get_session_token(expected_login, expected_password)
    response = JSONResponse(
        content={"success": True, "message": "Авторизація успішна.", "redirect": "/"},
    )
    response.set_cookie(
        key=SESSION_COOKIE_NAME,
        value=token,
        max_age=30 * 24 * 3600,
        httponly=True,
        samesite="lax",
        secure=False,
        path="/",
    )
    response.set_cookie(
        key=ALT_COOKIE_NAME,
        value=token,
        max_age=30 * 24 * 3600,
        httponly=True,
        samesite="lax",
        secure=False,
        path="/",
    )
    return response


@app.post("/api/logout")
def logout_endpoint() -> Response:
    response = JSONResponse(content={"success": True, "redirect": "/login"})
    response.delete_cookie(key=SESSION_COOKIE_NAME, path="/")
    response.delete_cookie(key=ALT_COOKIE_NAME, path="/")
    return response


@app.get("/api/auth/status")
def auth_status(request: Request) -> dict[str, Any]:
    runtime_settings, _ = get_runtime()
    authenticated = is_request_authenticated(request, runtime_settings)
    return {
        "authenticated": authenticated,
        "auth_enabled": runtime_settings.auth_enabled,
        "user": runtime_settings.auth_login if authenticated else None,
        "has_horoshop_credentials": bool(runtime_settings.login and runtime_settings.password),
        "horoshop_login": runtime_settings.login if authenticated else None,
        "domain": runtime_settings.domain if authenticated else None,
    }


@app.get("/", response_class=HTMLResponse)
def index(request: Request) -> Response:
    runtime_settings, _ = get_runtime()
    if not is_request_authenticated(request, runtime_settings):
        return RedirectResponse(url="/login", status_code=303)
    return HTMLResponse(
        content=page_html(),
        headers={"Cache-Control": "no-store, no-cache, must-revalidate, max-age=0"},
    )


@app.get("/api/template")
def download_template() -> Response:
    return Response(
        content=build_excel_template(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": 'attachment; filename="horoshop_sets_template_v3.xlsx"',
            "Cache-Control": "no-store",
        },
    )


@app.get("/api/state")
def get_state() -> dict[str, Any]:
    _, store = get_runtime()
    with state_lock:
        snapshot = store.snapshot()
        history = store.recent_history(50)
    enriched = []
    for item in snapshot:
        row = dict(item)
        arts = row.get("display_articles") or row.get("products") or []
        row["products_info"] = images_feed.enrich_products(arts)
        enriched.append(row)
    return {
        "sets": enriched,
        "count": len(enriched),
        "images_loaded": images_feed.is_loaded(),
        "server_now": format_iso_datetime(local_now()),
        "scheduler": scheduler.status_dict(),
        "history": history,
    }


@app.get("/api/products/info")
def products_info(articles: str = "") -> dict[str, Any]:
    raw_list = [a.strip() for a in articles.replace(";", ",").split(",") if a.strip()]
    return {
        "items": [images_feed.get_product_meta(art) for art in raw_list],
    }


@app.get("/api/sets/export")
def export_sets() -> Response:
    _, store = get_runtime()
    with state_lock:
        contents = build_state_excel(store.snapshot())
    return Response(
        content=contents,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": 'attachment; filename="horoshop_sets_registry.xlsx"',
            "Cache-Control": "no-store",
        },
    )


@app.post("/api/sets/update")
async def update_set(request: Request) -> dict[str, Any]:
    try:
        data = await request.json()
        if not isinstance(data, dict):
            raise HoroshopSetsError("Дані редагування мають бути об'єктом JSON.")
        return await asyncio.to_thread(update_tracked_set, data)
    except (HoroshopSetsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/sets/create")
async def create_set(request: Request) -> dict[str, Any]:
    try:
        data = await request.json()
        if not isinstance(data, dict):
            raise HoroshopSetsError("Дані набору мають бути об'єктом JSON.")
        return await asyncio.to_thread(create_manual_set, data)
    except (HoroshopSetsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/sets/delete")
async def delete_sets(request: Request) -> dict[str, Any]:
    try:
        data = await request.json()
        if not isinstance(data, dict):
            raise HoroshopSetsError("Дані видалення мають бути об'єктом JSON.")
        return await asyncio.to_thread(delete_tracked_sets, data)
    except (HoroshopSetsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/sets/schedule")
async def batch_update_schedule(request: Request) -> dict[str, Any]:
    try:
        data = await request.json()
        if not isinstance(data, dict):
            raise HoroshopSetsError("Дані розкладу мають бути об'єктом JSON.")
        return await asyncio.to_thread(update_sets_schedule, data)
    except (HoroshopSetsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/sets/activate-now")
async def activate_sets_now(request: Request) -> dict[str, Any]:
    try:
        data = await request.json()
        if not isinstance(data, dict):
            raise HoroshopSetsError("Дані запуску мають бути об'єктом JSON.")
        raw_articles = data.get("articles")
        if not isinstance(raw_articles, list):
            raise HoroshopSetsError("Передайте список артикулів для запуску.")
        credentials = credentials_from_json(data)
        return await asyncio.to_thread(scheduler.activate_articles_now, raw_articles, credentials)
    except (HoroshopSetsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/scheduler/run")
async def run_scheduler_now() -> dict[str, Any]:
    result = await asyncio.to_thread(scheduler.run_once, True)
    return {
        **result,
        "scheduler": scheduler.status_dict(),
        "server_now": format_iso_datetime(local_now()),
    }


@app.get("/api/mappings/info")
def mappings_info() -> dict[str, int]:
    mappings = stored_mappings()
    return {
        "sources": len(mappings.entries),
        "rules": sum(len(targets) for targets in mappings.entries.values()),
    }


@app.get("/api/mappings/export")
def export_mappings() -> Response:
    content = build_mappings_excel(stored_mappings())
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": 'attachment; filename="horoshop_article_mappings.xlsx"',
            "Cache-Control": "no-store",
        },
    )


@app.post("/api/mappings/clear")
async def clear_mappings() -> dict[str, Any]:
    with mapping_lock:
        backup_name = ""
        if MAPPINGS_FILE.exists():
            import datetime

            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_file = MAPPINGS_FILE.with_name(f"article_mappings_{timestamp}.json.bak")
            latest_bak = MAPPINGS_FILE.with_suffix(".json.bak")
            try:
                content = MAPPINGS_FILE.read_text(encoding="utf-8")
                backup_file.write_text(content, encoding="utf-8")
                latest_bak.write_text(content, encoding="utf-8")
                backup_name = backup_file.name
            except OSError as error:
                logger.warning("Could not backup mappings file: %s", error)
        save_article_mappings(MAPPINGS_FILE, ArticleMappings.empty())
        return {"status": "cleared", "backup": backup_name}


@app.post("/api/mappings")
async def upload_mappings_endpoint(request: Request) -> dict[str, int]:
    try:
        mappings = await uploaded_mappings(await request.form())
        if mappings is None:
            raise HoroshopSetsError("Оберіть Excel-файл сопоставлень.")
        stored = await asyncio.to_thread(add_to_stored_mappings, mappings)
        return {
            "sources": len(stored.entries),
            "rules": sum(len(targets) for targets in stored.entries.values()),
        }
    except (HoroshopSetsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/preview")
async def preview(request: Request) -> dict[str, Any]:
    try:
        (
            contents,
            credentials,
            default_discount,
            default_price_base,
            normalize_articles,
            mappings,
            default_start_at,
            default_end_at,
        ) = await upload_bytes(request)
        return await asyncio.to_thread(
            preview_excel,
            contents,
            credentials,
            default_discount,
            default_price_base,
            normalize_articles,
            mappings,
            default_start_at,
            default_end_at,
        )
    except (HoroshopSetsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/import")
async def import_sets(request: Request) -> dict[str, Any]:
    try:
        (
            contents,
            credentials,
            default_discount,
            default_price_base,
            normalize_articles,
            mappings,
            default_start_at,
            default_end_at,
        ) = await upload_bytes(request)
        return await asyncio.to_thread(
            import_excel,
            contents,
            credentials,
            default_discount,
            default_price_base,
            normalize_articles,
            mappings,
            default_start_at,
            default_end_at,
        )
    except (HoroshopSetsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


def run_server() -> None:
    import uvicorn

    runtime_settings, _ = get_runtime()
    configure_service_output(runtime_settings)
    threading.Thread(target=images_feed.load, daemon=True).start()
    uvicorn.run(app, host=runtime_settings.host, port=runtime_settings.port)


if __name__ == "__main__":
    run_server()
