from __future__ import annotations

import logging
import threading
from datetime import datetime, timedelta
from decimal import Decimal
from typing import Any, Callable

from horoshop_sets import (
    ArticleMappings,
    CatalogIndex,
    CatalogProduct,
    Credentials,
    HoroshopClient,
    HoroshopSetsError,
    PRICE_BASE_CURRENT,
    PlanItem,
    STATUS_SCHEDULED,
    STATUS_SCHEDULE_ERROR,
    SetRow,
    StateStore,
    _calculate_combo_price,
    entry_in_horoshop,
    format_iso_datetime,
    import_payload,
    import_results,
    local_now,
    normalize,
    parse_discount_percent,
    parse_iso_datetime,
    parse_price,
    prepare_plan,
    remove_results,
)


logger = logging.getLogger(__name__)

RETRY_BACKOFF_SECONDS = (60, 120, 300, 600, 900, 1800)
NOT_FOUND_MARKERS = (
    "не найден",
    "не знайдено",
    "not found",
    "відсутн",
    "не существует",
    "не існує",
)


def is_not_found_message(message: str) -> bool:
    folded = normalize(message).casefold()
    return any(marker in folded for marker in NOT_FOUND_MARKERS)


def _entry_needs_catalog(entry: dict[str, Any]) -> bool:
    if "price_is_fixed" in entry:
        price_is_fixed = bool(entry["price_is_fixed"])
    else:
        price_is_fixed = not bool(normalize(entry.get("discount_percent")))
    products = [normalize(p) for p in entry.get("products", []) if normalize(p)]
    has_price = bool(normalize(entry.get("discounted_price")))
    return not (price_is_fixed and len(products) >= 2 and has_price)


def plan_item_from_entry(
    entry: dict[str, Any],
    catalog: CatalogIndex | None,
    mappings: ArticleMappings,
    *,
    scheduled_start_at_override: str | None = None,
) -> PlanItem:
    article = normalize(entry.get("article"))
    display_articles = tuple(
        normalize(value) for value in entry.get("display_articles", []) if normalize(value)
    )
    products = tuple(normalize(value) for value in entry.get("products", []) if normalize(value))
    currency = normalize(entry.get("currency"))
    enabled = bool(entry.get("enabled", True))
    sort_order = entry.get("sort_order")
    price_base = normalize(entry.get("price_base")) or PRICE_BASE_CURRENT
    scheduled_start_at = (
        normalize(scheduled_start_at_override)
        if scheduled_start_at_override is not None
        else normalize(entry.get("scheduled_start_at"))
    )
    scheduled_end_at = normalize(entry.get("scheduled_end_at"))
    normalize_articles = bool(entry.get("normalize_articles", True))
    source_display = (
        tuple(normalize(value) for value in entry.get("source_display_articles", []) if normalize(value))
        or display_articles
    )
    if "price_is_fixed" in entry:
        price_is_fixed = bool(entry["price_is_fixed"])
    else:
        price_is_fixed = not bool(normalize(entry.get("discount_percent")))

    raw_price = normalize(entry.get("discounted_price"))
    fixed_price: Decimal | None = None
    if price_is_fixed and raw_price:
        try:
            fixed_price = parse_price(raw_price)
        except ValueError as error:
            return PlanItem(
                article=article,
                display_articles=display_articles,
                discounted_price=None,
                products=products,
                row_number=1,
                error=str(error),
                enabled=enabled,
                sort_order=sort_order,
                currency=currency,
                price_base=price_base,
                scheduled_start_at=scheduled_start_at,
                scheduled_end_at=scheduled_end_at,
                price_is_fixed=price_is_fixed,
                normalize_articles=normalize_articles,
                source_display_articles=source_display,
            )

    if price_is_fixed and fixed_price is not None and len(products) >= 2:
        return PlanItem(
            article=article,
            display_articles=display_articles,
            discounted_price=fixed_price,
            products=products,
            row_number=1,
            enabled=enabled,
            sort_order=sort_order,
            currency=currency,
            price_base=price_base,
            scheduled_start_at=scheduled_start_at,
            scheduled_end_at=scheduled_end_at,
            price_is_fixed=True,
            normalize_articles=normalize_articles,
            source_display_articles=source_display,
        )

    if catalog is None:
        return PlanItem(
            article=article,
            display_articles=display_articles,
            discounted_price=fixed_price,
            products=products,
            row_number=1,
            error="Не вдалося завантажити каталог Хорошоп для перерахунку ціни.",
            enabled=enabled,
            sort_order=sort_order,
            discount_percent=parse_discount_percent(entry.get("discount_percent")),
            currency=currency,
            price_base=price_base,
            scheduled_start_at=scheduled_start_at,
            scheduled_end_at=scheduled_end_at,
            price_is_fixed=price_is_fixed,
            normalize_articles=normalize_articles,
            source_display_articles=source_display,
        )

    discount_percent = parse_discount_percent(entry.get("discount_percent"))
    if not price_is_fixed and discount_percent is None:
        discount_percent = Decimal("0.00")

    row = SetRow(
        article=article,
        display_articles=display_articles,
        discounted_price=fixed_price,
        row_number=1,
        enabled=enabled,
        sort_order=sort_order,
        discount_percent=discount_percent,
        currency=currency,
        price_base=price_base,
        scheduled_start_at=scheduled_start_at,
        scheduled_end_at=scheduled_end_at,
    )

    if len(display_articles) >= 2:
        resolved_products: list[CatalogProduct] = []
        for idx, disp in enumerate(display_articles):
            product, _ = catalog.resolve_product(disp, use_normalized=normalize_articles)
            if product is None and idx < len(products):
                product = catalog.by_article.get(products[idx])
            if product is None:
                resolved_products = []
                break
            resolved_products.append(product)

        if len(resolved_products) == len(display_articles) and len({p.article for p in resolved_products}) == len(resolved_products):
            resolved_pairs = list(zip(display_articles, resolved_products))
            calc_price, base_sum, resolved_base, calc_error = _calculate_combo_price(row, resolved_pairs)
            return PlanItem(
                article=article,
                display_articles=display_articles,
                discounted_price=calc_price if not calc_error else fixed_price,
                products=tuple(p.article for p in resolved_products) if not calc_error else (),
                row_number=1,
                error=calc_error,
                enabled=enabled,
                sort_order=sort_order,
                discount_percent=discount_percent,
                currency=currency,
                price_base=resolved_base,
                base_price_sum=base_sum if not calc_error else None,
                scheduled_start_at=scheduled_start_at,
                scheduled_end_at=scheduled_end_at,
                price_is_fixed=price_is_fixed,
                normalize_articles=normalize_articles,
                source_display_articles=source_display,
            )

    fallback_items = prepare_plan(
        [row],
        catalog,
        normalize_articles=normalize_articles,
        mappings=mappings,
    )
    matching = [item for item in fallback_items if item.article.casefold() == article.casefold()]
    chosen = matching[0] if matching else (fallback_items[0] if len(fallback_items) == 1 else None)
    if chosen is None:
        return PlanItem(
            article=article,
            display_articles=display_articles,
            discounted_price=fixed_price,
            products=(),
            row_number=1,
            error=f"Не вдалося однозначно зіставити товари для набору '{article}' у каталозі.",
            enabled=enabled,
            sort_order=sort_order,
            discount_percent=discount_percent,
            currency=currency,
            price_base=price_base,
            scheduled_start_at=scheduled_start_at,
            scheduled_end_at=scheduled_end_at,
            price_is_fixed=price_is_fixed,
            normalize_articles=normalize_articles,
            source_display_articles=source_display,
        )
    return PlanItem(
        article=chosen.article,
        display_articles=chosen.display_articles,
        discounted_price=chosen.discounted_price,
        products=chosen.products,
        row_number=1,
        error=chosen.error,
        enabled=chosen.enabled,
        sort_order=chosen.sort_order,
        discount_percent=chosen.discount_percent,
        currency=chosen.currency,
        price_base=chosen.price_base,
        base_price_sum=chosen.base_price_sum,
        scheduled_start_at=scheduled_start_at,
        scheduled_end_at=scheduled_end_at,
        price_is_fixed=price_is_fixed,
        normalize_articles=normalize_articles,
        source_display_articles=source_display,
    )


class SetScheduler:
    def __init__(
        self,
        get_runtime_fn: Callable[[], tuple[Any, StateStore]],
        state_lock: threading.Lock,
        mappings_provider: Callable[[], ArticleMappings],
        client_factory: Callable[[Any, Credentials], HoroshopClient] = HoroshopClient,
        now_fn: Callable[[], datetime] = local_now,
    ) -> None:
        self.get_runtime = get_runtime_fn
        self.state_lock = state_lock
        self.mappings_provider = mappings_provider
        self.client_factory = client_factory
        self.now_fn = now_fn

        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._tick_lock = threading.Lock()
        self.last_run_at: str = ""
        self.last_error: str = ""
        self.last_summary: dict[str, int] = {
            "expired": 0,
            "activated": 0,
            "deleted": 0,
            "errors": 0,
        }

    def start(self) -> None:
        if self._thread is not None and self._thread.is_alive():
            return
        self._stop_event.clear()
        self._thread = threading.Thread(
            target=self._loop,
            name="horoshop-set-scheduler",
            daemon=True,
        )
        self._thread.start()
        logger.info("Фоновий планувальник тимчасових наборів запущено.")

    def stop(self, timeout: float = 5.0) -> None:
        self._stop_event.set()
        if self._thread is not None and self._thread.is_alive():
            self._thread.join(timeout=timeout)
        self._thread = None

    def is_running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def _loop(self) -> None:
        if self._stop_event.wait(timeout=3.0):
            return
        while not self._stop_event.is_set():
            poll_seconds = 15
            try:
                runtime_settings, _ = self.get_runtime()
                poll_seconds = max(5, int(getattr(runtime_settings, "scheduler_poll_seconds", 15)))
                if getattr(runtime_settings, "scheduler_enabled", True):
                    self.run_once(force=False)
            except Exception as exc:
                self.last_error = str(exc)
                logger.exception("Помилка в циклі фонового планувальника: %s", exc)
            if self._stop_event.wait(timeout=poll_seconds):
                break

    @staticmethod
    def _next_retry_iso(now: datetime, existing: dict[str, Any]) -> str:
        attempts = int(existing.get("schedule_attempts") or 0)
        delay = RETRY_BACKOFF_SECONDS[min(attempts, len(RETRY_BACKOFF_SECONDS) - 1)]
        return format_iso_datetime(now + timedelta(seconds=delay))

    def run_once(self, force: bool = False) -> dict[str, Any]:
        acquired = self._tick_lock.acquire(blocking=force)
        if not acquired:
            return {"skipped": True}
        try:
            now = self.now_fn()
            runtime_settings, store = self.get_runtime()

            to_expire: list[tuple[str, dict[str, Any], str]] = []
            to_activate: list[tuple[str, dict[str, Any], str]] = []
            to_delete: list[tuple[str, dict[str, Any], str]] = []

            with self.state_lock:
                for article, entry in list(store.sets.items()):
                    status = normalize(entry.get("status"))
                    updated_at = normalize(entry.get("updated_at"))
                    start_dt = parse_iso_datetime(entry.get("scheduled_start_at"))
                    end_dt = parse_iso_datetime(entry.get("scheduled_end_at"))
                    retry_dt = parse_iso_datetime(entry.get("schedule_next_retry_at"))
                    in_horoshop = entry_in_horoshop(entry)
                    retry_ready = force or retry_dt is None or retry_dt <= now

                    if status in {STATUS_SCHEDULED, STATUS_SCHEDULE_ERROR}:
                        if end_dt is not None and end_dt <= now:
                            if in_horoshop:
                                if retry_ready:
                                    to_delete.append((article, dict(entry), updated_at))
                            else:
                                to_expire.append((article, dict(entry), updated_at))
                        elif (start_dt is None or start_dt <= now) and retry_ready:
                            to_activate.append((article, dict(entry), updated_at))
                    elif in_horoshop and end_dt is not None and end_dt <= now and retry_ready:
                        to_delete.append((article, dict(entry), updated_at))

            if not to_expire and not to_activate and not to_delete:
                summary = {"expired": 0, "activated": 0, "deleted": 0, "errors": 0}
                self.last_run_at = format_iso_datetime(now)
                self.last_summary = summary
                return summary

            dirty = False
            expired_count = 0
            activated_count = 0
            deleted_count = 0
            errors_count = 0
            tick_error = ""

            if to_expire:
                with self.state_lock:
                    for article, _, expected_updated_at in to_expire:
                        current = store.get(article)
                        if current is None or normalize(current.get("updated_at")) != expected_updated_at:
                            continue
                        store.record_cancellation(
                            article,
                            "expired",
                            "Термін дії акції завершився до створення набору.",
                            action="schedule_expired",
                        )
                        expired_count += 1
                        dirty = True

            if to_activate or to_delete:
                login_val = normalize(getattr(runtime_settings, "login", ""))
                password_val = normalize(getattr(runtime_settings, "password", ""))
                if not login_val or not password_val:
                    tick_error = "Планувальник: не вказано логін або пароль API Хорошоп у config.json."
                    logger.error(tick_error)
                    with self.state_lock:
                        for article, _, expected_updated_at in to_activate:
                            current = store.get(article)
                            if current is None or normalize(current.get("updated_at")) != expected_updated_at:
                                continue
                            store.record_schedule_retry(
                                article,
                                STATUS_SCHEDULE_ERROR,
                                tick_error,
                                self._next_retry_iso(now, current),
                            )
                            errors_count += 1
                            dirty = True
                        for article, _, expected_updated_at in to_delete:
                            current = store.get(article)
                            if current is None or normalize(current.get("updated_at")) != expected_updated_at:
                                continue
                            store.record_schedule_retry(
                                article,
                                "delete_error",
                                tick_error,
                                self._next_retry_iso(now, current),
                            )
                            errors_count += 1
                            dirty = True
                        if dirty:
                            store.save()
                    summary = {
                        "expired": expired_count,
                        "activated": activated_count,
                        "deleted": deleted_count,
                        "errors": errors_count,
                    }
                    self.last_run_at = format_iso_datetime(now)
                    self.last_summary = summary
                    self.last_error = tick_error
                    return summary

                client = self.client_factory(
                    runtime_settings,
                    Credentials(login=login_val, password=password_val),
                )

                if to_activate:
                    catalog: CatalogIndex | None = None
                    catalog_error = ""
                    needs_catalog = any(_entry_needs_catalog(entry) for _, entry, _ in to_activate)
                    if needs_catalog:
                        try:
                            catalog = CatalogIndex.from_raw(client.export_catalog())
                        except Exception as exc:
                            catalog_error = f"Помилка завантаження каталогу Хорошоп: {exc}"
                            logger.warning("Планувальник: %s", catalog_error)

                    mappings = self.mappings_provider() if catalog is not None else ArticleMappings.empty()
                    ready_entries: list[tuple[str, str, PlanItem]] = []
                    failed_entries: list[tuple[str, str, str]] = []

                    for article, entry, expected_updated_at in to_activate:
                        plan_item = plan_item_from_entry(entry, catalog, mappings)
                        if plan_item.ready:
                            ready_entries.append((article, expected_updated_at, plan_item))
                        else:
                            err_msg = plan_item.error or catalog_error or "Не вдалося підготувати набір до запуску."
                            if catalog is None and catalog_error:
                                err_msg = catalog_error
                            failed_entries.append((article, expected_updated_at, err_msg))

                    if failed_entries:
                        with self.state_lock:
                            for article, expected_updated_at, err_msg in failed_entries:
                                current = store.get(article)
                                if current is None or normalize(current.get("updated_at")) != expected_updated_at:
                                    continue
                                store.record_schedule_retry(
                                    article,
                                    STATUS_SCHEDULE_ERROR,
                                    err_msg,
                                    self._next_retry_iso(now, current),
                                )
                                errors_count += 1
                                dirty = True
                                tick_error = err_msg

                    batch_size = max(1, int(getattr(runtime_settings, "batch_size", 50)))
                    for start in range(0, len(ready_entries), batch_size):
                        batch = ready_entries[start : start + batch_size]
                        payload_items = [item for _, _, item in batch]
                        batch_error = ""
                        batch_results: dict[str, tuple[bool, str]] = {}
                        try:
                            response = client.import_sets(import_payload(payload_items, runtime_settings))
                            batch_results = import_results(response)
                        except Exception as exc:
                            batch_error = f"Помилка API під час запуску за розкладом: {exc}"
                            logger.warning("Планувальник: %s", batch_error)
                            tick_error = batch_error

                        with self.state_lock:
                            for article, expected_updated_at, plan_item in batch:
                                current = store.get(article)
                                if current is None or normalize(current.get("updated_at")) != expected_updated_at:
                                    continue
                                if batch_error:
                                    store.record_schedule_retry(
                                        article,
                                        STATUS_SCHEDULE_ERROR,
                                        batch_error,
                                        self._next_retry_iso(now, current),
                                    )
                                    errors_count += 1
                                    dirty = True
                                    continue

                                success, msg = batch_results.get(
                                    plan_item.article,
                                    (False, "API не повернуло результат для цього набору."),
                                )
                                if success:
                                    full_msg = f"Активовано за розкладом. {msg}".strip()
                                    store.record(
                                        plan_item,
                                        status="synced",
                                        message=full_msg,
                                        source="scheduler",
                                        in_horoshop=True,
                                        activated_at=format_iso_datetime(now),
                                    )
                                    activated_count += 1
                                    dirty = True
                                    logger.info("Планувальник активував набір '%s' (ціна %s).", plan_item.article, plan_item.discounted_price)
                                else:
                                    store.record_schedule_retry(
                                        article,
                                        STATUS_SCHEDULE_ERROR,
                                        msg or "Помилка імпорту в Хорошоп.",
                                        self._next_retry_iso(now, current),
                                    )
                                    errors_count += 1
                                    dirty = True
                                    tick_error = msg

                if to_delete:
                    batch_size = max(1, int(getattr(runtime_settings, "batch_size", 50)))
                    for start in range(0, len(to_delete), batch_size):
                        batch = to_delete[start : start + batch_size]
                        batch_articles = [article for article, _, _ in batch]
                        batch_error = ""
                        batch_results: dict[str, tuple[bool, str]] = {}
                        try:
                            response = client.remove_sets(batch_articles)
                            batch_results = remove_results(response)
                        except Exception as exc:
                            batch_error = f"Помилка API під час автовидалення: {exc}"
                            logger.warning("Планувальник: %s", batch_error)
                            tick_error = batch_error

                        with self.state_lock:
                            for article, _, _ in batch:
                                current = store.get(article)
                                if current is None:
                                    continue
                                end_dt = parse_iso_datetime(current.get("scheduled_end_at"))
                                if end_dt is None or end_dt > now:
                                    continue
                                if batch_error:
                                    store.record_schedule_retry(
                                        article,
                                        "delete_error",
                                        batch_error,
                                        self._next_retry_iso(now, current),
                                    )
                                    errors_count += 1
                                    dirty = True
                                    continue

                                success, msg = batch_results.get(
                                    article,
                                    (False, "API не повернуло результат для цього набору."),
                                )
                                if success:
                                    full_msg = f"Автоматично видалено за розкладом. {msg}".strip()
                                    store.record_deletion(article, "deleted", full_msg, action="auto_delete")
                                    deleted_count += 1
                                    dirty = True
                                    logger.info("Планувальник автоматично видалив набір '%s'.", article)
                                elif is_not_found_message(msg):
                                    full_msg = f"Автовидалення завершено: набір вже відсутній у Хорошоп ({msg})."
                                    store.record_deletion(article, "deleted", full_msg, action="auto_delete")
                                    deleted_count += 1
                                    dirty = True
                                    logger.info("Планувальник прибрав набір '%s' (вже відсутній у Хорошоп).", article)
                                else:
                                    store.record_schedule_retry(
                                        article,
                                        "delete_error",
                                        msg or "Не вдалося видалити набір за розкладом.",
                                        self._next_retry_iso(now, current),
                                    )
                                    errors_count += 1
                                    dirty = True
                                    tick_error = msg

            with self.state_lock:
                if dirty:
                    store.save()

            summary = {
                "expired": expired_count,
                "activated": activated_count,
                "deleted": deleted_count,
                "errors": errors_count,
            }
            self.last_run_at = format_iso_datetime(now)
            self.last_summary = summary
            self.last_error = tick_error
            return summary
        finally:
            self._tick_lock.release()

    def activate_articles_now(self, articles: list[str], credentials: Credentials) -> dict[str, Any]:
        cleaned = list(dict.fromkeys(normalize(a) for a in articles if normalize(a)))
        if not cleaned:
            raise HoroshopSetsError("Виберіть хоча б один запланований набір для запуску.")

        with self._tick_lock:
            now = self.now_fn()
            runtime_settings, store = self.get_runtime()
            pending_entries: list[tuple[str, dict[str, Any]]] = []
            already_active: list[str] = []

            with self.state_lock:
                for article in cleaned:
                    entry = store.get(article)
                    if entry is None:
                        raise HoroshopSetsError(f"Набір '{article}' не знайдено в локальному реєстрі.")
                    if entry_in_horoshop(entry) and normalize(entry.get("status")) not in {STATUS_SCHEDULED, STATUS_SCHEDULE_ERROR}:
                        already_active.append(article)
                    else:
                        pending_entries.append((article, dict(entry)))

            if not pending_entries:
                return {
                    "items": [
                        {
                            "article": art,
                            "success": True,
                            "message": "Набір уже активний у Хорошоп.",
                        }
                        for art in already_active
                    ],
                    "activated": 0,
                    "errors": 0,
                    "success": True,
                }

            client = self.client_factory(runtime_settings, credentials)
            needs_catalog = any(_entry_needs_catalog(entry) for _, entry in pending_entries)
            catalog = CatalogIndex.from_raw(client.export_catalog()) if needs_catalog else None
            mappings = self.mappings_provider() if catalog is not None else ArticleMappings.empty()

            prepared: list[tuple[str, PlanItem]] = []
            for article, entry in pending_entries:
                plan_item = plan_item_from_entry(
                    entry,
                    catalog,
                    mappings,
                    scheduled_start_at_override="",
                )
                if not plan_item.ready:
                    raise HoroshopSetsError(f"{article}: {plan_item.error}")
                prepared.append((article, plan_item))

            results: dict[str, tuple[bool, str]] = {}
            batch_size = max(1, int(getattr(runtime_settings, "batch_size", 50)))
            for start in range(0, len(prepared), batch_size):
                batch = prepared[start : start + batch_size]
                response = client.import_sets(import_payload([pi for _, pi in batch], runtime_settings))
                results.update(import_results(response))

            dirty = False
            activated_count = 0
            error_count = 0
            output_items: list[dict[str, Any]] = [
                {
                    "article": art,
                    "success": True,
                    "message": "Набір уже активний у Хорошоп.",
                }
                for art in already_active
            ]

            with self.state_lock:
                for article, plan_item in prepared:
                    success, msg = results.get(
                        plan_item.article,
                        (False, "API не повернуло результат для цього набору."),
                    )
                    if success:
                        full_msg = f"Запущено вручну. {msg}".strip()
                        store.record(
                            plan_item,
                            status="synced",
                            message=full_msg,
                            source="api",
                            in_horoshop=True,
                            activated_at=format_iso_datetime(now),
                        )
                        activated_count += 1
                    else:
                        full_msg = msg or "Помилка запуску набору в Хорошоп."
                        store.record_schedule_retry(
                            article,
                            STATUS_SCHEDULE_ERROR,
                            full_msg,
                            self._next_retry_iso(now, store.get(article) or {}),
                        )
                        error_count += 1
                    dirty = True
                    output_items.append(
                        {
                            "article": article,
                            "success": success,
                            "message": full_msg,
                        }
                    )
                if dirty:
                    store.save()

            return {
                "items": output_items,
                "activated": activated_count,
                "errors": error_count,
                "success": error_count == 0,
            }

    def status_dict(self) -> dict[str, Any]:
        runtime_settings, store = self.get_runtime()
        scheduled_count = 0
        timed_active_count = 0
        schedule_errors_count = 0
        with self.state_lock:
            for entry in store.sets.values():
                status = normalize(entry.get("status"))
                in_horoshop = entry_in_horoshop(entry)
                if status == STATUS_SCHEDULE_ERROR or (status == "delete_error" and normalize(entry.get("scheduled_end_at"))):
                    schedule_errors_count += 1
                if status in {STATUS_SCHEDULED, STATUS_SCHEDULE_ERROR}:
                    scheduled_count += 1
                elif in_horoshop and normalize(entry.get("scheduled_end_at")):
                    timed_active_count += 1

        return {
            "enabled": bool(getattr(runtime_settings, "scheduler_enabled", True)),
            "running": self.is_running(),
            "poll_seconds": int(getattr(runtime_settings, "scheduler_poll_seconds", 15)),
            "last_run_at": self.last_run_at,
            "last_error": self.last_error,
            "last_summary": dict(self.last_summary),
            "counts": {
                "scheduled": scheduled_count,
                "timed_active": timed_active_count,
                "schedule_errors": schedule_errors_count,
            },
        }
