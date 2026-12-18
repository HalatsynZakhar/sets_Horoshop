from __future__ import annotations

import io
import json
import os
import re
import shutil
from dataclasses import dataclass
from datetime import UTC, date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from itertools import chain, product as cartesian_product
from pathlib import Path
from typing import Any
from urllib.parse import urljoin

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


DEFAULT_EXPORT_LIMIT = 500
SET_TITLE = "Разом дешевше"
PRICE_BASE_CURRENT = "current"
PRICE_BASE_RRC = "rrc"
STATUS_SCHEDULED = "scheduled"
STATUS_SCHEDULE_ERROR = "schedule_error"
DEFAULT_SCHEDULER_POLL_SECONDS = 15
PUBLIC_LOG_PATH_JSON_PATTERN = re.compile(r'("public_log_path"\s*:\s*")(?P<value>[^"]*)(")')
MAPPING_HEADER_MARKERS = (
    "артикул",
    "article",
    "варіант",
    "вариант",
    "variant",
    "подартикул",
    "підартикул",
    "субартикул",
    "source",
    "target",
    "ключ",
)


class HoroshopSetsError(RuntimeError):
    pass


@dataclass(frozen=True)
class Settings:
    domain: str
    host: str
    port: int
    currency: str
    title: str
    batch_size: int
    request_timeout_seconds: int
    state_file: Path
    public_log_path: Path = Path("logs")
    public_log_name: str = "horoshop_sets.log"
    login: str = ""
    password: str = ""
    auth_enabled: bool = True
    auth_login: str = "admin"
    auth_password: str = "Bublik44"
    scheduler_enabled: bool = True
    scheduler_poll_seconds: int = DEFAULT_SCHEDULER_POLL_SECONDS

    @property
    def public_log_file(self) -> Path:
        return self.public_log_path / self.public_log_name


@dataclass(frozen=True)
class Credentials:
    login: str = ""
    password: str = ""
    token: str = ""


@dataclass(frozen=True)
class SetRow:
    article: str
    display_articles: tuple[str, ...]
    discounted_price: Decimal | None
    row_number: int
    action: str = "upsert"
    title: str = ""
    enabled: bool = True
    sort_order: int | None = None
    discount_percent: Decimal | int | None = None
    currency: str = ""
    price_base: str = PRICE_BASE_CURRENT
    scheduled_start_at: str = ""
    scheduled_end_at: str = ""


@dataclass(frozen=True)
class CatalogProduct:
    article: str
    article_for_display: str
    price: Decimal | None = None
    price_old: Decimal | None = None


@dataclass(frozen=True)
class PlanItem:
    article: str
    display_articles: tuple[str, ...]
    discounted_price: Decimal | None
    products: tuple[str, ...]
    row_number: int
    error: str = ""
    action: str = "upsert"
    title: str = ""
    enabled: bool = True
    sort_order: int | None = None
    discount_percent: Decimal | int | None = None
    currency: str = ""
    price_base: str = PRICE_BASE_CURRENT
    base_price_sum: Decimal | None = None
    scheduled_start_at: str = ""
    scheduled_end_at: str = ""
    price_is_fixed: bool = False
    normalize_articles: bool = True
    source_display_articles: tuple[str, ...] = ()

    @property
    def ready(self) -> bool:
        return not self.error


def utc_now() -> str:
    return datetime.now(UTC).isoformat(timespec="seconds")


def local_now() -> datetime:
    return datetime.now().astimezone()


def format_iso_datetime(value: datetime | None) -> str:
    if value is None:
        return ""
    return value.astimezone().isoformat(timespec="seconds")


def parse_iso_datetime(value: Any) -> datetime | None:
    text = normalize(value)
    if not text:
        return None
    try:
        parsed = datetime.fromisoformat(text)
    except ValueError:
        return None
    return parsed.astimezone()


def format_excel_datetime(value: str | datetime | None) -> str:
    if value is None or value == "":
        return ""
    dt = value.astimezone() if isinstance(value, datetime) else parse_iso_datetime(value)
    if dt is None:
        return normalize(value)
    return dt.strftime("%d.%m.%Y %H:%M")


def is_future_start(start_at: datetime | None, now: datetime | None = None) -> bool:
    return start_at is not None and start_at > (now or local_now())


def entry_in_horoshop(entry: dict[str, Any] | None) -> bool:
    if not entry:
        return False
    if "in_horoshop" in entry:
        return bool(entry["in_horoshop"])
    return entry.get("status") not in {STATUS_SCHEDULED, STATUS_SCHEDULE_ERROR}


def parse_schedule_datetime(
    value: Any,
    *,
    is_end: bool = False,
    cell_number_format: str = "",
) -> datetime | None:
    if value is None:
        return None
    if isinstance(value, bool):
        raise ValueError("некоректне значення дати/часу.")
    if type(value) is date:
        base = (
            datetime(value.year, value.month, value.day, 23, 59, 59)
            if is_end
            else datetime(value.year, value.month, value.day, 0, 0, 0)
        )
        return base.astimezone()
    if isinstance(value, datetime):
        if is_end and (value.hour, value.minute, value.second, value.microsecond) == (0, 0, 0, 0) and cell_number_format:
            cleaned_fmt = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", cell_number_format.lower())
            if ("d" in cleaned_fmt or "y" in cleaned_fmt) and "h" not in cleaned_fmt and ":" not in cleaned_fmt:
                value = value.replace(hour=23, minute=59, second=59)
        return value.astimezone()

    text = " ".join(normalize(value).split())
    if not text:
        return None

    for date_fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%d.%m.%y"):
        try:
            parsed_date = datetime.strptime(text, date_fmt)
            if is_end:
                parsed_date = parsed_date.replace(hour=23, minute=59, second=59)
            return parsed_date.astimezone()
        except ValueError:
            continue

    if any(sep in text for sep in ("T", "t", " ", ":")):
        try:
            return datetime.fromisoformat(text).astimezone()
        except ValueError:
            pass

    for dt_fmt in (
        "%d.%m.%Y %H:%M",
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%y %H:%M",
        "%d.%m.%y %H:%M:%S",
        "%d/%m/%Y %H:%M",
        "%d/%m/%Y %H:%M:%S",
        "%Y.%m.%d %H:%M",
        "%Y.%m.%d %H:%M:%S",
    ):
        try:
            return datetime.strptime(text, dt_fmt).astimezone()
        except ValueError:
            continue

    raise ValueError(
        f"некоректний формат дати/часу «{text}». Використовуйте ДД.ММ.РРРР ГГ:ХХ (наприклад, 25.11.2026 09:00)."
    )


def validate_schedule_window(
    start_at: datetime | None,
    end_at: datetime | None,
    *,
    now: datetime | None = None,
    allow_past_end: bool = False,
) -> tuple[datetime | None, datetime | None]:
    if start_at is not None and end_at is not None and end_at <= start_at:
        raise ValueError("дата завершення акції має бути пізнішою за дату початку.")
    if not allow_past_end and end_at is not None and end_at <= (now or local_now()):
        raise ValueError("дата завершення акції не може бути в минулому.")
    return start_at, end_at


def normalize(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and not isinstance(value, bool) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def leading_zeros_count(text: str) -> int:
    count = 0
    for character in text:
        if character == "0":
            count += 1
        else:
            break
    return count


def normalize_article_code(value: Any) -> str:
    text = normalize(value)
    if not text:
        return ""
    raw_alpha = "".join(character if character.isalnum() else "-" for character in text).strip("-")
    zeros = leading_zeros_count(raw_alpha)
    cleaned = re.sub(r"-{2,}", "-", raw_alpha)
    if zeros > 0 and not cleaned.startswith("0" * zeros):
        cleaned = ("0" * zeros) + cleaned.lstrip("0")
    return cleaned


_COLOR_WORDS = frozenset((
    "black white blue green yellow red pink grey gray magenta orange purple violet silver gold brown "
    "beige cyan turquoise чорний білий синій зелений жовтий червоний рожевий сірий бежевий "
    "блакитний помаранчевий фіолетовий коричневий черный белый синий зеленый желтый "
    "красный розовый серый бежевый голубой оранжевый фиолетовый коричневый"
).split())


def _legacy_family(article: str, targets: tuple[str, ...]):
    def code(value):
        return re.sub(r"[\s_-]+", "-", value.strip().casefold())

    def color(value):
        words = code(value).split("-")
        return any(w in _COLOR_WORDS for w in words) and all(
            w in _COLOR_WORDS or w in {"dark", "light", "met", "metallic", "matt"} for w in words)

    key = code(article)
    if color(article):
        return ()
    codes = {code(value) for value in targets}
    detached_color = any(color(v) for v in targets)
    qualified_color = any(v.rsplit("-", 1)[-1] in _COLOR_WORDS for v in codes)
    family_roots = {p for p in codes if sum(v.startswith(p + "-") for v in codes) >= 2}
    if not detached_color and not qualified_color and not family_roots:
        return None
    parents = [p for p in codes if key.startswith(p + "-") and p != key]
    if parents:
        parent = max(parents, key=len)
        # Some catalogues repeat the model before the colour, e.g. S107H-S107H-Red.
        def variant(value):
            text = code(value)
            while text.startswith(parent + "-" + parent + "-"):
                text = text[len(parent) + 1:]
            return text
        return tuple(dict.fromkeys([article, *(v for v in targets if variant(v) == variant(article) and v.casefold() != article.casefold())]))
    children = [v for v in targets if code(v).startswith(key + "-")]
    if children and (detached_color or any(p != key and not p.startswith(key + "-") for p in family_roots)):
        return tuple(dict.fromkeys([article, *children]))
    if detached_color:
        # Detached colours in old files joined unrelated models. Only an exact
        # catalogue code remains actionable until explicit links are supplied.
        return (article,)
    return None


@dataclass(frozen=True)
class ArticleMappings:
    entries: dict[str, tuple[str, ...]]

    def __post_init__(self):
        folded = {}
        normalized = {}
        for source, targets in self.entries.items():
            folded.setdefault(source.casefold(), []).append(targets)
            key = normalize_article_code(source).casefold()
            normalized.setdefault((key, leading_zeros_count(key)), []).append(targets)
        object.__setattr__(self, "_folded", folded)
        object.__setattr__(self, "_normalized", normalized)

    @classmethod
    def empty(cls) -> "ArticleMappings":
        return cls({})

    def merged_with(self, other: "ArticleMappings") -> "ArticleMappings":
        combined = {source: list(targets) for source, targets in self.entries.items()}
        for source, targets in other.entries.items():
            combined.setdefault(source, []).extend(targets)
        result: dict[str, tuple[str, ...]] = {}
        for source, targets in combined.items():
            deduped = tuple(dict.fromkeys(targets))
            if any(target.casefold() != source.casefold() for target in deduped):
                result[source] = deduped
        return ArticleMappings(result)

    def targets_for(self, article: str, use_normalized: bool) -> tuple[str, ...]:
        if not self.entries:
            return (article,)
        exact = self.entries.get(article)
        if exact:
            return exact
        case_matches = self._folded.get(article.casefold(), ())
        if len(case_matches) == 1:
            return case_matches[0]
        if use_normalized:
            key = normalize_article_code(article).casefold()
            matches = self._normalized.get((key, leading_zeros_count(key)), ())
            if len(matches) == 1:
                return matches[0]
        return (article,)

    def rule_targets(self, article: str, use_normalized: bool = True) -> tuple[str, ...]:
        """Use direct rule members. A reverse edge to a broader parent is not a sibling."""
        if re.fullmatch(r"[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}", article, re.IGNORECASE):
            return (article,)
        targets = self.targets_for(article, use_normalized)
        members = {value.casefold() for value in targets} | {article.casefold()}
        # Legacy Excel exports flattened entire connected components into one row.
        # Narrow those components only when their codes give a verifiable family.
        if len(members) > 2:
            peers = [t for t in targets if t.casefold() != article.casefold()]
            dense = any({v.casefold() for v in self.targets_for(t, False)} == members for t in peers)
            if dense:
                narrowed = _legacy_family(article, targets)
                if narrowed is not None:
                    return narrowed
        result = [article]
        for target in targets:
            if target.casefold() == article.casefold():
                continue
            adjacent = {value.casefold() for value in self.targets_for(target, False)}
            if members < adjacent:
                continue
            result.append(target)
        return tuple(result)



def endpoint_url(domain: str, endpoint: str) -> str:
    return urljoin(f"{domain.rstrip('/')}/", endpoint.lstrip("/"))


def repair_public_log_path_json(config_text: str) -> str:
    def replace_path(match: re.Match[str]) -> str:
        path_value = re.sub(r"(?<!\\)\\(?!\\)", lambda _: "\\\\", match.group("value"))
        return f'{match.group(1)}{path_value}{match.group(3)}'

    return PUBLIC_LOG_PATH_JSON_PATTERN.sub(replace_path, config_text)


def load_settings(config_file: Path) -> Settings:
    config_text = config_file.read_text(encoding="utf-8-sig")
    try:
        raw = json.loads(config_text)
    except json.JSONDecodeError as original_error:
        repaired_config_text = repair_public_log_path_json(config_text)
        if repaired_config_text == config_text:
            raise original_error
        try:
            raw = json.loads(repaired_config_text)
        except json.JSONDecodeError:
            raise original_error
        try:
            config_file.write_text(repaired_config_text, encoding="utf-8")
        except OSError:
            pass
    if not isinstance(raw, dict):
        raise ValueError("config.json must contain an object.")

    horoshop = raw.get("horoshop") or {}
    server = raw.get("server") or {}
    logging_config = raw.get("logging") or {}
    auth_config = raw.get("auth") or {}
    scheduler_config = raw.get("scheduler") or {}
    if (
        not isinstance(horoshop, dict)
        or not isinstance(server, dict)
        or not isinstance(logging_config, dict)
        or not isinstance(scheduler_config, dict)
    ):
        raise ValueError("Sections horoshop, server, logging and scheduler must contain objects.")

    domain = normalize(horoshop.get("domain"))
    if not domain:
        raise ValueError("Set horoshop.domain in config.json.")
    currency = normalize(horoshop.get("currency", "UAH")).upper()
    if len(currency) != 3:
        raise ValueError("horoshop.currency must be a three-letter ISO code.")

    state_value = normalize(server.get("state_file", "data/sets_state.json"))
    state_file = Path(state_value)
    if not state_file.is_absolute():
        state_file = config_file.parent / state_file
    public_log_path = Path(normalize(logging_config.get("public_log_path", "logs")) or "logs")
    if not public_log_path.is_absolute():
        public_log_path = config_file.parent / public_log_path
    public_log_name = normalize(logging_config.get("public_log_name", "horoshop_sets.log")) or "horoshop_sets.log"
    if Path(public_log_name).name != public_log_name:
        raise ValueError("logging.public_log_name must be a file name without a path.")
    title = SET_TITLE

    login = normalize(horoshop.get("login"))
    password = normalize(horoshop.get("password"))

    auth_enabled = True
    auth_login = "admin"
    auth_password = "Bublik44"
    if isinstance(auth_config, dict):
        if "enabled" in auth_config:
            auth_enabled = bool(auth_config.get("enabled"))
        if normalize(auth_config.get("login")):
            auth_login = normalize(auth_config.get("login"))
        if normalize(auth_config.get("password")):
            auth_password = normalize(auth_config.get("password"))
    if (not auth_password or auth_password == "Bublik44") and normalize(raw.get("admin_password")):
        auth_password = normalize(raw.get("admin_password"))

    scheduler_enabled = bool(scheduler_config.get("enabled", True))
    scheduler_poll_seconds = max(
        5, min(3600, int(scheduler_config.get("poll_seconds", DEFAULT_SCHEDULER_POLL_SECONDS)))
    )

    return Settings(
        domain=domain.rstrip("/"),
        host=normalize(server.get("host", "0.0.0.0")) or "0.0.0.0",
        port=max(1, min(65535, int(server.get("port", 8093)))),
        currency=currency,
        title=title,
        batch_size=max(1, int(horoshop.get("batch_size", 50))),
        request_timeout_seconds=max(
            1, int(horoshop.get("request_timeout_seconds", 60))
        ),
        state_file=state_file,
        public_log_path=public_log_path,
        public_log_name=public_log_name,
        login=login,
        password=password,
        auth_enabled=auth_enabled,
        auth_login=auth_login,
        auth_password=auth_password,
        scheduler_enabled=scheduler_enabled,
        scheduler_poll_seconds=scheduler_poll_seconds,
    )


def parse_price(value: Any) -> Decimal:
    text = normalize(value).replace(" ", "").replace(",", ".")
    try:
        price = Decimal(text)
    except (InvalidOperation, ValueError) as error:
        raise ValueError("ціна має бути числом, більшим за нуль.") from error
    if price <= 0:
        raise ValueError("ціна має бути більшою за нуль.")
    return price.quantize(Decimal("0.01"))


def parse_catalog_price(value: Any) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    text = normalize(value).replace(" ", "").replace(",", ".")
    if not text:
        return None
    try:
        price = Decimal(text)
    except (InvalidOperation, ValueError):
        return None
    if price <= 0:
        return None
    return price.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def parse_discount_percent(value: Any) -> Decimal | None:
    if value is None or isinstance(value, bool):
        return None
    text = normalize(value).replace("%", "").replace(" ", "").replace(",", ".")
    if text.startswith("-"):
        text = text[1:].strip()
    if not text:
        return None
    try:
        discount = Decimal(text)
    except (InvalidOperation, ValueError) as error:
        raise ValueError("знижка має бути числом у відсотках (від 0 до 99).") from error
    if discount < 0 or discount >= 100:
        raise ValueError("знижка має бути в межах від 0 до 99%.")
    return discount.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def format_discount(value: Decimal | int | float | str | None) -> str:
    if value is None or normalize(value) == "":
        return ""
    try:
        dec = Decimal(normalize(value).replace(",", "."))
    except (InvalidOperation, ValueError):
        return normalize(value)
    if dec == dec.to_integral_value():
        return str(int(dec))
    return str(dec.normalize())


def parse_price_base(value: Any, default: str = PRICE_BASE_CURRENT) -> str:
    text = normalize(value).casefold()
    if not text:
        return default
    current_aliases = {
        "current",
        "current_price",
        "price",
        "ціна",
        "цена",
        "поточна",
        "поточна ціна",
        "актуальна",
        "актуальна ціна",
        "текущая",
        "текущая цена",
        "актуальная",
        "актуальная цена",
    }
    rrc_aliases = {
        "rrc",
        "rrp",
        "old",
        "old_price",
        "price_old",
        "ррц",
        "сума ррц",
        "сумма ррц",
        "стара",
        "стара ціна",
        "старая",
        "старая цена",
        "ррц (стара ціна)",
        "ррц (старая цена)",
        "сума ррц (старої ціни)",
        "сумма ррц (старой цены)",
    }
    if text in current_aliases:
        return PRICE_BASE_CURRENT
    if text in rrc_aliases:
        return PRICE_BASE_RRC
    raise ValueError("база розрахунку має бути «Ціна» (актуальна ціна) або «РРЦ» (стара ціна).")


def price_base_label(value: Any) -> str:
    return "РРЦ" if normalize(value).casefold() == PRICE_BASE_RRC else "Ціна"


def calculate_discounted_price(base_price_sum: Decimal, discount_percent: Decimal) -> Decimal:
    raw = base_price_sum * (Decimal("100") - discount_percent) / Decimal("100")
    return raw.quantize(Decimal("1"), rounding=ROUND_HALF_UP)


def split_display_articles(value: Any) -> tuple[str, ...]:
    values = tuple(item.strip() for item in normalize(value).split(";") if item.strip())
    if len(values) < 2:
        raise ValueError("у наборі має бути щонайменше два артикули товарів.")
    if len({item.casefold() for item in values}) != len(values):
        raise ValueError("артикули товарів у наборі не можуть повторюватися.")
    return values


def build_set_article(display_articles: tuple[str, ...]) -> str:
    return ".".join(display_articles)


def parse_action(value: Any) -> str:
    action = normalize(value).casefold()
    aliases = {
        "": "upsert",
        "обновить": "upsert",
        "создать": "upsert",
        "update": "upsert",
        "upsert": "upsert",
        "удалить": "delete",
        "delete": "delete",
        "да": "delete",
        "так": "delete",
        "yes": "delete",
        "1": "delete",
        "нет": "upsert",
        "ні": "upsert",
        "no": "upsert",
        "0": "upsert",
        "принять на учет": "register",
        "принять на учёт": "register",
        "учет": "register",
        "учёт": "register",
        "register": "register",
    }
    if action not in aliases:
        raise ValueError("у колонці «Видалити (Так)» вкажіть Так або залиште її порожньою.")
    return aliases[action]


def parse_bool(value: Any, default: bool = True) -> bool:
    text = normalize(value).casefold()
    if not text:
        return default
    if text in {"да", "true", "1", "yes", "y"}:
        return True
    if text in {"нет", "false", "0", "no", "n"}:
        return False
    raise ValueError("значение активности должно быть Да или Нет.")


def parse_optional_int(value: Any, label: str, minimum: int, maximum: int | None = None) -> int | None:
    text = normalize(value)
    if not text:
        return None
    try:
        parsed = int(text)
    except ValueError as error:
        raise ValueError(f"{label} должно быть целым числом.") from error
    if parsed < minimum or (maximum is not None and parsed > maximum):
        limits = f"от {minimum} до {maximum}" if maximum is not None else f"не меньше {minimum}"
        raise ValueError(f"{label} должно быть {limits}.")
    return parsed


def _detect_excel_columns(
    header_row: list[Any] | tuple[Any, ...],
) -> tuple[int | None, int, int, int | None, int | None]:
    action_idx: int | None = None
    discount_idx: int | None = None
    price_base_idx: int | None = None
    start_idx: int | None = None
    end_idx: int | None = None
    for idx in range(3, len(header_row)):
        header = normalize(header_row[idx]).casefold()
        if not header:
            continue
        if any(
            word in header
            for word in (
                "завершен",
                "окончан",
                "кінець",
                "конец",
                "автовидален",
                "автоудален",
                "дата видален",
                "дата удален",
                "end",
                "expir",
                "фініш",
                "финиш",
            )
        ):
            end_idx = idx
        elif any(word in header for word in ("початок", "початку", "начал", "старт", "start", "активац")):
            start_idx = idx
        elif any(word in header for word in ("видалити", "удалить", "дія", "действие", "action", "delete")):
            action_idx = idx
        elif any(word in header for word in ("знижка", "скидка", "discount")):
            discount_idx = idx
        elif any(word in header for word in ("база", "ррц", "тип ціни", "тип цены", "розрахунок", "розрахунку", "расчет", "расчёт", "base")):
            price_base_idx = idx

    if action_idx == 3:
        resolved_discount = discount_idx if discount_idx is not None else 4
        resolved_base = price_base_idx if price_base_idx is not None else 5
        default_start, default_end = 6, 7
    else:
        resolved_discount = discount_idx if discount_idx is not None else 3
        resolved_base = price_base_idx if price_base_idx is not None else 4
        default_start, default_end = 5, 6

    claimed = {x for x in (action_idx, resolved_discount, resolved_base) if x is not None}
    resolved_start = start_idx if start_idx is not None else (default_start if default_start not in claimed else None)
    if resolved_start is not None:
        claimed.add(resolved_start)
    resolved_end = end_idx if end_idx is not None else (default_end if default_end not in claimed else None)
    return (action_idx, resolved_discount, resolved_base, resolved_start, resolved_end)


def _cell_value(cell: Any, is_discount: bool = False) -> Any:
    if cell is None or not hasattr(cell, "value"):
        return cell
    value = cell.value
    if (
        is_discount
        and isinstance(value, (int, float, Decimal))
        and not isinstance(value, bool)
        and "%" in str(getattr(cell, "number_format", "") or "")
    ):
        try:
            dec = Decimal(str(value))
            if Decimal("0") < abs(dec) < Decimal("1"):
                return dec * Decimal("100")
        except (InvalidOperation, ValueError):
            pass
    return value


def _is_percent_cell(cell: Any) -> bool:
    if cell is None:
        return False
    value = cell.value if hasattr(cell, "value") else cell
    if isinstance(value, str) and "%" in value:
        return True
    if (
        hasattr(cell, "number_format")
        and "%" in str(getattr(cell, "number_format", "") or "")
        and isinstance(value, (int, float, Decimal))
        and not isinstance(value, bool)
    ):
        return True
    return False


def _is_header_row(row: tuple[Any, ...], row_number: int) -> bool:
    col0 = normalize(row[0] if len(row) > 0 else "").casefold()
    col1 = normalize(row[1] if len(row) > 1 else "").casefold()
    col2 = normalize(row[2] if len(row) > 2 else "").casefold()
    if col0 in {
        "article",
        "артикул",
        "артикул набору",
        "артикул набору (необов'язково)",
        "артикул набора",
    } or col0.startswith(("артикул набору", "артикул набора")):
        return True
    if row_number == 1 and ";" not in col1:
        if any(word in col1 for word in ("артикул", "товар", "display", "product")):
            return True
        if any(word in col2 for word in ("ціна", "цена", "price", "знижка", "скидка")):
            return True
    return False


def parse_excel_sets(
    data: bytes,
    default_discount_percent: Decimal | None = None,
    default_price_base: str = PRICE_BASE_CURRENT,
    default_start_at: datetime | None = None,
    default_end_at: datetime | None = None,
    now: datetime | None = None,
) -> list[SetRow]:
    try:
        workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception as error:
        raise ValueError(
            "Не вдалося прочитати Excel-файл. Переконайтеся, що це коректний файл .xlsx або .xlsm."
        ) from error
    try:
        worksheet = workbook.worksheets[0]
        rows: list[SetRow] = []
        seen_articles: set[str] = set()
        action_idx: int | None = None
        discount_idx, price_base_idx = 3, 4
        start_idx: int | None = 5
        end_idx: int | None = 6
        normalized_default_base = parse_price_base(default_price_base, default=PRICE_BASE_CURRENT)
        for row_number, cell_row in enumerate(worksheet.iter_rows(values_only=False), start=1):
            if not cell_row:
                continue
            row = tuple(_cell_value(cell) for cell in cell_row)
            if all(normalize(value) == "" for value in row[:12]):
                continue
            article = normalize(row[0] if len(row) > 0 else "")
            if _is_header_row(row, row_number):
                action_idx, discount_idx, price_base_idx, start_idx, end_idx = _detect_excel_columns(row)
                continue
            try:
                if action_idx is not None:
                    raw_action = row[action_idx] if len(row) > action_idx else ""
                    action = parse_action(raw_action)
                else:
                    col3_text = normalize(row[3] if len(row) > 3 else "").casefold()
                    if col3_text in {"удалить", "delete", "да", "так", "yes"}:
                        action = "delete"
                    elif col3_text in {"принять на учет", "принять на учёт", "учет", "учёт", "register"}:
                        action = "register"
                    else:
                        action = "upsert"

                if action == "delete":
                    if not article:
                        raise ValueError("для видалення вкажіть артикул набору.")
                    key = article.casefold()
                    if key in seen_articles:
                        raise ValueError(f"артикул набору '{article}' повторюється.")
                    seen_articles.add(key)
                    rows.append(SetRow(article, (), None, row_number, action=action))
                    continue
                display_articles = split_display_articles(row[1] if len(row) > 1 else "")
                article = article or build_set_article(display_articles)
                key = article.casefold()
                if key in seen_articles:
                    raise ValueError(f"артикул набору '{article}' повторюється.")
                seen_articles.add(key)

                price_cell = cell_row[2] if len(cell_row) > 2 else None
                raw_price = normalize(_cell_value(price_cell))
                discount_cell = cell_row[discount_idx] if len(cell_row) > discount_idx else None
                raw_discount = _cell_value(discount_cell, is_discount=True)
                raw_price_base = row[price_base_idx] if len(row) > price_base_idx else None

                if _is_percent_cell(price_cell) and normalize(raw_discount) == "":
                    raw_discount = _cell_value(price_cell, is_discount=True)
                    raw_price = ""

                row_discount = parse_discount_percent(raw_discount)

                if raw_price:
                    price: Decimal | None = parse_price(raw_price)
                    discount_percent = row_discount
                    price_base = (
                        parse_price_base(raw_price_base, default=PRICE_BASE_CURRENT)
                        if normalize(raw_price_base)
                        else PRICE_BASE_CURRENT
                    )
                else:
                    price = None
                    discount_percent = (
                        row_discount
                        if row_discount is not None
                        else (default_discount_percent if default_discount_percent is not None else Decimal("0.00"))
                    )
                    price_base = parse_price_base(raw_price_base, default=normalized_default_base)

                start_cell = cell_row[start_idx] if start_idx is not None and start_idx < len(cell_row) else None
                end_cell = cell_row[end_idx] if end_idx is not None and end_idx < len(cell_row) else None
                row_start = parse_schedule_datetime(
                    _cell_value(start_cell),
                    is_end=False,
                    cell_number_format=str(getattr(start_cell, "number_format", "") or ""),
                )
                row_end = parse_schedule_datetime(
                    _cell_value(end_cell),
                    is_end=True,
                    cell_number_format=str(getattr(end_cell, "number_format", "") or ""),
                )
                effective_start = row_start if row_start is not None else default_start_at
                effective_end = row_end if row_end is not None else default_end_at
                validate_schedule_window(effective_start, effective_end, now=now)

                title = ""
                enabled = True
                sort_order = None
                currency = ""
            except ValueError as error:
                raise ValueError(f"Рядок {row_number}: {error}") from error
            rows.append(
                SetRow(
                    article,
                    display_articles,
                    price,
                    row_number,
                    action=action,
                    title=title,
                    enabled=enabled,
                    sort_order=sort_order,
                    discount_percent=discount_percent,
                    currency=currency,
                    price_base=price_base,
                    scheduled_start_at=format_iso_datetime(effective_start),
                    scheduled_end_at=format_iso_datetime(effective_end),
                )
            )
        if not rows:
            raise ValueError("Excel не містить жодного набору.")
        return rows
    finally:
        workbook.close()


def build_excel_template() -> bytes:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Набори"
    worksheet.append(
        [
            "Артикул набору (необов'язково)",
            "Артикули відображення товарів",
            "Кінцева ціна",
            "Знижка %",
            "База розрахунку (Ціна / РРЦ)",
            "Початок акції (ДД.ММ.РРРР ГГ:ХХ)",
            "Завершення акції (ДД.ММ.РРРР ГГ:ХХ)",
        ]
    )
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = "A1:G1"
    worksheet.column_dimensions["A"].width = 28
    worksheet.column_dimensions["B"].width = 58
    worksheet.column_dimensions["C"].width = 18
    worksheet.column_dimensions["D"].width = 14
    worksheet.column_dimensions["E"].width = 28
    worksheet.column_dimensions["F"].width = 30
    worksheet.column_dimensions["G"].width = 32

    header_fill = PatternFill("solid", fgColor="166534")
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    for row in range(2, 102):
        worksheet.cell(row=row, column=1).number_format = "@"
        worksheet.cell(row=row, column=2).number_format = "@"
        worksheet.cell(row=row, column=3).number_format = "0.00"
        worksheet.cell(row=row, column=4).number_format = "0.##"
        worksheet.cell(row=row, column=5).number_format = "@"
        worksheet.cell(row=row, column=6).number_format = "@"
        worksheet.cell(row=row, column=7).number_format = "@"

    guide = workbook.create_sheet("Інструкція")
    guide.column_dimensions["A"].width = 105
    guide["A1"] = "Шаблон для створення та оновлення наборів"
    guide["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    guide["A1"].fill = header_fill
    guide.merge_cells("A1:B1")
    instructions = [
        "Заповнюйте лист «Набори». Кожен рядок створює або оновлює один набір.",
        "Артикул набору необов'язковий: якщо залишити його порожнім, він буде складений з артикулів товарів через крапку.",
        "Артикули товарів: щонайменше два значення article_for_display, розділені крапкою з комою (;).",
        "Кінцева ціна: ціна набору після знижки. Якщо залишити поле порожнім, ціна буде розрахована автоматично за вказаною знижкою % (із заокругленням до цілих).",
        "Знижка %: додаткова знижка у відсотках (наприклад, 10), яка застосовується, якщо «Кінцева ціна» не заповнена.",
        "База розрахунку (Ціна / РРЦ): вкажіть «Ціна» (сума актуальних цін товарів) або «РРЦ» (сума старих цін / РРЦ товарів). При розрахунку від РРЦ у кожного товару в наборі обов'язково має бути заповнена стара ціна.",
        "Початок акції (необов'язково): дата та час автостворення набору, наприклад 25.11.2026 09:00. Якщо порожньо або дата вже настала — набір створюється одразу. Якщо вказати лише дату (без часу) — запуск о 00:00.",
        "Завершення акції (необов'язково): дата та час автоматичного видалення набору з Хорошоп, наприклад 30.11.2026 23:59. Якщо вказати лише дату — видалення відбудеться о 23:59:59. Порожнє поле — безстроковий набір.",
        "Для масового видалення вивантажте реєстр: у ньому є окрема колонка «Видалити (Так)».",
    ]
    for row, instruction in enumerate(instructions, start=3):
        cell = guide.cell(row=row, column=1, value=instruction)
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    guide.freeze_panes = "A3"

    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def header_key(value: Any) -> str:
    return " ".join(normalize(value).casefold().split())


def mapping_column_indexes(headers: tuple[Any, ...]) -> tuple[int, ...]:
    indexes = tuple(index for index, value in enumerate(headers) if normalize(value))
    if len(indexes) < 2:
        raise ValueError("У файлі сопоставлень має бути мінімум два стовпці з варіантами артикула.")
    return indexes


def is_mapping_header(row: tuple[Any, ...]) -> bool:
    return any(marker in header_key(value) for value in row for marker in MAPPING_HEADER_MARKERS)


def parse_article_mappings(data: bytes) -> ArticleMappings:
    try:
        workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except Exception as error:
        raise ValueError(
            "Не вдалося прочитати файл сопоставлень. Переконайтеся, що це коректний файл .xlsx або .xlsm."
        ) from error
    try:
        worksheet = workbook.worksheets[0]
        iterator = worksheet.iter_rows(values_only=True)
        try:
            first_row = next(iterator)
        except StopIteration as error:
            raise ValueError("Файл сопоставлень порожній.") from error
        color_columns = {i for i, label in enumerate(first_row)
                         if header_key(label) in {"колір", "цвет", "color", "colour"}}
        if header_key(first_row[0]) == "ключ правила":
            directed = {}
            for number, row in enumerate(iterator, 2):
                if not any(value is not None for value in row):
                    continue
                source = normalize(row[0])
                targets = [normalize(value) for value in row[1:] if normalize(value)]
                if not source or not targets:
                    raise ValueError(f"Рядок {number}: вкажіть ключ правила та відповідності")
                codes = [source, *targets]
                zeros = {}
                for code in codes:
                    stripped = code.lstrip("0").casefold()
                    if stripped in zeros and zeros[stripped] != code.casefold():
                        raise ValueError(f"Рядок {number}: різні початкові нулі")
                    zeros[stripped] = code.casefold()
                directed.setdefault(source, []).extend(targets)
            return ArticleMappings({key: tuple(dict.fromkeys(values)) for key, values in directed.items()})

        has_header = is_mapping_header(first_row)
        if has_header:
            column_indexes = mapping_column_indexes(first_row)
            rows = iterator
            start_row = 2
        else:
            column_indexes = tuple(range(len(first_row)))
            rows = chain((first_row,), iterator)
            start_row = 1
        mappings: dict[str, list[str]] = {}
        for row_number, row in enumerate(rows, start=start_row):
            if not row or all(value is None for value in row):
                continue
            if has_header:
                raw_articles = [
                    normalize(row[index] if index < len(row) else None)
                    for index in column_indexes
                    if normalize(row[index] if index < len(row) else None)
                ]
            else:
                raw_articles = [normalize(value) for value in row if normalize(value)]
            if has_header and color_columns:
                codes = [normalize(row[i]) for i in column_indexes if i < len(row) and i not in color_columns and normalize(row[i])]
                if not codes:
                    continue
                parent_column = next((i for i in column_indexes if "куп" in header_key(first_row[i])
                                      or header_key(first_row[i]) in {"артикул", "артикул 1с"}), None)
                base = normalize(row[parent_column]) if parent_column is not None and parent_column < len(row) else codes[0]
                raw_articles = codes + [f"{base}_{normalize(row[i])}" for i in sorted(color_columns)
                                        if base and i < len(row) and normalize(row[i])]
            unique_articles: list[str] = list(dict.fromkeys(raw_articles))
            if len(unique_articles) < 2:
                continue
            if len({a.casefold() for a in unique_articles}) < 2:
                continue
            for i in range(len(unique_articles)):
                for j in range(i + 1, len(unique_articles)):
                    a, b = unique_articles[i], unique_articles[j]
                    if a.lstrip("0") == b.lstrip("0") and a != b:
                        raise ValueError(
                            f"Рядок {row_number}: артикули «{a}» та «{b}» відрізняються лише початковими нулями (це різні бренди/товари). "
                            f"Їх заборонено зіставляти один з одним."
                        )
            for source in unique_articles:
                mappings.setdefault(source, []).extend(unique_articles)

        final_entries: dict[str, tuple[str, ...]] = {}
        for source, targets in mappings.items():
            deduped = tuple(dict.fromkeys(targets))
            if any(target.casefold() != source.casefold() for target in deduped):
                final_entries[source] = deduped

        if not final_entries:
            raise ValueError(
                "У файлі сопоставлень немає жодного корисного правила (усі рядки порожні, містять лише один артикул або однакові значення)."
            )
        return ArticleMappings(final_entries)
    finally:
        workbook.close()


def load_article_mappings(path: Path) -> ArticleMappings:
    if not path.exists():
        return ArticleMappings.empty()
    try:
        raw_entries = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as error:
        raise HoroshopSetsError(f"Не вдалося прочитати базу сопоставлень: {path}.") from error
    if not isinstance(raw_entries, dict):
        raise HoroshopSetsError("База сопоставлень має некоректний формат.")
    entries: dict[str, tuple[str, ...]] = {}
    for source, targets in raw_entries.items():
        source_article = normalize(source)
        if not source_article or not isinstance(targets, list):
            raise HoroshopSetsError("База сопоставлень має некоректний формат.")
        target_articles = tuple(dict.fromkeys(normalize(target) for target in targets if normalize(target)))
        if not target_articles:
            raise HoroshopSetsError("База сопоставлень має некоректний формат.")
        if any(target.casefold() != source_article.casefold() for target in target_articles):
            entries[source_article] = target_articles
    return ArticleMappings(entries)


def save_article_mappings(path: Path, mappings: ArticleMappings) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    serialized = {source: list(targets) for source, targets in mappings.entries.items()}
    temporary_path = path.with_suffix(path.suffix + ".tmp")
    try:
        temporary_path.write_text(json.dumps(serialized, ensure_ascii=False, indent=2), encoding="utf-8")
        temporary_path.replace(path)
    except OSError as error:
        raise HoroshopSetsError(f"Не вдалося зберегти базу сопоставлень: {path}.") from error


def extract_clusters(mappings: ArticleMappings) -> list[list[str]]:
    visited: set[str] = set()
    clusters: list[list[str]] = []
    for source in sorted(mappings.entries.keys()):
        if source in visited:
            continue
        cluster: list[str] = []
        queue = [source]
        visited.add(source)
        while queue:
            current = queue.pop(0)
            cluster.append(current)
            for target in mappings.entries.get(current, ()):
                if target not in visited:
                    visited.add(target)
                    queue.append(target)
        if len(cluster) >= 2:
            clusters.append(sorted(cluster))
    clusters.sort(key=lambda item: item[0])
    return clusters


def _style_mappings_header(worksheet: Any) -> None:
    header_fill = PatternFill("solid", fgColor="166534")
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")


def build_mappings_excel(mappings: ArticleMappings) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Таблиця сопоставлень"

    rules = sorted(mappings.entries.items())
    max_cols = max((1 + len(targets) for _, targets in rules), default=2)
    headers = ["Ключ правила", *(f"Відповідність {i}" for i in range(1, max_cols))]
    sheet.append(headers)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{sheet.cell(row=1, column=len(headers)).coordinate}"
    _style_mappings_header(sheet)

    for row_index, (source, targets) in enumerate(rules, start=2):
        sheet.append([source, *targets])
        for column_index in range(1, max_cols + 1):
            sheet.cell(row=row_index, column=column_index).number_format = "@"

    for column_index in range(1, max_cols + 1):
        column_letter = sheet.cell(row=1, column=column_index).column_letter
        sheet.column_dimensions[column_letter].width = 30

    register_sheet = workbook.create_sheet("Повний реєстр")
    register_headers = ["Пошуковий артикул", "Кількість відповідностей", "Всі відповідні артикули"]
    register_sheet.append(register_headers)
    register_sheet.freeze_panes = "A2"
    register_sheet.auto_filter.ref = "A1:C1"
    _style_mappings_header(register_sheet)

    for row_index, (source, targets) in enumerate(sorted(mappings.entries.items()), start=2):
        register_sheet.append([source, len(targets), ", ".join(targets)])
        register_sheet.cell(row=row_index, column=1).number_format = "@"
        register_sheet.cell(row=row_index, column=3).number_format = "@"

    register_sheet.column_dimensions["A"].width = 28
    register_sheet.column_dimensions["B"].width = 24
    register_sheet.column_dimensions["C"].width = 60

    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


class CatalogIndex:
    def __init__(self, products: list[CatalogProduct]):
        products = [product for product in products if not product.article.strip().upper().endswith("-BOX-DMG")]
        self.products = products
        self.product_articles = {product.article for product in products}
        self.by_article = {product.article: product for product in products}
        self.by_article_folded: dict[str, list[CatalogProduct]] = {}
        self.by_display: dict[str, list[CatalogProduct]] = {}
        self.by_display_folded: dict[str, list[CatalogProduct]] = {}
        self.by_normalized: dict[str, list[CatalogProduct]] = {}
        for product in products:
            if product.article:
                self.by_article_folded.setdefault(product.article.casefold(), []).append(product)
            if product.article_for_display:
                self.by_display.setdefault(product.article_for_display, []).append(product)
                self.by_display_folded.setdefault(
                    product.article_for_display.casefold(), []
                ).append(product)
            for key in {product.article, product.article_for_display} - {""}:
                normalized = normalize_article_code(key)
                if normalized:
                    self.by_normalized.setdefault(normalized.casefold(), []).append(product)

    @classmethod
    def from_raw(cls, raw_products: list[dict[str, Any]]) -> "CatalogIndex":
        products = []
        for raw in raw_products:
            if not isinstance(raw, dict):
                continue
            article = normalize(raw.get("article"))
            if article:
                products.append(
                    CatalogProduct(
                        article=article,
                        article_for_display=normalize(raw.get("article_for_display")),
                        price=parse_catalog_price(raw.get("price")),
                        price_old=parse_catalog_price(
                            raw.get("price_old") if raw.get("price_old") is not None else raw.get("old_price")
                        ),
                    )
                )
        return cls(products)

    def resolve_product(self, display_article: str, use_normalized: bool = False) -> tuple[CatalogProduct | None, str]:
        exact = list({item.article: item for item in self.by_display.get(display_article, [])}.values())
        if len(exact) == 1:
            return exact[0], ""
        if len(exact) > 1:
            return None, f"Артикул відображення '{display_article}' не є унікальним."
        insensitive = list({item.article: item for item in self.by_display_folded.get(display_article.casefold(), [])}.values())
        if len(insensitive) == 1:
            return insensitive[0], ""
        if len(insensitive) > 1:
            return None, f"Артикул відображення '{display_article}' не є унікальним."
        if display_article in self.by_article:
            return self.by_article[display_article], ""
        internal_folded = list({item.article: item for item in self.by_article_folded.get(display_article.casefold(), [])}.values())
        if len(internal_folded) == 1:
            return internal_folded[0], ""
        if len(internal_folded) > 1:
            return None, f"Артикул '{display_article}' не є унікальним."
        if use_normalized:
            norm_val = normalize_article_code(display_article)
            zeros = leading_zeros_count(norm_val)
            normalized = norm_val.casefold()
            candidates = self.by_normalized.get(normalized, [])
            valid_candidates = []
            for item in candidates:
                for key in {item.article, item.article_for_display} - {""}:
                    norm_k = normalize_article_code(key)
                    if norm_k.casefold() == normalized and leading_zeros_count(norm_k) == zeros:
                        valid_candidates.append(item)
                        break
            normalized_matches = list({item.article: item for item in valid_candidates}.values())
            if len(normalized_matches) == 1:
                return normalized_matches[0], ""
            if len(normalized_matches) > 1:
                return None, f"Нормалізований артикул '{norm_val}' для '{display_article}' не є унікальним."
        return None, f"Артикул відображення '{display_article}' не знайдений у каталозі."

    def resolve_display_article(self, display_article: str, use_normalized: bool = False) -> tuple[str | None, str]:
        product, error = self.resolve_product(display_article, use_normalized=use_normalized)
        return (product.article if product else None), error

    def resolve_variants(
        self,
        display_article: str,
        use_normalized: bool = False,
        mappings: ArticleMappings | None = None,
    ) -> tuple[list[CatalogProduct], str]:
        targets = mappings.rule_targets(display_article, use_normalized) if mappings is not None else (display_article,)
        matched: list[CatalogProduct] = []
        seen_articles: set[str] = set()
        resolution_errors: list[str] = []
        for target_article in targets:
            product, error = self.resolve_product(target_article, use_normalized=use_normalized)
            if product is not None:
                if product.article not in seen_articles:
                    seen_articles.add(product.article)
                    matched.append(product)
            elif error and "не знайдений у каталозі" not in error:
                resolution_errors.append(error)
        if matched:
            return matched, ""
        if resolution_errors:
            return [], resolution_errors[0]
        if len(targets) > 1:
            return [], f"Жоден варіант артикула для '{display_article}' не знайдений у каталозі."
        return [], f"Артикул відображення '{display_article}' не знайдений у каталозі."


def _calculate_combo_price(
    row: SetRow,
    resolved_products: list[tuple[str, CatalogProduct]],
) -> tuple[Decimal | None, Decimal | None, str, str]:
    discounted_price = row.discounted_price
    base_price_sum: Decimal | None = None
    price_base = row.price_base or PRICE_BASE_CURRENT
    error = ""

    if discounted_price is None:
        try:
            price_base = parse_price_base(row.price_base, default=PRICE_BASE_CURRENT)
            discount_dec = parse_discount_percent(row.discount_percent)
        except ValueError as calc_error:
            error = str(calc_error)
            discount_dec = None

        if not error and discount_dec is None:
            discount_dec = Decimal("0.00")
        if not error and discount_dec is not None:
            if price_base == PRICE_BASE_RRC:
                missing_rrc = [
                    disp for disp, prod in resolved_products if prod.price_old is None or prod.price_old <= 0
                ]
                if missing_rrc:
                    quoted = ", ".join(f"'{disp}'" for disp in missing_rrc)
                    noun = "товару" if len(missing_rrc) == 1 else "товарів"
                    error = f"Для {noun} {quoted} у каталозі не вказана стара ціна (РРЦ)."
                else:
                    base_price_sum = sum(
                        (prod.price_old for _, prod in resolved_products if prod.price_old is not None),
                        Decimal("0.00"),
                    )
            else:
                missing_price = [
                    disp for disp, prod in resolved_products if prod.price is None or prod.price <= 0
                ]
                if missing_price:
                    quoted = ", ".join(f"'{disp}'" for disp in missing_price)
                    noun = "товару" if len(missing_price) == 1 else "товарів"
                    error = f"Для {noun} {quoted} у каталозі не вказана актуальна ціна."
                else:
                    base_price_sum = sum(
                        (prod.price for _, prod in resolved_products if prod.price is not None),
                        Decimal("0.00"),
                    )

            if not error and base_price_sum is not None:
                discounted_price = calculate_discounted_price(base_price_sum, discount_dec)
                if discounted_price <= 0:
                    error = "Розрахована кінцева ціна набору має бути більшою за нуль."
                    discounted_price = None

    return discounted_price, base_price_sum, price_base, error


def prepare_plan(
    rows: list[SetRow],
    catalog: CatalogIndex,
    normalize_articles: bool = False,
    mappings: ArticleMappings | None = None,
) -> list[PlanItem]:
    plan: list[PlanItem] = []
    active_mappings = mappings or ArticleMappings.empty()
    explicit_row_articles = {row.article.casefold() for row in rows if row.action != "delete" and row.article}
    seen_plan_articles: set[str] = set()

    for row in rows:
        if row.action == "delete":
            plan.append(
                PlanItem(
                    article=row.article,
                    display_articles=(),
                    discounted_price=None,
                    products=(),
                    row_number=row.row_number,
                    action="delete",
                )
            )
            continue
        if row.article in catalog.product_articles:
            plan.append(
                PlanItem(
                    article=row.article,
                    display_articles=row.display_articles,
                    discounted_price=row.discounted_price,
                    products=(),
                    row_number=row.row_number,
                    error="Артикул набору збігається з артикулом наявного товару.",
                    action=row.action,
                    title=row.title,
                    enabled=row.enabled,
                    sort_order=row.sort_order,
                    discount_percent=row.discount_percent,
                    currency=row.currency,
                    price_base=row.price_base,
                    scheduled_start_at=row.scheduled_start_at,
                    scheduled_end_at=row.scheduled_end_at,
                    price_is_fixed=(row.discounted_price is not None),
                    normalize_articles=normalize_articles,
                    source_display_articles=row.display_articles,
                )
            )
            continue

        candidates_per_position: list[list[CatalogProduct]] = []
        error = ""
        for display_article in row.display_articles:
            variants, error = catalog.resolve_variants(
                display_article,
                use_normalized=normalize_articles,
                mappings=active_mappings,
            )
            if error:
                break
            candidates_per_position.append(variants)

        if error:
            plan.append(
                PlanItem(
                    article=row.article,
                    display_articles=row.display_articles,
                    discounted_price=row.discounted_price,
                    products=(),
                    row_number=row.row_number,
                    error=error,
                    action=row.action,
                    title=row.title,
                    enabled=row.enabled,
                    sort_order=row.sort_order,
                    discount_percent=row.discount_percent,
                    currency=row.currency,
                    price_base=row.price_base or PRICE_BASE_CURRENT,
                    scheduled_start_at=row.scheduled_start_at,
                    scheduled_end_at=row.scheduled_end_at,
                    price_is_fixed=(row.discounted_price is not None),
                    normalize_articles=normalize_articles,
                    source_display_articles=row.display_articles,
                )
            )
            continue

        all_combos = list(cartesian_product(*candidates_per_position))
        valid_combos = [
            combo for combo in all_combos if len({prod.article for prod in combo}) == len(combo)
        ]
        if not valid_combos:
            plan.append(
                PlanItem(
                    article=row.article,
                    display_articles=row.display_articles,
                    discounted_price=row.discounted_price,
                    products=(),
                    row_number=row.row_number,
                    error="Кілька артикулів відображення вказують на один товар.",
                    action=row.action,
                    title=row.title,
                    enabled=row.enabled,
                    sort_order=row.sort_order,
                    discount_percent=row.discount_percent,
                    currency=row.currency,
                    price_base=row.price_base or PRICE_BASE_CURRENT,
                    scheduled_start_at=row.scheduled_start_at,
                    scheduled_end_at=row.scheduled_end_at,
                    price_is_fixed=(row.discounted_price is not None),
                    normalize_articles=normalize_articles,
                    source_display_articles=row.display_articles,
                )
            )
            continue

        is_custom_article = bool(row.article) and row.article != build_set_article(row.display_articles)
        prepared_variations: list[tuple[tuple[CatalogProduct, ...], tuple[str, ...], str]] = []
        for combo in valid_combos:
            combo_display_articles = tuple(prod.article_for_display or prod.article for prod in combo)
            if len(valid_combos) == 1 and is_custom_article:
                combo_article = row.article
            else:
                combo_article = build_set_article(combo_display_articles)
            prepared_variations.append((combo, combo_display_articles, combo_article))

        if len(prepared_variations) > 1:
            filtered = [
                (combo, disp, art)
                for combo, disp, art in prepared_variations
                if art.casefold() == row.article.casefold()
                or (art.casefold() not in explicit_row_articles and art.casefold() not in seen_plan_articles)
            ]
            if filtered:
                prepared_variations = filtered
            else:
                prepared_variations = [prepared_variations[0]]

        for combo, combo_display_articles, combo_article in prepared_variations:
            combo_products = tuple(prod.article for prod in combo)
            resolved_pairs = list(zip(combo_display_articles, combo))
            combo_error = ""
            discounted_price = row.discounted_price
            base_price_sum: Decimal | None = None
            price_base = row.price_base or PRICE_BASE_CURRENT

            if combo_article.casefold() in seen_plan_articles:
                combo_error = f"Артикул набору '{combo_article}' повторюється."
            elif combo_article in catalog.product_articles:
                combo_error = "Артикул набору збігається з артикулом наявного товару."
            else:
                discounted_price, base_price_sum, price_base, combo_error = _calculate_combo_price(
                    row, resolved_pairs
                )

            if not combo_error:
                seen_plan_articles.add(combo_article.casefold())

            plan.append(
                PlanItem(
                    article=combo_article,
                    display_articles=combo_display_articles,
                    discounted_price=discounted_price if not combo_error else row.discounted_price,
                    products=combo_products if not combo_error else (),
                    row_number=row.row_number,
                    error=combo_error,
                    action=row.action,
                    title=row.title,
                    enabled=row.enabled,
                    sort_order=row.sort_order,
                    discount_percent=row.discount_percent,
                    currency=row.currency,
                    price_base=price_base,
                    base_price_sum=base_price_sum if not combo_error else None,
                    scheduled_start_at=row.scheduled_start_at,
                    scheduled_end_at=row.scheduled_end_at,
                    price_is_fixed=(row.discounted_price is not None),
                    normalize_articles=normalize_articles,
                    source_display_articles=row.display_articles,
                )
            )
    return plan


def import_payload(items: list[PlanItem], settings: Settings) -> list[dict[str, Any]]:
    payload = []
    for item in items:
        if not item.ready or item.action != "upsert":
            continue
        value: dict[str, Any] = {
            "article": item.article,
            "title": SET_TITLE,
            "discountedPrice": float(item.discounted_price or Decimal("0")),
            "currency": item.currency or settings.currency,
            "enabled": item.enabled,
            "products": list(item.products),
        }
        payload.append(value)
    return payload


class HoroshopClient:
    def __init__(self, settings: Settings, credentials: Credentials):
        self.settings = settings
        self.credentials = credentials
        self.session = requests.Session()
        self._token = credentials.token

    def _post(self, endpoint: str, payload: dict[str, Any]) -> dict[str, Any]:
        try:
            response = self.session.post(
                endpoint_url(self.settings.domain, endpoint),
                json=payload,
                timeout=self.settings.request_timeout_seconds,
            )
            response.raise_for_status()
            data = response.json()
        except requests.RequestException as error:
            raise HoroshopSetsError(f"Horoshop API request failed: {error}") from error
        except ValueError as error:
            raise HoroshopSetsError("Horoshop API returned a non-JSON response.") from error
        if not isinstance(data, dict):
            raise HoroshopSetsError("Horoshop API returned an invalid JSON response.")
        if str(data.get("status", "")).upper() in {"ERROR", "EXCEPTION"}:
            raise HoroshopSetsError(str(data))
        return data

    def token(self) -> str:
        if self._token:
            return self._token
        login_val = self.credentials.login or self.settings.login
        password_val = self.credentials.password or self.settings.password
        if not login_val or not password_val:
            raise ValueError("Enter Horoshop login and password.")
        response = self._post(
            "/api/auth/",
            {"login": login_val, "password": password_val},
        )
        token = response.get("response", {}).get("token")
        if not token:
            raise HoroshopSetsError("Horoshop did not return an authorization token.")
        self._token = str(token)
        return self._token

    def export_catalog(self, force_refresh: bool = False) -> list[dict[str, Any]]:
        try:
            from exporthub_bridge import ExportHubBridge, ExportHubUnavailableError
            bridge = ExportHubBridge(client_name="sets_Horoshop", hub_url="http://10.10.100.3:8111", enabled=True)
            try:
                prods, _meta = bridge.fetch_catalog(
                    export_type="light",
                    max_age_seconds=None if force_refresh else 3600,
                    force=force_refresh,
                    fields=["article", "article_for_display", "price", "price_old"],
                    trigger="manual" if force_refresh else "auto",
                )
                return [item for item in prods if isinstance(item, dict)]
            except ExportHubUnavailableError as exc:
                bridge.notify_fallback(reason=str(exc), export_type="light")
        except ImportError:
            pass
        offset = 0
        products: list[dict[str, Any]] = []
        while True:
            response = self._post(
                "/api/catalog/export/",
                {
                    "token": self.token(),
                    "offset": offset,
                    "limit": DEFAULT_EXPORT_LIMIT,
                    "includedParams": ["article_for_display", "price", "price_old"],
                },
            )
            nested = response.get("response")
            page = nested.get("products") if isinstance(nested, dict) else response.get("products")
            if not isinstance(page, list):
                raise HoroshopSetsError("Catalog export did not contain products.")
            products.extend(item for item in page if isinstance(item, dict))
            if len(page) < DEFAULT_EXPORT_LIMIT:
                return products
            offset += DEFAULT_EXPORT_LIMIT

    def import_sets(self, items: list[dict[str, Any]]) -> dict[str, Any]:
        allowed, skipped = [], []
        for item in items:
            if any(normalize(article).upper().endswith("-BOX-DMG") for article in (item.get("products") or [])):
                skipped.append({"article": item["article"], "info": [{"code": 1, "message": "Для набору виберіть оригінальний артикул."}]})
            else:
                allowed.append(item)
        result = (self._post("/api/productSet/import/", {"token": self.token(), "items": allowed})
                  if allowed else {"status": "OK", "response": {"log": []}})
        if skipped:
            response = result.get("response") or {}
            result["response"] = {**response, "log": [*(response.get("log") or []), *skipped]}
        return result

    def remove_sets(self, articles: list[str]) -> dict[str, Any]:
        if not articles:
            return {"status": "OK", "response": {"log": []}}
        return self._post(
            "/api/productSet/remove/",
            {"token": self.token(), "articles": articles},
        )


def import_results(response: dict[str, Any]) -> dict[str, tuple[bool, str]]:
    status = str(response.get("status", "")).upper()
    nested = response.get("response")
    log_items = nested.get("log", []) if isinstance(nested, dict) else []
    results: dict[str, tuple[bool, str]] = {}
    if isinstance(log_items, list):
        for entry in log_items:
            if not isinstance(entry, dict):
                continue
            article = normalize(entry.get("article"))
            info = entry.get("info", [])
            messages = []
            codes = []
            if isinstance(info, list):
                for item in info:
                    if isinstance(item, dict):
                        codes.append(item.get("code"))
                        messages.append(normalize(item.get("message")))
            success = 0 in codes or (status == "OK" and not codes)
            results[article] = (success, "; ".join(message for message in messages if message))
    return results


def remove_results(response: dict[str, Any]) -> dict[str, tuple[bool, str]]:
    nested = response.get("response")
    log_items = nested.get("log", []) if isinstance(nested, dict) else []
    results: dict[str, tuple[bool, str]] = {}
    if not isinstance(log_items, list):
        return results
    for entry in log_items:
        if not isinstance(entry, dict):
            continue
        article = normalize(entry.get("article"))
        if article:
            results[article] = (bool(entry.get("deleted")), normalize(entry.get("message")))
    return results


def _export_status_label(status: Any) -> str:
    labels = {
        "scheduled": "заплановано",
        "schedule_error": "помилка запуску",
        "synced": "активний",
        "registered": "на обліку",
        "error": "помилка",
        "delete_error": "помилка видалення",
    }
    key = normalize(status)
    return labels.get(key, key or "активний")


def build_state_excel(entries: list[dict[str, Any]]) -> bytes:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Наборы"
    headers = [
        "Артикул набору",
        "Артикули відображення товарів",
        "Кінцева ціна",
        "Видалити (Так)",
        "Знижка %",
        "База розрахунку (Ціна / РРЦ)",
        "Початок акції",
        "Завершення акції",
        "Статус",
    ]
    worksheet.append(headers)
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = "A1:I1"
    for column, width in {
        "A": 28,
        "B": 52,
        "C": 16,
        "D": 14,
        "E": 14,
        "F": 28,
        "G": 20,
        "H": 20,
        "I": 18,
    }.items():
        worksheet.column_dimensions[column].width = width
    header_fill = PatternFill("solid", fgColor="166534")
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")
    for entry in entries:
        discount_val = format_discount(entry.get("discount_percent"))
        base_val = price_base_label(entry.get("price_base")) if discount_val else ""
        worksheet.append([
            entry.get("article", ""),
            "; ".join(entry.get("display_articles", [])),
            entry.get("discounted_price", ""),
            "",
            discount_val,
            base_val,
            format_excel_datetime(entry.get("scheduled_start_at")),
            format_excel_datetime(entry.get("scheduled_end_at")),
            _export_status_label(entry.get("status")),
        ])
    for row in range(2, worksheet.max_row + 1):
        worksheet.cell(row=row, column=1).number_format = "@"
        worksheet.cell(row=row, column=2).number_format = "@"
        worksheet.cell(row=row, column=3).number_format = "0.00"
        worksheet.cell(row=row, column=4).number_format = "@"
        worksheet.cell(row=row, column=5).number_format = "0.##"
        worksheet.cell(row=row, column=6).number_format = "@"
        worksheet.cell(row=row, column=7).number_format = "@"
        worksheet.cell(row=row, column=8).number_format = "@"
        worksheet.cell(row=row, column=9).number_format = "@"
    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


class StateStore:
    def __init__(self, path: Path):
        self.path = path
        self.sets: dict[str, dict[str, Any]] = {}
        self.history: list[dict[str, Any]] = []
        self.load()

    def load(self) -> None:
        if not self.path.exists():
            return
        with self.path.open("r", encoding="utf-8-sig") as file:
            data = json.load(file)
        if not isinstance(data, dict):
            raise HoroshopSetsError("Файл реестра наборов имеет неверный формат.")
        if isinstance(data.get("sets"), dict):
            self.sets = {
                normalize(article): value
                for article, value in data["sets"].items()
                if normalize(article) and isinstance(value, dict)
            }
        if isinstance(data.get("history"), list):
            self.history = [item for item in data["history"] if isinstance(item, dict)][-1000:]

    def _backup_current_file(self) -> None:
        if not self.path.exists():
            return
        backup_dir = self.path.parent / "backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now(UTC).strftime("%Y%m%dT%H%M%SZ")
        backup = backup_dir / f"{self.path.stem}-{stamp}{self.path.suffix}"
        shutil.copy2(self.path, backup)
        backups = sorted(backup_dir.glob(f"{self.path.stem}-*{self.path.suffix}"))
        for old_backup in backups[:-50]:
            old_backup.unlink(missing_ok=True)

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self._backup_current_file()
        temp = self.path.with_suffix(f"{self.path.suffix}.tmp")
        with temp.open("w", encoding="utf-8") as file:
            json.dump(
                {
                    "version": 2,
                    "updated_at": utc_now(),
                    "sets": self.sets,
                    "history": self.history[-1000:],
                },
                file,
                ensure_ascii=False,
                indent=2,
            )
        os.replace(temp, self.path)

    def contains(self, article: str) -> bool:
        return normalize(article) in self.sets

    def get(self, article: str) -> dict[str, Any] | None:
        return self.sets.get(normalize(article))

    def _append_history(self, action: str, article: str, status: str, message: str, snapshot: dict[str, Any] | None = None) -> None:
        event: dict[str, Any] = {
            "action": action,
            "article": article,
            "status": status,
            "message": message,
            "at": utc_now(),
        }
        if snapshot is not None:
            event["snapshot"] = snapshot
        self.history.append(event)
        self.history = self.history[-1000:]

    def record(
        self,
        item: PlanItem,
        status: str,
        message: str,
        source: str = "api",
        *,
        in_horoshop: bool | None = None,
        preserve_schedule: bool = False,
        activated_at: str | None = None,
    ) -> None:
        existing = self.get(item.article) or {}
        now = utc_now()
        discount_str = format_discount(item.discount_percent)
        if preserve_schedule:
            scheduled_start_at = normalize(existing.get("scheduled_start_at"))
            scheduled_end_at = normalize(existing.get("scheduled_end_at"))
        else:
            scheduled_start_at = item.scheduled_start_at
            scheduled_end_at = item.scheduled_end_at

        if in_horoshop is not None:
            resolved_in_horoshop = bool(in_horoshop)
        elif status in {"synced", "registered", "delete_error"}:
            resolved_in_horoshop = True
        elif status in {STATUS_SCHEDULED, STATUS_SCHEDULE_ERROR}:
            resolved_in_horoshop = bool(existing.get("in_horoshop", False))
        else:
            resolved_in_horoshop = entry_in_horoshop(existing)

        entry = {
            "article": item.article,
            "display_articles": list(item.display_articles),
            "products": list(item.products),
            "discounted_price": str(item.discounted_price or ""),
            "title": SET_TITLE,
            "currency": item.currency or existing.get("currency", "UAH"),
            "enabled": item.enabled,
            "sort_order": item.sort_order,
            "discount_percent": discount_str or None,
            "price_base": item.price_base if discount_str else "",
            "base_price_sum": str(item.base_price_sum) if item.base_price_sum is not None else "",
            "status": status,
            "message": message,
            "source": source,
            "in_horoshop": resolved_in_horoshop,
            "scheduled_start_at": scheduled_start_at,
            "scheduled_end_at": scheduled_end_at,
            "price_is_fixed": bool(item.price_is_fixed),
            "normalize_articles": bool(item.normalize_articles),
            "source_display_articles": list(
                item.source_display_articles or existing.get("source_display_articles", [])
            ),
            "activated_at": (
                activated_at if activated_at is not None else normalize(existing.get("activated_at"))
            ),
            "schedule_attempts": 0,
            "schedule_next_retry_at": "",
            "schedule_last_error": "",
            "created_at": existing.get("created_at", now),
            "updated_at": now,
        }
        self.sets[item.article] = entry
        self._append_history(item.action, item.article, status, message, entry)

    def record_failed_attempt(self, item: PlanItem, message: str) -> None:
        self._append_history(item.action, item.article, "error", message)

    def record_deletion(self, article: str, status: str, message: str, *, action: str = "delete") -> None:
        key = normalize(article)
        existing = self.sets.get(key)
        self._append_history(action, key, status, message, existing)
        if status == "deleted":
            self.sets.pop(key, None)
        elif existing is not None:
            existing["status"] = status
            existing["message"] = message
            existing["updated_at"] = utc_now()

    def record_cancellation(
        self,
        article: str,
        status: str,
        message: str,
        *,
        action: str = "cancel_schedule",
    ) -> None:
        key = normalize(article)
        existing = self.sets.pop(key, None)
        self._append_history(action, key, status, message, existing)

    def update_schedule(
        self,
        article: str,
        scheduled_start_at: str,
        scheduled_end_at: str,
        message: str = "",
    ) -> dict[str, Any]:
        key = normalize(article)
        entry = self.sets.get(key)
        if entry is None:
            raise HoroshopSetsError(f"Набір '{article}' не знайдено в локальному реєстрі.")
        entry["scheduled_start_at"] = scheduled_start_at
        entry["scheduled_end_at"] = scheduled_end_at
        entry["schedule_attempts"] = 0
        entry["schedule_next_retry_at"] = ""
        entry["schedule_last_error"] = ""
        if message:
            entry["message"] = message
        if entry.get("status") == STATUS_SCHEDULE_ERROR and not entry_in_horoshop(entry):
            entry["status"] = STATUS_SCHEDULED
        entry["updated_at"] = utc_now()
        self._append_history(
            "schedule_update",
            key,
            str(entry.get("status", "")),
            message or "Розклад оновлено.",
            dict(entry),
        )
        return dict(entry)

    def record_schedule_retry(
        self,
        article: str,
        status: str,
        error_message: str,
        next_retry_at: str,
    ) -> None:
        key = normalize(article)
        entry = self.sets.get(key)
        if entry is None:
            return
        entry["schedule_attempts"] = int(entry.get("schedule_attempts") or 0) + 1
        entry["status"] = status
        entry["message"] = error_message
        entry["schedule_last_error"] = error_message
        entry["schedule_next_retry_at"] = next_retry_at
        entry["updated_at"] = utc_now()
        self._append_history("schedule_retry", key, status, error_message)

    def recent_history(self, limit: int = 50) -> list[dict[str, Any]]:
        return [
            {
                "action": event.get("action", ""),
                "article": event.get("article", ""),
                "status": event.get("status", ""),
                "message": event.get("message", ""),
                "at": event.get("at", ""),
            }
            for event in reversed(self.history[-limit:])
        ]

    def snapshot(self) -> list[dict[str, Any]]:
        return sorted(
            self.sets.values(),
            key=lambda item: str(item.get("updated_at", "")),
            reverse=True,
        )
