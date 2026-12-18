"""Трекер активных заявок на вывоз остатков FBO со складов Ozon в ПВЗ.

Загружает ключи OZON_CLIENT_ID и OZON_API_KEY из .env, запрашивает данные
через Ozon Seller API (/v1/removal/from-stock/list и дополнительно
/v1/return/giveout/list + /info), анализирует сроки доставки до 31.12.2026,
сверяется с планом вывоза из Excel, сохраняет обновляемый Excel-трекер,
создаёт наглядный HTML-дашборд и отправляет системное уведомление Windows.
"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import subprocess
import sys
import traceback
import webbrowser
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import requests

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")


DEFAULT_DIR = Path(__file__).resolve().parent
DEFAULT_ENV_PATH = DEFAULT_DIR / ".env"
DEFAULT_PLAN_XLSX = DEFAULT_DIR / "Вывоз_платных_товаров_по_складам_18_12_2026.xlsx"
DEFAULT_OUTPUT_XLSX = DEFAULT_DIR / "Трекер_вывоза_Озон_ШУШАРЫ_36.xlsx"
DEFAULT_OUTPUT_HTML = DEFAULT_DIR / "Отчёт_вывоз_Озон_ШУШАРЫ_36.html"
DEFAULT_RAW_JSON = DEFAULT_DIR / "ozon_removal_raw_last.json"
DEFAULT_ERROR_LOG = DEFAULT_DIR / "ozon_tracker_error.log"

DEFAULT_DATE_FROM = "2026-12-18"
DEFAULT_DEADLINE = "2026-12-31"
DEFAULT_PVZ_NAME = "ШУШАРЫ_36"
DEFAULT_PVZ_ADDRESS = "Санкт-Петербург, посёлок Шушары, Первомайская ул., 19к1"
MSK_TZ = timezone(timedelta(hours=3))


def now_msk() -> datetime:
    """Возвращает текущее локальное время Москвы/СПб (UTC+3)."""
    return datetime.now(MSK_TZ)

ENV_TEMPLATE = """# Ключи Ozon Seller API (ЛК Ozon Seller -> Настройки -> Seller API -> Создать ключ)
# Рекомендуемые права ключа: Администратор (или чтение FBO / Вывоз / Возвраты)
OZON_CLIENT_ID=your_client_id_here
OZON_API_KEY=your_api_key_here

# Параметры отслеживания (можно оставить по умолчанию)
OZON_DATE_FROM=2026-12-18
OZON_DEADLINE=2026-12-31
OZON_PVZ_NAME=ШУШАРЫ_36
OZON_PVZ_ADDRESS=Санкт-Петербург, посёлок Шушары, Первомайская ул., 19к1
"""

PLACEHOLDER_VALUES = {
    "",
    "your_client_id_here",
    "your_api_key_here",
    "changeme",
    "xxx",
}

CAT_READY = "READY"
CAT_SOON = "SOON_1_2D"
CAT_TRANSIT = "IN_TRANSIT"
CAT_COMPLETED = "COMPLETED"
CAT_CANCELLED = "CANCELLED"

CATEGORY_PRIORITY = {
    CAT_READY: 1,
    CAT_SOON: 2,
    CAT_TRANSIT: 3,
    CAT_COMPLETED: 4,
    CAT_CANCELLED: 5,
}

CATEGORY_LABELS = {
    CAT_READY: "🔴 Готово к выдаче",
    CAT_SOON: "🟠 Приедет за 1–2 дня",
    CAT_TRANSIT: "🔵 В пути / сборка",
    CAT_COMPLETED: "🟢 Выдано",
    CAT_CANCELLED: "⚫ Отменено / утилизация",
}


@dataclass
class RemovalItem:
    """Нормализованная строка товара/коробки в заявке на вывоз."""

    source: str
    removal_id: str
    created_at: date | None
    warehouse_name: str
    destination: str
    status_raw: str
    eta_date: date | None
    delivered_at: date | None
    qty: int
    box_number: str = ""
    sku: str = ""
    offer_id: str = ""
    product_name: str = ""
    cost: float | None = None
    is_auto: bool | None = None


@dataclass
class RemovalOrder:
    """Агрегированная заявка на вывоз по номеру заявки и складу."""

    removal_id: str
    warehouse_name: str
    destination: str
    created_at: date | None
    status_raw: str
    eta_date: date | None
    delivered_at: date | None
    total_qty: int
    boxes_count: int
    sku_count: int
    total_cost: float | None
    source: str
    category: str = CAT_TRANSIT
    category_label: str = ""
    deadline_status: str = ""
    days_to_eta: int | None = None
    recommendation: str = ""
    items: list[RemovalItem] = field(default_factory=list)


def log_error(message: str) -> None:
    """Пишет ошибку с отметкой времени (МСК) в ozon_tracker_error.log."""
    try:
        stamp = now_msk().strftime("%Y-%m-%d %H:%M:%S МСК")
        with DEFAULT_ERROR_LOG.open("a", encoding="utf-8") as fh:
            fh.write(f"[{stamp}] {message}\n")
    except OSError:
        pass


def load_env_file(env_path: Path) -> bool:
    """Загружает переменные из .env без перезаписи уже заданных в окружении."""
    if not env_path.exists():
        return False

    for raw_line in env_path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        if key.startswith("export "):
            key = key[7:].strip()
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in ('"', "'"):
            value = value[1:-1]
        if key and key not in os.environ:
            os.environ[key] = value
    return True


def parse_date(value: Any) -> date | None:
    """Преобразует строку/дату из JSON Ozon или CLI в объект date."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = str(value).strip()
    if not text or text.lower() in {"null", "none", "n/a", "-"}:
        return None

    iso_candidate = text.replace("Z", "+00:00")
    try:
        return datetime.fromisoformat(iso_candidate).date()
    except ValueError:
        pass

    match = re.search(r"(\d{4})-(\d{2})-(\d{2})", text)
    if match:
        try:
            return date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            pass

    match_ru = re.search(r"(\d{2})\.(\d{2})\.(\d{4})", text)
    if match_ru:
        try:
            return date(int(match_ru.group(3)), int(match_ru.group(2)), int(match_ru.group(1)))
        except ValueError:
            pass

    return None


def to_int(value: Any, default: int = 0) -> int:
    """Безопасное приведение к int."""
    if value is None or isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return int(round(value))
    text = str(value).strip().replace(" ", "").replace(",", ".")
    if not text:
        return default
    try:
        return int(round(float(text)))
    except ValueError:
        return default


def to_float(value: Any) -> float | None:
    """Безопасное приведение к float."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def pick_first(mapping: dict[str, Any], *keys: str) -> Any:
    """Возвращает первое непустое значение из словаря по списку возможных ключей."""
    for key in keys:
        if key in mapping:
            val = mapping[key]
            if val is not None and val != "":
                return val
    return None


def normalize_wh_name(name: str) -> str:
    """Нормализует название склада для сверки с планом."""
    cleaned = re.sub(r"\s+", " ", str(name or "").strip().upper())
    cleaned = cleaned.replace("Ё", "Е")
    return cleaned


class OzonRemovalClient:
    """Клиент для получения заявок на вывоз и возвратных выдач из Ozon Seller API."""

    BASE_URL = "https://api-seller.ozon.ru"

    def __init__(self, client_id: str, api_key: str, timeout: int = 30) -> None:
        self.session = requests.Session()
        self.session.headers.update(
            {
                "Client-Id": str(client_id).strip(),
                "Api-Key": str(api_key).strip(),
                "Content-Type": "application/json",
            }
        )
        self.timeout = timeout

    def _post(self, endpoint: str, payload: dict[str, Any]) -> tuple[int, dict[str, Any] | str]:
        url = f"{self.BASE_URL}{endpoint}"
        resp = self.session.post(url, json=payload, timeout=self.timeout)
        try:
            body: dict[str, Any] | str = resp.json()
        except ValueError:
            body = resp.text
        return resp.status_code, body

    def fetch_removal_from_stock(self, date_from: date, date_to: date) -> dict[str, Any]:
        """Запрашивает /v1/removal/from-stock/list (date_from/date_to YYYY-MM-DD, limit 500)."""
        max_to = date_from + timedelta(days=89)
        effective_to = min(date_to, max_to)

        dt_from_str = date_from.isoformat()
        dt_to_str = effective_to.isoformat()
        limit = 500

        all_pages: list[dict[str, Any]] = []
        last_id: Any = None
        seen_cursors: set[str] = set()

        for _ in range(50):
            payload: dict[str, Any] = {
                "date_from": dt_from_str,
                "date_to": dt_to_str,
                "limit": limit,
            }
            if last_id is not None:
                payload["last_id"] = last_id

            status, body = self._post("/v1/removal/from-stock/list", payload)
            if status >= 400:
                raise RuntimeError(
                    f"Ошибка Ozon API /v1/removal/from-stock/list (HTTP {status}): {body}"
                )
            if not isinstance(body, dict):
                raise RuntimeError(f"Неожиданный ответ Ozon API (не JSON-объект): {body}")

            rows = extract_records_from_page(body)
            if rows:
                all_pages.append(body)

            next_cursor = pick_first(body, "last_id", "cursor", "next_last_id")
            if next_cursor is None and isinstance(body.get("result"), dict):
                next_cursor = pick_first(body["result"], "last_id", "cursor")

            if len(rows) < limit or next_cursor in (None, "", 0):
                break

            cursor_key = str(next_cursor)
            if cursor_key in seen_cursors:
                break
            seen_cursors.add(cursor_key)
            last_id = next_cursor

        return {
            "endpoint": "/v1/removal/from-stock/list",
            "fetched_at": datetime.now(timezone.utc).isoformat(),
            "date_from": dt_from_str,
            "date_to": dt_to_str,
            "pages": all_pages,
        }

    def fetch_giveouts_best_effort(self) -> dict[str, Any]:
        """Дополнительно проверяет /v1/return/giveout/list + /info для готовых к выдаче коробок."""
        result: dict[str, Any] = {
            "endpoint": "/v1/return/giveout/list",
            "available": False,
            "giveouts": [],
            "error": None,
        }
        try:
            status, body = self._post("/v1/return/giveout/list", {"limit": 100, "offset": 0})
        except requests.RequestException as exc:
            result["error"] = str(exc)
            return result

        if status >= 400 or not isinstance(body, dict):
            result["error"] = f"HTTP {status}: {body}"
            return result

        result["available"] = True
        raw_list = (
            body.get("giveouts")
            or (body.get("result", {}).get("giveouts") if isinstance(body.get("result"), dict) else None)
            or body.get("items")
            or []
        )
        if not isinstance(raw_list, list):
            return result

        enriched: list[dict[str, Any]] = []
        for entry in raw_list[:50]:
            if not isinstance(entry, dict):
                continue
            gid = entry.get("giveout_id")
            merged = dict(entry)
            if gid is not None:
                try:
                    info_status, info_body = self._post(
                        "/v1/return/giveout/info", {"giveout_id": gid}
                    )
                    if info_status == 200 and isinstance(info_body, dict):
                        merged["_info"] = info_body
                except requests.RequestException:
                    pass
            enriched.append(merged)

        result["giveouts"] = enriched
        return result


def extract_records_from_page(page: dict[str, Any]) -> list[dict[str, Any]]:
    """Извлекает массив записей из ответа /v1/removal/from-stock/list независимо от обёртки."""
    for key in (
        "returns_summary_report_rows",
        "items",
        "removals",
        "rows",
        "data",
        "list",
        "reports",
    ):
        val = page.get(key)
        if isinstance(val, list):
            return [x for x in val if isinstance(x, dict)]

    res = page.get("result")
    if isinstance(res, list):
        return [x for x in res if isinstance(x, dict)]
    if isinstance(res, dict):
        for key in (
            "returns_summary_report_rows",
            "items",
            "removals",
            "rows",
            "data",
            "list",
            "reports",
        ):
            val = res.get(key)
            if isinstance(val, list):
                return [x for x in val if isinstance(x, dict)]
    return []


def _resolve_row_status(rec: dict[str, Any]) -> str:
    """Определяет итоговый текстовый статус записи с учётом return_state, box_state и дат."""
    given_out = parse_date(pick_first(rec, "given_out_date", "actual_delivery_date", "completed_at"))
    utilization = parse_date(pick_first(rec, "utilization_date"))
    box_state = str(rec.get("box_state") or "").strip()
    return_state = str(
        pick_first(
            rec,
            "return_state",
            "status",
            "state",
            "removal_status",
            "status_name",
            "delivery_status",
            "giveout_status",
        )
        or ""
    ).strip()

    if given_out is not None:
        return return_state or "Выдано"
    if utilization is not None:
        return f"Утилизация ({return_state})" if return_state else "Утилизация"
    if box_state and box_state != return_state:
        return f"{box_state}" if not return_state else f"{box_state} ({return_state})"
    return return_state or "Неизвестно"


def _parse_single_dict_to_items(
    rec: dict[str, Any],
    default_pvz: str,
    source: str,
) -> list[RemovalItem]:
    """Разворачивает одну запись заявки (плоскую Ozon или с вложенными коробками/товарами)."""
    removal_id = str(
        pick_first(
            rec,
            "return_id",
            "removal_id",
            "id",
            "removal_number",
            "request_id",
            "number",
            "application_id",
            "giveout_id",
        )
        or "БЕЗ_НОМЕРА"
    )
    created_at = parse_date(
        pick_first(
            rec,
            "return_created_at",
            "created_at",
            "creation_date",
            "date_created",
            "created_date",
            "date",
        )
    )
    warehouse_name = str(
        pick_first(
            rec,
            "clearing_warehouse_name",
            "warehouse_name",
            "source_warehouse_name",
            "from_warehouse_name",
            "warehouse",
            "storage_name",
            "src_warehouse_name",
        )
        or "Не указан"
    )
    destination = str(
        pick_first(
            rec,
            "destination_warehouse_name",
            "destination_name",
            "destination",
            "delivery_point_name",
            "pvz_name",
            "pickup_point_name",
            "destination_address",
            "warehouse_address",
        )
        or default_pvz
    )
    status_raw = _resolve_row_status(rec)
    eta_date = parse_date(
        pick_first(
            rec,
            "delivery_date",
            "estimated_delivery_date",
            "planned_delivery_date",
            "delivery_date_estimated",
            "expected_delivery_date",
            "eta_date",
            "arrival_date",
            "planned_date",
        )
    )
    delivered_at = parse_date(
        pick_first(
            rec,
            "given_out_date",
            "actual_delivery_date",
            "delivered_at",
            "ready_for_pickup_at",
            "arrived_at",
            "fact_delivery_date",
            "completed_at",
        )
    )
    is_auto_raw = pick_first(rec, "is_auto_return", "is_auto", "is_automatic", "auto_removal")
    is_auto = bool(is_auto_raw) if is_auto_raw is not None else None
    top_cost = to_float(
        pick_first(
            rec,
            "preliminary_delivery_price",
            "cost",
            "price",
            "preliminary_cost",
            "total_cost",
            "amount",
        )
    )

    box_barcode = str(rec.get("box_barcode") or "").strip()
    raw_box_id = rec.get("box_id")
    box_num_top = box_barcode or (
        str(raw_box_id) if raw_box_id not in (None, "", 0, "0") else ""
    )

    # Вариант 1: вложенные коробки (boxes / packages)
    boxes = pick_first(rec, "boxes", "packages", "cargo_places")
    if isinstance(boxes, list) and boxes:
        items_out: list[RemovalItem] = []
        for box in boxes:
            if not isinstance(box, dict):
                continue
            box_num = str(
                pick_first(box, "box_barcode", "box_number", "box_id", "number", "barcode") or ""
            )
            box_status = str(
                pick_first(box, "box_state", "delivery_status", "status", "state") or status_raw
            )
            box_eta = (
                parse_date(pick_first(box, "delivery_date", "estimated_delivery_date", "eta_date"))
                or eta_date
            )
            box_delivered = (
                parse_date(
                    pick_first(box, "given_out_date", "actual_delivery_date", "delivered_at")
                )
                or delivered_at
            )
            box_items = pick_first(box, "items", "products", "goods")
            if isinstance(box_items, list) and box_items:
                for prod in box_items:
                    if not isinstance(prod, dict):
                        continue
                    items_out.append(
                        RemovalItem(
                            source=source,
                            removal_id=removal_id,
                            created_at=created_at,
                            warehouse_name=warehouse_name,
                            destination=destination,
                            status_raw=str(pick_first(prod, "status") or box_status),
                            eta_date=box_eta,
                            delivered_at=box_delivered,
                            qty=to_int(
                                pick_first(prod, "quantity_for_return", "quantity", "qty", "count"),
                                1,
                            ),
                            box_number=box_num,
                            sku=str(pick_first(prod, "sku", "ozon_sku", "product_id") or ""),
                            offer_id=str(
                                pick_first(prod, "offer_id", "article", "seller_sku") or ""
                            ),
                            product_name=str(
                                pick_first(prod, "name", "product_name", "title") or ""
                            ),
                            cost=to_float(pick_first(prod, "cost", "price")) or top_cost,
                            is_auto=is_auto,
                        )
                    )
            else:
                items_out.append(
                    RemovalItem(
                        source=source,
                        removal_id=removal_id,
                        created_at=created_at,
                        warehouse_name=warehouse_name,
                        destination=destination,
                        status_raw=box_status,
                        eta_date=box_eta,
                        delivered_at=box_delivered,
                        qty=to_int(
                            pick_first(box, "quantity_for_return", "quantity", "qty"), 1
                        ),
                        box_number=box_num,
                        sku=str(pick_first(box, "sku") or ""),
                        offer_id=str(pick_first(box, "offer_id", "article") or ""),
                        product_name=str(pick_first(box, "name", "product_name") or ""),
                        cost=top_cost,
                        is_auto=is_auto,
                    )
                )
        if items_out:
            return items_out

    # Вариант 2: вложенные товары (items / products / articles)
    nested_items = pick_first(rec, "items", "products", "goods", "articles")
    if isinstance(nested_items, list) and nested_items:
        items_out = []
        for prod in nested_items:
            if not isinstance(prod, dict):
                continue
            items_out.append(
                RemovalItem(
                    source=source,
                    removal_id=removal_id,
                    created_at=created_at,
                    warehouse_name=warehouse_name,
                    destination=destination,
                    status_raw=str(pick_first(prod, "status", "delivery_status") or status_raw),
                    eta_date=parse_date(
                        pick_first(prod, "delivery_date", "estimated_delivery_date", "eta_date")
                    )
                    or eta_date,
                    delivered_at=parse_date(
                        pick_first(prod, "given_out_date", "actual_delivery_date", "delivered_at")
                    )
                    or delivered_at,
                    qty=to_int(
                        pick_first(prod, "quantity_for_return", "quantity", "qty", "count"), 1
                    ),
                    box_number=str(pick_first(prod, "box_number", "box_id") or box_num_top),
                    sku=str(pick_first(prod, "sku", "ozon_sku", "product_id") or ""),
                    offer_id=str(pick_first(prod, "offer_id", "article", "seller_sku") or ""),
                    product_name=str(pick_first(prod, "name", "product_name", "title") or ""),
                    cost=to_float(pick_first(prod, "cost", "price")) or top_cost,
                    is_auto=is_auto,
                )
            )
        if items_out:
            return items_out

    # Вариант 3: плоская строка отчёта (returns_summary_report_rows)
    return [
        RemovalItem(
            source=source,
            removal_id=removal_id,
            created_at=created_at,
            warehouse_name=warehouse_name,
            destination=destination,
            status_raw=status_raw,
            eta_date=eta_date,
            delivered_at=delivered_at,
            qty=to_int(
                pick_first(
                    rec, "quantity_for_return", "quantity", "qty", "count", "items_count", "amount"
                ),
                1,
            ),
            box_number=box_num_top,
            sku=str(pick_first(rec, "sku", "ozon_sku", "product_id") or ""),
            offer_id=str(pick_first(rec, "offer_id", "article", "seller_sku") or ""),
            product_name=str(pick_first(rec, "name", "product_name", "title") or ""),
            cost=top_cost,
            is_auto=is_auto,
        )
    ]


def parse_api_payload(
    raw_payload: dict[str, Any],
    date_from: date,
    default_pvz: str,
) -> list[RemovalItem]:
    """Преобразует сохранённый JSON-ответ (из API или --from-json) в список RemovalItem."""
    items: list[RemovalItem] = []

    removal_part = raw_payload.get("removal") if "removal" in raw_payload else raw_payload
    if isinstance(removal_part, dict):
        pages = removal_part.get("pages")
        if isinstance(pages, list):
            for page in pages:
                if isinstance(page, dict):
                    for rec in extract_records_from_page(page):
                        items.extend(
                            _parse_single_dict_to_items(rec, default_pvz, "removal_from_stock")
                        )
        else:
            for rec in extract_records_from_page(removal_part):
                items.extend(_parse_single_dict_to_items(rec, default_pvz, "removal_from_stock"))

    existing_ids = {it.removal_id for it in items}
    giveouts_part = raw_payload.get("giveouts")
    if isinstance(giveouts_part, dict):
        for g in giveouts_part.get("giveouts") or []:
            if not isinstance(g, dict):
                continue
            info = g.get("_info") if isinstance(g.get("_info"), dict) else g
            gid = str(info.get("giveout_id") or g.get("giveout_id") or "")
            if gid and gid in existing_ids:
                continue
            items.extend(_parse_single_dict_to_items(info, default_pvz, "return_giveout"))

    filtered: list[RemovalItem] = []
    for it in items:
        if it.created_at is not None and it.created_at < date_from:
            continue
        filtered.append(it)
    return filtered


def classify_status(
    status_raw: str,
    eta_date: date | None,
    delivered_at: date | None,
    today: date,
    deadline: date,
) -> tuple[str, str, int | None, str]:
    """Определяет категорию заявки, оценку успеваемости к deadline и рекомендацию."""
    s = status_raw.strip().lower()

    ready_tokens = (
        "готов",
        "к выдач",
        "прибыло в пвз",
        "доставлено в пвз",
        "ожидает в пвз",
        "ожидает получения",
        "awaiting_giveout",
        "ready_for_pickup",
        "ready_to_giveout",
        "arrived_at_pickup",
        "delivered_to_pickup",
    )
    completed_tokens = (
        "выдан",
        "получен",
        "забран",
        "completed",
        "given_out",
        "received",
        "closed",
        "done",
    )
    cancelled_tokens = (
        "отмен",
        "утилиз",
        "cancelled",
        "canceled",
        "disposed",
        "utiliz",
        "rejected",
    )

    if any(tok in s for tok in cancelled_tokens):
        return (
            CAT_CANCELLED,
            "⚫ Отменено / утилизация",
            None,
            "Проверить причину отмены/утилизации в ЛК Ozon",
        )

    if delivered_at is not None or any(tok in s for tok in completed_tokens):
        return (
            CAT_COMPLETED,
            "✅ Выдано",
            None,
            "Товар уже забран; сдать на FBO до 31.12.2026",
        )

    if any(tok in s for tok in ready_tokens):
        return (
            CAT_READY,
            "🔴 В ПВЗ (срок хранения: 1 бесплатный день!)",
            0,
            "⚠️ 1 бесплатный день хранения в ПВЗ ШУШАРЫ_36 — забрать срочно!",
        )

    effective_eta = eta_date
    days_to_eta = (effective_eta - today).days if effective_eta is not None else None

    if effective_eta is None:
        deadline_status = "❓ Нет даты доставки"
    elif effective_eta <= deadline - timedelta(days=2):
        deadline_status = f"✅ Успевает до {deadline.strftime('%d.%m')}"
    elif effective_eta <= deadline:
        deadline_status = f"⚠️ Впритык к {deadline.strftime('%d.%m')}"
    else:
        deadline_status = f"❌ Риск опоздания (> {deadline.strftime('%d.%m')})"

    if days_to_eta is not None and 0 <= days_to_eta <= 2:
        eta_txt = effective_eta.strftime("%d.%m")
        return (
            CAT_SOON,
            deadline_status,
            days_to_eta,
            f"Прибудет {eta_txt} — объединить в одну поездку в ПВЗ ШУШАРЫ_36",
        )

    if days_to_eta is not None and days_to_eta < 0:
        return (
            CAT_TRANSIT,
            f"⚠️ Просрочен плановый срок ({effective_eta.strftime('%d.%m')})",
            days_to_eta,
            "Плановая дата уже прошла, статус ещё не «Готово к выдаче» — проверить в ЛК",
        )

    if effective_eta is not None and effective_eta > deadline:
        rec = f"Прибытие {effective_eta.strftime('%d.%m')} — после 31.12.2026, не успевает в акцию"
    elif effective_eta is not None and effective_eta >= deadline - timedelta(days=1):
        rec = f"Прибытие {effective_eta.strftime('%d.%m')} — забрать в день прибытия и сразу сдать на FBO"
    elif effective_eta is not None:
        rec = f"Ожидается {effective_eta.strftime('%d.%m')} — успевает для сдачи на FBO до 31.12"
    else:
        rec = "Ожидается на складе/в пути — уточнить дату доставки"

    return CAT_TRANSIT, deadline_status, days_to_eta, rec


def aggregate_orders(
    items: list[RemovalItem],
    today: date,
    deadline: date,
) -> list[RemovalOrder]:
    """Группирует детализацию в заявки и классифицирует каждую заявку."""
    grouped: dict[tuple[str, str], list[RemovalItem]] = defaultdict(list)
    for it in items:
        grouped[(it.removal_id, it.warehouse_name)].append(it)

    orders: list[RemovalOrder] = []
    for (removal_id, warehouse_name), group in grouped.items():
        created_dates = [x.created_at for x in group if x.created_at is not None]
        eta_dates = [x.eta_date for x in group if x.eta_date is not None]
        deliv_dates = [x.delivered_at for x in group if x.delivered_at is not None]

        best_cat = CAT_CANCELLED
        best_status = group[0].status_raw
        best_info = ("", "", None, "")
        for x in group:
            c, ds, d_eta, rec = classify_status(
                x.status_raw,
                x.eta_date or (min(eta_dates) if eta_dates else None),
                x.delivered_at,
                today,
                deadline,
            )
            if CATEGORY_PRIORITY[c] <= CATEGORY_PRIORITY[best_cat]:
                best_cat = c
                best_status = x.status_raw
                best_info = (c, ds, d_eta, rec)

        eta_date = min(eta_dates) if eta_dates else None
        delivered_at = max(deliv_dates) if deliv_dates else None
        cat, deadline_status, days_to_eta, rec = best_info

        boxes = {x.box_number for x in group if x.box_number}
        skus = {x.sku or x.offer_id for x in group if (x.sku or x.offer_id)}
        costs = [x.cost for x in group if x.cost is not None]
        total_cost: float | None = sum(costs) if costs else None

        orders.append(
            RemovalOrder(
                removal_id=removal_id,
                warehouse_name=warehouse_name,
                destination=next((x.destination for x in group if x.destination), DEFAULT_PVZ_NAME),
                created_at=min(created_dates) if created_dates else None,
                status_raw=best_status,
                eta_date=eta_date,
                delivered_at=delivered_at,
                total_qty=sum(x.qty for x in group),
                boxes_count=len(boxes),
                sku_count=len(skus) if skus else len(group),
                total_cost=total_cost,
                source=group[0].source,
                category=cat,
                category_label=CATEGORY_LABELS[cat],
                deadline_status=deadline_status,
                days_to_eta=days_to_eta,
                recommendation=rec,
                items=group,
            )
        )

    orders.sort(
        key=lambda o: (
            CATEGORY_PRIORITY[o.category],
            o.eta_date or date(2099, 12, 31),
            o.warehouse_name,
            o.removal_id,
        )
    )
    return orders


def load_plan_by_warehouse(plan_xlsx: Path) -> dict[str, dict[str, Any]]:
    """Читает лист 'Плоская таблица' из файла плана 18.12.2026 (только read-only)."""
    if not plan_xlsx.exists():
        return {}

    try:
        wb = openpyxl.load_workbook(plan_xlsx, read_only=True, data_only=True)
    except (PermissionError, OSError):
        return {}

    try:
        if "Плоская таблица" not in wb.sheetnames:
            return {}
        ws = wb["Плоская таблица"]

        header_idx: dict[str, int] = {}
        plan_map: dict[str, dict[str, Any]] = {}

        for row_num, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if row_num < 4:
                continue
            if row_num == 4:
                for idx, val in enumerate(row):
                    if val is not None:
                        header_idx[str(val).strip()] = idx
                continue

            wh_col = header_idx.get("Склад", 0)
            cluster_col = header_idx.get("Кластер", 1)
            sku_col = header_idx.get("SKU", 4)
            qty_col = header_idx.get("К вывозу (факт), шт", 11)

            if wh_col >= len(row) or not row[wh_col]:
                continue

            wh_raw = str(row[wh_col]).strip()
            wh_key = normalize_wh_name(wh_raw)
            qty = to_int(row[qty_col] if qty_col < len(row) else 0, 0)
            sku = str(row[sku_col]).strip() if sku_col < len(row) and row[sku_col] else ""
            cluster = (
                str(row[cluster_col]).strip()
                if cluster_col < len(row) and row[cluster_col]
                else ""
            )

            entry = plan_map.setdefault(
                wh_key,
                {
                    "warehouse": wh_raw,
                    "cluster": cluster,
                    "planned_qty": 0,
                    "skus": set(),
                    "rows": 0,
                },
            )
            entry["planned_qty"] += qty
            if sku:
                entry["skus"].add(sku)
            entry["rows"] += 1

        return plan_map
    finally:
        wb.close()


def read_existing_history(output_xlsx: Path) -> list[list[Any]]:
    """Читает предыдущие строки с листа 'История обновлений', если трекер уже создан."""
    if not output_xlsx.exists():
        return []
    try:
        wb = openpyxl.load_workbook(output_xlsx, read_only=True, data_only=True)
    except (PermissionError, OSError):
        return []

    try:
        if "История обновлений" not in wb.sheetnames:
            return []
        ws = wb["История обновлений"]
        rows: list[list[Any]] = []
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if idx == 1 or not any(row):
                continue
            rows.append(list(row))
        return rows
    finally:
        wb.close()


def _fmt_date(d: date | None) -> str:
    return d.strftime("%d.%m.%Y") if d else "—"


def _style_header_row(ws: Any, row_num: int, fill_hex: str = "1F4E78") -> None:
    fill = PatternFill("solid", fgColor=fill_hex)
    font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.row_dimensions[row_num].height = 28
    for cell in ws[row_num]:
        cell.fill = fill
        cell.font = font
        cell.alignment = align
        cell.border = border


def _auto_fit_columns(ws: Any, min_w: int = 10, max_w: int = 48) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            val = "" if cell.value is None else str(cell.value)
            longest_line = max((len(line) for line in val.splitlines()), default=0)
            if longest_line > max_len:
                max_len = longest_line
        ws.column_dimensions[col_letter].width = max(min_w, min(max_w, max_len + 4))


def save_excel_tracker(
    output_xlsx: Path,
    orders: list[RemovalOrder],
    items: list[RemovalItem],
    plan_map: dict[str, dict[str, Any]],
    today: date,
    deadline: date,
    pvz_name: str,
    pvz_address: str,
    is_demo: bool,
) -> Path:
    """Формирует и сохраняет обновляемый Excel-трекер с подсветкой приоритетов."""
    history_rows = read_existing_history(output_xlsx)

    wb = openpyxl.Workbook()
    thin = Side(border_style="thin", color="D9E1EC")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    fills = {
        CAT_READY: PatternFill("solid", fgColor="FDE8E8"),
        CAT_SOON: PatternFill("solid", fgColor="FFF3E0"),
        CAT_TRANSIT: PatternFill("solid", fgColor="F4F8FD"),
        CAT_COMPLETED: PatternFill("solid", fgColor="E8F5E9"),
        CAT_CANCELLED: PatternFill("solid", fgColor="F1F3F5"),
        "WARN": PatternFill("solid", fgColor="FFF8D6"),
        "RISK": PatternFill("solid", fgColor="FADBD8"),
    }
    font_regular = Font(name="Calibri", size=10, color="1F2937")
    font_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    font_danger = Font(name="Calibri", size=10, bold=True, color="991B1B")

    # Лист 1: Сводка
    ws_sum = wb.active
    ws_sum.title = "Сводка"
    ws_sum["A1"] = f"Трекер вывоза FBO со складов Ozon в ПВЗ {pvz_name}"
    ws_sum["A1"].font = Font(name="Calibri", size=15, bold=True, color="1F4E78")
    ws_sum["A2"] = (
        f"ПВЗ: {pvz_name} ({pvz_address}) | Акция FBO до {_fmt_date(deadline)} | "
        f"Обновлено: {now_msk().strftime('%d.%m.%Y %H:%M МСК')}"
        + (" [ДЕМО-ДАННЫЕ]" if is_demo else "")
    )
    ws_sum["A2"].font = Font(name="Calibri", size=10, italic=True, color="4B5563")

    ready_orders = [o for o in orders if o.category == CAT_READY]
    soon_orders = [o for o in orders if o.category == CAT_SOON]
    transit_orders = [o for o in orders if o.category == CAT_TRANSIT]
    completed_orders = [o for o in orders if o.category == CAT_COMPLETED]
    risk_orders = [
        o
        for o in orders
        if o.category in (CAT_SOON, CAT_TRANSIT)
        and (o.eta_date is None or o.eta_date >= deadline - timedelta(days=1))
    ]

    kpi_rows = [
        ("Показатель", "Заявок", "Товаров, шт", "Комментарий"),
        (
            "🔴 Готово к выдаче в ПВЗ",
            len(ready_orders),
            sum(o.total_qty for o in ready_orders),
            "⚠️ В ПВЗ ШУШАРЫ_36 действует 1 бесплатный день хранения! Забрать в первую очередь.",
        ),
        (
            "🟠 Приедет в ближайшие 1–2 дня",
            len(soon_orders),
            sum(o.total_qty for o in soon_orders),
            "Удобно дождаться и забрать одной поездкой в ШУШАРЫ_36.",
        ),
        (
            "🔵 В пути / на сборке",
            len(transit_orders),
            sum(o.total_qty for o in transit_orders),
            f"До дедлайна {_fmt_date(deadline)} осталось {(deadline - today).days} дн.",
        ),
        (
            "⚠️ Риск / впритык к 31.12.2026",
            len(risk_orders),
            sum(o.total_qty for o in risk_orders),
            "Прибытие 30–31.12, после 31.12 или без точной даты доставки.",
        ),
        (
            "🟢 Уже выдано",
            len(completed_orders),
            sum(o.total_qty for o in completed_orders),
            "Проверить, что возвращено на FBO по акции бесплатного хранения.",
        ),
        (
            "Всего активных и завершённых заявок",
            len(orders),
            sum(o.total_qty for o in orders),
            f"Плановый объём по файлу 18.12: {sum(v['planned_qty'] for v in plan_map.values())} шт"
            if plan_map
            else "",
        ),
    ]
    start_kpi = 4
    for offset, row_vals in enumerate(kpi_rows):
        r = start_kpi + offset
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_sum.cell(row=r, column=c_idx, value=val)
            cell.border = cell_border
            cell.font = font_bold if offset in (0, len(kpi_rows) - 1) else font_regular
            cell.alignment = Alignment(
                horizontal="center" if c_idx in (2, 3) else "left",
                vertical="center",
                wrap_text=True,
            )
            if offset == 1:
                cell.fill = fills[CAT_READY]
            elif offset == 2:
                cell.fill = fills[CAT_SOON]
            elif offset == 4 and len(risk_orders) > 0:
                cell.fill = fills["WARN"]
    _style_header_row(ws_sum, start_kpi)

    trip_header_row = start_kpi + len(kpi_rows) + 2
    ws_sum.cell(
        row=trip_header_row - 1,
        column=1,
        value="Календарь прибытия в ПВЗ ШУШАРЫ_36 (планирование поездок)",
    ).font = Font(name="Calibri", size=12, bold=True, color="1F4E78")

    trip_cols = ["Дата прибытия", "Категория", "Заявок", "Штук", "Склады отправления"]
    for c_idx, title in enumerate(trip_cols, start=1):
        ws_sum.cell(row=trip_header_row, column=c_idx, value=title)
    _style_header_row(ws_sum, trip_header_row, fill_hex="2F5597")

    by_date: dict[tuple[date | None, str], list[RemovalOrder]] = defaultdict(list)
    for o in orders:
        if o.category in (CAT_COMPLETED, CAT_CANCELLED):
            continue
        dt_key = today if o.category == CAT_READY else o.eta_date
        by_date[(dt_key, o.category_label)].append(o)

    r_trip = trip_header_row + 1
    for (dt_key, cat_lbl), grp in sorted(
        by_date.items(), key=lambda kv: (kv[0][0] or date(2099, 12, 31), kv[0][1])
    ):
        dt_text = "УЖЕ В ПВЗ" if cat_lbl == CATEGORY_LABELS[CAT_READY] else _fmt_date(dt_key)
        wh_list = ", ".join(sorted({x.warehouse_name for x in grp}))
        vals = [dt_text, cat_lbl, len(grp), sum(x.total_qty for x in grp), wh_list]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws_sum.cell(row=r_trip, column=c_idx, value=val)
            cell.border = cell_border
            cell.font = font_danger if cat_lbl == CATEGORY_LABELS[CAT_READY] else font_regular
            cell.alignment = Alignment(
                horizontal="center" if c_idx in (1, 3, 4) else "left",
                vertical="center",
                wrap_text=True,
            )
            if cat_lbl == CATEGORY_LABELS[CAT_READY]:
                cell.fill = fills[CAT_READY]
            elif cat_lbl == CATEGORY_LABELS[CAT_SOON]:
                cell.fill = fills[CAT_SOON]
        r_trip += 1
    _auto_fit_columns(ws_sum, max_w=60)

    # Лист 2: Заявки на вывоз
    ws_ord = wb.create_sheet("Заявки на вывоз")
    ord_headers = [
        "Приоритет / Группа",
        "№ заявки",
        "Дата заявки",
        "Склад отправления",
        "ПВЗ назначения",
        "Статус Ozon",
        "Ожидаемая дата в ПВЗ",
        "Дней до ПВЗ",
        "Факт прибытия / выдачи",
        "Успевает до 31.12.2026",
        "Товаров, шт",
        "Коробок",
        "SKU",
        "Ориент. стоимость, ₽",
        "Рекомендация",
    ]
    ws_ord.append(ord_headers)
    _style_header_row(ws_ord, 1)

    for idx, o in enumerate(orders, start=2):
        row_vals = [
            o.category_label,
            o.removal_id,
            _fmt_date(o.created_at),
            o.warehouse_name,
            o.destination,
            o.status_raw,
            _fmt_date(o.eta_date),
            o.days_to_eta if o.days_to_eta is not None else "—",
            _fmt_date(o.delivered_at),
            o.deadline_status,
            o.total_qty,
            o.boxes_count,
            o.sku_count,
            round(o.total_cost, 2) if o.total_cost is not None else "—",
            o.recommendation,
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_ord.cell(row=idx, column=c_idx, value=val)
            cell.border = cell_border
            is_risk = "Риск опоздания" in o.deadline_status
            cell.font = font_danger if (o.category == CAT_READY or is_risk) else font_regular
            cell.fill = fills["RISK"] if is_risk else fills[o.category]
            cell.alignment = Alignment(
                horizontal="center" if c_idx in (2, 3, 7, 8, 9, 11, 12, 13, 14) else "left",
                vertical="center",
                wrap_text=True,
            )

    ws_ord.freeze_panes = "A2"
    ws_ord.auto_filter.ref = f"A1:{get_column_letter(len(ord_headers))}{max(1, len(orders) + 1)}"
    _auto_fit_columns(ws_ord, max_w=52)

    # Лист 3: Детализация
    ws_det = wb.create_sheet("Детализация")
    det_headers = [
        "№ заявки",
        "Дата заявки",
        "Склад отправления",
        "Коробка",
        "Артикул",
        "SKU",
        "Название товара",
        "Кол-во, шт",
        "Статус",
        "Ожид. дата",
        "Факт. дата",
        "Источник API",
    ]
    ws_det.append(det_headers)
    _style_header_row(ws_det, 1)

    for idx, it in enumerate(items, start=2):
        row_vals = [
            it.removal_id,
            _fmt_date(it.created_at),
            it.warehouse_name,
            it.box_number or "—",
            it.offer_id or "—",
            it.sku or "—",
            it.product_name or "—",
            it.qty,
            it.status_raw,
            _fmt_date(it.eta_date),
            _fmt_date(it.delivered_at),
            it.source,
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws_det.cell(row=idx, column=c_idx, value=val)
            cell.border = cell_border
            cell.font = font_regular
            cell.alignment = Alignment(
                horizontal="center" if c_idx in (1, 2, 4, 6, 8, 10, 11) else "left",
                vertical="center",
                wrap_text=True,
            )

    ws_det.freeze_panes = "A2"
    ws_det.auto_filter.ref = f"A1:{get_column_letter(len(det_headers))}{max(1, len(items) + 1)}"
    _auto_fit_columns(ws_det, max_w=50)

    # Лист 4: Сверка с планом 18.12
    ws_rec = wb.create_sheet("Сверка с планом 18.12")
    rec_headers = [
        "Склад",
        "Кластер (из плана)",
        "План к вывозу (18.12), шт",
        "В заявках API, шт",
        "Разница (API - План)",
        "Заявок в API",
        "Статус сверки",
    ]
    ws_rec.append(rec_headers)
    _style_header_row(ws_rec, 1)

    api_by_wh: dict[str, list[RemovalOrder]] = defaultdict(list)
    for o in orders:
        if o.category != CAT_CANCELLED:
            api_by_wh[normalize_wh_name(o.warehouse_name)].append(o)

    all_wh_keys = sorted(set(plan_map.keys()) | set(api_by_wh.keys()))
    for idx, wh_key in enumerate(all_wh_keys, start=2):
        p_info = plan_map.get(wh_key)
        a_orders = api_by_wh.get(wh_key, [])
        wh_title = p_info["warehouse"] if p_info else a_orders[0].warehouse_name
        cluster = p_info["cluster"] if p_info else "—"
        planned_qty = p_info["planned_qty"] if p_info else 0
        api_qty = sum(o.total_qty for o in a_orders)
        diff = api_qty - planned_qty

        if planned_qty > 0 and api_qty == 0:
            rec_status = "❌ Нет заявки в API"
            row_fill = fills[CAT_READY]
        elif planned_qty == 0 and api_qty > 0:
            rec_status = "ℹ️ Вне плана 18.12"
            row_fill = fills[CAT_TRANSIT]
        elif diff == 0:
            rec_status = "✅ Совпадает"
            row_fill = fills[CAT_COMPLETED]
        else:
            rec_status = "⚠️ Расхождение по кол-ву"
            row_fill = fills["WARN"]

        vals = [wh_title, cluster, planned_qty, api_qty, diff, len(a_orders), rec_status]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws_rec.cell(row=idx, column=c_idx, value=val)
            cell.border = cell_border
            cell.font = font_regular
            cell.fill = row_fill
            cell.alignment = Alignment(
                horizontal="center" if c_idx in (3, 4, 5, 6) else "left",
                vertical="center",
            )

    ws_rec.freeze_panes = "A2"
    ws_rec.auto_filter.ref = f"A1:{get_column_letter(len(rec_headers))}{max(1, len(all_wh_keys) + 1)}"
    _auto_fit_columns(ws_rec, max_w=42)

    # Лист 5: История обновлений
    ws_hist = wb.create_sheet("История обновлений")
    hist_headers = [
        "Дата и время запуска",
        "Режим",
        "Заявок всего",
        "Готово к выдаче (заявок / шт)",
        "Приедет за 1–2 дня (заявок / шт)",
        "В пути (заявок / шт)",
        "Выдано (заявок / шт)",
    ]
    ws_hist.append(hist_headers)
    _style_header_row(ws_hist, 1)

    new_hist_row = [
        now_msk().strftime("%d.%m.%Y %H:%M:%S МСК"),
        "DEMO" if is_demo else "API",
        len(orders),
        f"{len(ready_orders)} / {sum(o.total_qty for o in ready_orders)}",
        f"{len(soon_orders)} / {sum(o.total_qty for o in soon_orders)}",
        f"{len(transit_orders)} / {sum(o.total_qty for o in transit_orders)}",
        f"{len(completed_orders)} / {sum(o.total_qty for o in completed_orders)}",
    ]
    for r_vals in history_rows + [new_hist_row]:
        ws_hist.append(r_vals)
        for cell in ws_hist[ws_hist.max_row]:
            cell.border = cell_border
            cell.font = font_regular
            cell.alignment = Alignment(horizontal="center", vertical="center")

    ws_hist.freeze_panes = "A2"
    _auto_fit_columns(ws_hist, max_w=34)

    try:
        wb.save(output_xlsx)
        return output_xlsx
    except PermissionError:
        fallback = output_xlsx.with_name(
            f"{output_xlsx.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{output_xlsx.suffix}"
        )
        print(
            f"⚠️ Файл '{output_xlsx.name}' сейчас открыт в Excel — закрывайте его перед запуском.\n"
            f"   Сохраняю резервную копию: {fallback}",
            file=sys.stderr,
        )
        wb.save(fallback)
        return fallback


def save_html_dashboard(
    output_html: Path,
    orders: list[RemovalOrder],
    today: date,
    deadline: date,
    pvz_name: str,
    pvz_address: str,
    excel_path: Path,
    is_demo: bool,
) -> Path:
    """Генерирует наглядный самодостаточный HTML-дашборд с календарём и фильтрами."""
    ready = [o for o in orders if o.category == CAT_READY]
    soon = [o for o in orders if o.category == CAT_SOON]
    transit = [o for o in orders if o.category == CAT_TRANSIT]
    completed = [o for o in orders if o.category == CAT_COMPLETED]
    risk_tight = [
        o
        for o in orders
        if o.category in (CAT_SOON, CAT_TRANSIT)
        and (o.eta_date is None or o.eta_date >= deadline - timedelta(days=1))
    ]
    on_time = [
        o
        for o in orders
        if o.category in (CAT_SOON, CAT_TRANSIT)
        and o.eta_date is not None
        and o.eta_date <= deadline - timedelta(days=2)
    ]

    days_left = (deadline - today).days
    updated_str = now_msk().strftime("%d.%m.%Y %H:%M МСК")

    # Баннеры-напоминания
    banners: list[str] = []
    if ready:
        wh_ready = ", ".join(html.escape(o.warehouse_name) for o in ready)
        banners.append(
            f"""
            <div class="alert alert-danger">
              <div class="alert-title">🔴 ГОТОВО К ВЫДАЧЕ В ПВЗ {html.escape(pvz_name)}: {len(ready)} заявок ({sum(o.total_qty for o in ready)} шт)</div>
              <div>⚠️ <strong>Напоминание:</strong> в ПВЗ действует только <strong>1 бесплатный день хранения</strong> — заберите как можно скорее! Склады: {wh_ready}.</div>
            </div>
            """
        )
    else:
        banners.append(
            f"""
            <div class="alert alert-ok">
              <div class="alert-title">🔴 Готово к выдаче: пока 0 заявок</div>
              <div>На текущий момент в ПВЗ {html.escape(pvz_name)} ещё ничего не приехало. Как только статус изменится на «Готово к выдаче», здесь появится срочное предупреждение (1 бесплатный день хранения).</div>
            </div>
            """
        )

    if soon:
        wh_soon = ", ".join(
            f"{html.escape(o.warehouse_name)} ({_fmt_date(o.eta_date)})" for o in soon
        )
        banners.append(
            f"""
            <div class="alert alert-warn">
              <div class="alert-title">🟠 ПРИЕДЕТ В БЛИЖАЙШИЕ 1–2 ДНЯ: {len(soon)} заявок ({sum(o.total_qty for o in soon)} шт)</div>
              <div>💡 Можно объединить в одну поездку в ПВЗ {html.escape(pvz_name)}: {wh_soon}.</div>
            </div>
            """
        )

    # Календарь прибытия по датам
    by_date: dict[date | None, list[RemovalOrder]] = defaultdict(list)
    for o in orders:
        if o.category in (CAT_COMPLETED, CAT_CANCELLED):
            continue
        dt_key = today if o.category == CAT_READY else o.eta_date
        by_date[dt_key].append(o)

    cal_rows_html: list[str] = []
    for dt_key in sorted(by_date.keys(), key=lambda d: d or date(2099, 12, 31)):
        grp = by_date[dt_key]
        qty_sum = sum(x.total_qty for x in grp)
        whs = ", ".join(f"{html.escape(x.warehouse_name)} ({x.total_qty} шт)" for x in grp)
        if dt_key is None:
            dt_label = "Без даты"
            badge = '<span class="badge badge-gray">Нет ETA</span>'
        elif any(x.category == CAT_READY for x in grp):
            dt_label = f"{_fmt_date(dt_key)} (уже в ПВЗ)"
            badge = '<span class="badge badge-red">Забрать сегодня!</span>'
        elif dt_key <= today + timedelta(days=2):
            dt_label = _fmt_date(dt_key)
            badge = '<span class="badge badge-orange">Через 1–2 дня</span>'
        elif dt_key <= deadline - timedelta(days=2):
            dt_label = _fmt_date(dt_key)
            badge = '<span class="badge badge-green">Успевает до 31.12</span>'
        elif dt_key <= deadline:
            dt_label = _fmt_date(dt_key)
            badge = '<span class="badge badge-yellow">Впритык к 31.12</span>'
        else:
            dt_label = _fmt_date(dt_key)
            badge = '<span class="badge badge-red">После 31.12 — опоздание</span>'

        cal_rows_html.append(
            f"""
            <tr>
              <td class="nowrap"><strong>{dt_label}</strong></td>
              <td>{badge}</td>
              <td class="center">{len(grp)}</td>
              <td class="center"><strong>{qty_sum}</strong></td>
              <td>{whs}</td>
            </tr>
            """
        )

    # Таблица всех заявок
    order_rows_html: list[str] = []
    for o in orders:
        is_late = o.eta_date is not None and o.eta_date > deadline
        is_tight = o.eta_date is not None and deadline - timedelta(days=1) <= o.eta_date <= deadline
        row_cls = {
            CAT_READY: "row-ready",
            CAT_SOON: "row-soon",
            CAT_TRANSIT: "row-late" if is_late else ("row-tight" if is_tight else "row-transit"),
            CAT_COMPLETED: "row-done",
            CAT_CANCELLED: "row-cancel",
        }[o.category]
        filter_tags = [o.category]
        if is_late or is_tight:
            filter_tags.append("RISK")

        order_rows_html.append(
            f"""
            <tr class="{row_cls}" data-tags="{' '.join(filter_tags)}" data-search="{html.escape((o.removal_id + ' ' + o.warehouse_name + ' ' + o.status_raw).lower())}">
              <td class="nowrap">{html.escape(o.category_label)}</td>
              <td class="nowrap"><strong>{html.escape(o.removal_id)}</strong></td>
              <td><strong>{html.escape(o.warehouse_name)}</strong></td>
              <td>{html.escape(o.status_raw)}</td>
              <td class="nowrap center">{_fmt_date(o.eta_date)}</td>
              <td class="nowrap">{html.escape(o.deadline_status)}</td>
              <td class="center"><strong>{o.total_qty}</strong></td>
              <td>{html.escape(o.recommendation)}</td>
            </tr>
            """
        )

    demo_badge = '<span class="badge badge-orange">DEMO</span>' if is_demo else ""
    html_content = f"""<!DOCTYPE html>
<html lang="ru">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover" />
  <meta name="apple-mobile-web-app-capable" content="yes" />
  <meta name="apple-mobile-web-app-status-bar-style" content="default" />
  <meta name="apple-mobile-web-app-title" content="Вывоз Ozon" />
  <meta name="theme-color" content="#1f4e78" />
  <title>Трекер вывоза Ozon FBO — {html.escape(pvz_name)}</title>
  <style>
    :root {{
      --bg: #f4f6fb;
      --card: #ffffff;
      --text: #111827;
      --muted: #6b7280;
      --border: #e5e7eb;
      --primary: #1f4e78;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      padding: 24px;
      font-family: "Segoe UI", system-ui, -apple-system, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.45;
    }}
    .container {{ max-width: 1280px; margin: 0 auto; }}
    .header {{
      background: linear-gradient(135deg, #1f4e78 0%, #2563eb 100%);
      color: #fff;
      padding: 22px 26px;
      border-radius: 16px;
      margin-bottom: 18px;
      display: flex;
      flex-wrap: wrap;
      justify-content: space-between;
      align-items: center;
      gap: 16px;
    }}
    .header h1 {{ margin: 0 0 6px; font-size: 22px; }}
    .header .sub {{ opacity: 0.92; font-size: 14px; }}
    .deadline-box {{
      background: rgba(255,255,255,0.16);
      padding: 12px 18px;
      border-radius: 12px;
      text-align: right;
    }}
    .deadline-box .big {{ font-size: 22px; font-weight: 700; }}
    .alert {{
      padding: 14px 18px;
      border-radius: 12px;
      margin-bottom: 14px;
      border-left: 6px solid;
    }}
    .alert-title {{ font-weight: 700; font-size: 15px; margin-bottom: 4px; }}
    .alert-danger {{ background: #fef2f2; border-color: #dc2626; color: #7f1d1d; }}
    .alert-warn {{ background: #fff7ed; border-color: #ea580c; color: #7c2d12; }}
    .alert-ok {{ background: #f8fafc; border-color: #64748b; color: #334155; }}
    .kpis {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
      gap: 12px;
      margin-bottom: 20px;
    }}
    .kpi {{
      background: var(--card);
      border: 2px solid var(--border);
      border-radius: 14px;
      padding: 14px 16px;
      cursor: pointer;
      transition: transform 0.12s ease, border-color 0.12s ease;
    }}
    .kpi:hover {{ transform: translateY(-2px); border-color: #93c5fd; }}
    .kpi.active {{ border-color: #2563eb; box-shadow: 0 4px 14px rgba(37,99,235,0.14); }}
    .kpi-label {{ font-size: 13px; color: var(--muted); font-weight: 600; }}
    .kpi-val {{ font-size: 24px; font-weight: 800; margin: 4px 0; }}
    .kpi-sub {{ font-size: 12px; color: var(--muted); }}
    .panel {{
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 18px;
      margin-bottom: 20px;
    }}
    .panel h2 {{ margin: 0 0 12px; font-size: 17px; color: var(--primary); }}
    .toolbar {{
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 12px;
    }}
    .search-input {{
      padding: 8px 12px;
      border: 1px solid #d1d5db;
      border-radius: 8px;
      min-width: 260px;
      font-size: 14px;
    }}
    table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
    th {{
      background: #f1f5f9;
      text-align: left;
      padding: 10px 10px;
      border-bottom: 2px solid #cbd5e1;
      font-weight: 700;
    }}
    td {{ padding: 9px 10px; border-bottom: 1px solid #e5e7eb; vertical-align: top; }}
    .center {{ text-align: center; }}
    .nowrap {{ white-space: nowrap; }}
    .row-ready {{ background: #fef2f2; }}
    .row-soon {{ background: #fff7ed; }}
    .row-transit {{ background: #ffffff; }}
    .row-tight {{ background: #fefce8; }}
    .row-late {{ background: #fff1f2; color: #881337; }}
    .row-done {{ background: #f0fdf4; }}
    .row-cancel {{ background: #f3f4f6; color: #6b7280; }}
    .badge {{
      display: inline-block;
      padding: 3px 9px;
      border-radius: 999px;
      font-size: 12px;
      font-weight: 700;
      white-space: nowrap;
    }}
    .badge-red {{ background: #fee2e2; color: #991b1b; }}
    .badge-orange {{ background: #ffedd5; color: #9a3412; }}
    .badge-yellow {{ background: #fef3c7; color: #92400e; }}
    .badge-green {{ background: #dcfce7; color: #166534; }}
    .badge-gray {{ background: #e5e7eb; color: #374151; }}
    .footer {{ font-size: 12px; color: var(--muted); text-align: center; margin-top: 8px; }}
    .table-wrap {{ overflow-x: auto; -webkit-overflow-scrolling: touch; }}
    .refresh-btn {{
      display: inline-block;
      margin-top: 8px;
      padding: 6px 12px;
      border: 1px solid rgba(255,255,255,0.4);
      border-radius: 8px;
      background: rgba(255,255,255,0.18);
      color: #fff;
      font-size: 13px;
      font-weight: 600;
      cursor: pointer;
    }}
    @media (max-width: 768px) {{
      body {{ padding: 10px; }}
      .header {{ padding: 16px; border-radius: 12px; }}
      .header h1 {{ font-size: 18px; }}
      .deadline-box {{ width: 100%; text-align: left; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; }}
      .deadline-box .big {{ font-size: 18px; }}
      .kpis {{ grid-template-columns: repeat(2, 1fr); gap: 8px; }}
      .kpi {{ padding: 10px 12px; }}
      .kpi-val {{ font-size: 20px; }}
      .panel {{ padding: 12px; }}
      .search-input {{ width: 100%; min-width: 0; }}
      table {{ font-size: 12px; }}
      th, td {{ padding: 7px 6px; }}
    }}
  </style>
</head>
<body>
  <div class="container">
    <div class="header">
      <div>
        <h1>Вывоз FBO со складов Ozon → ПВЗ {html.escape(pvz_name)} {demo_badge}</h1>
        <div class="sub">Адрес ПВЗ: {html.escape(pvz_address)} · Обновлено: {updated_str} (автообновление каждые 2 ч)</div>
      </div>
      <div class="deadline-box">
        <div>
          <div>Дедлайн акции FBO: <strong>{_fmt_date(deadline)}</strong></div>
          <div class="big">Осталось {days_left} дн.</div>
        </div>
        <button class="refresh-btn" type="button" onclick="location.reload()">🔄 Обновить</button>
      </div>
    </div>

    {''.join(banners)}

    <div class="kpis">
      <div class="kpi active" onclick="filterBy('ALL', this)">
        <div class="kpi-label">📦 Все заявки</div>
        <div class="kpi-val">{len(orders)}</div>
        <div class="kpi-sub">{sum(o.total_qty for o in orders)} шт</div>
      </div>
      <div class="kpi" onclick="filterBy('{CAT_READY}', this)">
        <div class="kpi-label">🔴 Готово к выдаче</div>
        <div class="kpi-val">{len(ready)}</div>
        <div class="kpi-sub">{sum(o.total_qty for o in ready)} шт · 1 беспл. день!</div>
      </div>
      <div class="kpi" onclick="filterBy('{CAT_SOON}', this)">
        <div class="kpi-label">🟠 Приедет за 1–2 дня</div>
        <div class="kpi-val">{len(soon)}</div>
        <div class="kpi-sub">{sum(o.total_qty for o in soon)} шт · одной поездкой</div>
      </div>
      <div class="kpi" onclick="filterBy('{CAT_TRANSIT}', this)">
        <div class="kpi-label">🔵 В пути / на сборке</div>
        <div class="kpi-val">{len(transit)}</div>
        <div class="kpi-sub">{sum(o.total_qty for o in transit)} шт · успевает ≤29.12: {len(on_time)}</div>
      </div>
      <div class="kpi" onclick="filterBy('RISK', this)">
        <div class="kpi-label">⚠️ Впритык / после 31.12</div>
        <div class="kpi-val">{len(risk_tight)}</div>
        <div class="kpi-sub">{sum(o.total_qty for o in risk_tight)} шт</div>
      </div>
      <div class="kpi" onclick="filterBy('{CAT_COMPLETED}', this)">
        <div class="kpi-label">🟢 Выдано</div>
        <div class="kpi-val">{len(completed)}</div>
        <div class="kpi-sub">{sum(o.total_qty for o in completed)} шт</div>
      </div>
    </div>

    <div class="panel">
      <h2>📅 Календарь прибытия в ПВЗ {html.escape(pvz_name)} (когда лучше ехать забирать)</h2>
      <div class="table-wrap">
      <table>
        <thead>
          <tr>
            <th>Дата в ПВЗ</th>
            <th>Оценка срока</th>
            <th class="center">Заявок</th>
            <th class="center">Штук</th>
            <th>Склады отправления</th>
          </tr>
        </thead>
        <tbody>
          {''.join(cal_rows_html) if cal_rows_html else '<tr><td colspan="5">Нет активных заявок</td></tr>'}
        </tbody>
      </table>
      </div>
    </div>

    <div class="panel">
      <div class="toolbar">
        <h2 style="margin:0;">📋 Все заявки на вывоз</h2>
        <input class="search-input" type="text" placeholder="Поиск по складу, № заявки, статусу..." oninput="searchRows(this.value)" />
      </div>
      <div class="table-wrap">
      <table id="ordersTable">
        <thead>
          <tr>
            <th>Группа</th>
            <th>№ заявки</th>
            <th>Склад отправления</th>
            <th>Статус Ozon</th>
            <th class="center">Дата в ПВЗ</th>
            <th>До 31.12.2026</th>
            <th class="center">Шт</th>
            <th>Что делать</th>
          </tr>
        </thead>
        <tbody>
          {''.join(order_rows_html) if order_rows_html else '<tr><td colspan="8">Заявок не найдено</td></tr>'}
        </tbody>
      </table>
      </div>
    </div>

    <div class="footer">
      Excel-трекер сохранён: {html.escape(str(excel_path))} · Чтобы обновить данные, запустите «Обновить_трекер_Озон.bat».
    </div>
  </div>

  <script>
    let currentTag = 'ALL';
    let currentSearch = '';
    function applyFilters() {{
      const rows = document.querySelectorAll('#ordersTable tbody tr');
      rows.forEach(tr => {{
        const tags = (tr.dataset.tags || '').split(' ');
        const text = tr.dataset.search || '';
        const matchTag = currentTag === 'ALL' || tags.includes(currentTag);
        const matchSearch = !currentSearch || text.includes(currentSearch);
        tr.style.display = (matchTag && matchSearch) ? '' : 'none';
      }});
    }}
    function filterBy(tag, el) {{
      currentTag = tag;
      document.querySelectorAll('.kpi').forEach(k => k.classList.remove('active'));
      el.classList.add('active');
      applyFilters();
    }}
    function searchRows(val) {{
      currentSearch = (val || '').trim().toLowerCase();
      applyFilters();
    }}
  </script>
</body>
</html>
"""
    output_html.parent.mkdir(parents=True, exist_ok=True)
    output_html.write_text(html_content, encoding="utf-8")
    return output_html


def send_windows_notification(title: str, message: str) -> None:
    """Показывает системное всплывающее уведомление Windows (best-effort)."""
    if sys.platform != "win32":
        return
    safe_title = title.replace("'", "''")
    safe_msg = message.replace("'", "''")
    ps_script = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "Add-Type -AssemblyName System.Drawing; "
        "$n = New-Object System.Windows.Forms.NotifyIcon; "
        "$n.Icon = [System.Drawing.SystemIcons]::Information; "
        "$n.Visible = $true; "
        f"$n.ShowBalloonTip(8000, '{safe_title}', '{safe_msg}', [System.Windows.Forms.ToolTipIcon]::Warning); "
        "Start-Sleep -Seconds 2; "
        "$n.Dispose()"
    )
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps_script],
            timeout=10,
            check=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception:
        pass


def load_state_file(state_path: Path | None) -> dict[str, Any]:
    """Читает предыдущее состояние заявок из JSON-файла."""
    if state_path is None or not state_path.exists():
        return {}
    try:
        data = json.loads(state_path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_state_file(state_path: Path | None, state: dict[str, Any]) -> None:
    """Сохраняет текущее состояние заявок в JSON-файл."""
    if state_path is None:
        return
    state_path.parent.mkdir(parents=True, exist_ok=True)
    state_path.write_text(
        json.dumps(state, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def build_state_snapshot(orders: list[RemovalOrder]) -> dict[str, dict[str, Any]]:
    """Строит компактный снимок заявок для отслеживания изменений между запусками."""
    return {
        f"{o.removal_id}:{o.warehouse_name}": {
            "category": o.category,
            "status_raw": o.status_raw,
            "eta_date": o.eta_date.isoformat() if o.eta_date else None,
            "qty": o.total_qty,
        }
        for o in orders
    }


def should_send_telegram(
    mode: str,
    orders: list[RemovalOrder],
    prev_state: dict[str, Any],
    now_dt: datetime,
) -> tuple[bool, str, dict[str, Any]]:
    """Определяет необходимость отправки уведомления в Telegram и обновляет метаданные."""
    current_snapshot = build_state_snapshot(orders)
    prev_snapshot = prev_state.get("orders") if isinstance(prev_state.get("orders"), dict) else {}
    today_iso = now_dt.date().isoformat()

    ready_ids = sorted(
        f"{o.removal_id}:{o.warehouse_name}" for o in orders if o.category == CAT_READY
    )
    prev_ready_ids = prev_state.get("ready_ids") or []
    ready_reminded_slots = set(prev_state.get("ready_reminded_slots") or [])
    # Удаляем слоты прошлых дней
    ready_reminded_slots = {s for s in ready_reminded_slots if s.startswith(today_iso)}

    last_digest_date = prev_state.get("last_digest_date")
    changed = current_snapshot != prev_snapshot

    send = False
    reason = "изменений нет"

    if mode == "off":
        send = False
        reason = "отключено (--telegram-mode off)"
    elif mode == "always":
        send = True
        reason = "принудительная отправка"
    else:
        # 1. Готово к выдаче: при появлении новых или как напоминание в ~11:00 / ~17:00 МСК
        slot_key = f"{today_iso}:{'am' if now_dt.hour < 14 else 'pm'}"
        new_ready = set(ready_ids) - set(prev_ready_ids)
        if ready_ids and new_ready:
            send = True
            reason = "появились товары «Готово к выдаче»"
        elif ready_ids and now_dt.hour in (11, 12, 16, 17) and slot_key not in ready_reminded_slots:
            send = True
            reason = "напоминание: товары ждут выдачи в ПВЗ (1 бесплатный день!)"
        # 2. Изменился статус или дата прибытия
        elif changed and prev_snapshot:
            send = True
            reason = "обновились статусы или даты доставки"
        # 3. Ежедневная сводка (после 11:00 МСК: 11:00–13:59)
        elif 11 <= now_dt.hour <= 13 and last_digest_date != today_iso:
            send = True
            reason = "ежедневная сводка (после 11:00 МСК)"

        if send and ready_ids:
            ready_reminded_slots.add(slot_key)

    new_state = {
        "updated_at_msk": now_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "last_digest_date": today_iso if (send and 11 <= now_dt.hour <= 13) else last_digest_date,
        "ready_ids": ready_ids,
        "ready_reminded_slots": sorted(ready_reminded_slots),
        "orders": current_snapshot,
    }
    return send, reason, new_state


def build_telegram_message(
    orders: list[RemovalOrder],
    now_dt: datetime,
    deadline: date,
    pvz_name: str,
    reason: str,
    is_demo: bool,
) -> str:
    """Формирует компактное HTML-сообщение для Telegram (<= 3800 символов)."""
    today = now_dt.date()
    days_left = (deadline - today).days

    ready = [o for o in orders if o.category == CAT_READY]
    soon = [o for o in orders if o.category == CAT_SOON]
    transit = [o for o in orders if o.category == CAT_TRANSIT]
    completed = [o for o in orders if o.category == CAT_COMPLETED]

    on_time = [
        o for o in transit if o.eta_date is not None and o.eta_date <= deadline - timedelta(days=2)
    ]
    tight = [
        o
        for o in transit
        if o.eta_date is not None and deadline - timedelta(days=1) <= o.eta_date <= deadline
    ]
    late = [o for o in transit if o.eta_date is not None and o.eta_date > deadline]

    demo_tag = " [DEMO]" if is_demo else ""
    lines: list[str] = [
        f"📦 <b>Вывоз Ozon FBO → ПВЗ {html.escape(pvz_name)}{demo_tag}</b>",
        f"🕒 {now_dt.strftime('%d.%m.%Y %H:%M МСК')} · До 31.12 осталось <b>{days_left} дн.</b>",
        f"<i>Повод: {html.escape(reason)}</i>",
        "",
    ]

    if ready:
        lines.append(
            f"🔴 <b>ГОТОВО К ВЫДАЧЕ: {len(ready)} заявок ({sum(o.total_qty for o in ready)} шт)</b>"
        )
        lines.append("⚠️ <b>1 бесплатный день хранения в ПВЗ — забрать срочно!</b>")
        for o in ready[:10]:
            lines.append(f"• №{html.escape(o.removal_id)} — {html.escape(o.warehouse_name)} ({o.total_qty} шт)")
        if len(ready) > 10:
            lines.append(f"• ... и ещё {len(ready) - 10} заявок")
        lines.append("")
    else:
        lines.append("🔴 Готово к выдаче: 0")

    if soon:
        lines.append(
            f"🟠 <b>Приедет за 1–2 дня: {len(soon)} заявок ({sum(o.total_qty for o in soon)} шт)</b>"
        )
        lines.append("💡 <i>Удобно забрать одной поездкой в ШУШАРЫ_36:</i>")
        for o in soon[:10]:
            lines.append(
                f"• {html.escape(o.warehouse_name)} ({o.total_qty} шт) — {_fmt_date(o.eta_date)}"
            )
        if len(soon) > 10:
            lines.append(f"• ... и ещё {len(soon) - 10} заявок")
        lines.append("")
    else:
        lines.append("🟠 Приедет за 1–2 дня: 0")

    lines.append(
        f"🔵 <b>В пути / сборка: {len(transit)} заявок ({sum(o.total_qty for o in transit)} шт)</b>"
    )
    lines.append(
        f"  ✅ Успевает (≤29.12): {len(on_time)} ({sum(o.total_qty for o in on_time)} шт)"
    )
    if tight:
        lines.append(
            f"  ⚠️ Впритык (30–31.12): {len(tight)} ({sum(o.total_qty for o in tight)} шт)"
        )
    if late:
        lines.append(
            f"  ❌ После 31.12: {len(late)} ({sum(o.total_qty for o in late)} шт)"
        )

    next_etas = sorted({o.eta_date for o in (soon + transit) if o.eta_date is not None})
    if next_etas:
        nearest = next_etas[0]
        nearest_orders = [o for o in (soon + transit) if o.eta_date == nearest]
        lines.append(
            f"📅 Ближайшее прибытие: <b>{_fmt_date(nearest)}</b> "
            f"({len(nearest_orders)} заявок, {sum(o.total_qty for o in nearest_orders)} шт)"
        )

    if completed:
        lines.append(
            f"🟢 Выдано: {len(completed)} заявок ({sum(o.total_qty for o in completed)} шт)"
        )

    text = "\n".join(lines)
    if len(text) > 3800:
        text = text[:3760].rsplit("\n", 1)[0] + "\n... (полный список в дашборде)"
    return text


def send_telegram_notification(
    token: str,
    chat_id: str,
    text: str,
    thread_id: str | None = None,
    dashboard_url: str | None = None,
) -> tuple[bool, str]:
    """Отправляет уведомление в Telegram-чат/группу через Bot API."""
    url = f"https://api.telegram.org/bot{token.strip()}/sendMessage"
    payload: dict[str, Any] = {
        "chat_id": chat_id.strip(),
        "text": text,
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if thread_id and str(thread_id).strip().isdigit():
        payload["message_thread_id"] = int(str(thread_id).strip())
    if dashboard_url and dashboard_url.strip().startswith(("http://", "https://")):
        payload["reply_markup"] = {
            "inline_keyboard": [
                [{"text": "📊 Открыть дашборд на телефоне", "url": dashboard_url.strip()}]
            ]
        }

    try:
        resp = requests.post(url, json=payload, timeout=20)
        if resp.status_code == 200:
            return True, "OK"
        return False, f"HTTP {resp.status_code}: {resp.text[:300]}"
    except requests.RequestException as exc:
        return False, str(exc)


def print_console_report(
    orders: list[RemovalOrder],
    today: date,
    deadline: date,
    pvz_name: str,
    pvz_address: str,
    saved_xlsx: Path,
    saved_html: Path,
    is_demo: bool,
) -> None:
    """Выводит короткий структурированный отчёт в консоль."""
    days_left = (deadline - today).days
    mode_tag = " [DEMO]" if is_demo else ""
    print("=" * 72)
    print(f"ОТЧЁТ ПО ВЫВОЗУ OZON FBO -> ПВЗ {pvz_name}{mode_tag}")
    print(f"Адрес ПВЗ: {pvz_address}")
    print(
        f"Дата отчёта: {today.strftime('%d.%m.%Y')} | Дедлайн акции FBO: {deadline.strftime('%d.%m.%Y')} (осталось {days_left} дн.)"
    )
    print(f"Всего заявок в выборке: {len(orders)} ({sum(o.total_qty for o in orders)} шт)")
    print("=" * 72)

    ready = [o for o in orders if o.category == CAT_READY]
    soon = [o for o in orders if o.category == CAT_SOON]
    transit = [o for o in orders if o.category == CAT_TRANSIT]
    completed = [o for o in orders if o.category == CAT_COMPLETED]
    cancelled = [o for o in orders if o.category == CAT_CANCELLED]

    print(f"\n1) 🔴 ГОТОВО К ВЫДАЧЕ ({len(ready)} заявок, {sum(o.total_qty for o in ready)} шт)")
    if ready:
        print("   ⚠️ ВНИМАНИЕ: в ПВЗ действует 1 бесплатный день хранения — нужно забрать срочно!")
        for o in ready:
            print(
                f"   • №{o.removal_id} | {o.warehouse_name} | {o.total_qty} шт | "
                f"статус: {o.status_raw}"
            )
    else:
        print("   • Пока ничего не ждёт выдачи.")

    print(
        f"\n2) 🟠 ПРИЕДЕТ В БЛИЖАЙШИЕ 1–2 ДНЯ ({len(soon)} заявок, {sum(o.total_qty for o in soon)} шт)"
    )
    if soon:
        print("   💡 Удобно дождаться и забрать одной поездкой в ПВЗ ШУШАРЫ_36:")
        for o in soon:
            print(
                f"   • №{o.removal_id} | {o.warehouse_name} | {o.total_qty} шт | "
                f"ожидается {_fmt_date(o.eta_date)} (через {o.days_to_eta} дн.) | {o.deadline_status}"
            )
    else:
        print("   • Ближайших прибытий на 1–2 дня нет.")

    print(
        f"\n3) 🔵 ЕЩЁ В ПУТИ / НА СБОРКЕ ({len(transit)} заявок, {sum(o.total_qty for o in transit)} шт)"
    )
    if transit:
        for o in transit:
            print(
                f"   • №{o.removal_id} | {o.warehouse_name} | {o.total_qty} шт | "
                f"ETA: {_fmt_date(o.eta_date)} | {o.deadline_status}"
            )
    else:
        print("   • Других заявок в пути нет.")

    if completed or cancelled:
        print(
            f"\nДополнительно: 🟢 Выдано: {len(completed)} ({sum(o.total_qty for o in completed)} шт) | "
            f"⚫ Отменено/утил.: {len(cancelled)} ({sum(o.total_qty for o in cancelled)} шт)"
        )

    print("-" * 72)
    print(f"Excel-трекер: {saved_xlsx}")
    print(f"Наглядный HTML-отчёт: {saved_html}")
    print("=" * 72)


def build_demo_payload(today: date) -> dict[str, Any]:
    """Генерирует демонстрационные данные в реальном формате returns_summary_report_rows."""
    return {
        "removal": {
            "pages": [
                {
                    "returns_summary_report_rows": [
                        {
                            "return_id": 990001,
                            "return_created_at": "2026-12-18T00:00:00Z",
                            "clearing_warehouse_name": "СПБ_ПОРОШКИНО_РФЦ",
                            "destination_warehouse_name": DEFAULT_PVZ_NAME,
                            "return_state": "Готово к выдаче",
                            "box_state": "",
                            "delivery_date": today.isoformat() + "T00:00:00Z",
                            "given_out_date": "",
                            "sku": 484612254,
                            "offer_id": "Ajbr1268621",
                            "name": "Набор застежек карабин12*6мм 6 цветов",
                            "quantity_for_return": 2,
                            "preliminary_delivery_price": 100,
                        },
                        {
                            "return_id": 990002,
                            "return_created_at": "2026-12-18T00:00:00Z",
                            "clearing_warehouse_name": "ТВЕРЬ_РФЦ",
                            "destination_warehouse_name": DEFAULT_PVZ_NAME,
                            "return_state": "Передаём в логистику",
                            "box_state": "",
                            "delivery_date": (today + timedelta(days=1)).isoformat() + "T00:00:00Z",
                            "given_out_date": "",
                            "sku": 578391116,
                            "offer_id": "Shv68622",
                            "name": "Набор швенз 6 цветов",
                            "quantity_for_return": 3,
                            "preliminary_delivery_price": 150,
                        },
                    ]
                }
            ]
        }
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Отслеживание заявок на вывоз Ozon FBO в ПВЗ ШУШАРЫ_36"
    )
    parser.add_argument("--env", type=Path, default=DEFAULT_ENV_PATH, help="Путь к .env")
    parser.add_argument("--date-from", type=str, default=None, help="Начальная дата (YYYY-MM-DD)")
    parser.add_argument("--deadline", type=str, default=None, help="Дедлайн акции FBO (YYYY-MM-DD)")
    parser.add_argument(
        "--output", type=Path, default=DEFAULT_OUTPUT_XLSX, help="Путь к Excel-трекеру"
    )
    parser.add_argument(
        "--html-output", type=Path, default=DEFAULT_OUTPUT_HTML, help="Путь к HTML-отчёту"
    )
    parser.add_argument(
        "--plan-xlsx", type=Path, default=DEFAULT_PLAN_XLSX, help="Путь к файлу плана вывоза"
    )
    parser.add_argument(
        "--from-json", type=Path, default=None, help="Построить отчёт из сохранённого JSON"
    )
    parser.add_argument("--demo", action="store_true", help="Тестовый запуск на демо-данных")
    parser.add_argument(
        "--state-file", type=Path, default=None, help="JSON-файл состояния для отслеживания изменений"
    )
    parser.add_argument(
        "--telegram-mode",
        choices=["smart", "always", "off"],
        default="smart",
        help="Режим отправки в Telegram: smart (по событиям и утром), always, off",
    )
    parser.add_argument(
        "--no-open", action="store_true", help="Не открывать HTML-отчёт в браузере автоматически"
    )
    parser.add_argument(
        "--no-notify", action="store_true", help="Не показывать системное уведомление Windows"
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    env_existed = load_env_file(args.env)

    date_from = parse_date(args.date_from or os.environ.get("OZON_DATE_FROM") or DEFAULT_DATE_FROM)
    deadline = parse_date(args.deadline or os.environ.get("OZON_DEADLINE") or DEFAULT_DEADLINE)
    if date_from is None or deadline is None:
        msg = "Неверный формат даты OZON_DATE_FROM / OZON_DEADLINE (ожидается YYYY-MM-DD)."
        log_error(msg)
        print(f"Ошибка: {msg}", file=sys.stderr)
        return 1

    pvz_name = os.environ.get("OZON_PVZ_NAME", DEFAULT_PVZ_NAME).strip() or DEFAULT_PVZ_NAME
    pvz_address = (
        os.environ.get("OZON_PVZ_ADDRESS", DEFAULT_PVZ_ADDRESS).strip() or DEFAULT_PVZ_ADDRESS
    )
    now_dt = now_msk()
    today = now_dt.date()

    if args.demo:
        raw_payload = build_demo_payload(today)
    elif args.from_json is not None:
        if not args.from_json.exists():
            msg = f"Файл JSON не найден: {args.from_json}"
            log_error(msg)
            print(f"Ошибка: {msg}", file=sys.stderr)
            return 1
        raw_payload = json.loads(args.from_json.read_text(encoding="utf-8"))
    else:
        client_id = os.environ.get("OZON_CLIENT_ID", "").strip()
        api_key = os.environ.get("OZON_API_KEY", "").strip()
        if client_id.lower() in PLACEHOLDER_VALUES or api_key.lower() in PLACEHOLDER_VALUES:
            if not env_existed:
                args.env.write_text(ENV_TEMPLATE, encoding="utf-8")
                print(
                    f"Создан шаблон файла настроек: {args.env}\n"
                    "Откройте его, впишите реальные OZON_CLIENT_ID и OZON_API_KEY и запустите скрипт снова."
                )
                return 1
            msg = f"Не заполнены ключи Ozon Seller API (проверьте {args.env} или переменные окружения)."
            log_error(msg)
            print(
                f"{msg}\nУкажите реальные значения OZON_CLIENT_ID и OZON_API_KEY и запустите скрипт повторно."
            )
            return 1

        client = OzonRemovalClient(client_id=client_id, api_key=api_key)
        try:
            removal_data = client.fetch_removal_from_stock(
                date_from=date_from,
                date_to=today + timedelta(days=1),
            )
        except Exception as exc:
            log_error(f"API error: {exc}\n{traceback.format_exc()}")
            print(f"Ошибка при запросе к Ozon Seller API: {exc}", file=sys.stderr)
            return 1

        giveouts_data = client.fetch_giveouts_best_effort()
        raw_payload = {
            "removal": removal_data,
            "giveouts": giveouts_data,
        }
        DEFAULT_RAW_JSON.write_text(
            json.dumps(raw_payload, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    items = parse_api_payload(raw_payload, date_from=date_from, default_pvz=pvz_name)
    orders = aggregate_orders(items, today=today, deadline=deadline)
    plan_map = load_plan_by_warehouse(args.plan_xlsx)

    saved_xlsx = save_excel_tracker(
        output_xlsx=args.output,
        orders=orders,
        items=items,
        plan_map=plan_map,
        today=today,
        deadline=deadline,
        pvz_name=pvz_name,
        pvz_address=pvz_address,
        is_demo=args.demo,
    )
    saved_html = save_html_dashboard(
        output_html=args.html_output,
        orders=orders,
        today=today,
        deadline=deadline,
        pvz_name=pvz_name,
        pvz_address=pvz_address,
        excel_path=saved_xlsx,
        is_demo=args.demo,
    )

    print_console_report(
        orders=orders,
        today=today,
        deadline=deadline,
        pvz_name=pvz_name,
        pvz_address=pvz_address,
        saved_xlsx=saved_xlsx,
        saved_html=saved_html,
        is_demo=args.demo,
    )

    ready_orders = [o for o in orders if o.category == CAT_READY]
    soon_orders = [o for o in orders if o.category == CAT_SOON]
    if not args.no_notify:
        if ready_orders:
            send_windows_notification(
                f"Ozon ПВЗ {pvz_name}: ГОТОВО К ВЫДАЧЕ!",
                f"{len(ready_orders)} заявок ({sum(o.total_qty for o in ready_orders)} шт) ждут в ПВЗ. Помните: 1 бесплатный день хранения!",
            )
        elif soon_orders:
            send_windows_notification(
                f"Ozon ПВЗ {pvz_name}: прибудет за 1-2 дня",
                f"{len(soon_orders)} заявок ({sum(o.total_qty for o in soon_orders)} шт) скоро в ПВЗ — можно забрать одной поездкой.",
            )

    prev_state = load_state_file(args.state_file)
    should_send_tg, tg_reason, new_state = should_send_telegram(
        mode=args.telegram_mode,
        orders=orders,
        prev_state=prev_state,
        now_dt=now_dt,
    )
    tg_token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
    tg_chat_id = os.environ.get("TELEGRAM_CHAT_ID", "").strip()
    tg_thread_id = os.environ.get("TELEGRAM_THREAD_ID", "").strip() or None
    dashboard_url = os.environ.get("DASHBOARD_URL", "").strip() or None

    if args.telegram_mode != "off" and tg_token and tg_chat_id and should_send_tg:
        tg_text = build_telegram_message(
            orders=orders,
            now_dt=now_dt,
            deadline=deadline,
            pvz_name=pvz_name,
            reason=tg_reason,
            is_demo=args.demo,
        )
        ok, tg_info = send_telegram_notification(
            token=tg_token,
            chat_id=tg_chat_id,
            text=tg_text,
            thread_id=tg_thread_id,
            dashboard_url=dashboard_url,
        )
        if ok:
            print(f"Telegram: уведомление отправлено ({tg_reason}).")
        else:
            log_error(f"Telegram error: {tg_info}")
            print(f"Telegram: ошибка отправки — {tg_info}", file=sys.stderr)
    elif args.telegram_mode != "off" and tg_token and tg_chat_id:
        print(f"Telegram: отправка не требуется ({tg_reason}).")

    save_state_file(args.state_file, new_state)

    if not args.no_open:
        try:
            webbrowser.open(saved_html.resolve().as_uri())
        except Exception:
            pass

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
