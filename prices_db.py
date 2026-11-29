import re
import shutil
import sqlite3
import tempfile
import json
from copy import copy
from contextlib import closing
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


WAREHOUSES = {
    "common": "Общий прайс",
}
PRICE_SOURCE = "common"


def normalize_price_text(value: str) -> str:
    value = value.casefold().replace("ё", "е")
    value = re.sub(r"[^a-zа-я0-9]+", " ", value)
    aliases = {
        "огго": "oggo",
        "влик": "vliq",
        "доджо": "dojo",
        "аромамикс": "ароматизатор",
        "аромамиксы": "ароматизатор",
        "арома": "ароматизатор",
        "жижка": "жидкость",
    }
    return " ".join(aliases.get(word, word) for word in value.split())


def is_sp_position(full_path: str, item_name: str = "") -> bool:
    """Return True only for the standalone СП marker, not words like «распродажа»."""
    return "сп" in normalize_price_text(f"{full_path} {item_name}").split()


def group_identity(full_path: str, display_name: str | None = None, item_name: str = "") -> tuple[str, str]:
    """Build a stable group key while keeping regular and СП positions separate."""
    display = display_name if display_name is not None else clean_group_name(full_path)
    is_sp = is_sp_position(full_path, item_name)
    if is_sp:
        display = re.sub(r"^\s*(?:\(\s*СП\s*\)|СП)\s*", "", display, flags=re.IGNORECASE).strip()
        display = f"{display} · СП"
    category_key, _ = category_from_path(full_path)
    merge_key = f"{category_key}|{normalize_price_text(display)}"
    return merge_key, display


def clean_group_name(full_path: str) -> str:
    def clean_segment(value: str) -> str:
        value = re.sub(r"^\d+\s*\.\s*", "", value.strip())
        value = re.sub(r"^Д\s+(?=[A-ZА-ЯЁ])", "", value)
        return re.sub(r"\s+", " ", value).strip()

    segments = [clean_segment(value) for value in full_path.split("/") if value.strip()]
    if not segments:
        return ""
    leaf = segments[-1]
    if len(segments) < 2:
        return leaf
    parent_raw = segments[-2]
    parent = re.sub(r"^(?:производитель|бренд)\s+", "", parent_raw, flags=re.IGNORECASE).strip()
    leaf_normalized = normalize_price_text(leaf)
    parent_normalized = normalize_price_text(parent)
    generic_names = {
        "расходники", "расходные материалы", "аксессуары", "комплектующие", "прочее",
    }
    parent_is_manufacturer = bool(
        re.match(r"^(?:производитель|бренд)\s+", parent_raw, flags=re.IGNORECASE)
    )
    context_needed = leaf_normalized in generic_names or parent_is_manufacturer
    parent_tokens = [token for token in parent_normalized.split() if len(token) > 1]
    parent_already_present = bool(parent_tokens) and all(token in leaf_normalized.split() for token in parent_tokens)
    if context_needed and parent_normalized and parent_normalized != leaf_normalized and not parent_already_present:
        return f"{parent} {leaf}"
    return leaf


def variant_display_name(name: str) -> str:
    name = re.sub(r"^\s*АКЦИЯ\s+", "", name, flags=re.IGNORECASE).strip()
    if " - " in name:
        return name.split(" - ", 1)[1].strip()
    flavor_match = re.search(r"\bс ароматом\s+(.+)$", name, flags=re.IGNORECASE)
    if flavor_match:
        return flavor_match.group(1).strip()
    return name


def category_from_path(full_path: str) -> tuple[str, str]:
    normalized = normalize_price_text(full_path)
    rules = (
        ("жидкост", "liquids", "Жидкости"),
        ("конструктор", "mixes", "Конструкторы и ароматизаторы"),
        ("однораз", "disposables", "Одноразовые системы"),
        ("картридж", "cartridges", "Картриджи"),
        ("расходник", "consumables", "Расходники"),
        ("электронные системы", "devices", "Электронные системы"),
    )
    for marker, key, label in rules:
        if marker in normalized:
            return key, label
    segments = [segment.strip() for segment in full_path.split("/") if segment.strip()]
    fallback = segments[-2] if len(segments) > 1 else "Прочее"
    return normalize_price_text(fallback), fallback


def to_decimal(value, allow_zero: bool = False) -> Decimal | None:
    if isinstance(value, bool) or value is None:
        return None
    try:
        result = Decimal(str(value).replace(",", "."))
    except Exception:
        return None
    return result if result > 0 or (allow_zero and result == 0) else None


@dataclass(frozen=True)
class ParsedItem:
    code: str
    name: str
    cash: Decimal
    cashless: Decimal


@dataclass(frozen=True)
class ParsedGroup:
    merge_key: str
    display_name: str
    full_path: str
    category_key: str
    category_name: str
    items: tuple[ParsedItem, ...]


@dataclass(frozen=True)
class ParsedPrice:
    sheet_name: str
    price_date: str | None
    groups: tuple[ParsedGroup, ...]
    action_count: int

    @property
    def item_count(self) -> int:
        return sum(len(group.items) for group in self.groups)












def price_header_indexes(headers: list[str]) -> tuple[int, int, int] | None:
    """Return name/cash/cashless indexes for both legacy and simplified common prices."""
    name_idx = next((i for i, value in enumerate(headers) if value == "наименование"), None)
    cashless_idx = next((i for i, value in enumerate(headers) if "безнал" in value), None)
    cash_idx = next(
        (i for i, value in enumerate(headers) if "нал" in value and "безнал" not in value),
        None,
    )
    if None in (name_idx, cash_idx, cashless_idx):
        return None
    return name_idx, cash_idx, cashless_idx


def parse_price_file(path: Path) -> ParsedPrice:
    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook.active
    rows = sheet.iter_rows(values_only=True)
    header_row = None
    buffered = []
    price_date = None
    for number, row in enumerate(rows, 1):
        values = tuple(row)
        buffered.append((number, values))
        first = normalize_price_text(str(values[0] or "")) if values else ""
        if "актуален" in first and len(values) > 1 and values[1]:
            raw_date = values[1]
            price_date = raw_date.isoformat() if hasattr(raw_date, "isoformat") else str(raw_date)
        normalized = [normalize_price_text(str(value or "")) for value in values]
        if price_header_indexes(normalized):
            header_row = (number, normalized)
            break
        if number >= 30:
            break
    if not header_row:
        workbook.close()
        raise ValueError("Не найдена строка заголовков прайса.")

    _, headers = header_row
    name_idx, cash_idx, cashless_idx = price_header_indexes(headers)
    code_idx = next((i for i, value in enumerate(headers) if value == "код"), 0)

    parsed_groups = []
    current_path = None
    current_items = []
    action_count = 0
    action_groups = {}

    def finish_group() -> None:
        nonlocal current_items
        if not current_path or not current_items:
            current_items = []
            return
        display_name = clean_group_name(current_path)
        category_key, category_name = category_from_path(current_path)
        merge_key, display_name = group_identity(current_path, display_name)
        parsed_groups.append(
            ParsedGroup(
                merge_key, display_name, current_path, category_key, category_name,
                tuple(current_items),
            )
        )
        current_items = []

    for row in rows:
        values = tuple(row)
        first = str(values[0] or "").strip() if values else ""
        name = str(values[name_idx] or "").strip() if len(values) > name_idx else ""
        cash = to_decimal(values[cash_idx] if len(values) > cash_idx else None, allow_zero=True)
        cashless = to_decimal(values[cashless_idx] if len(values) > cashless_idx else None, allow_zero=True)
        valid_prices = (
            cash is not None
            and cashless is not None
            and (
                (cash > 0 and cashless > 0)
                or (is_sp_position(current_path or first, name) and (cash > 0 or cashless > 0))
            )
        )
        if first and "/" in first and (not name or not valid_prices):
            finish_group()
            current_path = first
            continue
        if not name or not valid_prices or not current_path:
            continue
        if normalize_price_text(name).startswith("акция "):
            action_count += 1
            clean_name = re.sub(r"^\s*АКЦИЯ\s+", "", name, flags=re.IGNORECASE)
            base_name = clean_name.split(" - ", 1)[0].strip() if " - " in clean_name else clean_name
            category_key, category_name = category_from_path(current_path)
            merge_key, display_name = group_identity(current_path, base_name, clean_name)
            if merge_key not in action_groups:
                action_groups[merge_key] = {
                    "display": display_name,
                    "path": f"{current_path}/{base_name}",
                    "category_key": category_key,
                    "category_name": category_name,
                    "items": [],
                }
            code = str(values[code_idx] or "").strip() if len(values) > code_idx else ""
            action_groups[merge_key]["items"].append(ParsedItem(code, clean_name, cash, cashless))
            continue
        code = str(values[code_idx] or "").strip() if len(values) > code_idx else ""
        current_items.append(ParsedItem(code, name, cash, cashless))
    finish_group()
    workbook.close()
    for merge_key, group in action_groups.items():
        parsed_groups.append(
            ParsedGroup(
                merge_key,
                group["display"],
                group["path"],
                group["category_key"],
                group["category_name"],
                tuple(group["items"]),
            )
        )
    combined = {}
    for group in parsed_groups:
        existing = combined.get(group.merge_key)
        if existing:
            combined[group.merge_key] = ParsedGroup(
                existing.merge_key,
                existing.display_name,
                f"{existing.full_path} {group.full_path}",
                existing.category_key,
                existing.category_name,
                existing.items + group.items,
            )
        else:
            combined[group.merge_key] = group
    parsed_groups = list(combined.values())
    if not parsed_groups or not sum(len(group.items) for group in parsed_groups):
        raise ValueError("В прайсе не найдено товарных групп с корректными ценами.")
    return ParsedPrice(sheet.title, price_date, tuple(parsed_groups), action_count)


class PricesDB:
    def __init__(self, path: Path):
        self.path = path
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self._initialize()

    def _connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        return connection

    def _initialize(self) -> None:
        with closing(self._connect()) as connection, connection:
            connection.executescript(
                """
                CREATE TABLE IF NOT EXISTS price_imports (
                    warehouse TEXT PRIMARY KEY,
                    file_name TEXT NOT NULL,
                    price_date TEXT,
                    item_count INTEGER NOT NULL,
                    group_count INTEGER NOT NULL,
                    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
                );
                CREATE TABLE IF NOT EXISTS price_groups (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    warehouse TEXT NOT NULL,
                    merge_key TEXT NOT NULL,
                    display_name TEXT NOT NULL,
                    full_path TEXT NOT NULL,
                    category_name TEXT NOT NULL,
                    position INTEGER NOT NULL,
                    UNIQUE(warehouse, merge_key)
                );
                CREATE TABLE IF NOT EXISTS price_items (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    group_id INTEGER NOT NULL REFERENCES price_groups(id) ON DELETE CASCADE,
                    code TEXT,
                    name TEXT NOT NULL,
                    cash TEXT NOT NULL,
                    cashless TEXT NOT NULL,
                    position INTEGER NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_price_groups_merge_key ON price_groups(merge_key);
                CREATE INDEX IF NOT EXISTS idx_price_items_group_id ON price_items(group_id);
                CREATE TABLE IF NOT EXISTS price_latest_reports (
                    warehouse TEXT PRIMARY KEY,
                    report_json TEXT NOT NULL,
                    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
                );
                CREATE TABLE IF NOT EXISTS price_broadcast_state (
                    id INTEGER PRIMARY KEY CHECK(id = 1),
                    report_signature TEXT NOT NULL,
                    sent_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
                );
                """
            )

    def replace_warehouse(self, warehouse: str, parsed: ParsedPrice, file_name: str) -> None:
        if warehouse not in WAREHOUSES:
            raise ValueError("Неизвестный источник прайса.")
        with closing(self._connect()) as connection, connection:
            connection.execute("DELETE FROM price_groups WHERE warehouse = ?", (warehouse,))
            for group_position, group in enumerate(parsed.groups):
                cursor = connection.execute(
                    """INSERT INTO price_groups(
                           warehouse, merge_key, display_name, full_path, category_name, position
                       ) VALUES (?, ?, ?, ?, ?, ?)""",
                    (
                        warehouse, group.merge_key, group.display_name, group.full_path,
                        group.category_name, group_position,
                    ),
                )
                group_id = cursor.lastrowid
                connection.executemany(
                    """INSERT INTO price_items(group_id, code, name, cash, cashless, position)
                       VALUES (?, ?, ?, ?, ?, ?)""",
                    [
                        (group_id, item.code, item.name, str(item.cash), str(item.cashless), position)
                        for position, item in enumerate(group.items)
                    ],
                )
            connection.execute(
                """INSERT INTO price_imports(
                       warehouse, file_name, price_date, item_count, group_count, updated_at
                   ) VALUES (?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
                   ON CONFLICT(warehouse) DO UPDATE SET
                       file_name=excluded.file_name, price_date=excluded.price_date,
                       item_count=excluded.item_count, group_count=excluded.group_count,
                       updated_at=CURRENT_TIMESTAMP""",
                (warehouse, file_name, parsed.price_date, parsed.item_count, len(parsed.groups)),
            )

    def import_statuses(self) -> dict[str, sqlite3.Row]:
        with closing(self._connect()) as connection, connection:
            rows = connection.execute(
                "SELECT * FROM price_imports WHERE warehouse = ?", (PRICE_SOURCE,)
            ).fetchall()
        return {row["warehouse"]: row for row in rows}

    def build_change_report(
        self, warehouse: str, parsed: ParsedPrice, new_file_name: str
    ) -> dict | None:
        statuses = self.import_statuses()
        previous = statuses.get(warehouse)
        if not previous:
            return None
        with closing(self._connect()) as connection:
            rows = connection.execute(
                """SELECT g.merge_key, g.display_name, g.category_name,
                          i.code, i.name, i.cash, i.cashless
                   FROM price_items i JOIN price_groups g ON g.id = i.group_id
                   WHERE g.warehouse = ?""",
                (warehouse,),
            ).fetchall()

        def identity(code: str, name: str, merge_key: str) -> str:
            return code.strip() if code and code.strip() else f"{merge_key}|{normalize_price_text(name)}"

        old_items = {}
        for row in rows:
            key = identity(row["code"] or "", row["name"], row["merge_key"])
            old_items[key] = {
                "code": row["code"] or "", "name": row["name"],
                "group": row["display_name"], "category": row["category_name"],
                "merge_key": row["merge_key"],
                "cash": row["cash"], "cashless": row["cashless"],
            }
        new_items = {}
        for group in parsed.groups:
            for item in group.items:
                key = identity(item.code, item.name, group.merge_key)
                new_items[key] = {
                    "code": item.code, "name": item.name,
                    "group": group.display_name, "category": group.category_name,
                    "merge_key": group.merge_key,
                    "cash": str(item.cash), "cashless": str(item.cashless),
                }

        added = [new_items[key] for key in new_items.keys() - old_items.keys()]
        removed = [old_items[key] for key in old_items.keys() - new_items.keys()]
        price_changes = []
        for key in old_items.keys() & new_items.keys():
            old, new = old_items[key], new_items[key]
            if Decimal(old["cash"]) == Decimal(new["cash"]) and Decimal(old["cashless"]) == Decimal(new["cashless"]):
                continue
            price_changes.append({
                "code": new["code"] or old["code"], "name": new["name"],
                "group": new["group"], "category": new.get("category", ""),
                "old_cash": old["cash"], "new_cash": new["cash"],
                "old_cashless": old["cashless"], "new_cashless": new["cashless"],
            })
        old_groups = {value["merge_key"]: value["group"] for value in old_items.values()}
        new_groups = {value["merge_key"]: value["group"] for value in new_items.values()}
        added.sort(key=lambda item: normalize_price_text(f"{item['group']} {item['name']}"))
        removed.sort(key=lambda item: normalize_price_text(f"{item['group']} {item['name']}"))
        price_changes.sort(key=lambda item: normalize_price_text(f"{item['group']} {item['name']}"))
        return {
            "warehouse": warehouse,
            "previous_file": previous["file_name"],
            "current_file": new_file_name,
            "previous_date": previous["price_date"] or previous["updated_at"],
            "current_date": parsed.price_date or datetime.now().isoformat(timespec="seconds"),
            "created_at": datetime.now().astimezone().isoformat(timespec="seconds"),
            "previous_count": len(old_items), "current_count": len(new_items),
            "added": added, "removed": removed, "price_changes": price_changes,
            "added_groups": sorted(new_groups[key] for key in new_groups.keys() - old_groups.keys()),
            "removed_groups": sorted(old_groups[key] for key in old_groups.keys() - new_groups.keys()),
        }

    def save_latest_report(self, report: dict | None) -> None:
        if not report:
            return
        with closing(self._connect()) as connection, connection:
            connection.execute(
                """INSERT INTO price_latest_reports(warehouse, report_json, created_at)
                   VALUES (?, ?, CURRENT_TIMESTAMP)
                   ON CONFLICT(warehouse) DO UPDATE SET
                       report_json=excluded.report_json, created_at=CURRENT_TIMESTAMP""",
                (report["warehouse"], json.dumps(report, ensure_ascii=False)),
            )

    def latest_report(self, warehouse: str) -> dict | None:
        with closing(self._connect()) as connection:
            row = connection.execute(
                "SELECT report_json FROM price_latest_reports WHERE warehouse = ?", (warehouse,)
            ).fetchone()
        return json.loads(row["report_json"]) if row else None

    def latest_reports(self) -> dict[str, dict]:
        with closing(self._connect()) as connection:
            rows = connection.execute(
                "SELECT warehouse, report_json FROM price_latest_reports WHERE warehouse = ?",
                (PRICE_SOURCE,),
            ).fetchall()
        return {row["warehouse"]: json.loads(row["report_json"]) for row in rows}

    def report_broadcast_sent(self, signature: str) -> bool:
        with closing(self._connect()) as connection:
            row = connection.execute(
                "SELECT report_signature FROM price_broadcast_state WHERE id = 1"
            ).fetchone()
        return bool(row and row["report_signature"] == signature)

    def mark_report_broadcast_sent(self, signature: str) -> None:
        with closing(self._connect()) as connection, connection:
            connection.execute(
                """INSERT INTO price_broadcast_state(id, report_signature, sent_at)
                   VALUES (1, ?, CURRENT_TIMESTAMP)
                   ON CONFLICT(id) DO UPDATE SET
                       report_signature=excluded.report_signature, sent_at=CURRENT_TIMESTAMP""",
                (signature,),
            )









    def backup_to(self, destination: Path) -> None:
        destination.parent.mkdir(parents=True, exist_ok=True)
        source = self._connect()
        target = sqlite3.connect(destination)
        try:
            source.backup(target)
        finally:
            target.close()
            source.close()


def generate_change_report_excel(report: dict, destination: Path) -> None:
    workbook = Workbook()
    summary = workbook.active
    summary.title = "Сводка"
    warehouse_name = WAREHOUSES.get(report["warehouse"], report["warehouse"])
    summary_rows = (
        ("Отчёт об изменениях прайса", warehouse_name),
        ("Предыдущий прайс", report["previous_file"]),
        ("Текущий прайс", report["current_file"]),
        ("Было позиций", report["previous_count"]),
        ("Стало позиций", report["current_count"]),
        ("Появилось", len(report["added"])),
        ("Закончилось", len(report["removed"])),
        ("Изменились цены", len(report["price_changes"])),
        ("Новые группы", len(report["added_groups"])),
        ("Исчезнувшие группы", len(report["removed_groups"])),
    )
    for row in summary_rows:
        summary.append(row)
    summary.column_dimensions["A"].width = 28
    summary.column_dimensions["B"].width = 55
    summary["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    summary["B1"].font = Font(bold=True, size=14, color="FFFFFF")
    for cell in summary[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")

    def add_items_sheet(title: str, items: list[dict], price_prefix: str = "") -> None:
        sheet = workbook.create_sheet(title)
        if price_prefix:
            headers = ["Код", "Товарная группа", "Наименование", "Нал", "Безнал"]
        else:
            headers = [
                "Код", "Товарная группа", "Наименование",
                "Старая цена нал", "Новая цена нал", "Изменение нал",
                "Старая цена безнал", "Новая цена безнал", "Изменение безнал",
            ]
        sheet.append(headers)
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="5B9BD5")
        for item in items:
            if price_prefix:
                sheet.append([
                    item["code"], item["group"], item["name"],
                    float(Decimal(item["cash"])), float(Decimal(item["cashless"])),
                ])
            else:
                old_cash, new_cash = Decimal(item["old_cash"]), Decimal(item["new_cash"])
                old_cashless, new_cashless = Decimal(item["old_cashless"]), Decimal(item["new_cashless"])
                sheet.append([
                    item["code"], item["group"], item["name"],
                    float(old_cash), float(new_cash), float(new_cash - old_cash),
                    float(old_cashless), float(new_cashless), float(new_cashless - old_cashless),
                ])
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        widths = (16, 35, 70, 19, 19, 19, 22, 22, 22)
        for index, width in enumerate(widths[:sheet.max_column], 1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        for row in sheet.iter_rows(min_row=2, min_col=4):
            for cell in row:
                cell.number_format = "0.00"

    add_items_sheet("Появилось", report["added"], "new")
    add_items_sheet("Закончилось", report["removed"], "old")
    add_items_sheet("Изменились цены", report["price_changes"])
    groups = workbook.create_sheet("Изменения групп")
    groups.append(["Изменение", "Товарная группа"])
    for cell in groups[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="5B9BD5")
    for name in report["added_groups"]:
        groups.append(["Новая группа", name])
    for name in report["removed_groups"]:
        groups.append(["Исчезла", name])
    groups.column_dimensions["A"].width = 22
    groups.column_dimensions["B"].width = 70
    destination.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(destination)
    workbook.close()


def save_price_source(source: Path, storage_dir: Path, warehouse: str) -> Path | None:
    storage_dir.mkdir(parents=True, exist_ok=True)
    destination = storage_dir / f"{warehouse}.xlsx"
    backup = None
    if destination.exists():
        backup_dir = storage_dir / "backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        backup = backup_dir / f"{warehouse}_{timestamp}.xlsx"
        shutil.copy2(destination, backup)
    shutil.copy2(source, destination)
    return backup


def generate_discounted_price(source: Path, destination: Path, percent: int = 10) -> int:
    if percent <= 0 or percent >= 100:
        raise ValueError("Скидка должна быть от 1 до 99 процентов.")
    workbook = load_workbook(source, data_only=False)
    sheet = workbook.active
    header_row = None
    headers = None
    for row_number, row in enumerate(sheet.iter_rows(min_row=1, max_row=30), 1):
        normalized = [normalize_price_text(str(cell.value or "")) for cell in row]
        if price_header_indexes(normalized):
            header_row, headers = row_number, normalized
            break
    if not header_row or headers is None:
        workbook.close()
        raise ValueError("Не найдена строка заголовков прайса.")
    name_idx = headers.index("наименование") + 1
    _, cash_zero, cashless_zero = price_header_indexes(headers)
    cash_idx, cashless_idx = cash_zero + 1, cashless_zero + 1
    sheet.cell(header_row, cash_idx).value = f"от 50т.р. нал — скидка {percent}%"
    sheet.cell(header_row, cashless_idx).value = f"от 50т.р. безнал — скидка {percent}%"
    multiplier = Decimal(100 - percent) / Decimal(100)
    changed = 0
    for row_number in range(header_row + 1, sheet.max_row + 1):
        if not sheet.cell(row_number, name_idx).value:
            continue
        row_changed = False
        for column in (cash_idx, cashless_idx):
            cell = sheet.cell(row_number, column)
            original = to_decimal(cell.value)
            if original is None:
                continue
            discounted_price = (original * multiplier).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            cell.value = float(discounted_price)
            cell.number_format = "0.00"
            row_changed = True
        if row_changed:
            changed += 1
    destination.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(destination)
    workbook.close()
    return changed




def restore_native_drawings(source: Path, destination: Path) -> None:
    """Restore drawing parts unsupported by openpyxl (notably absolute anchors)."""
    with ZipFile(source) as source_zip, ZipFile(destination) as output_zip:
        source_names = set(source_zip.namelist())
        source_sheet = source_zip.read("xl/worksheets/sheet1.xml").decode("utf-8")
        output_sheet = output_zip.read("xl/worksheets/sheet1.xml").decode("utf-8")
        drawing_tags = re.findall(
            r"<(?:drawing|legacyDrawing|legacyDrawingHF|picture)\b[^>]*/>", source_sheet
        )
        if drawing_tags and not any(tag.split()[0] in output_sheet for tag in drawing_tags):
            if "xmlns:r=" not in output_sheet:
                output_sheet = output_sheet.replace(
                    "<worksheet ",
                    '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
                    1,
                )
            output_sheet = output_sheet.replace("</worksheet>", "".join(drawing_tags) + "</worksheet>")

        content_types = ElementTree.fromstring(output_zip.read("[Content_Types].xml"))
        source_types = ElementTree.fromstring(source_zip.read("[Content_Types].xml"))
        existing_types = {(child.tag, tuple(sorted(child.attrib.items()))) for child in content_types}
        for child in source_types:
            signature = (child.tag, tuple(sorted(child.attrib.items())))
            if signature not in existing_types and (
                "drawing" in child.attrib.get("PartName", "")
                or child.attrib.get("Extension", "").casefold() in {"jpeg", "jpg", "png", "gif", "svg"}
            ):
                content_types.append(copy(child))

        with tempfile.NamedTemporaryFile(suffix=".xlsx", dir=destination.parent, delete=False) as temp_file:
            replacement = Path(temp_file.name)
        try:
            with ZipFile(replacement, "w", ZIP_DEFLATED) as rebuilt:
                for item in output_zip.infolist():
                    name = item.filename
                    if name in {"xl/worksheets/sheet1.xml", "[Content_Types].xml"}:
                        continue
                    if name == "xl/worksheets/_rels/sheet1.xml.rels" and name in source_names:
                        continue
                    if name.startswith(("xl/drawings/", "xl/media/")) and name in source_names:
                        continue
                    rebuilt.writestr(item, output_zip.read(name))
                rebuilt.writestr("xl/worksheets/sheet1.xml", output_sheet.encode("utf-8"))
                rebuilt.writestr(
                    "[Content_Types].xml",
                    ElementTree.tostring(content_types, encoding="utf-8", xml_declaration=True),
                )
                sheet_relationships = "xl/worksheets/_rels/sheet1.xml.rels"
                if sheet_relationships in source_names:
                    rebuilt.writestr(sheet_relationships, source_zip.read(sheet_relationships))
                for name in source_names:
                    if name.startswith(("xl/drawings/", "xl/media/")):
                        rebuilt.writestr(name, source_zip.read(name))
            shutil.move(replacement, destination)
        finally:
            replacement.unlink(missing_ok=True)
