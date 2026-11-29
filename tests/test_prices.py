import asyncio
from decimal import Decimal

from openpyxl import Workbook, load_workbook

from bot import (
    format_combined_report_notification,
    format_price_report,
    manager_html,
    money,
)
from prices_db import (
    ParsedGroup,
    ParsedItem,
    ParsedPrice,
    PricesDB,
    clean_group_name,
    generate_discounted_price,
    generate_change_report_excel,
    parse_price_file,
)
from materials_db import MaterialsDB
import bot as bot_module


def make_price(path, suffix="", include_action=True):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["ПРАЙС-ЛИСТ"])
    for _ in range(6):
        sheet.append([])
    sheet.append(["Код", "Наименование", "Ед.изм.", "от 50т.р. нал", "от 50т.р. безнал"])
    sheet.append(["ЭС/3.Жидкости/Производитель OGGO/VLIQ OGGO BALANCE 20"])
    sheet.append(["001", f"VLIQ OGGO BALANCE Манго{suffix}", "шт", 235, 259])
    if include_action:
        sheet.append(["002", "АКЦИЯ VLIQ OGGO BALANCE Арбуз", "шт", 100, 110])
    sheet.append(["ЭС/3.Жидкости/Производитель OGGO/VLIQ OGGO BALANCE 20"])
    sheet.append(["003", f"VLIQ OGGO BALANCE Вишня{suffix}", "шт", 247, 270])
    sheet.merge_cells("A2:E2")
    sheet["A2"] = "Минимальный заказ — 50 000 ₽"
    sheet["F10"] = "=D10*G10"
    sheet["F13"] = "=D13*G13"
    workbook.save(path)


def test_price_parser_uses_group_rows_and_ignores_actions(tmp_path):
    path = tmp_path / "price.xlsx"
    make_price(path)
    parsed = parse_price_file(path)

    assert len(parsed.groups) == 2
    regular = next(group for group in parsed.groups if group.display_name == "VLIQ OGGO BALANCE 20")
    action = next(group for group in parsed.groups if group.display_name == "VLIQ OGGO BALANCE Арбуз")
    assert regular.category_name == "Жидкости"
    assert len(regular.items) == 2
    assert action.items[0].name == "VLIQ OGGO BALANCE Арбуз"
    assert parsed.action_count == 1


def test_simplified_three_column_common_price(tmp_path):
    path = tmp_path / "common.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["Наименование", "Цена нал", "Цена безнал"])
    sheet.append(["ЭС/3.Жидкости/Производитель OGGO/OGGO VLIQ"])
    sheet.append(["OGGO VLIQ Манго", 235, 259])
    sheet.append(["OGGO VLIQ Арбуз", 235, 259])
    workbook.save(path)

    parsed = parse_price_file(path)
    assert parsed.item_count == 2
    assert parsed.groups[0].display_name == "OGGO VLIQ"
    assert parsed.groups[0].items[0].cash == Decimal("235")


def test_discounted_excel_changes_copy_but_not_original(tmp_path):
    source = tmp_path / "base.xlsx"
    destination = tmp_path / "discount.xlsx"
    make_price(source)

    changed = generate_discounted_price(source, destination, 10)
    assert changed == 3

    base = load_workbook(source, data_only=True)
    discounted_book = load_workbook(destination, data_only=True)
    assert base.active["D10"].value == 235
    assert discounted_book.active["D8"].value == "от 50т.р. нал — скидка 10%"
    assert discounted_book.active["E8"].value == "от 50т.р. безнал — скидка 10%"
    assert discounted_book.active["D10"].value == 211.5
    assert discounted_book.active["E10"].value == 233.1
    assert discounted_book.active["D11"].value == 90
    base.close()
    discounted_book.close()


def test_parser_keeps_brand_context_for_generic_and_short_group_names(tmp_path):
    path = tmp_path / "brands.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    for _ in range(7):
        sheet.append([])
    sheet.append(["Код", "Наименование", "Ед.изм.", "от 50т.р. нал", "от 50т.р. безнал"])
    sheet.append(["ЭС/5.Расходники/Vaporesso/Расходники"])
    sheet.append(["V1", "Испаритель Vaporesso", "шт", 100, 110])
    sheet.append(["ЭС/5.Расходники/GeekVape/Расходники"])
    sheet.append(["G1", "Испаритель GeekVape", "шт", 120, 130])
    sheet.append(["ЭС/3.Жидкости/Производитель OGGO X ELFLIQ/Ice 20mg"])
    sheet.append(["O1", "OGGO X ELFLIQ Ice Манго", "шт", 230, 250])
    workbook.save(path)

    parsed = parse_price_file(path)
    names = {group.display_name for group in parsed.groups}
    keys = {group.merge_key for group in parsed.groups}
    assert names == {"Vaporesso Расходники", "GeekVape Расходники", "OGGO X ELFLIQ Ice 20mg"}
    assert "consumables|vaporesso расходники" in keys
    assert "consumables|geekvape расходники" in keys
    assert "liquids|oggo x elfliq ice 20mg" in keys


def test_latest_price_change_report_replaces_previous_report(tmp_path):
    source = tmp_path / "old.xlsx"
    make_price(source, include_action=False)
    db = PricesDB(tmp_path / "prices.sqlite3")
    old = parse_price_file(source)
    db.replace_warehouse("common", old, source.name)
    original_group = old.groups[0]
    new = ParsedPrice(
        "Sheet", "2026-07-22", (
            ParsedGroup(
                original_group.merge_key, original_group.display_name, original_group.full_path,
                original_group.category_key, original_group.category_name,
                (
                    ParsedItem("001", "VLIQ OGGO BALANCE Манго", Decimal("250"), Decimal("275")),
                    ParsedItem("004", "VLIQ OGGO BALANCE Киви", Decimal("240"), Decimal("265")),
                ),
            ),
        ), 0,
    )

    report = db.build_change_report("common", new, "new.xlsx")
    assert report is not None
    formatted = format_price_report(report)
    assert isinstance(formatted, str)
    assert "Изменения общего прайса" in formatted
    assert "Появилось: <b>1</b>" in formatted
    combined = {"common": report}
    notification = format_combined_report_notification(combined)
    assert "Общий прайс обновлён" in notification
    assert "Появилось: <b>1</b>" in notification
    assert [item["code"] for item in report["added"]] == ["004"]
    assert [item["code"] for item in report["removed"]] == ["003"]
    assert [item["code"] for item in report["price_changes"]] == ["001"]
    db.save_latest_report(report)
    assert db.latest_report("common")["current_file"] == "new.xlsx"
    assert db.report_broadcast_sent("daily-signature") is False
    db.mark_report_broadcast_sent("daily-signature")
    assert db.report_broadcast_sent("daily-signature") is True

    destination = tmp_path / "changes.xlsx"
    generate_change_report_excel(report, destination)
    workbook = load_workbook(destination, data_only=True)
    assert workbook["Появилось"]["A2"].value == "004"
    assert workbook["Закончилось"]["A2"].value == "003"
    assert workbook["Изменились цены"]["A2"].value == "001"
    workbook.close()
