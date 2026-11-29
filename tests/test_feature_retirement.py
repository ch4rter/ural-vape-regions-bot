import sqlite3
import zipfile

import bot
from materials_db import MaterialsDB


def test_initialization_preserves_retired_data(tmp_path):
    path = tmp_path / "materials.sqlite3"
    MaterialsDB(path)
    with sqlite3.connect(path) as db:
        db.execute("INSERT INTO wait_entries(chat_id,client_title,manager_id,manager_name,query) VALUES(1,'client',2,'manager','product')")
        db.execute("INSERT INTO memory_entries(name,start_date,end_date,epitaph) VALUES('name','start','end','text')")
        db.execute("INSERT INTO inline_order_cards(order_id,fingerprint,telegram_file_id) VALUES('order','hash','file')")
        before = {table: db.execute(f"SELECT * FROM {table}").fetchall() for table in ('wait_entries', 'memory_entries', 'inline_order_cards')}
    MaterialsDB(path)
    with sqlite3.connect(path) as db:
        for table, rows in before.items():
            assert db.execute(f"SELECT * FROM {table}").fetchall() == rows
        assert db.execute("PRAGMA integrity_check").fetchone()[0] == "ok"


def test_backup_preserves_archived_databases_and_contract_files(tmp_path, monkeypatch):
    from test_admin_files import make_excel

    monkeypatch.setattr(bot, "materials_db", MaterialsDB(tmp_path / "materials.sqlite3"), raising=False)
    excel = tmp_path / "managers.xlsx"
    make_excel(excel, "region")
    monkeypatch.setattr(bot, "active_excel_path", excel, raising=False)
    monkeypatch.setattr(bot, "catalog", bot.Catalog(excel), raising=False)
    for setting, name in (("CRM_DB", "crm.sqlite3"), ("CONTRACTS_DB", "contracts.sqlite3")):
        source = tmp_path / ("custom_" + name)
        with sqlite3.connect(source) as db:
            db.execute("CREATE TABLE saved(value TEXT)")
            db.execute("INSERT INTO saved VALUES('preserved')")
        monkeypatch.setenv(setting, str(source))
    docs = tmp_path / "saved_contracts"
    docs.mkdir()
    (docs / "existing.docx").write_bytes(b"original document")
    monkeypatch.setenv("CONTRACTS_STORAGE", str(docs))
    archive = tmp_path / "backup.zip"
    bot.build_backup_archive(archive)
    with zipfile.ZipFile(archive) as backup:
        assert backup.read("contracts/existing.docx") == b"original document"
        for name in ("crm.sqlite3", "contracts.sqlite3"):
            copied = tmp_path / ("copied_" + name)
            copied.write_bytes(backup.read(name))
            with sqlite3.connect(copied) as db:
                assert db.execute("SELECT value FROM saved").fetchone() == ("preserved",)


def test_employee_menu_keeps_prices_without_retired_sections(tmp_path, monkeypatch):
    db = MaterialsDB(tmp_path / "materials.sqlite3")
    db.add_access_user("123456789")
    monkeypatch.setattr(bot, "materials_db", db, raising=False)
    callbacks = {button.callback_data for row in bot.main_menu(123456789).inline_keyboard for button in row}
    assert {"main:price_files", "main:price_reports", "adm:split_order"} <= callbacks
    assert not any(value.startswith(("crm:", "contract:", "wait:", "main:prices")) for value in callbacks)
    assert not bot.router.inline_query.handlers
    assert not bot.router.chosen_inline_result.handlers
