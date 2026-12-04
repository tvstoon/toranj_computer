import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import pytest
from main import (
    Database, parse_import_file, export_products, write_template,
    create_backup, validate_backup, restore_backup, rotate_backups,
)


@pytest.fixture
def db(tmp_path):
    d = Database(tmp_path / "test.db")
    yield d
    d.close()


def test_schema(db):
    tables = {r[0] for r in db.conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
    assert {"products", "categories", "brands", "inventory_movements"}.issubset(tables)


def test_add_and_get(db):
    pid = db.add_product({"sku": "A1", "name": "کیبورد"}, initial_stock=3)
    p = db.get_product(pid)
    assert p["sku"] == "A1" and p["quantity"] == 3


def test_duplicate_sku(db):
    db.add_product({"sku": "DUP", "name": "X"})
    with pytest.raises(ValueError):
        db.add_product({"sku": "DUP", "name": "Y"})


def test_stock_operations(db):
    pid = db.add_product({"sku": "S1", "name": "X"}, initial_stock=1)
    db.increase_stock(pid, 5, "خرید")
    db.decrease_stock(pid, 2, "فروش")
    assert db.get_product(pid)["quantity"] == 4
    assert len(db.list_movements(pid)) == 3


def test_negative_prevented(db):
    pid = db.add_product({"sku": "N1", "name": "X"}, initial_stock=1)
    with pytest.raises(ValueError):
        db.decrease_stock(pid, 5, "خطا")


def test_archive(db):
    pid = db.add_product({"sku": "AR1", "name": "X"})
    db.archive_product(pid, True)
    assert db.get_product(pid)["is_archived"] == 1


def test_search(db):
    db.add_product({"sku": "SE1", "name": "کیبورد"})
    db.add_product({"sku": "SE2", "name": "ماوس"})
    res = db.list_products(search="کیبورد")
    assert len(res) == 1


def test_persistence(tmp_path):
    path = tmp_path / "p.db"
    d1 = Database(path)
    d1.add_product({"sku": "P", "name": "M"}, initial_stock=3)
    d1.close()
    d2 = Database(path)
    assert d2.list_products()[0]["quantity"] == 3
    d2.close()


def test_excel_template(tmp_path):
    p = tmp_path / "t.xlsx"
    write_template(p)
    assert p.exists()


def test_excel_export(db, tmp_path):
    db.add_product({"sku": "E1", "name": "X", "selling_price": 5000}, initial_stock=2)
    p = tmp_path / "out.xlsx"
    export_products(p, db.list_products())
    assert p.exists()


def test_backup_restore(tmp_path):
    db_path = tmp_path / "src.db"
    d = Database(db_path)
    d.add_product({"sku": "B1", "name": "X"})
    d.close()
    bdir = tmp_path / "bk"
    dest = create_backup(db_path, bdir)
    assert validate_backup(dest) is True
    d = Database(db_path)
    d.add_product({"sku": "B2", "name": "Y"})
    d.close()
    restore_backup(dest, db_path, keep_count=5)
    d = Database(db_path)
    assert len(d.list_products()) == 1
    d.close()
