import os
import sys
import sqlite3
import shutil
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter

# ==================== مسیرها ====================
APP_NAME = "ToranjComputer"


def _app_data_dir() -> Path:
    override = os.environ.get("TORANJ_DATA_DIR")
    if override:
        return Path(override)
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or (Path.home() / "AppData" / "Local")
    else:
        base = os.environ.get("XDG_DATA_HOME") or (Path.home() / ".local" / "share")
    return Path(base) / APP_NAME


DATA_DIR = _app_data_dir()
DB_PATH = DATA_DIR / "toranj.db"
BACKUP_DIR = DATA_DIR / "backups"
EXPORT_DIR = DATA_DIR / "exports"
LOG_DIR = DATA_DIR / "logs"


def ensure_dirs() -> None:
    for d in (DATA_DIR, BACKUP_DIR, EXPORT_DIR, LOG_DIR):
        d.mkdir(parents=True, exist_ok=True)


# ==================== دیتابیس ====================
SCHEMA = """
CREATE TABLE IF NOT EXISTS categories (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL UNIQUE,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS brands (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL UNIQUE,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS products (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sku TEXT NOT NULL UNIQUE,
    name TEXT NOT NULL,
    category_id INTEGER REFERENCES categories(id) ON DELETE SET NULL,
    brand_id INTEGER REFERENCES brands(id) ON DELETE SET NULL,
    model TEXT,
    description TEXT,
    barcode TEXT,
    quantity INTEGER NOT NULL DEFAULT 0 CHECK(quantity >= 0),
    purchase_price INTEGER NOT NULL DEFAULT 0 CHECK(purchase_price >= 0),
    selling_price INTEGER NOT NULL DEFAULT 0 CHECK(selling_price >= 0),
    min_stock INTEGER NOT NULL DEFAULT 0 CHECK(min_stock >= 0),
    serial_info TEXT,
    is_archived INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS inventory_movements (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    product_id INTEGER NOT NULL REFERENCES products(id),
    operation TEXT NOT NULL,
    prev_qty INTEGER NOT NULL,
    delta INTEGER NOT NULL,
    new_qty INTEGER NOT NULL,
    reason TEXT,
    notes TEXT,
    created_at TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_products_sku ON products(sku);
CREATE INDEX IF NOT EXISTS idx_products_archived ON products(is_archived);
CREATE INDEX IF NOT EXISTS idx_movements_product ON inventory_movements(product_id);
CREATE INDEX IF NOT EXISTS idx_movements_date ON inventory_movements(created_at);
"""


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class Database:
    def __init__(self, path=None):
        ensure_dirs()
        self.path = Path(path) if path else DB_PATH
        self.conn = sqlite3.connect(str(self.path))
        self.conn.row_factory = sqlite3.Row
        self.conn.execute("PRAGMA foreign_keys = ON")
        self.conn.executescript(SCHEMA)
        self.conn.commit()

    def close(self):
        self.conn.close()

    @contextmanager
    def tx(self):
        try:
            yield self.conn
            self.conn.commit()
        except Exception:
            self.conn.rollback()
            raise

    def add_category(self, name):
        name = (name or "").strip()
        if not name:
            raise ValueError("نام دسته نمی‌تواند خالی باشد")
        try:
            with self.tx() as c:
                cur = c.execute("INSERT INTO categories(name, created_at) VALUES(?,?)",
                                (name, now_str()))
                return cur.lastrowid
        except sqlite3.IntegrityError:
            raise ValueError("این دسته قبلاً ثبت شده است")

    def update_category(self, cid, name):
        name = (name or "").strip()
        if not name:
            raise ValueError("نام دسته نمی‌تواند خالی باشد")
        try:
            with self.tx() as c:
                c.execute("UPDATE categories SET name=? WHERE id=?", (name, cid))
        except sqlite3.IntegrityError:
            raise ValueError("این دسته قبلاً ثبت شده است")

    def list_categories(self):
        return [dict(r) for r in self.conn.execute(
            "SELECT * FROM categories ORDER BY name").fetchall()]

    def add_brand(self, name):
        name = (name or "").strip()
        if not name:
            raise ValueError("نام برند نمی‌تواند خالی باشد")
        try:
            with self.tx() as c:
                cur = c.execute("INSERT INTO brands(name, created_at) VALUES(?,?)",
                                (name, now_str()))
                return cur.lastrowid
        except sqlite3.IntegrityError:
            raise ValueError("این برند قبلاً ثبت شده است")

    def update_brand(self, bid, name):
        name = (name or "").strip()
        if not name:
            raise ValueError("نام برند نمی‌تواند خالی باشد")
        try:
            with self.tx() as c:
                c.execute("UPDATE brands SET name=? WHERE id=?", (name, bid))
        except sqlite3.IntegrityError:
            raise ValueError("این برند قبلاً ثبت شده است")

    def list_brands(self):
        return [dict(r) for r in self.conn.execute(
            "SELECT * FROM brands ORDER BY name").fetchall()]

    def add_product(self, data, initial_stock=0, initial_reason="موجودی اولیه"):
        sku = (data.get("sku") or "").strip()
        name = (data.get("name") or "").strip()
        if not sku:
            raise ValueError("کد محصول الزامی است")
        if not name:
            raise ValueError("نام محصول الزامی است")
        if initial_stock < 0:
            raise ValueError("موجودی نمی‌تواند منفی باشد")
        ts = now_str()
        try:
            with self.tx() as c:
                cur = c.execute("""
                    INSERT INTO products(sku, name, category_id, brand_id, model, description,
                        barcode, quantity, purchase_price, selling_price, min_stock,
                        serial_info, is_archived, created_at, updated_at)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?,0,?,?)
                """, (sku, name, data.get("category_id"), data.get("brand_id"),
                      data.get("model"), data.get("description"), data.get("barcode"),
                      initial_stock,
                      int(data.get("purchase_price") or 0),
                      int(data.get("selling_price") or 0),
                      int(data.get("min_stock") or 0),
                      data.get("serial_info"), ts, ts))
                pid = cur.lastrowid
                if initial_stock > 0:
                    c.execute("""
                        INSERT INTO inventory_movements(product_id, operation, prev_qty, delta,
                            new_qty, reason, notes, created_at)
                        VALUES(?,?,?,?,?,?,?,?)
                    """, (pid, "initial", 0, initial_stock, initial_stock,
                          initial_reason, None, ts))
                return pid
        except sqlite3.IntegrityError:
            raise ValueError("کد محصول تکراری است")

    def update_product(self, pid, data):
        sku = (data.get("sku") or "").strip()
        name = (data.get("name") or "").strip()
        if not sku:
            raise ValueError("کد محصول الزامی است")
        if not name:
            raise ValueError("نام محصول الزامی است")
        try:
            with self.tx() as c:
                c.execute("""
                    UPDATE products SET sku=?, name=?, category_id=?, brand_id=?, model=?,
                        description=?, barcode=?, purchase_price=?, selling_price=?,
                        min_stock=?, serial_info=?, updated_at=?
                    WHERE id=?
                """, (sku, name, data.get("category_id"), data.get("brand_id"),
                      data.get("model"), data.get("description"), data.get("barcode"),
                      int(data.get("purchase_price") or 0),
                      int(data.get("selling_price") or 0),
                      int(data.get("min_stock") or 0),
                      data.get("serial_info"), now_str(), pid))
        except sqlite3.IntegrityError:
            raise ValueError("کد محصول تکراری است")

    def archive_product(self, pid, archived=True):
        with self.tx() as c:
            c.execute("UPDATE products SET is_archived=?, updated_at=? WHERE id=?",
                      (1 if archived else 0, now_str(), pid))

    def get_product(self, pid):
        row = self.conn.execute("""
            SELECT p.*, c.name AS category_name, b.name AS brand_name
            FROM products p
            LEFT JOIN categories c ON c.id=p.category_id
            LEFT JOIN brands b ON b.id=p.brand_id
            WHERE p.id=?
        """, (pid,)).fetchone()
        return dict(row) if row else None

    def get_product_by_sku(self, sku):
        row = self.conn.execute("SELECT * FROM products WHERE sku=?", (sku,)).fetchone()
        return dict(row) if row else None

    def list_products(self, search="", status="all", low_only=False):
        sql = """
            SELECT p.*, c.name AS category_name, b.name AS brand_name
            FROM products p
            LEFT JOIN categories c ON c.id=p.category_id
            LEFT JOIN brands b ON b.id=p.brand_id
            WHERE 1=1
        """
        params = []
        if search:
            like = f"%{search}%"
            sql += " AND (p.name LIKE ? OR p.sku LIKE ? OR p.barcode LIKE ? OR p.model LIKE ?)"
            params += [like, like, like, like]
        if status == "active":
            sql += " AND p.is_archived=0"
        elif status == "archived":
            sql += " AND p.is_archived=1"
        if low_only:
            sql += " AND p.is_archived=0 AND p.quantity <= p.min_stock"
        sql += " ORDER BY p.name"
        return [dict(r) for r in self.conn.execute(sql, params).fetchall()]

    def _adjust(self, product_id, operation, delta, reason, notes):
        with self.tx() as c:
            row = c.execute("SELECT quantity, is_archived FROM products WHERE id=?",
                            (product_id,)).fetchone()
            if not row:
                raise ValueError("محصول یافت نشد")
            if row["is_archived"]:
                raise ValueError("محصول بایگانی شده است")
            prev = row["quantity"]
            new = prev + delta
            if new < 0:
                raise ValueError("موجودی نمی‌تواند منفی شود")
            c.execute("UPDATE products SET quantity=?, updated_at=? WHERE id=?",
                      (new, now_str(), product_id))
            c.execute("""
                INSERT INTO inventory_movements(product_id, operation, prev_qty, delta,
                    new_qty, reason, notes, created_at)
                VALUES(?,?,?,?,?,?,?,?)
            """, (product_id, operation, prev, delta, new, reason, notes, now_str()))
            return new

    def increase_stock(self, pid, amount, reason, notes=None):
        if amount <= 0:
            raise ValueError("مقدار افزایش باید مثبت باشد")
        return self._adjust(pid, "increase", amount, reason, notes)

    def decrease_stock(self, pid, amount, reason, notes=None):
        if amount <= 0:
            raise ValueError("مقدار کاهش باید مثبت باشد")
        return self._adjust(pid, "decrease", -amount, reason, notes)

    def correct_stock(self, pid, new_qty, reason, notes=None):
        if new_qty < 0:
            raise ValueError("موجودی نمی‌تواند منفی باشد")
        with self.tx() as c:
            row = c.execute("SELECT quantity FROM products WHERE id=?", (pid,)).fetchone()
            if not row:
                raise ValueError("محصول یافت نشد")
            prev = row["quantity"]
            delta = new_qty - prev
            if delta == 0:
                raise ValueError("موجودی جدید با موجودی فعلی یکسان است")
            c.execute("UPDATE products SET quantity=?, updated_at=? WHERE id=?",
                      (new_qty, now_str(), pid))
            c.execute("""
                INSERT INTO inventory_movements(product_id, operation, prev_qty, delta,
                    new_qty, reason, notes, created_at)
                VALUES(?,?,?,?,?,?,?,?)
            """, (pid, "correction", prev, delta, new_qty, reason, notes, now_str()))
            return new_qty

    def list_movements(self, product_id=None, limit=None):
        sql = """
            SELECT m.*, p.name AS product_name, p.sku AS product_sku
            FROM inventory_movements m
            JOIN products p ON p.id=m.product_id
        """
        params = []
        if product_id:
            sql += " WHERE m.product_id=?"
            params.append(product_id)
        sql += " ORDER BY m.created_at DESC, m.id DESC"
        if limit:
            sql += f" LIMIT {int(limit)}"
        return [dict(r) for r in self.conn.execute(sql, params).fetchall()]

    def dashboard_stats(self):
        c = self.conn
        return {
            "active": c.execute("SELECT COUNT(*) FROM products WHERE is_archived=0").fetchone()[0],
            "archived": c.execute("SELECT COUNT(*) FROM products WHERE is_archived=1").fetchone()[0],
            "units": c.execute("SELECT COALESCE(SUM(quantity),0) FROM products WHERE is_archived=0").fetchone()[0],
            "low": c.execute("SELECT COUNT(*) FROM products WHERE is_archived=0 AND quantity>0 AND quantity<=min_stock").fetchone()[0],
            "out": c.execute("SELECT COUNT(*) FROM products WHERE is_archived=0 AND quantity=0").fetchone()[0],
            "recent": self.list_movements(limit=15),
        }


# ==================== Excel ====================
TEMPLATE_HEADERS = [
    "کد محصول", "نام محصول", "دسته", "برند", "مدل", "توضیحات",
    "بارکد", "موجودی اولیه", "قیمت خرید", "قیمت فروش",
    "حد اقل موجودی", "شماره سری",
]


def write_template(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "محصولات"
    ws.sheet_view.rightToLeft = True
    for i, h in enumerate(TEMPLATE_HEADERS, 1):
        cell = ws.cell(row=1, column=i, value=h)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = max(14, len(h) + 2)
    ws.append(["SKU-1001", "کیبورد مکانیکی", "لوازم جانبی", "Logitech",
               "K120", "توضیح نمونه", "1234567890", 10, 500000, 750000, 3, ""])
    wb.save(str(path))


def _to_int(v, default=0):
    if v is None or v == "":
        return default
    try:
        return int(float(str(v).replace(",", "").strip()))
    except (ValueError, TypeError):
        return None


def parse_import_file(path):
    wb = load_workbook(str(path), data_only=True)
    ws = wb.active
    raw = list(ws.iter_rows(values_only=True))
    if not raw:
        return [], ["فایل خالی است"]
    header = [str(h).strip() if h is not None else "" for h in raw[0]]
    mapping = {h: i for i, h in enumerate(header) if h}

    for req in ("کد محصول", "نام محصول"):
        if req not in mapping:
            raise ValueError(f"ستون «{req}» در فایل یافت نشد")

    rows, errors = [], []
    for ridx, row in enumerate(raw[1:], start=2):
        if not any(row):
            continue

        def get(name):
            i = mapping.get(name)
            return row[i] if i is not None and i < len(row) else None

        sku = str(get("کد محصول") or "").strip()
        name = str(get("نام محصول") or "").strip()
        if not sku and not name:
            continue
        if not sku:
            errors.append(f"سطر {ridx}: کد محصول خالی است")
            continue
        if not name:
            errors.append(f"سطر {ridx}: نام محصول خالی است")
            continue

        qty = _to_int(get("موجودی اولیه"), 0)
        pp = _to_int(get("قیمت خرید"), 0)
        sp = _to_int(get("قیمت فروش"), 0)
        ms = _to_int(get("حد اقل موجودی"), 0)
        if None in (qty, pp, sp, ms) or min(qty, pp, sp, ms) < 0:
            errors.append(f"سطر {ridx}: مقدار عددی نامعتبر")
            continue

        rows.append({
            "row": ridx,
            "sku": sku,
            "name": name,
            "category": (str(get("دسته")).strip() if get("دسته") else ""),
            "brand": (str(get("برند")).strip() if get("برند") else ""),
            "model": (str(get("مدل")).strip() if get("مدل") else ""),
            "description": (str(get("توضیحات")).strip() if get("توضیحات") else ""),
            "barcode": (str(get("بارکد")).strip() if get("بارکد") else ""),
            "initial_stock": qty,
            "purchase_price": pp,
            "selling_price": sp,
            "min_stock": ms,
            "serial_info": (str(get("شماره سری")).strip() if get("شماره سری") else ""),
        })
    return rows, errors


def export_products(path, products, title="محصولات"):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.sheet_view.rightToLeft = True
    headers = ["کد محصول", "نام محصول", "دسته", "برند", "مدل", "بارکد",
               "موجودی", "قیمت خرید", "قیمت فروش", "حد اقل موجودی",
               "وضعیت", "تاریخ ایجاد"]
    for i, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=i, value=h)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(i)].width = 16
    for p in products:
        ws.append([
            p["sku"], p["name"], p.get("category_name") or "", p.get("brand_name") or "",
            p.get("model") or "", p.get("barcode") or "", p["quantity"],
            p["purchase_price"], p["selling_price"], p["min_stock"],
            "بایگانی" if p["is_archived"] else "فعال", p["created_at"],
        ])
    wb.save(str(path))


def export_movements(path, movements):
    wb = Workbook()
    ws = wb.active
    ws.title = "تاریخچه"
    ws.sheet_view.rightToLeft = True
    op_map = {"increase": "افزایش", "decrease": "کاهش",
              "correction": "اصلاح", "initial": "موجودی اولیه"}
    headers = ["تاریخ", "کد محصول", "نام محصول", "عملیات",
               "موجودی قبلی", "تغییر", "موجودی جدید", "دلیل", "یادداشت"]
    for i, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=i, value=h)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(i)].width = 16
    for m in movements:
        ws.append([m["created_at"], m["product_sku"], m["product_name"],
                   op_map.get(m["operation"], m["operation"]),
                   m["prev_qty"], m["delta"], m["new_qty"],
                   m.get("reason") or "", m.get("notes") or ""])
    wb.save(str(path))


# ==================== پشتیبان ====================
def create_backup(db_path=None, backup_dir=None, reason="manual"):
    ensure_dirs()
    db_path = Path(db_path) if db_path else DB_PATH
    backup_dir = Path(backup_dir) if backup_dir else BACKUP_DIR
    backup_dir.mkdir(parents=True, exist_ok=True)
    if not db_path.exists():
        raise FileNotFoundError("فایل دیتابیس یافت نشد")
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = backup_dir / f"toranj_{reason}_{ts}.db"
    src = sqlite3.connect(str(db_path))
    dst = sqlite3.connect(str(dest))
    try:
        src.backup(dst)
    finally:
        dst.close()
        src.close()
    return dest


def list_backups(backup_dir=None):
    backup_dir = Path(backup_dir) if backup_dir else BACKUP_DIR
    if not backup_dir.exists():
        return []
    files = sorted(backup_dir.glob("toranj_*.db"),
                   key=lambda p: p.stat().st_mtime, reverse=True)
    return [{
        "path": str(p), "name": p.name, "size": p.stat().st_size,
        "mtime": datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
    } for p in files]


def validate_backup(path):
    p = Path(path)
    if not p.exists():
        raise ValueError("فایل پشتیبان یافت نشد")
    try:
        conn = sqlite3.connect(str(p))
        try:
            tables = {r[0] for r in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        finally:
            conn.close()
    except sqlite3.DatabaseError as e:
        raise ValueError(f"فایل پشتیبان معتبر نیست: {e}")
    required = {"products", "inventory_movements", "categories", "brands"}
    if not required.issubset(tables):
        raise ValueError("فایل پشتیبان ناقص است")
    return True


def rotate_backups(keep=10, backup_dir=None):
    backup_dir = Path(backup_dir) if backup_dir else BACKUP_DIR
    files = sorted(backup_dir.glob("toranj_*.db"),
                   key=lambda p: p.stat().st_mtime, reverse=True)
    for f in files[keep:]:
        try:
            f.unlink()
        except OSError:
            pass


def restore_backup(backup_path, db_path=None, keep_count=10):
    db_path = Path(db_path) if db_path else DB_PATH
    validate_backup(backup_path)
    if db_path.exists():
        create_backup(db_path, reason="prerestore")
    shutil.copy2(str(backup_path), str(db_path))
    rotate_backups(keep_count)
    return True


# ==================== رابط کاربری ====================
APP_QSS = """
* {
    font-family: "Vazirmatn", "Segoe UI", Tahoma, sans-serif;
    font-size: 13px;
}
QMainWindow, QWidget { background: #f5f6f8; color: #1f2937; }
#SideNav { background: #1e293b; }
#SideNav QPushButton {
    color: #cbd5e1; background: transparent; border: none;
    padding: 12px 20px; text-align: right; font-size: 14px;
    border-radius: 6px; margin: 2px 8px;
}
#SideNav QPushButton:hover { background: #334155; color: #ffffff; }
#SideNav QPushButton:checked { background: #0ea5e9; color: #ffffff; font-weight: bold; }
#AppTitle { color: #ffffff; font-size: 18px; font-weight: bold; padding: 20px 20px 8px 20px; }
#AppSubtitle { color: #94a3b8; font-size: 12px; padding: 0px 20px 20px 20px; }
#PageTitle { font-size: 20px; font-weight: bold; color: #0f172a; padding: 8px 0px; }
QPushButton {
    background: #ffffff; color: #1f2937; border: 1px solid #d1d5db;
    border-radius: 6px; padding: 8px 16px; min-height: 22px;
}
QPushButton:hover { background: #f1f5f9; }
QPushButton:pressed { background: #e2e8f0; }
QPushButton#Primary { background: #0ea5e9; color: #ffffff; border: 1px solid #0284c7; }
QPushButton#Primary:hover { background: #0284c7; }
QPushButton#Danger { background: #ef4444; color: #ffffff; border: 1px solid #dc2626; }
QPushButton#Danger:hover { background: #dc2626; }
QLineEdit, QComboBox, QSpinBox, QTextEdit, QPlainTextEdit {
    background: #ffffff; border: 1px solid #d1d5db;
    border-radius: 6px; padding: 6px 10px; min-height: 22px;
}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QTextEdit:focus { border: 1px solid #0ea5e9; }
QTableWidget, QTableView {
    background: #ffffff; border: 1px solid #e5e7eb; gridline-color: #f1f5f9;
    selection-background-color: #e0f2fe; selection-color: #0c4a6e;
    alternate-background-color: #f8fafc;
}
QHeaderView::section {
    background: #f1f5f9; color: #334155; padding: 8px;
    border: none; border-bottom: 1px solid #e2e8f0; font-weight: bold;
}
#StatCard { background: #ffffff; border: 1px solid #e5e7eb; border-radius: 10px; }
#StatValue { font-size: 24px; font-weight: bold; color: #0f172a; }
#StatLabel { font-size: 12px; color: #64748b; }
QLabel#Muted { color: #64748b; }
QLabel#AboutName { font-size: 22px; font-weight: bold; color: #0f172a; }
QStatusBar { background: #ffffff; border-top: 1px solid #e5e7eb; }
"""

try:
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QHBoxLayout, QVBoxLayout, QLabel,
        QPushButton, QStackedWidget, QFrame, QButtonGroup, QLineEdit, QComboBox,
        QTableWidget, QTableWidgetItem, QHeaderView, QMessageBox,
        QAbstractItemView, QGridLayout, QDialog, QFormLayout, QSpinBox,
        QTextEdit, QDialogButtonBox, QPlainTextEdit, QTabWidget, QFileDialog,
        QInputDialog,
    )
    HAS_QT = True
except ImportError:
    HAS_QT = False


if HAS_QT:
    def _make_table(headers):
        t = QTableWidget()
        t.setColumnCount(len(headers))
        t.setHorizontalHeaderLabels(headers)
        t.setAlternatingRowColors(True)
        t.setSelectionBehavior(QAbstractItemView.SelectRows)
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        t.verticalHeader().setVisible(False)
        t.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        t.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        t.setLayoutDirection(Qt.RightToLeft)
        return t

    class ProductDialog(QDialog):
        def __init__(self, db, product=None, parent=None):
            super().__init__(parent)
            self.db = db
            self.product = product
            self.setWindowTitle("ویرایش محصول" if product else "افزودن محصول جدید")
            self.setLayoutDirection(Qt.RightToLeft)
            self.setMinimumWidth(520)
            self._build()
            if product:
                self._load(product)

        def _build(self):
            layout = QVBoxLayout(self)
            form = QFormLayout()
            form.setSpacing(10)
            self.sku_edit = QLineEdit()
            self.name_edit = QLineEdit()
            self.category_combo = QComboBox()
            self.brand_combo = QComboBox()
            self.model_edit = QLineEdit()
            self.barcode_edit = QLineEdit()
            self.purchase_spin = QSpinBox()
            self.selling_spin = QSpinBox()
            self.min_stock_spin = QSpinBox()
            self.initial_spin = QSpinBox()
            self.serial_edit = QLineEdit()
            self.desc_edit = QTextEdit()
            self.desc_edit.setMaximumHeight(80)
            for s in (self.purchase_spin, self.selling_spin):
                s.setRange(0, 2_000_000_000)
                s.setSingleStep(1000)
            self.min_stock_spin.setRange(0, 1_000_000)
            self.initial_spin.setRange(0, 1_000_000)
            self.category_combo.addItem("—", None)
            for c in self.db.list_categories():
                self.category_combo.addItem(c["name"], c["id"])
            self.brand_combo.addItem("—", None)
            for b in self.db.list_brands():
                self.brand_combo.addItem(b["name"], b["id"])
            form.addRow("کد محصول (SKU) *:", self.sku_edit)
            form.addRow("نام محصول *:", self.name_edit)
            form.addRow("دسته:", self.category_combo)
            form.addRow("برند:", self.brand_combo)
            form.addRow("مدل:", self.model_edit)
            form.addRow("بارکد:", self.barcode_edit)
            form.addRow("قیمت خرید:", self.purchase_spin)
            form.addRow("قیمت فروش:", self.selling_spin)
            form.addRow("حد اقل موجودی:", self.min_stock_spin)
            if not self.product:
                form.addRow("موجودی اولیه:", self.initial_spin)
            form.addRow("شماره سری:", self.serial_edit)
            form.addRow("توضیحات:", self.desc_edit)
            layout.addLayout(form)
            buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
            buttons.button(QDialogButtonBox.Save).setText("ذخیره")
            buttons.button(QDialogButtonBox.Cancel).setText("لغو")
            buttons.accepted.connect(self._save)
            buttons.rejected.connect(self.reject)
            layout.addWidget(buttons)

        def _load(self, p):
            self.sku_edit.setText(p.get("sku") or "")
            self.name_edit.setText(p.get("name") or "")
            i = self.category_combo.findData(p.get("category_id"))
            if i >= 0:
                self.category_combo.setCurrentIndex(i)
            i = self.brand_combo.findData(p.get("brand_id"))
            if i >= 0:
                self.brand_combo.setCurrentIndex(i)
            self.model_edit.setText(p.get("model") or "")
            self.barcode_edit.setText(p.get("barcode") or "")
            self.purchase_spin.setValue(int(p.get("purchase_price") or 0))
            self.selling_spin.setValue(int(p.get("selling_price") or 0))
            self.min_stock_spin.setValue(int(p.get("min_stock") or 0))
            self.serial_edit.setText(p.get("serial_info") or "")
            self.desc_edit.setPlainText(p.get("description") or "")

        def _collect(self):
            return {
                "sku": self.sku_edit.text().strip(),
                "name": self.name_edit.text().strip(),
                "category_id": self.category_combo.currentData(),
                "brand_id": self.brand_combo.currentData(),
                "model": self.model_edit.text().strip() or None,
                "barcode": self.barcode_edit.text().strip() or None,
                "purchase_price": self.purchase_spin.value(),
                "selling_price": self.selling_spin.value(),
                "min_stock": self.min_stock_spin.value(),
                "serial_info": self.serial_edit.text().strip() or None,
                "description": self.desc_edit.toPlainText().strip() or None,
            }

        def _save(self):
            try:
                if self.product:
                    self.db.update_product(self.product["id"], self._collect())
                else:
                    self.db.add_product(self._collect(),
                                        initial_stock=self.initial_spin.value())
                self.accept()
            except ValueError as e:
                QMessageBox.warning(self, "خطا", str(e))

    class StockDialog(QDialog):
        OPS = {
            "increase": ("افزایش موجودی", "مقدار افزایش:"),
            "decrease": ("کاهش موجودی", "مقدار کاهش:"),
            "correction": ("اصلاح موجودی", "موجودی جدید:"),
        }

        def __init__(self, db, product, op, parent=None):
            super().__init__(parent)
            self.db = db
            self.product = product
            self.op = op
            self.setWindowTitle(self.OPS[op][0])
            self.setLayoutDirection(Qt.RightToLeft)
            self.setMinimumWidth(420)
            self._build()

        def _build(self):
            layout = QVBoxLayout(self)
            form = QFormLayout()
            form.addRow("محصول:", QLabel(f"{self.product['name']} ({self.product['sku']})"))
            form.addRow("موجودی فعلی:", QLabel(str(self.product["quantity"])))
            self.amount_spin = QSpinBox()
            self.amount_spin.setRange(0, 10_000_000)
            if self.op == "correction":
                self.amount_spin.setValue(self.product["quantity"])
            form.addRow(self.OPS[self.op][1], self.amount_spin)
            self.reason_edit = QLineEdit()
            self.reason_edit.setPlaceholderText("مثلاً خرید، فروش، مفقودی...")
            form.addRow("دلیل *:", self.reason_edit)
            self.notes_edit = QPlainTextEdit()
            self.notes_edit.setMaximumHeight(70)
            form.addRow("یادداشت:", self.notes_edit)
            layout.addLayout(form)
            buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
            buttons.button(QDialogButtonBox.Ok).setText("ثبت")
            buttons.button(QDialogButtonBox.Cancel).setText("لغو")
            buttons.accepted.connect(self._save)
            buttons.rejected.connect(self.reject)
            layout.addWidget(buttons)

        def _save(self):
            reason = self.reason_edit.text().strip()
            if not reason:
                QMessageBox.warning(self, "خطا", "ذکر دلیل الزامی است")
                return
            notes = self.notes_edit.toPlainText().strip() or None
            try:
                v = self.amount_spin.value()
                if self.op == "increase":
                    self.db.increase_stock(self.product["id"], v, reason, notes)
                elif self.op == "decrease":
                    self.db.decrease_stock(self.product["id"], v, reason, notes)
                elif self.op == "correction":
                    self.db.correct_stock(self.product["id"], v, reason, notes)
                self.accept()
            except ValueError as e:
                QMessageBox.warning(self, "خطا", str(e))

    class BasePage(QWidget):
        def __init__(self, db, main, title):
            super().__init__()
            self.db = db
            self.main = main
            self.vbox = QVBoxLayout(self)
            self.vbox.setContentsMargins(24, 20, 24, 20)
            self.vbox.setSpacing(14)
            t = QLabel(title)
            t.setObjectName("PageTitle")
            self.vbox.addWidget(t)

        def refresh(self):
            pass

    class DashboardPage(BasePage):
        def __init__(self, db, main):
            super().__init__(db, main, "داشبورد")
            grid = QGridLayout()
            grid.setSpacing(14)
            self.cards = {}
            specs = [("active", "محصولات فعال"), ("units", "کل موجودی (واحد)"),
                     ("low", "کالاهای کم موجود"), ("out", "کالاهای تمام‌شده")]
            for i, (key, label) in enumerate(specs):
                card = QFrame()
                card.setObjectName("StatCard")
                cl = QVBoxLayout(card)
                val = QLabel("0")
                val.setObjectName("StatValue")
                lab = QLabel(label)
                lab.setObjectName("StatLabel")
                cl.addWidget(val)
                cl.addWidget(lab)
                grid.addWidget(card, 0, i)
                self.cards[key] = val
            self.vbox.addLayout(grid)
            self.vbox.addWidget(QLabel("آخرین گردش‌های انبار:"))
            self.table = _make_table(["تاریخ", "کد", "محصول", "عملیات", "تغییر", "موجودی جدید"])
            self.vbox.addWidget(self.table)

        def refresh(self):
            s = self.db.dashboard_stats()
            self.cards["active"].setText(str(s["active"]))
            self.cards["units"].setText(str(s["units"]))
            self.cards["low"].setText(str(s["low"]))
            self.cards["out"].setText(str(s["out"]))
            op_map = {"increase": "افزایش", "decrease": "کاهش",
                      "correction": "اصلاح", "initial": "موجودی اولیه"}
            recent = s["recent"]
            self.table.setRowCount(len(recent))
            for r, m in enumerate(recent):
                vals = [m["created_at"], m["product_sku"], m["product_name"],
                        op_map.get(m["operation"], m["operation"]),
                        ("+" if m["delta"] > 0 else "") + str(m["delta"]),
                        str(m["new_qty"])]
                for c, v in enumerate(vals):
                    item = QTableWidgetItem(v)
                    item.setTextAlignment(Qt.AlignCenter if c != 2 else Qt.AlignRight | Qt.AlignVCenter)
                    self.table.setItem(r, c, item)

    class ProductsPage(BasePage):
        def __init__(self, db, main):
            super().__init__(db, main, "مدیریت محصولات")
            bar = QHBoxLayout()
            self.search = QLineEdit()
            self.search.setPlaceholderText("جستجو...")
            self.search.textChanged.connect(self.refresh)
            self.status = QComboBox()
            self.status.addItem("همه", "all")
            self.status.addItem("فعال", "active")
            self.status.addItem("بایگانی", "archived")
            self.status.currentIndexChanged.connect(self.refresh)
            self.low_only = QComboBox()
            self.low_only.addItem("همه محصولات", False)
            self.low_only.addItem("فقط کم‌موجود", True)
            self.low_only.currentIndexChanged.connect(self.refresh)
            add_btn = QPushButton("افزودن محصول")
            add_btn.setObjectName("Primary")
            add_btn.clicked.connect(self._add)
            bar.addWidget(self.search, 1)
            bar.addWidget(self.status)
            bar.addWidget(self.low_only)
            bar.addWidget(add_btn)
            self.vbox.addLayout(bar)
            self.table = _make_table(["کد", "نام", "دسته", "برند", "موجودی",
                                      "قیمت خرید", "قیمت فروش", "وضعیت"])
            self.vbox.addWidget(self.table)
            actions = QHBoxLayout()
            self.edit_btn = QPushButton("ویرایش")
            self.edit_btn.clicked.connect(self._edit)
            self.archive_btn = QPushButton("بایگانی / بازگردانی")
            self.archive_btn.clicked.connect(self._archive_toggle)
            actions.addWidget(self.edit_btn)
            actions.addWidget(self.archive_btn)
            actions.addStretch()
            self.vbox.addLayout(actions)
            self._products = []

        def refresh(self):
            self._products = self.db.list_products(
                search=self.search.text().strip(),
                status=self.status.currentData(),
                low_only=self.low_only.currentData())
            self.table.setRowCount(len(self._products))
            for r, p in enumerate(self._products):
                status = "بایگانی" if p["is_archived"] else "فعال"
                if not p["is_archived"] and p["quantity"] <= p["min_stock"]:
                    status = "کم‌موجود" if p["quantity"] > 0 else "ناموجود"
                vals = [p["sku"], p["name"], p.get("category_name") or "—",
                        p.get("brand_name") or "—", str(p["quantity"]),
                        f"{p['purchase_price']:,}", f"{p['selling_price']:,}", status]
                for c, v in enumerate(vals):
                    item = QTableWidgetItem(v)
                    item.setTextAlignment(Qt.AlignCenter if c in (4, 5, 6)
                                          else Qt.AlignRight | Qt.AlignVCenter)
                    self.table.setItem(r, c, item)

        def _selected(self):
            r = self.table.currentRow()
            if r < 0 or r >= len(self._products):
                return None
            return self._products[r]

        def _add(self):
            d = ProductDialog(self.db, None, self)
            if d.exec():
                self.main.refresh_all()

        def _edit(self):
            p = self._selected()
            if not p:
                QMessageBox.information(self, "توجه", "یک محصول انتخاب کنید")
                return
            d = ProductDialog(self.db, p, self)
            if d.exec():
                self.main.refresh_all()

        def _archive_toggle(self):
            p = self._selected()
            if not p:
                return
            try:
                self.db.archive_product(p["id"], not p["is_archived"])
                self.main.refresh_all()
            except Exception as e:
                QMessageBox.warning(self, "خطا", str(e))

    class InventoryPage(BasePage):
        def __init__(self, db, main):
            super().__init__(db, main, "مدیریت انبار")
            info = QLabel("برای عملیات، یک محصول را از فهرست زیر انتخاب کنید.")
            info.setObjectName("Muted")
            self.vbox.addWidget(info)
            self.search = QLineEdit()
            self.search.setPlaceholderText("جستجو...")
            self.search.textChanged.connect(self.refresh)
            self.vbox.addWidget(self.search)
            self.table = _make_table(["کد", "نام", "موجودی", "حد اقل", "دسته"])
            self.vbox.addWidget(self.table)
            actions = QHBoxLayout()
            for label, op in [("افزایش موجودی", "increase"),
                              ("کاهش موجودی", "decrease"),
                              ("اصلاح موجودی", "correction")]:
                b = QPushButton(label)
                b.clicked.connect(lambda _=False, o=op: self._adjust(o))
                actions.addWidget(b)
            actions.addStretch()
            self.vbox.addLayout(actions)
            self._products = []

        def refresh(self):
            self._products = self.db.list_products(
                search=self.search.text().strip(), status="active")
            self.table.setRowCount(len(self._products))
            for r, p in enumerate(self._products):
                vals = [p["sku"], p["name"], str(p["quantity"]),
                        str(p["min_stock"]), p.get("category_name") or "—"]
                for c, v in enumerate(vals):
                    item = QTableWidgetItem(v)
                    item.setTextAlignment(Qt.AlignCenter if c in (2, 3)
                                          else Qt.AlignRight | Qt.AlignVCenter)
                    self.table.setItem(r, c, item)

        def _adjust(self, op):
            r = self.table.currentRow()
            if r < 0 or r >= len(self._products):
                QMessageBox.information(self, "توجه", "یک محصول انتخاب کنید")
                return
            d = StockDialog(self.db, self._products[r], op, self)
            if d.exec():
                self.main.refresh_all()

    class HistoryPage(BasePage):
        def __init__(self, db, main):
            super().__init__(db, main, "تاریخچه گردش انبار")
            self.search = QLineEdit()
            self.search.setPlaceholderText("جستجو در کد یا نام...")
            self.search.textChanged.connect(self.refresh)
            self.vbox.addWidget(self.search)
            self.table = _make_table(["تاریخ", "کد", "محصول", "عملیات",
                                      "قبلی", "تغییر", "جدید", "دلیل", "یادداشت"])
            self.vbox.addWidget(self.table)

        def refresh(self):
            q = self.search.text().strip()
            moves = self.db.list_movements()
            if q:
                moves = [m for m in moves
                         if q in m["product_name"] or q in m["product_sku"]]
            self.table.setRowCount(len(moves))
            op_map = {"increase": "افزایش", "decrease": "کاهش",
                      "correction": "اصلاح", "initial": "موجودی اولیه"}
            for r, m in enumerate(moves):
                vals = [m["created_at"], m["product_sku"], m["product_name"],
                        op_map.get(m["operation"], m["operation"]),
                        str(m["prev_qty"]),
                        ("+" if m["delta"] > 0 else "") + str(m["delta"]),
                        str(m["new_qty"]), m.get("reason") or "—", m.get("notes") or "—"]
                for c, v in enumerate(vals):
                    item = QTableWidgetItem(v)
                    item.setTextAlignment(Qt.AlignCenter if c in (0, 4, 5, 6)
                                          else Qt.AlignRight | Qt.AlignVCenter)
                    self.table.setItem(r, c, item)

    class TaxonomyPage(BasePage):
        def __init__(self, db, main):
            super().__init__(db, main, "دسته‌بندی و برند")
            tabs = QTabWidget()
            self.cat_tab = self._make_tab("categories")
            self.brand_tab = self._make_tab("brands")
            tabs.addTab(self.cat_tab["widget"], "دسته‌بندی‌ها")
            tabs.addTab(self.brand_tab["widget"], "برندها")
            self.vbox.addWidget(tabs)

        def _make_tab(self, kind):
            w = QWidget()
            v = QVBoxLayout(w)
            search = QLineEdit()
            search.setPlaceholderText("جستجو...")
            table = _make_table(["نام"])
            add = QPushButton("افزودن")
            edit = QPushButton("ویرایش")
            add.clicked.connect(lambda: self._add(kind))
            edit.clicked.connect(lambda: self._edit(kind, table))
            search.textChanged.connect(lambda: self._fill(kind, table, search.text()))
            row = QHBoxLayout()
            row.addWidget(search, 1)
            row.addWidget(add)
            row.addWidget(edit)
            v.addLayout(row)
            v.addWidget(table)
            return {"widget": w, "table": table, "search": search}

        def refresh(self):
            self._fill("categories", self.cat_tab["table"], self.cat_tab["search"].text())
            self._fill("brands", self.brand_tab["table"], self.brand_tab["search"].text())

        def _list(self, kind):
            return (self.db.list_categories() if kind == "categories"
                    else self.db.list_brands())

        def _fill(self, kind, table, q):
            items = [x for x in self._list(kind) if q in x["name"]]
            table.setProperty("_items", items)
            table.setRowCount(len(items))
            for r, x in enumerate(items):
                item = QTableWidgetItem(x["name"])
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                table.setItem(r, 0, item)

        def _add(self, kind):
            name, ok = QInputDialog.getText(self, "افزودن", "نام جدید:")
            if not ok or not name.strip():
                return
            try:
                if kind == "categories":
                    self.db.add_category(name)
                else:
                    self.db.add_brand(name)
                self.refresh()
            except ValueError as e:
                QMessageBox.warning(self, "خطا", str(e))

        def _edit(self, kind, table):
            r = table.currentRow()
            items = table.property("_items") or []
            if r < 0 or r >= len(items):
                return
            old = items[r]
            name, ok = QInputDialog.getText(self, "ویرایش", "نام جدید:",
                                            text=old["name"])
            if not ok or not name.strip():
                return
            try:
                if kind == "categories":
                    self.db.update_category(old["id"], name)
                else:
                    self.db.update_brand(old["id"], name)
                self.refresh()
            except ValueError as e:
                QMessageBox.warning(self, "خطا", str(e))

    class ImportPage(BasePage):
        def __init__(self, db, main):
            super().__init__(db, main, "ورود محصولات از Excel")
            info = QLabel("ابتدا قالب را دریافت کنید، سپس فایل تکمیل‌شده را بارگذاری کنید.")
            info.setObjectName("Muted")
            info.setWordWrap(True)
            self.vbox.addWidget(info)
            bar = QHBoxLayout()
            t_btn = QPushButton("دریافت قالب Excel")
            t_btn.clicked.connect(self._download_template)
            u_btn = QPushButton("انتخاب فایل Excel")
            u_btn.setObjectName("Primary")
            u_btn.clicked.connect(self._load_file)
            bar.addWidget(t_btn)
            bar.addWidget(u_btn)
            bar.addStretch()
            self.vbox.addLayout(bar)
            self.status = QLabel("")
            self.vbox.addWidget(self.status)
            self.table = _make_table(["سطر", "کد", "نام", "دسته", "برند",
                                      "موجودی", "قیمت خرید", "قیمت فروش",
                                      "حد اقل", "وضعیت"])
            self.vbox.addWidget(self.table)
            self.save_btn = QPushButton("اعمال و ذخیره")
            self.save_btn.setObjectName("Primary")
            self.save_btn.setEnabled(False)
            self.save_btn.clicked.connect(self._save)
            self.vbox.addWidget(self.save_btn)
            self._rows = []

        def _download_template(self):
            ensure_dirs()
            path, _ = QFileDialog.getSaveFileName(
                self, "ذخیره قالب", str(EXPORT_DIR / "toranj_template.xlsx"),
                "Excel (*.xlsx)")
            if not path:
                return
            write_template(path)
            QMessageBox.information(self, "آماده شد", f"قالب ذخیره شد:\n{path}")

        def _load_file(self):
            path, _ = QFileDialog.getOpenFileName(
                self, "انتخاب فایل Excel", str(Path.home()), "Excel (*.xlsx)")
            if not path:
                return
            try:
                rows, errors = parse_import_file(path)
            except Exception as e:
                QMessageBox.warning(self, "خطا", str(e))
                return
            self._rows = []
            existing = {r["sku"] for r in self.db.list_products()}
            seen = set()
            valid = []
            for r in rows:
                if r["sku"] in seen:
                    errors.append(f"سطر {r['row']}: کد {r['sku']} تکراری در فایل")
                    continue
                seen.add(r["sku"])
                if r["sku"] in existing:
                    errors.append(f"سطر {r['row']}: کد {r['sku']} قبلاً موجود است")
                    continue
                valid.append(r)
            self._rows = valid
            self.table.setRowCount(len(valid) + len(errors))
            for i, r in enumerate(valid):
                vals = [str(r["row"]), r["sku"], r["name"], r["category"] or "—",
                        r["brand"] or "—", str(r["initial_stock"]),
                        f"{r['purchase_price']:,}", f"{r['selling_price']:,}",
                        str(r["min_stock"]), "آماده ورود"]
                for c, v in enumerate(vals):
                    item = QTableWidgetItem(v)
                    item.setTextAlignment(Qt.AlignCenter if c in (0, 5, 6, 7, 8, 9)
                                          else Qt.AlignRight | Qt.AlignVCenter)
                    self.table.setItem(i, c, item)
            for j, e in enumerate(errors):
                item = QTableWidgetItem(e)
                item.setForeground(Qt.red)
                self.table.setItem(len(valid) + j, 0, item)
                self.table.setSpan(len(valid) + j, 0, 1, 10)
            self.status.setText(
                f"{len(valid)} ردیف آماده • {len(errors)} خطا/ردیف رد شده")
            self.save_btn.setEnabled(len(valid) > 0)

        def _save(self):
            if not self._rows:
                return
            if QMessageBox.question(self, "تایید",
                                    f"{len(self._rows)} محصول جدید ثبت شود؟") != QMessageBox.Yes:
                return
            added = 0
            failed = []
            for r in self._rows:
                try:
                    cat_id = None
                    if r["category"]:
                        try:
                            cat_id = self.db.add_category(r["category"])
                        except ValueError:
                            cat_id = next((c["id"] for c in self.db.list_categories()
                                           if c["name"] == r["category"]), None)
                    brand_id = None
                    if r["brand"]:
                        try:
                            brand_id = self.db.add_brand(r["brand"])
                        except ValueError:
                            brand_id = next((b["id"] for b in self.db.list_brands()
                                             if b["name"] == r["brand"]), None)
                    self.db.add_product({
                        "sku": r["sku"], "name": r["name"],
                        "category_id": cat_id, "brand_id": brand_id,
                        "model": r["model"], "description": r["description"],
                        "barcode": r["barcode"],
                        "purchase_price": r["purchase_price"],
                        "selling_price": r["selling_price"],
                        "min_stock": r["min_stock"],
                        "serial_info": r["serial_info"],
                    }, initial_stock=r["initial_stock"])
                    added += 1
                except Exception as e:
                    failed.append(f"{r['sku']}: {e}")
            QMessageBox.information(self, "پایان",
                                    f"{added} محصول اضافه شد." +
                                    (f"\n{len(failed)} خطا." if failed else ""))
            self._rows = []
            self.table.setRowCount(0)
            self.status.setText("")
            self.save_btn.setEnabled(False)
            self.main.refresh_all()

    class ExportPage(BasePage):
        def __init__(self, db, main):
            super().__init__(db, main, "خروجی Excel")
            self.vbox.addWidget(QLabel("نوع خروجی را انتخاب کنید:"))
            for label, kind in [("خروجی کامل محصولات", "all"),
                                ("خروجی موجودی جاری", "inventory"),
                                ("خروجی کالاهای کم‌موجود", "low"),
                                ("خروجی تاریخچه گردش انبار", "movements")]:
                b = QPushButton(label)
                b.clicked.connect(lambda _=False, k=kind: self._export(k))
                self.vbox.addWidget(b)
            self.vbox.addStretch()

        def _export(self, kind):
            ensure_dirs()
            path, _ = QFileDialog.getSaveFileName(
                self, "ذخیره فایل", str(EXPORT_DIR / f"toranj_{kind}.xlsx"),
                "Excel (*.xlsx)")
            if not path:
                return
            try:
                if kind in ("all", "inventory"):
                    products = self.db.list_products(status="active")
                    export_products(path, products, "محصولات")
                elif kind == "low":
                    products = self.db.list_products(low_only=True)
                    export_products(path, products, "کم‌موجود")
                elif kind == "movements":
                    moves = self.db.list_movements()
                    export_movements(path, moves)
                QMessageBox.information(self, "پایان", f"ذخیره شد:\n{path}")
            except Exception as e:
                QMessageBox.warning(self, "خطا", str(e))

    class BackupPage(BasePage):
        def __init__(self, db, main):
            super().__init__(db, main, "پشتیبان‌گیری و بازیابی")
            info = QLabel(
                "قبل از هر بازیابی، یک پشتیبان خودکار از دیتابیس فعلی گرفته می‌شود.")
            info.setObjectName("Muted")
            info.setWordWrap(True)
            self.vbox.addWidget(info)
            b1 = QPushButton("پشتیبان‌گیری دستی")
            b1.setObjectName("Primary")
            b1.clicked.connect(self._backup_now)
            self.vbox.addWidget(b1)
            self.vbox.addWidget(QLabel("پشتیبان‌های موجود:"))
            self.table = _make_table(["نام فایل", "تاریخ", "حجم (KB)"])
            self.vbox.addWidget(self.table)
            row = QHBoxLayout()
            refresh_btn = QPushButton("به‌روزرسانی فهرست")
            refresh_btn.clicked.connect(self.refresh)
            restore_btn = QPushButton("بازیابی از فایل انتخابی")
            restore_btn.setObjectName("Danger")
            restore_btn.clicked.connect(self._restore)
            import_btn = QPushButton("بازیابی از فایل خارجی...")
            import_btn.clicked.connect(self._restore_external)
            row.addWidget(refresh_btn)
            row.addWidget(restore_btn)
            row.addWidget(import_btn)
            row.addStretch()
            self.vbox.addLayout(row)
            self._items = []

        def refresh(self):
            self._items = list_backups()
            self.table.setRowCount(len(self._items))
            for r, it in enumerate(self._items):
                for c, v in enumerate([it["name"], it["mtime"],
                                        f"{it['size']/1024:.1f}"]):
                    item = QTableWidgetItem(v)
                    item.setTextAlignment(Qt.AlignCenter)
                    self.table.setItem(r, c, item)

        def _backup_now(self):
            try:
                p = create_backup()
                rotate_backups(keep=20)
                self.refresh()
                QMessageBox.information(self, "موفق", f"پشتیبان ساخته شد:\n{p}")
            except Exception as e:
                QMessageBox.warning(self, "خطا", str(e))

        def _restore(self):
            r = self.table.currentRow()
            if r < 0 or r >= len(self._items):
                QMessageBox.information(self, "توجه", "یک پشتیبان انتخاب کنید")
                return
            self._do_restore(self._items[r]["path"])

        def _restore_external(self):
            p, _ = QFileDialog.getOpenFileName(
                self, "انتخاب فایل", str(Path.home()), "SQLite (*.db)")
            if p:
                self._do_restore(p)

        def _do_restore(self, path):
            if QMessageBox.question(
                    self, "تایید",
                    "دیتابیس فعلی ابتدا پشتیبان‌گیری و سپس جایگزین می‌شود. ادامه؟"
            ) != QMessageBox.Yes:
                return
            try:
                self.db.close()
                restore_backup(path)
                Database.__init__(self.db)
                self.refresh()
                self.main.refresh_all()
                QMessageBox.information(
                    self, "موفق",
                    "بازیابی انجام شد. لطفاً برنامه را ببندید و دوباره باز کنید.")
            except Exception as e:
                QMessageBox.warning(self, "خطا", str(e))

    class AboutPage(BasePage):
        def __init__(self, db, main):
            super().__init__(db, main, "درباره ما")
            v = QVBoxLayout()
            v.addStretch()
            name = QLabel("ساخت سامیار سیروسیان")
            name.setObjectName("AboutName")
            name.setAlignment(Qt.AlignCenter)
            v.addWidget(name)
            sub = QLabel("ترنج کامپیوتر — سیستم مدیریت انبار و کالا")
            sub.setObjectName("Muted")
            sub.setAlignment(Qt.AlignCenter)
            v.addWidget(sub)
            v.addStretch()
            self.vbox.addLayout(v)

    class MainWindow(QMainWindow):
        def __init__(self, db):
            super().__init__()
            self.db = db
            self.setWindowTitle("ترنج کامپیوتر")
            self.resize(1280, 800)
            self.setLayoutDirection(Qt.RightToLeft)
            self._build()
            self.refresh_all()

        def _build(self):
            central = QWidget()
            self.setCentralWidget(central)
            h = QHBoxLayout(central)
            h.setContentsMargins(0, 0, 0, 0)
            h.setSpacing(0)
            nav = QFrame()
            nav.setObjectName("SideNav")
            nav.setFixedWidth(230)
            nav_v = QVBoxLayout(nav)
            nav_v.setContentsMargins(0, 0, 0, 0)
            nav_v.setSpacing(0)
            t = QLabel("ترنج کامپیوتر")
            t.setObjectName("AppTitle")
            s = QLabel("سیستم مدیریت انبار و کالا")
            s.setObjectName("AppSubtitle")
            nav_v.addWidget(t)
            nav_v.addWidget(s)
            self.stack = QStackedWidget()
            self.dashboard = DashboardPage(self.db, self)
            self.products = ProductsPage(self.db, self)
            self.inventory = InventoryPage(self.db, self)
            self.history = HistoryPage(self.db, self)
            self.taxonomy = TaxonomyPage(self.db, self)
            self.import_page = ImportPage(self.db, self)
            self.export_page = ExportPage(self.db, self)
            self.backup_page = BackupPage(self.db, self)
            self.about = AboutPage(self.db, self)
            pages = [("داشبورد", self.dashboard), ("محصولات", self.products),
                     ("انبار", self.inventory), ("تاریخچه انبار", self.history),
                     ("دسته و برند", self.taxonomy), ("ورود از Excel", self.import_page),
                     ("خروجی Excel", self.export_page), ("پشتیبان‌گیری", self.backup_page),
                     ("درباره ما", self.about)]
            self.group = QButtonGroup(self)
            self.group.setExclusive(True)
            for i, (label, page) in enumerate(pages):
                b = QPushButton(label)
                b.setCheckable(True)
                if i == 0:
                    b.setChecked(True)
                b.clicked.connect(lambda _=False, idx=i: self._switch(idx))
                self.group.addButton(b, i)
                nav_v.addWidget(b)
                self.stack.addWidget(page)
            nav_v.addStretch()
            h.addWidget(nav)
            h.addWidget(self.stack, 1)
            self.statusBar().showMessage("آماده")

        def _switch(self, idx):
            self.stack.setCurrentIndex(idx)
            w = self.stack.widget(idx)
            if hasattr(w, "refresh"):
                w.refresh()

        def refresh_all(self):
            for i in range(self.stack.count()):
                w = self.stack.widget(i)
                if hasattr(w, "refresh"):
                    try:
                        w.refresh()
                    except Exception:
                        pass


# ==================== ورودی ====================
def run_self_check() -> int:
    try:
        with TemporaryDirectory() as tmp:
            db = Database(Path(tmp) / "check.db")
            pid = db.add_product(
                {"sku": "SELFCHECK-1", "name": "آزمون", "purchase_price": 100,
                 "selling_price": 200, "min_stock": 1}, initial_stock=5)
            assert db.get_product(pid)["quantity"] == 5
            db.increase_stock(pid, 2, "تست")
            assert db.get_product(pid)["quantity"] == 7
            db.decrease_stock(pid, 1, "تست")
            assert db.get_product(pid)["quantity"] == 6
            assert len(db.list_movements(pid)) == 3
            db.close()
        print("SELF-CHECK OK")
        return 0
    except Exception as e:
        print(f"SELF-CHECK FAILED: {e}", file=sys.stderr)
        return 1


def main() -> int:
    if "--self-check" in sys.argv:
        return run_self_check()
    if not HAS_QT:
        print("PySide6 not available", file=sys.stderr)
        return 1
    ensure_dirs()
    app = QApplication(sys.argv)
    app.setApplicationName("Toranj Computer")
    app.setApplicationDisplayName("ترنج کامپیوتر")
    app.setLayoutDirection(Qt.RightToLeft)
    app.setStyleSheet(APP_QSS)
    db = Database()
    win = MainWindow(db)
    win.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
