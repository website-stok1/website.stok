from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
import os
import re
import sqlite3
from zoneinfo import ZoneInfo


JAKARTA = ZoneInfo("Asia/Jakarta")
DB_PATH = Path(os.environ.get("STOK_DB_PATH", Path(__file__).parent / "data/stok.sqlite3"))
FEE_SCALE = 10_000
FEE_COLUMN = f"INTEGER NOT NULL DEFAULT 0 CHECK (fee_bps BETWEEN 0 AND {FEE_SCALE})"
UNIT_FEE_COLUMN = (
    "INTEGER NOT NULL DEFAULT 0 "
    "CHECK (typeof(fee_per_satuan) = 'integer' AND fee_per_satuan >= 0)"
)
SKU_FIELDS = {"category": "Kategori", "kind": "Jenis", "variant": "Varian"}
DEFAULT_SKU_REFERENCES = (
    ("category", "JOK", "Jok mobil"), ("category", "DCL", "Decal"),
    ("kind", "CIVIC", "Civic"), ("kind", "JDM", "JDM"),
    ("variant", "HTM", "Hitam"), ("variant", "MRH", "Merah"), ("variant", "BRU", "Biru"),
)

SCHEMA = f"""
CREATE TABLE IF NOT EXISTS suppliers (
    id INTEGER PRIMARY KEY,
    name TEXT NOT NULL COLLATE NOCASE UNIQUE,
    contact TEXT NOT NULL DEFAULT '',
    phone TEXT NOT NULL DEFAULT '',
    email TEXT NOT NULL DEFAULT '',
    address TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS products (
    id INTEGER PRIMARY KEY,
    sku TEXT NOT NULL COLLATE NOCASE UNIQUE,
    name TEXT NOT NULL,
    category TEXT NOT NULL,
    unit TEXT NOT NULL,
    minimum INTEGER NOT NULL CHECK (minimum >= 0),
    cost INTEGER NOT NULL CHECK (cost >= 0),
    description TEXT NOT NULL DEFAULT '',
    supplier_id INTEGER REFERENCES suppliers(id),
    fee_bps {FEE_COLUMN},
    photo BLOB
);
CREATE TABLE IF NOT EXISTS movements (
    id INTEGER PRIMARY KEY,
    product_id INTEGER NOT NULL REFERENCES products(id),
    movement_date TEXT NOT NULL,
    kind TEXT NOT NULL CHECK (kind IN ('in', 'out')),
    quantity INTEGER NOT NULL CHECK (quantity > 0),
    supplier_id INTEGER REFERENCES suppliers(id),
    note TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS movement_prices (
    movement_id INTEGER PRIMARY KEY REFERENCES movements(id),
    unit_cost INTEGER NOT NULL CHECK (unit_cost >= 0),
    fee_bps {FEE_COLUMN},
    sale_price INTEGER CHECK (sale_price >= 0),
    fee_per_satuan {UNIT_FEE_COLUMN}
);
CREATE TABLE IF NOT EXISTS sku_references (
    field TEXT NOT NULL CHECK (field IN ('category', 'kind', 'variant')),
    code TEXT NOT NULL,
    label TEXT NOT NULL,
    PRIMARY KEY (field, code)
);
CREATE TABLE IF NOT EXISTS product_sku (
    product_id INTEGER PRIMARY KEY REFERENCES products(id),
    category TEXT NOT NULL,
    kind TEXT NOT NULL,
    variant TEXT NOT NULL,
    sequence INTEGER NOT NULL CHECK (sequence > 0),
    UNIQUE (category, kind, sequence)
);
CREATE INDEX IF NOT EXISTS movements_by_product ON movements(product_id, movement_date, id);
CREATE INDEX IF NOT EXISTS movements_by_date ON movements(movement_date);
"""

PRODUCTS = """
SELECT p.id, p.sku, p.name, p.category, p.unit, p.minimum, p.cost, p.description,
       p.supplier_id, p.fee_bps, p.photo IS NOT NULL AS has_photo,
       k.category AS sku_category, k.kind AS sku_kind, k.variant AS sku_variant, k.sequence AS sku_sequence,
       s.name AS supplier_name, COALESCE(m.stock, 0) AS stock
FROM products p
LEFT JOIN suppliers s ON s.id = p.supplier_id
LEFT JOIN product_sku k ON k.product_id = p.id
LEFT JOIN (
    SELECT product_id, SUM(CASE kind WHEN 'in' THEN quantity ELSE -quantity END) AS stock
    FROM movements
    GROUP BY product_id
) m ON m.product_id = p.id
ORDER BY p.name COLLATE NOCASE, p.sku
"""

MOVEMENTS = """
SELECT m.*, p.sku, p.name AS product_name, p.unit, p.category, s.name AS supplier_name,
       s.id AS report_supplier_id, prices.sale_price, prices.movement_id IS NOT NULL AS has_price_snapshot,
       COALESCE(prices.unit_cost, p.cost) AS report_cost, COALESCE(prices.fee_bps, p.fee_bps) AS report_fee_bps,
       COALESCE(prices.fee_per_satuan, 0) AS fee_per_satuan
FROM movements m
JOIN products p ON p.id = m.product_id
LEFT JOIN movement_prices prices ON prices.movement_id = m.id
LEFT JOIN suppliers s ON s.id = CASE
    WHEN m.kind = 'out' AND prices.movement_id IS NULL AND m.supplier_id IS NULL THEN p.supplier_id
    ELSE m.supplier_id END
"""


class StockError(ValueError):
    pass


@contextmanager
def connect(*, write=False):
    connection = sqlite3.connect(DB_PATH, timeout=10)
    connection.row_factory = sqlite3.Row
    try:
        connection.execute("PRAGMA foreign_keys = ON")
        if write:
            connection.execute("BEGIN IMMEDIATE")
        yield connection
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def initialize():
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    with connect() as connection:
        connection.executescript(SCHEMA)
        columns = {row["name"] for row in connection.execute("PRAGMA table_info(products)")}
        seeded = connection.execute("SELECT 1 FROM sku_references LIMIT 1").fetchone()
        price_columns = {row["name"] for row in connection.execute("PRAGMA table_info(movement_prices)")}
    if seeded and {"fee_bps", "photo"}.issubset(columns) and "fee_per_satuan" in price_columns:
        return
    with connect(write=True) as connection:
        columns = {row["name"] for row in connection.execute("PRAGMA table_info(products)")}
        if "fee_bps" not in columns:
            connection.execute(f"ALTER TABLE products ADD COLUMN fee_bps {FEE_COLUMN}")
        if "photo" not in columns:
            connection.execute("ALTER TABLE products ADD COLUMN photo BLOB")
        price_columns = {row["name"] for row in connection.execute("PRAGMA table_info(movement_prices)")}
        if "fee_per_satuan" not in price_columns:
            connection.execute(f"ALTER TABLE movement_prices ADD COLUMN fee_per_satuan {UNIT_FEE_COLUMN}")
        if not seeded:
            connection.executemany("INSERT OR IGNORE INTO sku_references VALUES (?, ?, ?)", DEFAULT_SKU_REFERENCES)


def today():
    return datetime.now(JAKARTA).date()


def all_products():
    with connect() as connection:
        return [dict(row) for row in connection.execute(PRODUCTS)]


def sku_references():
    groups = {field: {} for field in SKU_FIELDS}
    with connect() as connection:
        for row in connection.execute("SELECT field, code, label FROM sku_references ORDER BY rowid"):
            groups[row["field"]][row["code"]] = row["label"]
    return groups


def save_sku_reference(field, code, label, *, editing=False):
    code, label = code.strip().upper(), label.strip()
    if field not in SKU_FIELDS or not re.fullmatch(r"[A-Z0-9]{1,10}", code):
        raise StockError("Kode harus berisi 1–10 huruf atau angka tanpa spasi.")
    if not label or len(label) > 40:
        raise StockError("Isi nama referensi, maksimal 40 karakter.")
    try:
        with connect(write=True) as connection:
            if not editing:
                connection.execute("INSERT INTO sku_references VALUES (?, ?, ?)", (field, code, label))
                return
            changed = connection.execute(
                "UPDATE sku_references SET label=? WHERE field=? AND code=?", (label, field, code)
            )
            if not changed.rowcount:
                raise StockError("Kode referensi tidak ditemukan.")
            connection.execute(
                f"""
                UPDATE products SET (name, category) = (
                    SELECT c.label || ' ' || j.label || ' ' || v.label, c.label
                    FROM product_sku k
                    JOIN sku_references c ON c.field='category' AND c.code=k.category
                    JOIN sku_references j ON j.field='kind' AND j.code=k.kind
                    JOIN sku_references v ON v.field='variant' AND v.code=k.variant
                    WHERE k.product_id=products.id
                )
                WHERE id IN (SELECT product_id FROM product_sku WHERE {field} = ?)
                """, (code,),
            )
    except sqlite3.IntegrityError as error:
        raise StockError("Kode ini sudah dipakai pada kelompok yang sama.") from error


def _next_sku(connection, codes):
    labels = []
    for field, code in zip(SKU_FIELDS, codes, strict=True):
        reference = connection.execute(
            "SELECT label FROM sku_references WHERE field=? AND code=?", (field, code)
        ).fetchone()
        if not reference:
            raise StockError(f"Pilih {SKU_FIELDS[field].lower()} dari kode referensi.")
        labels.append(reference["label"])

    prefix = f"{codes[0]}-{codes[1]}-"
    last = 0
    for row in connection.execute("SELECT sku FROM products WHERE sku LIKE ?", (prefix + "%",)):
        suffix = row["sku"][len(prefix):]
        match = re.fullmatch(r"[A-Z0-9]+-([0-9]{3,})", suffix)
        if match:
            last = max(last, int(match[1]))
    sequence = last + 1
    if sequence >= 2**63:
        raise StockError("Nomor urut untuk kategori dan jenis ini sudah mencapai batas.")
    return {
        "sku": f"{prefix}{codes[2]}-{sequence:03d}", "sequence": sequence,
        "name": " ".join(labels), "category": labels[0],
    }


def preview_sku(codes):
    with connect() as connection:
        return _next_sku(connection, codes)


def product_photo(product_id):
    return product_photos([product_id]).get(product_id)


def product_photos(product_ids):
    if not product_ids:
        return {}
    photos = {}
    with connect() as connection:
        for offset in range(0, len(product_ids), 500):
            batch = product_ids[offset:offset + 500]
            placeholders = ",".join("?" for _ in batch)
            matches = connection.execute(
                f"SELECT id, photo FROM products WHERE photo IS NOT NULL AND id IN ({placeholders})",
                batch,
            )
            photos.update((row["id"], row["photo"]) for row in matches)
    return photos


def all_suppliers():
    with connect() as connection:
        rows = connection.execute(
            """
            SELECT s.*, COUNT(p.id) AS product_count
            FROM suppliers s LEFT JOIN products p ON p.supplier_id = s.id
            GROUP BY s.id
            ORDER BY s.name COLLATE NOCASE
            """
        )
        return [dict(row) for row in rows]


def save_supplier(supplier_id, name, contact, phone, email, address):
    if not name.strip():
        raise StockError("Nama supplier wajib diisi.")
    values = (name.strip(), contact.strip(), phone.strip(), email.strip(), address.strip())
    try:
        with connect(write=True) as connection:
            if supplier_id is None:
                connection.execute(
                    "INSERT INTO suppliers (name, contact, phone, email, address) VALUES (?, ?, ?, ?, ?)",
                    values,
                )
            else:
                connection.execute(
                    "UPDATE suppliers SET name=?, contact=?, phone=?, email=?, address=? WHERE id=?",
                    (*values, supplier_id),
                )
    except sqlite3.IntegrityError as error:
        raise StockError("Nama supplier sudah dipakai.") from error


def save_product(product_id, sku, name, category, unit, supplier_id, minimum, cost, description,
                 *, fee_bps=0, photo=None, remove_photo=False, sku_codes=None):
    if not unit.strip() or (sku_codes is None and not all(value.strip() for value in (sku, name, category))):
        raise StockError("SKU, nama barang, kategori, dan satuan wajib diisi.")
    if not isinstance(fee_bps, int) or not 0 <= fee_bps <= FEE_SCALE:
        raise StockError("Fee harus antara 0% dan 100%.")
    if photo is not None and remove_photo:
        raise StockError("Untuk mengganti foto, unggah foto baru tanpa mencentang Hapus foto tersimpan.")
    identity = (sku.strip().upper(), name.strip(), category.strip())
    values = (unit.strip(), supplier_id, minimum, cost, description.strip(), fee_bps)
    try:
        with connect(write=True) as connection:
            if product_id is None:
                if sku_codes is not None:
                    assignment = _next_sku(connection, sku_codes)
                    identity = (assignment["sku"], assignment["name"], assignment["category"])
                inserted = connection.execute(
                    """INSERT INTO products
                    (sku, name, category, unit, supplier_id, minimum, cost, description, fee_bps, photo)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (*identity, *values, photo),
                )
                if sku_codes is not None:
                    connection.execute("INSERT INTO product_sku VALUES (?, ?, ?, ?, ?)",
                                       (inserted.lastrowid, *sku_codes, assignment["sequence"]))
            else:
                current = connection.execute(
                    """SELECT p.unit, p.sku, p.name, p.category, k.sequence
                    FROM products p LEFT JOIN product_sku k ON k.product_id=p.id WHERE p.id=?""", (product_id,),
                ).fetchone()
                if current is None:
                    raise StockError("Barang yang akan diedit tidak ditemukan.")
                if current["sequence"] is not None:
                    identity = (current["sku"], current["name"], current["category"])
                if current["unit"] != values[0] and connection.execute(
                    "SELECT 1 FROM movements WHERE product_id=? LIMIT 1", (product_id,)
                ).fetchone():
                    raise StockError("Satuan barang yang memiliki transaksi sudah terkunci.")
                connection.execute(
                    """UPDATE products SET sku=?, name=?, category=?, unit=?, supplier_id=?,
                    minimum=?, cost=?, description=?, fee_bps=?,
                    photo=CASE WHEN ? THEN ? ELSE photo END WHERE id=?""",
                    (*identity, *values, remove_photo or photo is not None, photo, product_id),
                )
            return identity[0]
    except sqlite3.IntegrityError as error:
        if "products.sku" in str(error):
            raise StockError("SKU sudah dipakai oleh barang lain.") from error
        raise StockError("Periksa supplier, stok minimum, dan harga modal.") from error


def transactions(*, start=None, end=None, product_id=None, limit=None):
    clauses, params = [], []
    for value, condition in (
        (start, "m.movement_date >= ?"),
        (end, "m.movement_date <= ?"),
        (product_id, "m.product_id = ?"),
    ):
        if value is not None:
            clauses.append(condition)
            params.append(value)
    query = MOVEMENTS
    if clauses:
        query += " WHERE " + " AND ".join(clauses)
    query += " ORDER BY m.movement_date DESC, m.id DESC"
    if limit is not None:
        query += " LIMIT ?"
        params.append(limit)
    with connect() as connection:
        return [dict(row) for row in connection.execute(query, params)]


def record_movement(product_id, kind, quantity, movement_date, supplier_id, note,
                    *, sale_price=None, fee_per_satuan=0):
    if kind not in ("in", "out") or not isinstance(quantity, int) or quantity < 1:
        raise StockError("Jenis transaksi atau jumlah barang tidak valid.")
    if movement_date > today():
        raise StockError("Tanggal transaksi tidak boleh melewati hari ini.")
    if sale_price is not None and (kind != "out" or type(sale_price) is not int or not 0 <= sale_price <= 10**12):
        raise StockError("Harga penjualan harus berupa Rupiah utuh pada transaksi barang keluar.")
    if type(fee_per_satuan) is not int or not 0 <= fee_per_satuan < 2**63:
        raise StockError("Fee per satuan harus berupa nominal Rupiah utuh yang valid, minimal 0.")

    with connect(write=True) as connection:
        pricing = connection.execute(
            "SELECT cost, fee_bps, supplier_id FROM products WHERE id=?", (product_id,)
        ).fetchone()
        if pricing is None:
            raise StockError("Barang yang dipilih tidak ditemukan.")
        if kind == "out":
            supplier_id = pricing["supplier_id"]
        movement = connection.execute(
            """INSERT INTO movements
            (product_id, movement_date, kind, quantity, supplier_id, note, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)""",
            (product_id, movement_date.isoformat(), kind, quantity, supplier_id,
             note.strip(), datetime.now(JAKARTA).isoformat(timespec="seconds")),
        )
        if kind == "out":
            first_negative = connection.execute(
                """
                SELECT movement_date FROM (
                    SELECT movement_date, id, SUM(CASE kind WHEN 'in' THEN quantity ELSE -quantity END)
                    OVER (ORDER BY movement_date, id ROWS UNBOUNDED PRECEDING) AS balance
                    FROM movements WHERE product_id=?
                )
                WHERE balance < 0 ORDER BY movement_date, id LIMIT 1
                """,
                (product_id,),
            ).fetchone()
            if first_negative:
                date_label = datetime.fromisoformat(first_negative["movement_date"]).strftime("%d/%m/%Y")
                raise StockError(f"Stok tidak cukup pada {date_label}. Periksa jumlah atau tanggal transaksi.")
        connection.execute(
            """INSERT INTO movement_prices (movement_id, unit_cost, fee_bps, sale_price, fee_per_satuan)
            VALUES (?, ?, ?, ?, ?)""",
            (movement.lastrowid, pricing["cost"], pricing["fee_bps"], sale_price,
             fee_per_satuan if sale_price is not None else 0),
        )
