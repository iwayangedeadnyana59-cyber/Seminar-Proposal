"""Validated Excel upload and manual-entry persistence for the BI demo."""
from pathlib import Path
from datetime import datetime, timezone
import json
import shutil
import sqlite3
import uuid
from openpyxl import load_workbook
from etl import BASE, DB, FIELDS

DATA = BASE / 'data'
HISTORY = BASE / 'upload_history'
DEFAULT_UNITS = ('ASG', 'RVP', 'SCK', 'UTU')


def init_tables():
    with sqlite3.connect(DB) as con:
        con.execute('''CREATE TABLE IF NOT EXISTS manual_reservations (
            id TEXT PRIMARY KEY, property TEXT NOT NULL, source TEXT NOT NULL,
            category TEXT, reservation_date TEXT, checkin TEXT NOT NULL,
            checkout TEXT NOT NULL, room_type TEXT, nights REAL,
            selling_price REAL, receive_payout REAL, net_rate REAL,
            madhava_revenue REAL, created_at TEXT NOT NULL)''')
        cols={r[1] for r in con.execute('PRAGMA table_info(manual_reservations)')}
        if 'nationality' not in cols:
            con.execute('ALTER TABLE manual_reservations ADD COLUMN nationality TEXT')
        con.execute('''CREATE TABLE IF NOT EXISTS properties (
            code TEXT PRIMARY KEY, name TEXT NOT NULL, location TEXT, room_count INTEGER,
            active INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL)''')
        for code in DEFAULT_UNITS:
            con.execute('INSERT OR IGNORE INTO properties (code,name,location,room_count,active,created_at) VALUES (?,?,?,?,?,?)',
                        (code,code,'',None,1,datetime.now(timezone.utc).isoformat()))
        con.execute('''CREATE TABLE IF NOT EXISTS upload_log (
            id TEXT PRIMARY KEY, property TEXT, mode TEXT, original_filename TEXT,
            stored_filename TEXT, created_at TEXT, records_after INTEGER,
            status TEXT)''')


def inspect_excel(raw):
    """Reject unsupported files and require source-specific booking headers."""
    from io import BytesIO
    if len(raw) > 25 * 1024 * 1024:
        raise ValueError('Ukuran file maksimal 25 MB.')
    if not raw.startswith(b'PK'):
        raise ValueError('File harus berupa Excel .xlsx yang valid.')
    wb = load_workbook(BytesIO(raw), read_only=True, data_only=True)
    found = []
    try:
        for ws in wb:
            for idx, row in enumerate(ws.iter_rows(max_row=60, values_only=True), 1):
                vals = {str(v).strip().upper() for v in row if v is not None}
                if {'DATE OF RSV', 'SOURCE', 'C/I', 'C/O'}.issubset(vals):
                    found.append(f'{ws.title} (header baris {idx})')
                    break
    finally:
        wb.close()
    if not found:
        raise ValueError('Header SOURCE, DATE OF RSV, C/I, dan C/O tidak ditemukan. Gunakan format Excel dataset asli.')
    return found


def import_excel(unit, mode, original_name, raw):
    """Append or replace a unit's Excel inputs; rollback files on ETL failure."""
    from etl import extract
    if unit not in get_property_codes() or mode not in ('Tambah data', 'Ganti seluruh data unit'):
        raise ValueError('Unit atau mode tidak valid.')
    if not original_name.lower().endswith('.xlsx'):
        raise ValueError('Unggah file .xlsx.')
    sheets = inspect_excel(raw)
    DATA.mkdir(exist_ok=True)
    HISTORY.mkdir(exist_ok=True)
    stamp = datetime.now(timezone.utc).strftime('%Y%m%dT%H%M%S')
    token = uuid.uuid4().hex[:10]
    name = f'{unit}__{stamp}__{token}.xlsx'
    target = DATA / name
    old_files = [p for p in DATA.glob('*.xlsx') if p.stem == unit or p.name.startswith(unit + '__')]
    backup = HISTORY / f'{stamp}_{token}'
    backup.mkdir()
    moved = []
    try:
        if mode == 'Ganti seluruh data unit':
            for p in old_files:
                dest = backup / p.name
                shutil.move(str(p), str(dest))
                moved.append((dest, p))
        target.write_bytes(raw)
        df = extract()
        init_tables()
        with sqlite3.connect(DB) as con:
            con.execute('INSERT INTO upload_log VALUES (?,?,?,?,?,?,?,?)',
                        (uuid.uuid4().hex, unit, mode, original_name, name,
                         datetime.now(timezone.utc).isoformat(), len(df), 'berhasil'))
        return {'records': len(df), 'sheets': sheets, 'filename': name}
    except Exception:
        target.unlink(missing_ok=True)
        for backup_path, original in moved:
            shutil.move(str(backup_path), str(original))
        extract()
        raise



def preview_excel(raw):
    """Read-only preview; never mutates property registry or reservation data."""
    from io import BytesIO
    from etl import FIELDS
    sheets = inspect_excel(raw)
    wb = load_workbook(BytesIO(raw), read_only=True, data_only=True)
    total = 0
    samples = []
    try:
        for ws in wb:
            if ws.title.upper().strip() in {'ACC_SETTING','ACC_DATABASE','OTA COMMISSION','OTA COMISSION','OTA COMMISION','DRAFT NET RATE'}:
                continue
            header = None
            for row in ws.iter_rows(values_only=True):
                normalized = [str(v).strip().upper() if v is not None else '' for v in row]
                if 'DATE OF RSV' in normalized and 'SOURCE' in normalized and 'C/I' in normalized:
                    header = {j: FIELDS[v] for j, v in enumerate(normalized) if v in FIELDS}
                    continue
                if header is None:
                    continue
                d = {name: row[j] if j < len(row) else None for j, name in header.items()}
                if not d.get('source') or not d.get('checkin') or not d.get('checkout'):
                    continue
                if str(d['source']).strip().upper() in {'SOURCE','TOTAL','SUB TOTAL'}:
                    continue
                total += 1
                if len(samples) < 5:
                    samples.append({'Worksheet': ws.title, 'Source': str(d.get('source','')), 'Check-in': str(d.get('checkin','')), 'Check-out': str(d.get('checkout',''))})
    finally:
        wb.close()
    if total == 0:
        raise ValueError('Tidak ada reservasi valid yang dapat dibaca dari file.')
    return {'sheets': sheets, 'rows': total, 'samples': samples}


def register_property_from_excel(code, name, location, room_count, original_name, raw):
    """Register a new unit and import its Excel, reverting registration on failure."""
    import re
    code = code.strip().upper()
    if not re.fullmatch(r'[A-Z0-9]{2,12}', code):
        raise ValueError('Kode properti harus 2–12 karakter huruf atau angka.')
    if code in get_property_codes():
        raise ValueError(f'Properti {code} sudah ada. Gunakan Input Report Terbaru.')
    if not original_name.lower().endswith('.xlsx'):
        raise ValueError('File harus berformat .xlsx.')
    preview_excel(raw)
    add_property(code, name, location, room_count)
    try:
        return import_excel(code, 'Ganti seluruh data unit', original_name, raw)
    except Exception:
        with sqlite3.connect(DB) as con:
            con.execute('DELETE FROM properties WHERE code=?', (code,))
        raise

def add_manual(unit, source, category, reservation_date, checkin, checkout,
               room_type, selling_price, receive_payout, net_rate, madhava_revenue, nationality=None):
    from datetime import date
    if unit not in get_property_codes() or not source.strip():
        raise ValueError('Unit dan sumber reservasi wajib diisi.')
    if checkout <= checkin:
        raise ValueError('Check-out harus setelah check-in.')
    vals = [selling_price, receive_payout, net_rate, madhava_revenue]
    if any(v < 0 for v in vals):
        raise ValueError('Nilai finansial tidak boleh negatif.')
    init_tables()
    with sqlite3.connect(DB) as con:
        con.execute('''INSERT INTO manual_reservations (id,property,source,category,reservation_date,checkin,checkout,room_type,nights,selling_price,receive_payout,net_rate,madhava_revenue,created_at,nationality) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',
                    (uuid.uuid4().hex, unit, source.strip(), category.strip(),
                     reservation_date.isoformat(), checkin.isoformat(), checkout.isoformat(),
                     room_type.strip(), (checkout-checkin).days, *map(float, vals),
                     datetime.now(timezone.utc).isoformat(), (nationality or '').strip()))


def get_manual():
    import pandas as pd
    init_tables()
    with sqlite3.connect(DB) as con:
        return pd.read_sql_query('SELECT * FROM manual_reservations', con)


def get_log():
    import pandas as pd
    init_tables()
    with sqlite3.connect(DB) as con:
        return pd.read_sql_query('SELECT * FROM upload_log ORDER BY created_at DESC', con)


def get_properties():
    import pandas as pd
    init_tables()
    with sqlite3.connect(DB) as con:
        return pd.read_sql_query('SELECT code, name, location, room_count, active, created_at FROM properties ORDER BY code', con)

def get_property_codes(active_only=False):
    init_tables()
    with sqlite3.connect(DB) as con:
        q='SELECT code FROM properties' + (' WHERE active=1' if active_only else '') + ' ORDER BY code'
        return [r[0] for r in con.execute(q)]

def add_property(code, name, location='', room_count=None):
    import re
    code=code.strip().upper();name=name.strip();location=location.strip()
    if not re.fullmatch(r'[A-Z0-9]{2,12}',code):
        raise ValueError('Kode properti harus 2–12 karakter huruf kapital atau angka.')
    if not name or len(name)>100:
        raise ValueError('Nama properti wajib diisi (maksimal 100 karakter).')
    if room_count is not None and not (1 <= int(room_count) <= 100000):
        raise ValueError('Jumlah kamar tidak valid.')
    init_tables()
    with sqlite3.connect(DB) as con:
        if con.execute('SELECT 1 FROM properties WHERE code=?',(code,)).fetchone():
            raise ValueError(f'Kode {code} sudah terdaftar.')
        con.execute('INSERT INTO properties (code,name,location,room_count,active,created_at) VALUES (?,?,?,?,1,?)',
                    (code,name,location,room_count,datetime.now(timezone.utc).isoformat()))
    return code

def update_property(code,name,location,room_count,active):
    init_tables()
    with sqlite3.connect(DB) as con:
        con.execute('UPDATE properties SET name=?,location=?,room_count=?,active=? WHERE code=?',
                    (name.strip(),location.strip(),room_count,int(active),code))
