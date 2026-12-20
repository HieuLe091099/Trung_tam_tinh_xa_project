import sqlite3
import os
from datetime import datetime

from config import DB_PATH


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute('PRAGMA foreign_keys = ON')
    return conn

def init_db():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = get_db()
    cursor = conn.cursor()
    
    # Table spirits (Hương linh / Bài vị / Hũ cốt)
    cursor.execute('''
    CREATE TABLE IF NOT EXISTS spirits (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        sheet TEXT,
        location_type TEXT,
        location_detail TEXT,
        row_position TEXT,
        shelf TEXT,
        tablet_no TEXT,
        name TEXT NOT NULL,
        dharma_name TEXT,
        birth_date TEXT,
        death_date_lunar TEXT,
        death_zodiac TEXT,
        death_date_solar TEXT,
        extracted_year INTEGER,
        extracted_month INTEGER,
        extracted_day INTEGER,
        received_date TEXT,
        received_year INTEGER,
        received_month INTEGER,
        received_day INTEGER,
        storage_end_year INTEGER,
        age TEXT,
        relative_name TEXT,
        relative_phone TEXT,
        relative_address TEXT,
        note TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    ''')

    # Migration: check and add missing columns if upgrading existing DB
    cursor.execute("PRAGMA table_info(spirits)")
    columns = [col['name'] for col in cursor.fetchall()]
    new_cols = [
        ('received_date', 'TEXT'),
        ('received_year', 'INTEGER'),
        ('received_month', 'INTEGER'),
        ('received_day', 'INTEGER'),
        ('storage_end_year', 'INTEGER')
    ]
    for col_name, col_type in new_cols:
        if col_name not in columns:
            cursor.execute(f"ALTER TABLE spirits ADD COLUMN {col_name} {col_type}")

    # Table fees_payment (Lịch sử đóng niên liễm)
    cursor.execute('''
    CREATE TABLE IF NOT EXISTS fees_payment (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        spirit_id INTEGER NOT NULL,
        year INTEGER NOT NULL,
        amount REAL NOT NULL,
        payment_date TEXT NOT NULL,
        payer_name TEXT,
        payer_phone TEXT,
        receipt_no TEXT,
        note TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (spirit_id) REFERENCES spirits(id) ON DELETE CASCADE
    )
    ''')

    # Table settings
    cursor.execute('''
    CREATE TABLE IF NOT EXISTS settings (
        key TEXT PRIMARY KEY,
        value TEXT
    )
    ''')

    # Default settings
    default_settings = [
        ('annual_fee', '100000'),
        ('current_year', '2026'),
        ('temple_name', 'TỊNH XÁ TRUNG TÂM'),
        ('temple_address', '21 Nguyễn Trung Trực, P.5, Q.Bình Thạnh, TP.HCM'),
        ('temple_phone', '028 3844 5678'),
        ('zalo_template_nien_liem', 'Kính gửi gia đình {relative_name}, Tịnh Xá xin thông báo: Hương linh {name} (Pháp danh: {dharma_name}, Vị trí: {location}, Bài vị số: {tablet_no}) có thời hạn gửi cốt {storage_term_years} năm, từ {received_year} đến {storage_end_year}. Tình trạng: {renewal_status}. Kính mời gia đình liên hệ Tịnh Xá để gia hạn. Số tiền niên liễm năm {year}: {amount} đ. Xin tri ân gia đình!'),
        ('zalo_template_10_nam', 'Kính gửi gia đình {relative_name}, Tịnh Xá xin thông báo: Hương linh {name} (Pháp danh: {dharma_name}, Vị trí: {location}, Bài vị số: {tablet_no}) năm nay tròn {years_milestone} năm lưu cốt tại Tịnh Xá ({start_year} - {current_year}). Kính mời quý gia đình sắp xếp thời gian đến Tịnh Xá để cập nhật thông tin và làm lễ tưởng niệm/gia hạn. Xin cảm ơn!')
    ]

    for k, v in default_settings:
        cursor.execute('INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)', (k, v))

    # Indices for fast queries
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_spirits_name ON spirits(name)')
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_spirits_phone ON spirits(relative_phone)')
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_spirits_loc ON spirits(location_type, location_detail)')
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_spirits_year_month ON spirits(extracted_year, extracted_month)')
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_spirits_received_year ON spirits(received_year)')
    cursor.execute('CREATE INDEX IF NOT EXISTS idx_fees_spirit ON fees_payment(spirit_id, year)')

    conn.commit()
    conn.close()

if __name__ == '__main__':
    init_db()
    print("Database initialized successfully at", DB_PATH)

