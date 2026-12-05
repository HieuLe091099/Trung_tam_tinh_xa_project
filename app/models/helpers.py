import datetime
import re

from app.database import get_db

def parse_received_date(val):
    if not val:
        return None, None, None, ''
    s = str(val).strip()
    if not s or s in ['None', 'nan', '-']:
        return None, None, None, ''

    match = re.search(r'(\d{1,2})[/\.-](\d{1,2})[/\.-](\d{4})', s)
    if match:
        day, month, year = map(int, match.groups())
        if 1 <= month <= 12 and 1 <= day <= 31:
            return year, month, day, f'{day:02d}/{month:02d}/{year:04d}'

    match = re.search(r'(\d{4})[/\.-](\d{1,2})[/\.-](\d{1,2})', s)
    if match:
        year, month, day = map(int, match.groups())
        if 1 <= month <= 12 and 1 <= day <= 31:
            return year, month, day, f'{day:02d}/{month:02d}/{year:04d}'

    match = re.search(r'\b(19\d\d|20\d\d)\b', s)
    if match:
        return int(match.group(1)), None, None, s

    return None, None, None, s


def get_setting(key, default=''):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('SELECT value FROM settings WHERE key = ?', (key,))
    row = cursor.fetchone()
    conn.close()
    return row['value'] if row else default


def set_setting(key, value):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)', (key, str(value)))
    conn.commit()
    conn.close()
