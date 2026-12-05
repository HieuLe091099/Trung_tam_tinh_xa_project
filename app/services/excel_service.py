import openpyxl
import re
import os
import sys
import glob
import shutil
import datetime
import sqlite3
from copy import copy
from openpyxl.cell.cell import MergedCell

from app.database import init_db, get_db
from config import BACKUP_DIR, EXCEL_DIR

sys.stdout.reconfigure(encoding='utf-8')


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def find_excel_file():
    """Return the active workbook, excluding Excel temp lock files like '~$file.xlsm'.

    When Excel is open, Windows creates a temporary lock file with a name beginning
    with '~$'. Those files are not valid workbooks, but they often have newer mtimes
    than the real file; the old code would therefore select the temp file and import
    would fail or read the wrong data.
    """

    search_dirs = []
    excel_root = os.path.abspath(EXCEL_DIR)
    parent_dir = os.path.abspath(os.path.dirname(EXCEL_DIR))

    for directory in [excel_root, parent_dir]:
        if directory and os.path.isdir(directory) and directory not in search_dirs:
            search_dirs.append(directory)

    candidates = []
    for directory in search_dirs:
        try:
            for name in os.listdir(directory):
                if name.startswith('~$'):
                    continue
                lower_name = name.lower()
                if 'danhsachtrungtamtinhxa' not in lower_name:
                    continue
                if not lower_name.endswith(('.xlsm', '.xlsx')):
                    continue
                full_path = os.path.join(directory, name)
                if os.path.isfile(full_path):
                    candidates.append(os.path.abspath(full_path))
        except OSError:
            continue

    seen = set()
    unique_candidates = []
    for candidate in candidates:
        if candidate not in seen:
            seen.add(candidate)
            unique_candidates.append(candidate)

    if unique_candidates:
        unique_candidates.sort(key=os.path.getmtime, reverse=True)
        return unique_candidates[0]

    fallback_candidates = [
        os.path.join(EXCEL_DIR, 'DanhSachTrungTamTinhXa_2026_09_01.xlsm'),
        os.path.join(EXCEL_DIR, 'DanhSachTrungTamTinhXa_2026_08_30.xlsm'),
    ]
    for fallback in fallback_candidates:
        if os.path.exists(fallback):
            return fallback

    return os.path.join(EXCEL_DIR, 'DanhSachTrungTamTinhXa_2026_09_01.xlsm')


EXCEL_FILE = find_excel_file()


def clean_str(val):
    if val is None:
        return ''
    s = str(val).strip()
    if s in ('None', 'nan'):
        return ''
    return s


def parse_received_date(val):
    if val is None:
        return None, None, None, ''
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.year, val.month, val.day, val.strftime('%d/%m/%Y')

    s = str(val).strip()
    if not s or s in ('None', 'nan', '-'):
        return None, None, None, ''

    # Try DD/MM/YYYY
    m = re.search(r'(\d{1,2})[/\.-](\d{1,2})[/\.-](\d{4})', s)
    if m:
        d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return y, mo, d, f"{d:02d}/{mo:02d}/{y:04d}"

    # Try YYYY-MM-DD
    m = re.search(r'(\d{4})[/\.-](\d{1,2})[/\.-](\d{1,2})', s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return y, mo, d, f"{d:02d}/{mo:02d}/{y:04d}"

    # Standalone Year
    m = re.search(r'\b(19\d\d|20\d\d)\b', s)
    if m:
        y = int(m.group(1))
        return y, None, None, s

    return None, None, None, s


def _to_excel_date(value):
    year, month, day, _ = parse_received_date(value)
    if year is None or month is None or day is None:
        return None
    try:
        return datetime.date(year, month, day)
    except ValueError:
        return None


def extract_date_info(solar_str, lunar_str, birth_str, sheetname):
    sources = [solar_str, lunar_str, birth_str]
    year = None
    month = None
    day = None

    for s in sources[:2]:
        if not s:
            continue
        # YYYY-MM-DD
        m = re.search(r'(\d{4})[-/](\d{1,2})[-/](\d{1,2})', s)
        if m:
            year = int(m.group(1))
            month = int(m.group(2))
            day = int(m.group(3))
            break
        # DD/MM/YYYY
        m = re.search(r'(\d{1,2})[/\.](\d{1,2})[/\.](\d{4})', s)
        if m:
            day = int(m.group(1))
            month = int(m.group(2))
            year = int(m.group(3))
            break

    if not year:
        for s in sources[:2]:
            if not s:
                continue
            m = re.search(r'\b(19\d\d|20\d\d)\b', s)
            if m:
                year = int(m.group(1))
                break

    if not month:
        for s in sources[:2]:
            if not s:
                continue
            m = re.search(r'^\s*(\d{1,2})[/\.](\d{1,2})', s)
            if m:
                d = int(m.group(1))
                mo = int(m.group(2))
                if 1 <= mo <= 12 and 1 <= d <= 31:
                    day = d
                    month = mo
                    break

    # Fallback to sheet year if sheet is Dulieu_YYYY
    if not year:
        m = re.search(r'Dulieu_(\d{4})', sheetname)
        if m:
            year = int(m.group(1))

    if month and (month < 1 or month > 12):
        month = None
    if day and (day < 1 or day > 31):
        day = None

    return year, month, day


def _build_col_map(header):
    """Ánh xạ tên cột header → tên trường nội bộ."""
    col_map = {}
    for idx, h in enumerate(header):
        hl = h.lower()
        if 'vị trí' in hl or 'vi tri' in hl:
            col_map['location_row'] = idx
        elif 'kệ' in hl or 'ke' in hl:
            col_map['shelf'] = idx
        elif 'stt' in hl and 'bài vị' in hl:
            col_map['tablet_no'] = idx
        elif 'pháp danh' in hl or 'phap danh' in hl:
            col_map['dharma_name'] = idx
        elif 'sinh' in hl:
            col_map['birth_date'] = idx
        elif 'mất' in hl and 'con giáp' in hl:
            col_map['death_zodiac'] = idx
        elif 'mất' in hl and 'dl' in hl:
            col_map['death_date_solar'] = idx
        elif 'mất' in hl:
            if 'death_date_lunar' not in col_map:
                col_map['death_date_lunar'] = idx
            elif 'death_date_solar' not in col_map:
                col_map['death_date_solar'] = idx
        elif 'thời gian gửi cốt' in hl or 'thoi gian gui cot' in hl:
            col_map['storage_end_year'] = idx
        elif 'ngày nhận cốt' in hl or 'ngay nhan cot' in hl:
            col_map['received_date'] = idx
        elif 'gửi cốt' in hl or 'gui cot' in hl:
            col_map['received_date'] = idx
        elif 'tuổi thọ' in hl or 'tuoi tho' in hl:
            col_map['age'] = idx
        elif 'ghi chú' in hl or 'ghi chu' in hl:
            col_map['note'] = idx
        elif 'thân nhân' in hl and ('tên' in hl or 'ten' in hl):
            col_map['relative_name'] = idx
        elif 'điện thoại' in hl or 'dien thoai' in hl or 'sđt' in hl:
            col_map['relative_phone'] = idx
        elif 'địa chỉ' in hl or 'dia chi' in hl:
            col_map['relative_address'] = idx
        elif 'tên' in hl or 'ten' in hl:
            if 'name' not in col_map:
                col_map['name'] = idx
    return col_map


def _sheet_location(sheetname):
    """Xác định loc_type và loc_detail từ tên sheet."""
    if sheetname.startswith('Tu_'):
        num = sheetname.split('_')[1]
        return 'Tủ', f'Tủ {num}'
    elif sheetname.startswith('Lau_'):
        num = sheetname.split('_')[1]
        return 'Lầu', f'Lầu {num}'
    elif sheetname.startswith('Dulieu_'):
        val = sheetname.split('_')[1]
        return 'Dữ liệu năm', f'Năm {val}' if val.isdigit() else val
    else:
        return 'Khác', sheetname


def sheet_name_for_location(location_detail):
    """Map vị trí Tủ/Lầu trên biểu mẫu sang tên sheet Excel."""
    match = re.fullmatch(r'\s*(Tủ|Tu|Lầu|Lau)\s*[_-]?\s*(\d+)\s*', str(location_detail or ''), re.IGNORECASE)
    if not match:
        return None
    prefix = 'Tu' if match.group(1).lower().startswith(('tủ', 'tu')) else 'Lau'
    return f'{prefix}_{int(match.group(2))}'


# ---------------------------------------------------------------------------
# import_excel – UPSERT thông minh (giữ nguyên fees_payment)
# ---------------------------------------------------------------------------

def import_excel():
    """
    Nạp dữ liệu từ file Excel vào DB theo chiến lược UPSERT:
    - Bản ghi đã có (khớp sheet + name + tablet_no) → UPDATE thông tin.
    - Bản ghi chưa có → INSERT mới.
    - Ô Ngày nhận cốt trống trong Excel sẽ xóa ngày nhận cốt tương ứng trong DB.
    - Bảng fees_payment KHÔNG bị xóa (lịch sử thu tiền được bảo toàn).
    Trả về: total_imported, inserted, updated, with_received_date.
    """
    excel_path = find_excel_file()
    print(f"Opening Excel file: {excel_path} ...")
    init_db()
    conn = get_db()
    cursor = conn.cursor()

    # Xây dựng lookup từ DB hiện tại: (sheet, name_lower, tablet_no_lower) → id
    cursor.execute("SELECT id, sheet, name, tablet_no FROM spirits")
    existing_lookup = {}
    for row in cursor.fetchall():
        key = (
            (row['sheet'] or '').strip(),
            (row['name'] or '').lower().strip(),
            (row['tablet_no'] or '').lower().strip(),
        )
        existing_lookup[key] = row['id']

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    total_imported = 0
    total_inserted = 0
    total_updated = 0
    total_with_received_date = 0

    ignored_sheets = {'Overview', 'Tong_Hop', 'Tim_kiem', 'Theo_doi', 'So1', 'So2', 'So3'}

    for sheetname in wb.sheetnames:
        if sheetname in ignored_sheets:
            continue

        ws = wb[sheetname]
        rows = list(ws.iter_rows(values_only=True))
        if len(rows) < 2:
            continue

        header = [clean_str(c).replace('\n', ' ') for c in rows[0]]
        col_map = _build_col_map(header)
        loc_type, loc_detail = _sheet_location(sheetname)

        sheet_inserted = 0
        sheet_updated = 0

        for row in rows[1:]:
            def get_raw_val(key):
                if key in col_map and col_map[key] < len(row):
                    return row[col_map[key]]
                return None

            def get_val(key):
                return clean_str(get_raw_val(key))

            name = get_val('name')
            if not name or name == '-' or name.lower().startswith('bước') or name.lower().startswith('nhập'):
                continue

            birth_date = get_val('birth_date')
            death_date_lunar = get_val('death_date_lunar')
            death_date_solar = get_val('death_date_solar')
            extracted_year, extracted_month, extracted_day = extract_date_info(
                death_date_solar, death_date_lunar, birth_date, sheetname
            )

            raw_rec = get_raw_val('received_date')
            rec_year, rec_month, rec_day, formatted_rec_date = parse_received_date(raw_rec)
            storage_end_year, _, _, _ = parse_received_date(get_raw_val('storage_end_year'))
            if formatted_rec_date:
                total_with_received_date += 1

            tablet_no = get_val('tablet_no')
            lookup_key = (sheetname.strip(), name.lower().strip(), tablet_no.lower().strip())

            if lookup_key in existing_lookup:
                # ---- UPDATE bản ghi đã tồn tại ----
                spirit_id = existing_lookup[lookup_key]
                cursor.execute('''
                    UPDATE spirits SET
                        location_type = ?,
                        location_detail = ?,
                        row_position = ?,
                        shelf = ?,
                        dharma_name = ?,
                        birth_date = ?,
                        death_date_lunar = ?,
                        death_zodiac = ?,
                        death_date_solar = ?,
                        extracted_year = ?,
                        extracted_month = ?,
                        extracted_day = ?,
                        received_date = CASE WHEN ? THEN ? ELSE received_date END,
                        received_year = CASE WHEN ? THEN ? ELSE received_year END,
                        received_month = CASE WHEN ? THEN ? ELSE received_month END,
                        received_day = CASE WHEN ? THEN ? ELSE received_day END,
                        storage_end_year = CASE WHEN ? THEN ? ELSE storage_end_year END,
                        age = ?,
                        relative_name = CASE WHEN ? != '' THEN ? ELSE relative_name END,
                        relative_phone = CASE WHEN ? != '' THEN ? ELSE relative_phone END,
                        relative_address = CASE WHEN ? != '' THEN ? ELSE relative_address END,
                        note = CASE WHEN ? != '' THEN ? ELSE note END,
                        updated_at = CURRENT_TIMESTAMP
                    WHERE id = ?
                ''', (
                    loc_type,
                    loc_detail,
                    get_val('location_row'),
                    get_val('shelf'),
                    get_val('dharma_name'),
                    birth_date,
                    death_date_lunar,
                    get_val('death_zodiac'),
                    death_date_solar,
                    extracted_year,
                    extracted_month,
                    extracted_day,
                    int('received_date' in col_map), formatted_rec_date or None,
                    int('received_date' in col_map), rec_year,
                    int('received_date' in col_map), rec_month,
                    int('received_date' in col_map), rec_day,
                    int('storage_end_year' in col_map), storage_end_year,
                    get_val('age'),
                    get_val('relative_name'), get_val('relative_name'),
                    get_val('relative_phone'), get_val('relative_phone'),
                    get_val('relative_address'), get_val('relative_address'),
                    get_val('note'), get_val('note'),
                    spirit_id,
                ))
                sheet_updated += 1
            else:
                # ---- INSERT bản ghi mới ----
                cursor.execute('''
                    INSERT INTO spirits (
                        sheet, location_type, location_detail, row_position, shelf, tablet_no,
                        name, dharma_name, birth_date, death_date_lunar, death_zodiac, death_date_solar,
                        extracted_year, extracted_month, extracted_day,
                        received_date, received_year, received_month, received_day, storage_end_year,
                        age, relative_name, relative_phone, relative_address, note
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ''', (
                    sheetname,
                    loc_type,
                    loc_detail,
                    get_val('location_row'),
                    get_val('shelf'),
                    tablet_no,
                    name,
                    get_val('dharma_name'),
                    birth_date,
                    death_date_lunar,
                    get_val('death_zodiac'),
                    death_date_solar,
                    extracted_year,
                    extracted_month,
                    extracted_day,
                    formatted_rec_date,
                    rec_year,
                    rec_month,
                    rec_day,
                    storage_end_year,
                    get_val('age'),
                    get_val('relative_name'),
                    get_val('relative_phone'),
                    get_val('relative_address'),
                    get_val('note'),
                ))
                sheet_inserted += 1

        total_inserted += sheet_inserted
        total_updated += sheet_updated
        total_imported += sheet_inserted + sheet_updated
        print(f"-> Sheet [{sheetname:12s}]: +{sheet_inserted} mới, ~{sheet_updated} cập nhật ({loc_detail})")

    conn.commit()
    conn.close()

    print(
        f"\n✅ HOÀN THÀNH! Tổng: {total_imported} bản ghi "
        f"(+{total_inserted} thêm mới, ~{total_updated} cập nhật). "
        f"Có {total_with_received_date} hồ sơ có Ngày nhận cốt."
    )
    return {
        'success': True,
        'file_name': os.path.basename(excel_path),
        'file_path': excel_path,
        'total_imported': total_imported,
        'inserted': total_inserted,
        'updated': total_updated,
        'with_received_date': total_with_received_date,
    }


# ---------------------------------------------------------------------------
# export_to_excel – Ghi ngược DB → Excel (giữ VBA, backup tự động)
# ---------------------------------------------------------------------------

def export_to_excel(deleted_spirits=None, append_spirit_ids=None):
    """
    Ghi ngược toàn bộ dữ liệu từ DB ra file Excel gốc.
    - Tự động backup trước khi ghi.
    - Giữ nguyên macro VBA (keep_vba=True).
    - Cập nhật các hàng đã có sẵn theo tên + tablet_no.
    - Thêm các bản ghi mới được chỉ định vào sheet theo vị trí.
    - Xử lý lỗi rõ ràng khi file Excel đang mở (bị lock).
    """
    excel_path = find_excel_file()
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Không tìm thấy file Excel: {excel_path}")

    # Kiểm tra file có đang bị lock không (file Excel đang mở trên Windows)
    tmp_test = excel_path + '.write_test'
    try:
        with open(excel_path, 'rb'):
            pass
        with open(tmp_test, 'wb') as f:
            f.write(b'')
        os.remove(tmp_test)
    except PermissionError:
        raise PermissionError(
            f"File Excel đang được mở bởi chương trình khác (Microsoft Excel). "
            f"Vui lòng đóng file '{os.path.basename(excel_path)}' rồi thử lại."
        )

    # --- Backup trước khi ghi ---
    backup_dir = BACKUP_DIR
    os.makedirs(backup_dir, exist_ok=True)
    ts = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    backup_name = (
        f"{os.path.splitext(os.path.basename(excel_path))[0]}"
        f"_backup_{ts}{os.path.splitext(excel_path)[1]}"
    )
    backup_path = os.path.join(backup_dir, backup_name)
    shutil.copy2(excel_path, backup_path)
    print(f"Đã backup: {backup_path}")

    # --- Lấy toàn bộ spirits từ DB ---
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM spirits ORDER BY id")
    all_spirits = [dict(r) for r in cursor.fetchall()]
    conn.close()

    # Nhóm spirits theo sheet nguồn
    spirits_by_sheet = {}
    skipped_no_sheet = 0
    for s in all_spirits:
        sheet_name = s.get('sheet') or ''
        if not sheet_name:
            skipped_no_sheet += 1
            continue
        spirits_by_sheet.setdefault(sheet_name, []).append(s)

    for deleted in (deleted_spirits or []):
        sheet_name = deleted.get('sheet') or ''
        if sheet_name:
            spirits_by_sheet.setdefault(sheet_name, [])

    append_spirit_ids = set(append_spirit_ids or [])

    # --- Mở file Excel (giữ VBA macro) ---
    wb = openpyxl.load_workbook(excel_path, keep_vba=True)
    ignored_sheets = {'Overview', 'Tong_Hop', 'Tim_kiem', 'Theo_doi', 'So1', 'So2', 'So3'}

    total_updated = 0
    total_added = 0
    total_deleted = 0
    total_not_found = 0
    sheet_results = []

    # Các trường ghi ngược về Excel
    writeback_fields = [
        ('dharma_name',      'dharma_name'),
        ('death_date_lunar', 'death_date_lunar'),
        ('death_date_solar', 'death_date_solar'),
        ('death_zodiac',     'death_zodiac'),
        ('received_date',    'received_date'),
        ('storage_end_year', 'storage_end_year'),
        ('age',              'age'),
        ('relative_name',    'relative_name'),
        ('relative_phone',   'relative_phone'),
        ('relative_address', 'relative_address'),
        ('note',             'note'),
    ]

    for sheetname, spirits in spirits_by_sheet.items():
        if sheetname not in wb.sheetnames:
            print(f"Sheet [{sheetname}] không tồn tại trong Excel, bỏ qua {len(spirits)} bản ghi.")
            total_not_found += len(spirits)
            sheet_results.append({
                'sheet': sheetname, 'updated': 0,
                'not_found': len(spirits), 'reason': 'sheet_missing'
            })
            continue

        if sheetname in ignored_sheets:
            continue

        ws = wb[sheetname]
        rows_data = list(ws.iter_rows())
        if not rows_data:
            continue

        # Build column map từ header
        header_row = rows_data[0]
        header = [clean_str(cell.value).replace('\n', ' ') for cell in header_row]
        col_map = _build_col_map(header)

        # Build lookup: (name_lower, tablet_no_lower) → excel row number (1-based)
        row_lookup = {}
        for row_idx, row_cells in enumerate(rows_data[1:], start=2):
            name_val = ''
            tablet_val = ''
            if 'name' in col_map and col_map['name'] < len(row_cells):
                name_val = clean_str(row_cells[col_map['name']].value)
            if 'tablet_no' in col_map and col_map['tablet_no'] < len(row_cells):
                tablet_val = clean_str(row_cells[col_map['tablet_no']].value)
            key = (name_val.lower().strip(), tablet_val.lower().strip())
            if key[0]:
                row_lookup[key] = row_idx

        sheet_updated = 0
        sheet_added = 0
        sheet_deleted = 0
        sheet_not_found = 0

        if deleted_spirits:
            for deleted in deleted_spirits:
                if (deleted.get('sheet') or '') != sheetname:
                    continue

                deleted_key = (
                    (deleted.get('name') or '').lower().strip(),
                    clean_str(deleted.get('tablet_no') or '').lower().strip(),
                )
                excel_row = row_lookup.get(deleted_key)
                if excel_row is None:
                    for (name, _tablet), row_number in row_lookup.items():
                        if name == deleted_key[0]:
                            excel_row = row_number
                            break

                if excel_row is None:
                    continue

                for cell in ws[excel_row]:
                    if not isinstance(cell, MergedCell):
                        cell.value = None
                sheet_deleted += 1

                # Removed rows must not remain as lookup targets for the DB update pass.
                row_lookup = {
                    key: row_number
                    for key, row_number in row_lookup.items()
                    if row_number != excel_row
                }

        for spirit in spirits:
            name_key = (
                spirit.get('name', '').lower().strip(),
                clean_str(spirit.get('tablet_no', '')).lower().strip()
            )

            # Tìm hàng khớp: ưu tiên name + tablet_no, fallback chỉ name
            excel_row = row_lookup.get(name_key)
            if excel_row is None:
                for (n, _t), ridx in row_lookup.items():
                    if n == name_key[0]:
                        excel_row = ridx
                        break

            if excel_row is None:
                if spirit.get('id') not in append_spirit_ids:
                    sheet_not_found += 1
                    continue
                if 'name' not in col_map or 'tablet_no' not in col_map:
                    raise ValueError(f"Sheet '{sheetname}' thiếu cột Tên hoặc STT bài vị để thêm dữ liệu mới")

                mapped_columns = sorted(set(col_map.values()))
                excel_row = next(
                    (
                        row_idx
                        for row_idx in range(2, ws.max_row + 1)
                        if all(
                            ws.cell(row=row_idx, column=col_idx + 1).value in (None, '')
                            for col_idx in mapped_columns
                        )
                    ),
                    ws.max_row + 1,
                )
                style_source_row = next(
                    (
                        row_idx
                        for row_idx in range(excel_row - 1, 1, -1)
                        if 'name' in col_map
                        and clean_str(ws.cell(row=row_idx, column=col_map['name'] + 1).value)
                    ),
                    None,
                )
                if style_source_row:
                    for col_idx in range(1, max(ws.max_column, max(mapped_columns, default=0) + 1) + 1):
                        source_cell = ws.cell(row=style_source_row, column=col_idx)
                        target_cell = ws.cell(row=excel_row, column=col_idx)
                        if source_cell.has_style:
                            target_cell._style = copy(source_cell._style)
                        if source_cell.number_format:
                            target_cell.number_format = source_cell.number_format

                append_fields = [
                    ('row_position', 'location_row'),
                    ('tablet_no', 'tablet_no'),
                    ('name', 'name'),
                    ('dharma_name', 'dharma_name'),
                    ('birth_date', 'birth_date'),
                    ('death_date_lunar', 'death_date_lunar'),
                    ('death_zodiac', 'death_zodiac'),
                    ('death_date_solar', 'death_date_solar'),
                    ('age', 'age'),
                    ('note', 'note'),
                    ('relative_name', 'relative_name'),
                    ('relative_phone', 'relative_phone'),
                    ('relative_address', 'relative_address'),
                    ('received_date', 'received_date'),
                    ('storage_end_year', 'storage_end_year'),
                ]
                for db_field, col_key in append_fields:
                    if col_key not in col_map:
                        continue
                    val = spirit.get(db_field, '') or ''
                    cell = ws.cell(row=excel_row, column=col_map[col_key] + 1)
                    if col_key in ('death_date_solar', 'received_date') and val:
                        excel_date = _to_excel_date(val)
                        if excel_date:
                            cell.value = excel_date
                            cell.number_format = 'dd/mm/yyyy'
                            continue
                    cell.value = val if val else None
                sheet_added += 1
                continue

            # Ghi từng trường vào đúng ô
            for db_field, col_key in writeback_fields:
                if col_key not in col_map:
                    continue
                col_idx = col_map[col_key] + 1  # openpyxl dùng 1-based index
                val = spirit.get(db_field, '') or ''
                cell = ws.cell(row=excel_row, column=col_idx)
                if col_key in ('death_date_solar', 'received_date') and val:
                    excel_date = _to_excel_date(val)
                    if excel_date:
                        cell.value = excel_date
                        cell.number_format = 'dd/mm/yyyy'
                        continue
                cell.value = val if val else None

            sheet_updated += 1

        total_updated += sheet_updated
        total_added += sheet_added
        total_deleted += sheet_deleted
        total_not_found += sheet_not_found
        sheet_results.append({
            'sheet': sheetname,
            'updated': sheet_updated,
            'added': sheet_added,
            'not_found': sheet_not_found
        })
        print(f"-> Sheet [{sheetname:12s}]: Cập nhật {sheet_updated} / Không tìm thấy {sheet_not_found}")

    # Lưu lại file Excel (có thể raise PermissionError nếu lock xảy ra lúc save)
    try:
        wb.save(excel_path)
    except PermissionError:
        wb.close()
        raise PermissionError(
            f"Không thể ghi vào file Excel vì đang bị mở bởi chương trình khác. "
            f"Vui lòng đóng file '{os.path.basename(excel_path)}' rồi thử lại.\n"
            f"(Backup đã được lưu tại: {backup_path})"
        )
    wb.close()

    print(f"\nHOÀN THÀNH! Đã ghi ngược {total_updated} bản ghi ra {os.path.basename(excel_path)}")
    print(f"Đã thêm {total_added} bản ghi mới vào Excel")
    print(f"Backup lưu tại: {backup_path}")
    print(f"Không tìm thấy hàng tương ứng: {total_not_found}")
    print(f"Bỏ qua (thêm mới từ GUI): {skipped_no_sheet}")

    return {
        'success': True,
        'file_name': os.path.basename(excel_path),
        'file_path': excel_path,
        'backup_path': backup_path,
        'total_updated': total_updated,
        'total_added': total_added,
        'total_deleted': total_deleted,
        'total_not_found': total_not_found,
        'skipped_no_sheet': skipped_no_sheet,
        'sheet_results': sheet_results,
    }


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == '__main__':
    import_excel()
