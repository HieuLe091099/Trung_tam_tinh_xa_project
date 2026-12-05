import datetime
import io
import os
import openpyxl
from flask import Blueprint, jsonify, render_template, request, send_file
from app.database import get_db
from app.models.helpers import get_setting, parse_received_date
from app.services.excel_service import find_excel_file, import_excel, export_to_excel

bp = Blueprint('nien_liem', __name__)


def _add_storage_term_info(row, report_year):
    item = dict(row)
    received_year = item.get('received_year')
    end_year = item.get('storage_end_year')
    if received_year is not None and end_year is None:
        end_year = received_year + 10
    item['year'] = report_year
    item['storage_end_year'] = end_year
    item['storage_term_years'] = (end_year - received_year) if received_year and end_year is not None else 0
    item['years_elapsed'] = (report_year - received_year) if received_year else 0
    if received_year is None:
        item['renewal_status'] = 'Chưa có năm gửi cốt'
    elif end_year is None:
        item['renewal_status'] = 'Chưa có hạn gửi cốt'
    elif end_year < report_year:
        item['renewal_status'] = 'Đã hết hạn'
    elif end_year == report_year:
        item['renewal_status'] = f'Đến hạn năm {end_year}'
    else:
        item['renewal_status'] = f'Sắp hết hạn năm {end_year}'
    return item


@bp.route('/api/nien-liem', methods=['GET'])
def get_nien_liem():
    conn = get_db()
    c = conn.cursor()

    year = int(request.args.get('year', get_setting('current_year', 2026)))
    month = request.args.get('month', '')
    location = request.args.get('location', '')
    status = request.args.get('status', 'all') # all, has_phone, missing_phone
    search = request.args.get('search', '').strip()
    page = int(request.args.get('page', 1))
    limit = int(request.args.get('limit', 50))
    offset = (page - 1) * limit

    query = """
        SELECT s.*
        FROM spirits s
        WHERE s.received_date IS NOT NULL AND TRIM(s.received_date) != ''
          AND s.received_year IS NOT NULL AND s.received_year > 1900
          AND (
              s.received_year = ?
              OR COALESCE(s.storage_end_year, s.received_year + 10) <= ?
          )
    """
    params = [year, year + 1]

    if month and month.isdigit():
        query += " AND s.received_month = ?"
        params.append(int(month))

    if location and location != 'all':
        query += " AND s.location_detail = ?"
        params.append(location)

    if status == 'has_phone':
        query += " AND s.relative_phone IS NOT NULL AND TRIM(s.relative_phone) != ''"
    elif status == 'missing_phone':
        query += " AND (s.relative_phone IS NULL OR TRIM(s.relative_phone) = '')"

    if search:
        search_like = f"%{search}%"
        query += """ AND (
            s.name LIKE ? OR s.dharma_name LIKE ? OR s.relative_name LIKE ? 
            OR s.relative_phone LIKE ? OR s.tablet_no LIKE ? OR s.row_position LIKE ? OR s.note LIKE ?
            OR s.received_date LIKE ? OR CAST(s.storage_end_year AS TEXT) LIKE ?
        )"""
        params.extend([search_like]*9)

    # Count total matching
    count_query = f"SELECT COUNT(*) as cnt FROM ({query})"
    c.execute(count_query, params)
    total_count = c.fetchone()['cnt']

    # Fetch paginated rows
    query += " ORDER BY s.location_detail, s.row_position, s.tablet_no LIMIT ? OFFSET ?"
    params.extend([limit, offset])

    c.execute(query, params)
    rows = c.fetchall()

    results = [_add_storage_term_info(r, year) for r in rows]

    conn.close()

    return jsonify({
        'success': True,
        'year': year,
        'page': page,
        'limit': limit,
        'total': total_count,
        'total_pages': (total_count + limit - 1) // limit if limit > 0 else 1,
        'data': results
    })


@bp.route('/api/export/nien-liem', methods=['GET'])
def export_nien_liem():
    year = int(request.args.get('year', get_setting('current_year', 2026)))
    month = request.args.get('month', '')
    location = request.args.get('location', '')
    status = request.args.get('status', 'all')
    search = request.args.get('search', '').strip()

    conn = get_db()
    c = conn.cursor()

    query = """SELECT s.* FROM spirits s
        WHERE s.received_date IS NOT NULL AND TRIM(s.received_date) != ''
          AND s.received_year IS NOT NULL AND s.received_year > 1900
          AND (
              s.received_year = ?
              OR COALESCE(s.storage_end_year, s.received_year + 10) <= ?
          )"""
    params = [year, year + 1]

    if month and month.isdigit():
        query += " AND s.received_month = ?"
        params.append(int(month))

    if location and location != 'all':
        query += " AND s.location_detail = ?"
        params.append(location)

    if status == 'has_phone':
        query += " AND s.relative_phone IS NOT NULL AND TRIM(s.relative_phone) != ''"
    elif status == 'missing_phone':
        query += " AND (s.relative_phone IS NULL OR TRIM(s.relative_phone) = '')"

    if search:
        search_like = f"%{search}%"
        query += """ AND (
            s.name LIKE ? OR s.dharma_name LIKE ? OR s.relative_name LIKE ? 
            OR s.relative_phone LIKE ? OR s.tablet_no LIKE ? OR s.row_position LIKE ? OR s.note LIKE ?
            OR s.received_date LIKE ? OR CAST(s.storage_end_year AS TEXT) LIKE ?
        )"""
        params.extend([search_like]*9)

    query += " ORDER BY s.location_detail, s.row_position, s.tablet_no"
    c.execute(query, params)
    rows = c.fetchall()
    conn.close()

    # Create Excel workbook in-memory
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Nhắc Gia Hạn {year}"

    headers = [
        "STT", "Vị Trí", "Hàng", "STT Bài Vị", "Họ Tên Hương Linh", "Pháp Danh",
        "Ngày Nhận Cốt", "Năm Nhận", "Thời Hạn (Năm)", "Năm Hết Hạn", "Tình Trạng",
        "Thân Nhân", "Số Điện Thoại", "Địa Chỉ", "Ghi Chú"
    ]
    ws.append(headers)

    for i, row in enumerate(rows, start=1):
        r = _add_storage_term_info(row, year)
        ws.append([
            i,
            r['location_detail'] or '',
            r['row_position'] or '',
            r['tablet_no'] or '',
            r['name'] or '',
            r['dharma_name'] or '',
            r['received_date'] or '',
            r['received_year'] or '',
            r['storage_term_years'],
            r['storage_end_year'],
            r['renewal_status'],
            r['relative_name'] or '',
            r['relative_phone'] or '',
            r['relative_address'] or '',
            r['note'] or ''
        ])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    filename = f"Danh_Sach_Gia_Han_Cot_{year}.xlsx"
    return send_file(
        output,
        download_name=filename,
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


