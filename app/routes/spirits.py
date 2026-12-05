import datetime
import io
import os
import openpyxl
from flask import Blueprint, jsonify, render_template, request, send_file
from app.database import get_db
from app.models.helpers import get_setting, parse_received_date
from app.services.excel_service import find_excel_file, import_excel, export_to_excel

bp = Blueprint('spirits', __name__)


def _auto_sync_excel(deleted_spirits=None):
    try:
        result = export_to_excel(deleted_spirits)
        warnings = []
        if result['total_not_found']:
            warnings.append(f"{result['total_not_found']} bản ghi trong cơ sở dữ liệu không tìm thấy dòng Excel tương ứng")
        if result['skipped_no_sheet']:
            warnings.append(f"{result['skipped_no_sheet']} bản ghi mới không có sheet Excel nguồn")
        deleted_count = result.get('total_deleted', 0)
        message = f"Đồng bộ Excel tự động đã cập nhật {result['total_updated']} bản ghi"
        if deleted_count:
            message += f" và đã xóa {deleted_count} bản ghi"
        message += '.'
        if warnings:
            message += ' ' + '; '.join(warnings) + '.'
        return {'success': not warnings, 'message': message}
    except Exception as e:
        return {'success': False, 'message': f"Đồng bộ Excel tự động thất bại: {e}"}


@bp.route('/api/spirits', methods=['GET'])
def get_spirits():
    conn = get_db()
    c = conn.cursor()

    search = request.args.get('search', '').strip()
    location = request.args.get('location', '')
    page = int(request.args.get('page', 1))
    limit = int(request.args.get('limit', 50))
    offset = (page - 1) * limit

    query = "SELECT * FROM spirits WHERE 1=1"
    params = []

    if location and location != 'all':
        query += " AND location_detail = ?"
        params.append(location)

    if search:
        search_like = f"%{search}%"
        query += """ AND (
            name LIKE ? OR dharma_name LIKE ? OR relative_name LIKE ? 
            OR relative_phone LIKE ? OR tablet_no LIKE ? OR row_position LIKE ? OR note LIKE ? OR relative_address LIKE ?
        )"""
        params.extend([search_like]*8)

    # Count
    c.execute(f"SELECT COUNT(*) as cnt FROM ({query})", params)
    total_count = c.fetchone()['cnt']

    query += " ORDER BY location_detail, row_position, tablet_no LIMIT ? OFFSET ?"
    params.extend([limit, offset])

    c.execute(query, params)
    rows = [dict(r) for r in c.fetchall()]
    conn.close()

    return jsonify({
        'success': True,
        'page': page,
        'limit': limit,
        'total': total_count,
        'total_pages': (total_count + limit - 1) // limit if limit > 0 else 1,
        'data': rows
    })

@bp.route('/api/spirit/<int:spirit_id>', methods=['GET'])
def get_spirit_detail(spirit_id):
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM spirits WHERE id = ?", (spirit_id,))
    spirit = c.fetchone()
    if not spirit:
        conn.close()
        return jsonify({'success': False, 'message': 'Không tìm thấy hương linh'}), 404

    c.execute("SELECT * FROM fees_payment WHERE spirit_id = ? ORDER BY year DESC", (spirit_id,))
    payments = [dict(p) for p in c.fetchall()]
    conn.close()

    res = dict(spirit)
    res['payments'] = payments
    return jsonify({'success': True, 'data': res})

@bp.route('/api/spirit/<int:spirit_id>', methods=['POST'])
def update_spirit(spirit_id):
    data = request.json or {}
    conn = get_db()
    c = conn.cursor()

    rec_date_raw = data.get('received_date')
    rec_year, rec_month, rec_day, formatted_rec_date = parse_received_date(rec_date_raw)
    storage_end_year, _, _, _ = parse_received_date(data.get('storage_end_year'))

    c.execute("""
        UPDATE spirits SET
            name = COALESCE(?, name),
            dharma_name = ?,
            relative_name = ?,
            relative_phone = ?,
            relative_address = ?,
            death_date_lunar = ?,
            death_date_solar = ?,
            death_zodiac = ?,
            birth_date = ?,
            extracted_year = ?,
            extracted_month = ?,
            extracted_day = ?,
            received_date = ?,
            received_year = ?,
            received_month = ?,
            received_day = ?,
            storage_end_year = ?,
            age = ?,
            note = ?,
            location_detail = COALESCE(?, location_detail),
            row_position = ?,
            shelf = ?,
            tablet_no = ?,
            updated_at = CURRENT_TIMESTAMP
        WHERE id = ?
    """, (
        data.get('name'),
        data.get('dharma_name', ''),
        data.get('relative_name', ''),
        data.get('relative_phone', ''),
        data.get('relative_address', ''),
        data.get('death_date_lunar', ''),
        data.get('death_date_solar', ''),
        data.get('death_zodiac', ''),
        data.get('birth_date', ''),
        data.get('extracted_year'),
        data.get('extracted_month'),
        data.get('extracted_day'),
        formatted_rec_date,
        rec_year,
        rec_month,
        rec_day,
        storage_end_year,
        data.get('age', ''),
        data.get('note', ''),
        data.get('location_detail'),
        data.get('row_position', ''),
        data.get('shelf', ''),
        data.get('tablet_no', ''),
        spirit_id
    ))
    conn.commit()
    conn.close()
    return jsonify({
        'success': True,
        'message': 'Cập nhật thành công',
        'excel_sync': _auto_sync_excel()
    })

@bp.route('/api/spirit/<int:spirit_id>', methods=['DELETE'])
def delete_spirit(spirit_id):
    conn = get_db()
    c = conn.cursor()

    c.execute("SELECT * FROM spirits WHERE id = ?", (spirit_id,))
    spirit = c.fetchone()
    if not spirit:
        conn.close()
        return jsonify({'success': False, 'message': 'Không tìm thấy hương linh'}), 404

    c.execute("DELETE FROM fees_payment WHERE spirit_id = ?", (spirit_id,))
    c.execute("DELETE FROM spirits WHERE id = ?", (spirit_id,))
    conn.commit()
    conn.close()

    deleted_spirit = dict(spirit)
    return jsonify({
        'success': True,
        'message': f"Đã xóa hương linh '{spirit['name']}' khỏi cơ sở dữ liệu",
        'excel_sync': _auto_sync_excel([deleted_spirit])
    })

@bp.route('/api/spirit', methods=['POST'])
def add_spirit():
    data = request.json or {}
    name = data.get('name', '').strip()
    if not name:
        return jsonify({'success': False, 'message': 'Tên hương linh không được để trống'}), 400

    rec_date_raw = data.get('received_date')
    rec_year, rec_month, rec_day, formatted_rec_date = parse_received_date(rec_date_raw)
    storage_end_year, _, _, _ = parse_received_date(data.get('storage_end_year'))

    conn = get_db()
    c = conn.cursor()
    c.execute("""
        INSERT INTO spirits (
            name, dharma_name, location_type, location_detail, row_position, shelf, tablet_no,
            birth_date, death_date_lunar, death_zodiac, death_date_solar, extracted_year,
            extracted_month, extracted_day, received_date, received_year, received_month, received_day, storage_end_year,
            age, relative_name, relative_phone, relative_address, note
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        name,
        data.get('dharma_name', ''),
        data.get('location_type', 'Tủ'),
        data.get('location_detail', 'Tủ 1'),
        data.get('row_position', ''),
        data.get('shelf', ''),
        data.get('tablet_no', ''),
        data.get('birth_date', ''),
        data.get('death_date_lunar', ''),
        data.get('death_zodiac', ''),
        data.get('death_date_solar', ''),
        data.get('extracted_year'),
        data.get('extracted_month'),
        data.get('extracted_day'),
        formatted_rec_date,
        rec_year,
        rec_month,
        rec_day,
        storage_end_year,
        data.get('age', ''),
        data.get('relative_name', ''),
        data.get('relative_phone', ''),
        data.get('relative_address', ''),
        data.get('note', '')
    ))
    new_id = c.lastrowid
    conn.commit()
    conn.close()
    return jsonify({
        'success': True,
        'message': 'Thêm mới thành công',
        'id': new_id,
        'excel_sync': _auto_sync_excel()
    })
