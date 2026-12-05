import datetime
import io
import os
import openpyxl
from flask import Blueprint, jsonify, render_template, request, send_file
from app.database import get_db
from app.models.helpers import get_setting, parse_received_date
from app.services.excel_service import find_excel_file, import_excel, export_to_excel

bp = Blueprint('milestones', __name__)

@bp.route('/api/milestones', methods=['GET'])
def get_milestones():
    conn = get_db()
    c = conn.cursor()

    current_year = int(get_setting('current_year', 2026))
    milestone_type = request.args.get('type', '10') # '10', '20', '30', 'all_10', 'upcoming'
    location = request.args.get('location', '')
    search = request.args.get('search', '').strip()
    page = int(request.args.get('page', 1))
    limit = int(request.args.get('limit', 50))
    offset = (page - 1) * limit

    query = """
         SELECT *, received_year as effective_year,
             storage_end_year as effective_end_year
        FROM spirits 
         WHERE received_date IS NOT NULL AND TRIM(received_date) != ''
           AND received_year IS NOT NULL AND received_year > 1900
           AND storage_end_year IS NOT NULL
    """
    params = []

    if milestone_type == '10':
        query += " AND storage_end_year = ?"
        params.append(current_year)
    elif milestone_type == '20':
        query += f" AND ({current_year} - received_year) = 20"
    elif milestone_type == '30':
        query += f" AND ({current_year} - received_year) = 30"
    elif milestone_type == 'all_10':
        query += f" AND ({current_year} - received_year) >= 10 AND ({current_year} - received_year) % 10 = 0"
    elif milestone_type == 'upcoming':
        query += " AND storage_end_year = ?"
        params.append(current_year + 1)

    if location and location != 'all':
        query += " AND location_detail = ?"
        params.append(location)

    if search:
        search_like = f"%{search}%"
        query += """ AND (
            name LIKE ? OR dharma_name LIKE ? OR relative_name LIKE ? 
            OR relative_phone LIKE ? OR tablet_no LIKE ? OR row_position LIKE ? OR received_date LIKE ?
        )"""
        params.extend([search_like]*7)

    # Count
    count_query = f"SELECT COUNT(*) as cnt FROM ({query})"
    c.execute(count_query, params)
    total_count = c.fetchone()['cnt']

    # Fetch rows
    query += " ORDER BY effective_year DESC, location_detail, tablet_no LIMIT ? OFFSET ?"
    params.extend([limit, offset])

    c.execute(query, params)
    rows = c.fetchall()

    results = []
    for r in rows:
        item = dict(r)
        eff_year = item.get('effective_year')
        item['effective_year'] = eff_year
        item['milestone_years'] = current_year - eff_year if eff_year else 0
        item['has_received_date'] = bool(item.get('received_date') and str(item.get('received_date')).strip())
        results.append(item)

    conn.close()

    return jsonify({
        'success': True,
        'current_year': current_year,
        'milestone_type': milestone_type,
        'page': page,
        'limit': limit,
        'total': total_count,
        'total_pages': (total_count + limit - 1) // limit if limit > 0 else 1,
        'data': results
    })


@bp.route('/api/export/milestones', methods=['GET'])
def export_milestones():
    current_year = int(get_setting('current_year', 2026))
    milestone_type = request.args.get('type', '10')
    location = request.args.get('location', '')

    conn = get_db()
    c = conn.cursor()

    query = """
                 SELECT *, received_year as effective_year,
                         storage_end_year as effective_end_year
        FROM spirits 
                WHERE received_date IS NOT NULL AND TRIM(received_date) != ''
                    AND received_year IS NOT NULL AND received_year > 1900
                    AND storage_end_year IS NOT NULL
    """
    params = []

    if milestone_type == '10':
        query += " AND storage_end_year = ?"
        params.append(current_year)
    elif milestone_type == '20':
        query += f" AND ({current_year} - received_year) = 20"
    elif milestone_type == '30':
        query += f" AND ({current_year} - received_year) = 30"
    elif milestone_type == 'all_10':
        query += f" AND ({current_year} - received_year) >= 10 AND ({current_year} - received_year) % 10 = 0"
    elif milestone_type == 'upcoming':
        query += " AND storage_end_year = ?"
        params.append(current_year + 1)

    if location and location != 'all':
        query += " AND location_detail = ?"
        params.append(location)

    query += " ORDER BY effective_year DESC, location_detail, tablet_no"
    c.execute(query, params)
    rows = c.fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Má»‘c 10 NÄƒm ({current_year})"

    headers = [
        "STT", "Vá»‹ TrÃ­", "HÃ ng", "STT BÃ i Vá»‹", "Há» TÃªn HÆ°Æ¡ng Linh", "PhÃ¡p Danh",
        "NgÃ y Nháº­n Cá»‘t", "NÄƒm Báº¯t Äáº§u LÆ°u Cá»‘t", "NÄƒm Háº¿t Háº¡n Gá»­i Cá»‘t", "Sá»‘ NÄƒm ÄÃ£ LÆ°u", "NgÃ y Máº¥t Ã‚L", "NgÃ y Máº¥t DL",
        "ThÃ¢n NhÃ¢n", "Sá»‘ Äiá»‡n Thoáº¡i", "Äá»‹a Chá»‰", "Ghi ChÃº"
    ]
    ws.append(headers)

    for i, r in enumerate(rows, start=1):
        eff_year = r['received_year']
        elapsed = current_year - eff_year if eff_year else ''
        ws.append([
            i,
            r['location_detail'] or '',
            r['row_position'] or '',
            r['tablet_no'] or '',
            r['name'] or '',
            r['dharma_name'] or '',
            r['received_date'] or '',
            eff_year or '',
            r['effective_end_year'] or '',
            f"{elapsed} nÄƒm" if elapsed else '',
            r['death_date_lunar'] or '',
            r['death_date_solar'] or '',
            r['relative_name'] or '',
            r['relative_phone'] or '',
            r['relative_address'] or '',
            r['note'] or ''
        ])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    filename = f"Danh_Sach_Moc_10_Nam_{current_year}.xlsx"
    return send_file(
        output,
        download_name=filename,
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

if __name__ == '__main__':
    print("=" * 60)
    print("ðŸŒ¸ Há»† THá»NG QUáº¢N LÃ NIÃŠN LIá»„M & THá»œI Háº N LÆ¯U Cá»T Tá»ŠNH XÃ ðŸŒ¸")
    print("ðŸš€ MÃ¡y chá»§ Ä‘ang khá»Ÿi Ä‘á»™ng táº¡i: http://127.0.0.1:5000")
    print("=" * 60)
    app.run(host='0.0.0.0', port=5000, debug=True)

