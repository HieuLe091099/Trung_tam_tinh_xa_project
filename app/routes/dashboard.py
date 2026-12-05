import datetime
import io
import os
import openpyxl
from flask import Blueprint, jsonify, render_template, request, send_file
from app.database import get_db
from app.models.helpers import get_setting, parse_received_date
from app.services.excel_service import find_excel_file, import_excel, export_to_excel

bp = Blueprint('dashboard', __name__)

@bp.route('/api/stats', methods=['GET'])
def get_stats():
    conn = get_db()
    c = conn.cursor()

    current_year = int(get_setting('current_year', datetime.datetime.now().year))
    current_month = datetime.datetime.now().month

    # Total spirits
    c.execute("SELECT COUNT(*) as cnt FROM spirits")
    total_spirits = c.fetchone()['cnt']

    # With phone / without phone
    c.execute("SELECT COUNT(*) as cnt FROM spirits WHERE relative_phone IS NOT NULL AND TRIM(relative_phone) != ''")
    with_phone = c.fetchone()['cnt']
    without_phone = total_spirits - with_phone

    # Due this month
    c.execute("SELECT COUNT(*) as cnt FROM spirits WHERE extracted_month = ?", (current_month,))
    due_this_month = c.fetchone()['cnt']

    # Only complete storage records count toward milestones.
    c.execute("""
        SELECT 
            SUM(CASE WHEN storage_end_year = ? THEN 1 ELSE 0 END) as milestone_10,
            SUM(CASE WHEN (? - received_year) = 20 THEN 1 ELSE 0 END) as milestone_20,
            SUM(CASE WHEN (? - received_year) = 30 THEN 1 ELSE 0 END) as milestone_30,
            SUM(CASE WHEN (? - received_year) >= 10 AND (? - received_year) % 10 = 0 THEN 1 ELSE 0 END) as milestone_all_10,
            SUM(CASE WHEN storage_end_year = ? + 1 THEN 1 ELSE 0 END) as upcoming_10
        FROM spirits
        WHERE received_date IS NOT NULL AND TRIM(received_date) != ''
          AND received_year IS NOT NULL AND received_year > 1900
          AND storage_end_year IS NOT NULL
    """, (current_year, current_year, current_year, current_year, current_year, current_year))
    milestone_row = c.fetchone()
    milestones = {
        '10_years': milestone_row['milestone_10'] or 0,
        '20_years': milestone_row['milestone_20'] or 0,
        '30_years': milestone_row['milestone_30'] or 0,
        'all_10': milestone_row['milestone_all_10'] or 0,
        'upcoming_10': milestone_row['upcoming_10'] or 0
    }

    c.execute("""
        SELECT COUNT(*) as cnt
        FROM spirits
        WHERE received_date IS NOT NULL AND TRIM(received_date) != ''
          AND received_year IS NOT NULL AND received_year > 1900
          AND storage_end_year IS NOT NULL
          AND storage_end_year >= received_year
          AND storage_end_year <= ?
    """, (current_year + 1,))
    renewal_reminders = c.fetchone()['cnt']

    # Count spirits with received_date
    c.execute("SELECT COUNT(*) as cnt FROM spirits WHERE received_date IS NOT NULL AND TRIM(received_date) != ''")
    with_received_date = c.fetchone()['cnt']

    # Location distribution
    c.execute("SELECT location_detail, COUNT(*) as cnt FROM spirits GROUP BY location_detail ORDER BY cnt DESC LIMIT 15")
    loc_rows = c.fetchall()
    by_location = [{'location': r['location_detail'], 'count': r['cnt']} for r in loc_rows]

    # Distinct locations for filter dropdowns
    c.execute("SELECT DISTINCT location_detail FROM spirits WHERE location_detail IS NOT NULL AND location_detail != '' ORDER BY location_detail")
    all_locations = [r['location_detail'] for r in c.fetchall()]

    conn.close()

    return jsonify({
        'success': True,
        'current_year': current_year,
        'current_month': current_month,
        'total_spirits': total_spirits,
        'with_phone': with_phone,
        'without_phone': without_phone,
        'with_received_date': with_received_date,
        'due_this_month': due_this_month,
        'renewal_reminders': renewal_reminders,
        'milestones': milestones,
        'by_location': by_location,
        'all_locations': all_locations
    })
