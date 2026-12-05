import datetime
import io
import os
import openpyxl
from flask import Blueprint, jsonify, render_template, request, send_file
from app.database import get_db
from app.models.helpers import get_setting, parse_received_date
from app.services.excel_service import find_excel_file, import_excel, export_to_excel

bp = Blueprint('settings', __name__)

@bp.route('/api/settings', methods=['GET'])
def get_all_settings():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT key, value FROM settings")
    settings = {r['key']: r['value'] for r in c.fetchall()}
    conn.close()
    return jsonify({'success': True, 'data': settings})

@bp.route('/api/settings', methods=['POST'])
def save_settings():
    data = request.json or {}
    conn = get_db()
    c = conn.cursor()
    for k, v in data.items():
        c.execute("INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)", (k, str(v)))
    conn.commit()
    conn.close()
    return jsonify({'success': True, 'message': 'Đã lưu cấu hình'})
