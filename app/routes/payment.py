import datetime
import io
import os
import openpyxl
from flask import Blueprint, jsonify, render_template, request, send_file
from app.database import get_db
from app.models.helpers import get_setting, parse_received_date
from app.services.excel_service import find_excel_file, import_excel, export_to_excel

bp = Blueprint('payment', __name__)

@bp.route('/api/payment', methods=['POST'])
def add_payment():
    data = request.json or {}
    spirit_id = data.get('spirit_id')
    year = int(data.get('year', datetime.datetime.now().year))
    amount = float(data.get('amount', 100000))
    payment_date = data.get('payment_date', datetime.datetime.now().strftime('%Y-%m-%d %H:%M'))
    payer_name = data.get('payer_name', '')
    payer_phone = data.get('payer_phone', '')
    receipt_no = data.get('receipt_no', f"PT-{year}-{datetime.datetime.now().strftime('%m%d%H%M%S')}")
    note = data.get('note', '')

    if not spirit_id:
        return jsonify({'success': False, 'message': 'Thiếu ID hương linh'}), 400

    conn = get_db()
    c = conn.cursor()
    c.execute("""
        INSERT INTO fees_payment (spirit_id, year, amount, payment_date, payer_name, payer_phone, receipt_no, note)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    """, (spirit_id, year, amount, payment_date, payer_name, payer_phone, receipt_no, note))
    conn.commit()
    conn.close()

    return jsonify({
        'success': True,
        'message': f'Đã ghi nhận đóng niên liễm năm {year} thành công',
        'receipt_no': receipt_no
    })

@bp.route('/api/payment/<int:payment_id>', methods=['DELETE'])
def delete_payment(payment_id):
    conn = get_db()
    c = conn.cursor()
    c.execute("DELETE FROM fees_payment WHERE id = ?", (payment_id,))
    conn.commit()
    conn.close()
    return jsonify({'success': True, 'message': 'Đã xóa phiếu thu'})
