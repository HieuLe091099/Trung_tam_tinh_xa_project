import datetime
import io
import os
import openpyxl
from flask import Blueprint, jsonify, render_template, request, send_file
from app.database import get_db
from app.models.helpers import get_setting, parse_received_date
from app.services.excel_service import find_excel_file, import_excel, export_to_excel

bp = Blueprint('excel_sync', __name__)

@bp.route('/api/excel-info', methods=['GET'])
def get_excel_info():
    try:
        excel_path = find_excel_file()
        if os.path.exists(excel_path):
            mtime = datetime.datetime.fromtimestamp(os.path.getmtime(excel_path)).strftime('%d/%m/%Y %H:%M:%S')
            size_kb = round(os.path.getsize(excel_path) / 1024, 1)
            return jsonify({
                'success': True,
                'exists': True,
                'file_name': os.path.basename(excel_path),
                'file_path': excel_path,
                'modified_time': mtime,
                'size_kb': size_kb
            })
        return jsonify({'success': True, 'exists': False, 'message': 'Không tìm thấy file Excel trong thư mục'})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@bp.route('/api/sync-excel', methods=['POST'])
def sync_excel():
    try:
        result = import_excel()
        inserted = result.get('inserted', 0)
        updated = result.get('updated', 0)
        msg = (
            f"Đồng bộ thành công từ file {result['file_name']}! "
            f"Tổng {result['total_imported']:,} bài vị "
            f"(+{inserted:,} thêm mới, ~{updated:,} cập nhật). "
            f"Có {result['with_received_date']:,} hồ sơ có Ngày nhận cốt."
        )
        return jsonify({'success': True, 'message': msg, 'data': result})
    except Exception as e:
        return jsonify({
            'success': False,
            'message': f"Lỗi khi nạp dữ liệu Excel: {str(e)}"
        }), 500

@bp.route('/api/export-to-excel', methods=['POST'])
def export_to_excel_route():
    """Ghi ngược toàn bộ dữ liệu từ DB ra file Excel gốc (có backup tự động)."""
    try:
        result = export_to_excel()
        msg = (
            f"Đã ghi ngược {result['total_updated']:,} bản ghi ra file {result['file_name']}! "
            f"(Backup: {os.path.basename(result['backup_path'])})"
        )
        if result['skipped_no_sheet']:
            msg += f" | {result['skipped_no_sheet']} bản ghi thêm mới từ giao diện được bỏ qua (chưa có trong Excel)."
        if result['total_not_found']:
            msg += f" | Không tìm thấy hàng tương ứng: {result['total_not_found']}."
        return jsonify({'success': True, 'message': msg, 'data': result})
    except PermissionError as e:
        return jsonify({'success': False, 'message': str(e)}), 409
    except Exception as e:
        return jsonify({'success': False, 'message': f"Lỗi khi ghi ra Excel: {str(e)}"}), 500
