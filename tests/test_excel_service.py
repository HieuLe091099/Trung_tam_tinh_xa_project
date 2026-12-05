import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

from app import database
from app.routes import spirits as spirits_routes
from app.services import excel_service
from flask import Flask


class ExcelServiceTests(unittest.TestCase):
    def test_find_excel_file_ignores_excel_lock_file(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            excel_dir = Path(temp_dir) / 'excel'
            excel_dir.mkdir()

            actual_file = excel_dir / 'DanhSachTrungTamTinhXa_2026_09_01.xlsm'
            actual_file.write_bytes(b'actual workbook')

            lock_file = excel_dir / '~$DanhSachTrungTamTinhXa_2026_09_01.xlsm'
            lock_file.write_bytes(b'lock temp')

            # Make the temp lock file newer so the old code would incorrectly select it.
            os.utime(lock_file, (time.time() + 10, time.time() + 10))

            with patch.object(excel_service, 'EXCEL_DIR', str(excel_dir)):
                selected = excel_service.find_excel_file()

            self.assertEqual(selected, str(actual_file))

    def test_import_excel_clears_received_date_when_excel_cell_is_blank(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            db_path = temp_path / 'test.db'
            workbook_path = temp_path / 'DanhSachTrungTamTinhXa_test.xlsx'

            workbook = openpyxl.Workbook()
            sheet = workbook.active
            sheet.title = 'Tu_1'
            sheet.append(['Vị Trí Hàng', 'Stt trên Bài Vị', 'Tên', 'Ngày nhận cốt'])
            sheet.append(['34.03', '5593', 'Diệp Thị Hoa', None])
            workbook.save(workbook_path)

            with patch.object(database, 'DB_PATH', str(db_path)):
                database.init_db()
                conn = database.get_db()
                conn.execute(
                    "INSERT INTO spirits (sheet, tablet_no, name, received_date, received_year, received_month, received_day) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?)",
                    ('Tu_1', '5593', 'Diệp Thị Hoa', '01/01/2025', 2025, 1, 1),
                )
                conn.commit()
                conn.close()

                with patch.object(excel_service, 'find_excel_file', return_value=str(workbook_path)):
                    excel_service.import_excel()

                conn = database.get_db()
                row = conn.execute(
                    "SELECT received_date, received_year, received_month, received_day FROM spirits WHERE name = ?",
                    ('Diệp Thị Hoa',),
                ).fetchone()
                conn.close()

            self.assertEqual(tuple(row), (None, None, None, None))

    def test_export_excel_clears_deleted_spirit_row(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            db_path = temp_path / 'test.db'
            workbook_path = temp_path / 'DanhSachTrungTamTinhXa_test.xlsx'
            backup_dir = temp_path / 'backups'

            workbook = openpyxl.Workbook()
            sheet = workbook.active
            sheet.title = 'Tu_1'
            sheet.append(['Vị Trí Hàng', 'Stt trên Bài Vị', 'Tên', 'Ghi chú'])
            sheet.append(['34.03', '5593', 'Diệp Thị Hoa', 'Cần xóa'])
            sheet.merge_cells('D2:E2')
            workbook.save(workbook_path)

            deleted = {
                'sheet': 'Tu_1',
                'tablet_no': '5593',
                'name': 'Diệp Thị Hoa',
            }

            with patch.object(database, 'DB_PATH', str(db_path)), \
                 patch.object(excel_service, 'BACKUP_DIR', str(backup_dir)), \
                 patch.object(excel_service, 'find_excel_file', return_value=str(workbook_path)):
                database.init_db()
                result = excel_service.export_to_excel([deleted])

            exported = openpyxl.load_workbook(workbook_path, data_only=True)
            exported_sheet = exported['Tu_1']
            exported_row = tuple(exported_sheet.cell(row=2, column=column).value for column in range(1, 5))
            exported.close()

            self.assertEqual(result['total_deleted'], 1)
            self.assertEqual(exported_row, (None, None, None, None))
            self.assertIn('D2:E2', {str(merged_range) for merged_range in exported_sheet.merged_cells.ranges})

    def test_export_excel_appends_new_spirit_to_its_location_sheet(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            db_path = temp_path / 'test.db'
            workbook_path = temp_path / 'DanhSachTrungTamTinhXa_test.xlsx'
            backup_dir = temp_path / 'backups'

            workbook = openpyxl.Workbook()
            cabinet = workbook.active
            cabinet.title = 'Tu_1'
            header = [
                'Vị Trí Hàng', 'Stt trên Bài Vị', 'Tên', 'Pháp Danh',
                'Ngày Tháng Năm Sinh', 'Ngày Tháng Năm Mất', 'Năm Mất (con Giáp)',
                'Ngày Mất DL', 'Tuổi Thọ', 'Ghi Chú', 'Tên Thân Nhân',
                'Số Điện Thoại Thân Nhân', 'Địa Chỉ Thân Nhân',
                'Ngày nhận cốt', 'Thời gian gửi cốt',
            ]
            cabinet.append(header)
            cabinet.append(['1.01', '1', 'Bản ghi có sẵn'])
            floor = workbook.create_sheet('Lau_3')
            floor.append(header)
            workbook.save(workbook_path)

            with patch.object(database, 'DB_PATH', str(db_path)), \
                 patch.object(excel_service, 'BACKUP_DIR', str(backup_dir)), \
                 patch.object(excel_service, 'find_excel_file', return_value=str(workbook_path)):
                database.init_db()
                conn = database.get_db()
                cursor = conn.execute(
                    "INSERT INTO spirits (sheet, location_type, location_detail, row_position, tablet_no, name, dharma_name, relative_phone) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                    ('Lau_3', 'Lầu', 'Lầu 3', '2.01', '9001', 'Hương Linh Mới', 'Pháp Danh Mới', '0900000000'),
                )
                spirit_id = cursor.lastrowid
                conn.commit()
                conn.close()

                result = excel_service.export_to_excel(append_spirit_ids=[spirit_id])

            exported = openpyxl.load_workbook(workbook_path, data_only=True)
            self.assertIsNone(exported['Tu_1']['C3'].value)
            self.assertEqual(exported['Lau_3']['A2'].value, '2.01')
            self.assertEqual(exported['Lau_3']['B2'].value, '9001')
            self.assertEqual(exported['Lau_3']['C2'].value, 'Hương Linh Mới')
            self.assertEqual(exported['Lau_3']['D2'].value, 'Pháp Danh Mới')
            self.assertEqual(exported['Lau_3']['L2'].value, '0900000000')
            exported.close()
            self.assertEqual(result['total_added'], 1)

    def test_sheet_name_for_location_maps_to_correct_excel_sheet(self):
        self.assertEqual(excel_service.sheet_name_for_location('Tủ 1'), 'Tu_1')
        self.assertEqual(excel_service.sheet_name_for_location('Lầu 3'), 'Lau_3')
        self.assertIsNone(excel_service.sheet_name_for_location('Phòng 1'))

    def test_add_spirit_saves_matching_excel_sheet_and_requests_export(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            db_path = Path(temp_dir) / 'test.db'
            app = Flask(__name__)
            app.register_blueprint(spirits_routes.bp)
            workbook_path = Path(temp_dir) / 'DanhSachTrungTamTinhXa_test.xlsx'
            workbook = openpyxl.Workbook()
            workbook.active.title = 'Lau_3'
            workbook.save(workbook_path)

            with patch.object(database, 'DB_PATH', str(db_path)), \
                 patch.object(spirits_routes, 'find_excel_file', return_value=str(workbook_path)), \
                 patch.object(spirits_routes, '_auto_sync_excel', return_value={'success': True}) as auto_sync:
                database.init_db()
                response = app.test_client().post('/api/spirit', json={
                    'name': 'Hương Linh Mới',
                    'location_detail': 'Lầu 3',
                })

                conn = database.get_db()
                row = conn.execute(
                    "SELECT sheet, location_type, location_detail FROM spirits WHERE name = ?",
                    ('Hương Linh Mới',),
                ).fetchone()
                conn.close()

            self.assertEqual(response.status_code, 200)
            self.assertEqual(tuple(row), ('Lau_3', 'Lầu', 'Lầu 3'))
            auto_sync.assert_called_once_with(append_spirit_ids=[response.get_json()['id']])

    def test_add_spirit_rejects_location_without_a_matching_excel_sheet(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            db_path = Path(temp_dir) / 'test.db'
            workbook_path = Path(temp_dir) / 'DanhSachTrungTamTinhXa_test.xlsx'
            workbook = openpyxl.Workbook()
            workbook.active.title = 'Tu_1'
            workbook.save(workbook_path)
            app = Flask(__name__)
            app.register_blueprint(spirits_routes.bp)

            with patch.object(database, 'DB_PATH', str(db_path)), \
                 patch.object(spirits_routes, 'find_excel_file', return_value=str(workbook_path)):
                database.init_db()
                response = app.test_client().post('/api/spirit', json={
                    'name': 'Hương Linh Mới',
                    'location_detail': 'Lầu 3',
                })

                conn = database.get_db()
                count = conn.execute("SELECT COUNT(*) FROM spirits").fetchone()[0]
                conn.close()

            self.assertEqual(response.status_code, 400)
            self.assertEqual(count, 0)

    def test_add_spirit_rejects_location_without_a_sheet_mapping(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            db_path = Path(temp_dir) / 'test.db'
            app = Flask(__name__)
            app.register_blueprint(spirits_routes.bp)

            with patch.object(database, 'DB_PATH', str(db_path)):
                database.init_db()
                response = app.test_client().post('/api/spirit', json={
                    'name': 'Hương Linh Mới',
                    'location_detail': 'Phòng 1',
                })

                conn = database.get_db()
                count = conn.execute("SELECT COUNT(*) FROM spirits").fetchone()[0]
                conn.close()

            self.assertEqual(response.status_code, 400)
            self.assertEqual(count, 0)


if __name__ == '__main__':
    unittest.main()
