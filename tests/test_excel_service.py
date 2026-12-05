import os
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

from app import database
from app.services import excel_service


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


if __name__ == '__main__':
    unittest.main()
