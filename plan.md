# Kế Hoạch Tái Cấu Trúc Project

## Mục tiêu

Chuyển từ **flat structure** sang **Flask Application Factory Pattern** — tổ chức rõ ràng, dễ bảo trì, không phá vỡ chức năng đang chạy.

> [!IMPORTANT]
> Tất cả API endpoints, URL và chức năng **giữ nguyên 100%** — chỉ tái tổ chức code, không thay đổi logic nghiệp vụ.

---

## Cấu trúc mới

```
quan_ly_tinh_xa/
│
├── run.py                          ← [MỚI] Entry point (thay app.py)
├── config.py                       ← [MỚI] Cấu hình tập trung
├── start_app.bat                   ← [CẬP NHẬT] Trỏ sang run.py
├── requirements.txt                ← Giữ nguyên
│
├── app/                            ← [MỚI] Application package
│   ├── __init__.py                 ← Application Factory create_app()
│   ├── database.py                 ← Move từ root
│   │
│   ├── models/                     ← [MỚI] Tầng SQL query
│   │   ├── __init__.py
│   │   └── helpers.py              ← parse_received_date, get_setting, set_setting
│   │
│   ├── routes/                     ← [MỚI] Blueprints tách từ app.py
│   │   ├── __init__.py
│   │   ├── main.py                 ← Route / (index)
│   │   ├── dashboard.py            ← /api/stats
│   │   ├── spirits.py              ← /api/spirits, /api/spirit/<id> (GET/POST), /api/spirit (POST)
│   │   ├── nien_liem.py            ← /api/nien-liem, /api/export/nien-liem
│   │   ├── milestones.py           ← /api/milestones, /api/export/milestones
│   │   ├── payment.py              ← /api/payment (POST/DELETE)
│   │   ├── settings.py             ← /api/settings (GET/POST)
│   │   └── excel_sync.py           ← /api/excel-info, /api/sync-excel, /api/export-to-excel
│   │
│   ├── services/                   ← [MỚI] Business logic / ETL
│   │   ├── __init__.py
│   │   └── excel_service.py        ← Move từ import_data.py
│   │
│   ├── static/                     ← Move từ static/
│   │   ├── js/
│   │   │   └── app.js
│   │   └── css/
│   │       └── style.css
│   │
│   └── templates/                  ← Move từ templates/
│       └── index.html
│
├── data/                           ← [MỚI] Dữ liệu tách khỏi code
│   ├── tinh_xa.db                  ← Move từ root
│   ├── excel/
│   │   └── DanhSachTrungTamTinhXa_2026_09_01.xlsm   ← Move
│   └── backup_excel/               ← Backup tự động
│
└── logs/                           ← [MỚI]
    └── app.log
```

---

## Proposed Changes

### Component 1: Entry point & Config

#### [NEW] `run.py`
- 5 dòng: import `create_app`, chạy server

#### [NEW] `config.py`
- Tập trung: `DB_PATH`, `EXCEL_DIR`, `DATA_DIR`, `LOG_FILE`, `DEBUG`

#### [DELETE] `app.py` (root)
- Toàn bộ nội dung được phân phối vào `app/routes/`

---

### Component 2: Application Factory

#### [NEW] `app/__init__.py`
- Hàm `create_app()`: tạo Flask app, đăng ký tất cả blueprints, gọi `init_db()`

#### [MODIFY → MOVE] `database.py` → `app/database.py`
- Cập nhật `DB_PATH` lấy từ `config.py`

---

### Component 3: Models (Helpers layer)

#### [NEW] `app/models/helpers.py`
- Move `parse_received_date()`, `get_setting()`, `set_setting()` từ `app.py`
- Dùng chung cho tất cả routes

---

### Component 4: Routes (Blueprints)

#### [NEW] `app/routes/main.py`
- Blueprint `main_bp`: route `/`

#### [NEW] `app/routes/dashboard.py`
- Blueprint `dashboard_bp`: `/api/stats`

#### [NEW] `app/routes/spirits.py`
- Blueprint `spirits_bp`: `/api/spirits`, `/api/spirit/<id>`, `/api/spirit`

#### [NEW] `app/routes/nien_liem.py`
- Blueprint `nien_liem_bp`: `/api/nien-liem`, `/api/export/nien-liem`

#### [NEW] `app/routes/milestones.py`
- Blueprint `milestones_bp`: `/api/milestones`, `/api/export/milestones`

#### [NEW] `app/routes/payment.py`
- Blueprint `payment_bp`: `/api/payment`, `/api/payment/<id>`

#### [NEW] `app/routes/settings.py`
- Blueprint `settings_bp`: `/api/settings`

#### [NEW] `app/routes/excel_sync.py`
- Blueprint `excel_bp`: `/api/excel-info`, `/api/sync-excel`, `/api/export-to-excel`

---

### Component 5: Services

#### [MOVE] `import_data.py` → `app/services/excel_service.py`
- Giữ nguyên toàn bộ logic `import_excel()` và `export_to_excel()`
- Cập nhật đường dẫn Excel theo `config.py`

---

### Component 6: Data & Static files

- Move `tinh_xa.db` → `data/tinh_xa.db`
- Move `DanhSachTrungTamTinhXa*.xlsm` → `data/excel/`
- Move `static/` → `app/static/` (Flask tự phát hiện)
- Move `templates/` → `app/templates/` (Flask tự phát hiện)
- **Cập nhật** `start_app.bat` trỏ sang `run.py`

---

## Verification Plan

### Automated Tests
```bash
python -m py_compile run.py
python -m py_compile config.py
python -c "from app import create_app; app = create_app(); print('OK')"
```

### Manual Verification
1. Chạy `python run.py` → server khởi động bình thường
2. Mở `http://127.0.0.1:5000` → Dashboard hiển thị đúng số liệu
3. Test "Đồng Bộ Excel" → sync thành công
4. Test "Ghi Ra Excel" → ghi ngược thành công
5. Test "Tra Cứu", "Niên Liễm", "Mốc 10 Năm" → hoạt động đúng
6. Nhấp đúp `start_app.bat` → chạy bình thường

> [!WARNING]
> Sau khi tái cấu trúc, file `app.py` gốc và `import_data.py` ở root sẽ bị **xóa**. Backup sẽ được tạo trước khi xóa.
