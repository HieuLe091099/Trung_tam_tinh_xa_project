@echo off
chcp 65001 > nul
echo ================================================================
echo   🌸 HỆ THỐNG QUẢN LÝ NIÊN LIỄM & THỜI HẠN TRO CỐT 10 NĂM 🌸
echo                    TỊNH XÁ TRUNG TÂM
echo ================================================================
echo.
echo Đang kiểm tra cơ sở dữ liệu...
if not exist "%~dp0data\tinh_xa.db" (
    echo Chưa có cơ sở dữ liệu, đang tự động nạp từ Excel...
    python "%~dp0app\services\excel_service.py"
)

echo.
echo Đang khởi động máy chủ Web nội bộ...
echo Đang mở trình duyệt tại: http://127.0.0.1:5000
echo.

start "" http://127.0.0.1:5000

python "%~dp0run.py"

pause

