# Hệ Thống Quản Lý Báo Niên Liễm & Thời Hạn Lưu Cốt 10 Năm (Tịnh Xá Trung Tâm)

Ứng dụng Web Dashboard nội bộ offline giúp tự động hóa toàn bộ quy trình quản lý hơn **7,290** bài vị, hũ tro cốt, cảnh báo thu niên liễm hàng năm và thông báo mốc 10 năm lưu cốt.

---

## 🌟 Tính Năng Nổi Bật

### 1. 📊 Tổng Quan (Dashboard)
- Hiển thị tức thì tổng số hương linh, số lượng có SĐT / thiếu SĐT.
- Báo cáo số trường hợp đến kỳ niên liễm trong tháng hiện tại.
- Thống kê các trường hợp chạm mốc 10 năm, 20 năm, 30 năm lưu cốt.
- Thống kê số tiền niên liễm đã thu / chưa thu trong năm.
- Biểu đồ phân bổ tro cốt theo từng Tủ (Tủ 1 - 34) và Lầu (Lầu 3 - 5).

### 2. 💰 Báo Niên Liễm (Hàng Năm)
- Bộ lọc thông minh theo **Năm** (2026, 2025, 2024...), **Tháng mất / Ngày giỗ** (Tháng 1 - 12), **Vị trí Tủ / Lầu**, và **Trạng thái thu tiền**.
- Tính năng **Thu tiền nhanh**: Ghi nhận số tiền đóng, lưu vào lịch sử và sinh mã phiếu thu tự động.
- Tính năng **📋 Copy Mẫu Tin Nhắn Zalo/SMS**: Tự động điền tên hương linh, vị trí bài vị, mức phí và tên thân nhân để gửi nhanh qua Zalo/SMS.
- Tính năng **💬 Nhắn Zalo 1-Click**: Mở trực tiếp khung chat Zalo của thân nhân (`zalo.me/sdt`).
- Xuất danh sách cần thu ra file **Excel** hoặc **In danh sách gọi điện**.

### 3. ⏳ Thông Báo Mốc 10 Năm (Lưu Cốt)
- Tự động lọc các mốc quan trọng:
  - **Tròn 10 Năm**: Các trường hợp gửi cốt năm **2016**.
  - **Tròn 20 Năm**: Các trường hợp gửi cốt năm **2006**.
  - **Tròn 30 Năm**: Các trường hợp gửi cốt năm **1996**.
  - **Sắp đến hạn**: Các trường hợp gửi năm **2017** (để chuẩn bị trước 1 năm).
- Mẫu tin nhắn thông báo gia hạn & tưởng niệm 10 năm chuyên biệt.
- Xuất danh sách 10 năm ra file Excel.

### 4. 🔍 Tra Cứu & Quản Lý Toàn Bộ
- Tìm kiếm tức thì theo bất kỳ từ khóa nào: Họ tên, Pháp danh, Số điện thoại, Địa chỉ, Số Tủ, Vị trí hàng, Bài vị số.
- Chỉnh sửa và cập nhật thông tin thân nhân, số điện thoại khi gia đình liên hệ.
- Thêm mới bài vị / hũ cốt mới tiếp nhận.

### 5. 🖨️ In Phiếu Thu Tiền
- Mẫu biên nhận thu niên liễm chuẩn với logo Phật giáo, tên Tịnh Xá, số tiền, ngày giờ và phần chữ ký rõ ràng.

### 6. ⚙️ Cài Đặt Linh Hoạt
- Tùy chỉnh mức phí niên liễm mặc định (VNĐ/năm).
- Tùy chỉnh nội dung mẫu tin nhắn Zalo/SMS theo ý muốn.
- Cập nhật thông tin địa chỉ và SĐT Tịnh Xá.
- Tự động nạp và đồng bộ dữ liệu từ file Excel khi mở ứng dụng.
- Bài vị thêm mới được ghi vào sheet Excel tương ứng với vị trí Tủ/Lầu.

---

## 🚀 Hướng Dẫn Sử Dụng

### Cách 1: Chạy bằng file Batch (1-Click - Khuyên dùng)
Nhấp đúp vào file [start_app.bat](file:///c:/Users/Admin/Desktop/C_C++/quan_ly_tinh_xa/start_app.bat).
Chương trình sẽ tự động mở giao diện Web tại địa chỉ `http://127.0.0.1:5000` trên trình duyệt của bạn.

### Cách 2: Chạy qua dòng lệnh Terminal
```bash
cd quan_ly_tinh_xa
python run.py
```
Sau đó mở trình duyệt và truy cập: `http://127.0.0.1:5000`

### Cách 3: Đóng gói thành file EXE trên Windows
Chạy `build_exe.bat`. Sau khi hoàn tất, ứng dụng nằm trong thư mục `dist`:
- `TrungTamTinhXa.exe`: chương trình khởi chạy ứng dụng và tự mở trình duyệt.
- `data/`: cơ sở dữ liệu và file Excel được ứng dụng sử dụng, cần giữ cùng thư mục với EXE.

Không gửi riêng file EXE nếu cần giữ dữ liệu hiện có; dữ liệu nằm trong `dist/data`. Hãy sao lưu thư mục `data` trước khi thay thế hoặc cập nhật bản đóng gói.

---

## 📁 Cấu Trúc Thư Mục
* `run.py`: Entry point khởi chạy ứng dụng Flask.
* `config.py`: Cấu hình đường dẫn dữ liệu và log.
* `app/`: Application factory, database, services và các Blueprint API.
* `data/`: Cơ sở dữ liệu SQLite, file Excel và backup.
* `app/templates/index.html`: Giao diện Web Dashboard.
* `app/static/js/app.js`: Xử lý tương tác, tính toán, copy tin nhắn và bộ lọc.
* `app/static/css/style.css`: Giao diện tùy biến và định dạng in ấn phiếu thu.
* `start_app.bat`: Phím tắt khởi chạy nhanh trên Windows.

