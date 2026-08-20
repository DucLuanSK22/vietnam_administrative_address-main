# Walkthrough - Localhost Web Application Chuyển Đổi Địa Chỉ Hành Chính Việt Nam

Dự án đã được phát triển và nâng cấp thành một **Ứng dụng Web Localhost** giao diện đẹp mắt, hỗ trợ người dùng chuyển đổi địa chỉ bằng tệp Excel hoặc tra cứu địa chỉ đơn trực quan.

---

## 🌟 Các tính năng đã hoàn thành

### 1. 🌐 Express Localhost Backend Server
- **Server File**: [server.js](file:///c:/Users/luanl/Downloads/vietnam_administrative_address-main/vietnam_administrative_address-main/server.js)
- Chạy trên địa chỉ: `http://localhost:3000`
- REST APIs:
  - `GET /api/sample-excel`: Tạo và tải về tệp Excel mẫu `mau_input_dia_chi.xlsx` có sẵn dữ liệu mẫu thực tế.
  - `POST /api/parse-excel-headers`: Đọc file Excel upload, trích xuất danh sách sheet và tự động nhận diện cột địa chỉ.
  - `POST /api/convert-excel-json`: Đọc dữ liệu Excel, chuyển đổi địa chỉ hàng loạt, tính toán thống kê (Tổng số dòng, Khớp hoàn toàn, Nghi vấn, Không tìm thấy) và trả về JSON cho màn hình xem trước.
  - `POST /api/export-excel-download`: Đóng gói dữ liệu đã chuyển đổi thành tệp `.xlsx` và trả về cho trình duyệt tự động tải xuống.
  - `POST /api/convert-single`: Chuyển đổi một chuỗi địa chỉ đơn tức thì.

### 2. 🎨 Giao diện Web Client trực quan (Dark/Glassmorphism Theme)
- **HTML**: [public/index.html](file:///c:/Users/luanl/Downloads/vietnam_administrative_address-main/vietnam_administrative_address-main/public/index.html)
- **CSS**: [public/style.css](file:///c:/Users/luanl/Downloads/vietnam_administrative_address-main/vietnam_administrative_address-main/public/style.css)
- **Javascript Client**: [public/app.js](file:///c:/Users/luanl/Downloads/vietnam_administrative_address-main/vietnam_administrative_address-main/public/app.js)

#### Tính năng UI nổi bật:
- **Khu vực Kéo & Thả (Drag & Drop)** tệp Excel mượt mà.
- **Nút "Tải tệp Excel mẫu"**: Cho phép tải ngay file mẫu `.xlsx` chuẩn để thử nghiệm.
- **Tùy chỉnh linh hoạt**: Chọn Sheet, chọn Cột chứa địa chỉ, cấu hình chế độ xử lý nhiều kết quả (`first`/`all`).
- **Dashboard Thống kê & Bảng Live Preview**:
  - Đếm tổng số dòng, số dòng khớp, nghi vấn và không tìm thấy.
  - Bộ lọc trạng thái (Tất cả / Khớp hoàn toàn / Nghi vấn / Không khớp) & Ô tìm kiếm thời gian thực.
- **Nút "Tải file Excel kết quả"**: Xuất file Excel đã bổ sung các cột địa chỉ mới, số nhà/đường, độ tin cậy (`%`) và ghi chú phương án sáp nhập.
- **Tab Tra cứu Địa chỉ Đơn**: Tra cứu nhanh chuỗi địa chỉ bất kỳ, hiển thị thanh độ tin cậy (Confidence Gauge Bar), chi tiết các candidate sáp nhập và viewer JSON response.

---

## 🧪 Kết quả Kiểm thử & Xác minh

1. **Khởi chạy Server**:
   - Chạy lệnh `npm start` hoặc `node server.js`
   - Log thông báo: `🚀 Server Localhost đã khởi động tại: http://localhost:3000`
2. **Kiểm tra API Tải File Mẫu (`/api/sample-excel`)**:
   - HTTP Status: `200 OK`
   - Content-Type: `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`
   - Content-Disposition: `attachment; filename="mau_input_dia_chi.xlsx"`
3. **Kiểm tra API Chuyển đổi (`/api/convert-single`)**:
   - Đã thử nghiệm thành công với các chuỗi địa chỉ ở TP.HCM, Hà Nội, Hải Phòng, Hải Dương, Đà Nẵng...
