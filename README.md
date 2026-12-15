# App Quản lý An ninh

Web app cho An ninh cổng dự án theo dõi nhập, xuất vật tư thiết bị (VT-TB) theo quy trình 6 bước: giấy đủ chữ ký, chụp ảnh giấy và thùng xe, kiểm 3 bên (ANDV, Thủ kho, NTP), xe ra 1 chạm, gắn cờ bất thường, rà soát của Trưởng nhóm An toàn.

- Giao diện: `index.html` (GitHub Pages). Link QR dán ở cổng: `?da=MÃ_DỰ_ÁN`.
- Biến `API` trong `index.html` để trống thì app chạy chế độ thử (dữ liệu lưu trên máy). Dán URL Apps Script vào `API` để nối Google Sheet.
- `Code.gs`: API Google Apps Script. Script Properties: `SHEET_ID`, `FOLDER_ID`, tùy chọn `PIN_TNAT`. Chạy hàm `caiDat` một lần để tạo tab `DuAn` và `Phieu`.
- Ảnh lưu trên Google Drive theo `Dự án/Năm/Tháng`, tên file có ngày giờ, NHAP/XUAT, biển số; thư mục này đồng bộ về NAS công ty.
- Kho chỉ chứa giao diện và mã, không chứa dữ liệu.
