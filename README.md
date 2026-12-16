# HANT v2

Webapp thu hồi nợ (Hant) đồng bộ với Google Sheet tab **MIX CHUẨN**. Giao diện giữ nguyên bản cũ.

## Có gì mới so với repo cũ
- **Không còn nhân bản hồ sơ:** Apps Script nhớ mã `tmp` của mỗi lệnh thêm khách; webapp gửi lại thì cập nhật đúng dòng cũ.
- **Giới hạn thời gian chờ 60 giây** cho mọi lần gọi Apps Script, không để treo đồng bộ.
- **Gạt trái thẻ khách (điện thoại) → Xóa hồ sơ**, có hộp xác nhận ghi tên và số tiền. Trong thẻ mở rộng có thêm nút "Xóa hồ sơ" cạnh "Xóa số thu". Xóa theo mã hồ sơ, không theo tên. Xóa xong tên khách và số thu bị xóa luôn trên Sheet; thông tin hồ sơ ghi trong Lịch sử (biểu tượng chuông).
- Tự dọn dòng "(Chưa có tên)" mồ côi; thẻ trùng mã hiển thị một lần.
- Bỏ hoàn toàn MIX 1 NEW.

## Apps Script (`apps-script/`)
- `Code.gs`: dùng chung cho HANH 2026 và MINH NGUYỆT 2026 (tìm tab theo tên `MIX CHUẨN`).
- `HANH/DinhDang_HANH.gs`: chỉ dán vào dự án của HANH (khóa định dạng, bản sao).
- Triển khai: thay toàn bộ Code.gs, chạy `kiemTraBoCuc`, rồi **Triển khai > Quản lý bản triển khai > Sửa > Phiên bản mới** (giữ nguyên link).
- Hoàn tác trong webapp chỉ có tác dụng trước khi đồng bộ (~1,2 giây); xóa hồ sơ thu sau đó cần nhập lại theo Lịch sử.

## Chạy
Mở `index.html` qua GitHub Pages (hoặc máy chủ tĩnh). Vào Cài đặt, nhập link Apps Script và mật khẩu (TOKEN trong Code.gs; nên đổi khỏi `1122`).
