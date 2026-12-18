# Đối chiếu hóa đơn đầu vào AMISS và EF

Web app chạy hoàn toàn trong trình duyệt: kéo thả bảng kê hóa đơn mua vào xuất từ **AMISS** (.xlsx) và từ phần mềm **EF** (.xls), app so từng hóa đơn theo 5 tiêu chí (Số HĐ, Ngày HĐ, MST, Doanh số, Thuế GTGT) và xuất báo cáo Excel 6 sheet:
Tổng hợp, Đối chiếu chi tiết, Lệch tiêu chí, Chỉ có ở AMISS, Chỉ có ở EF, Theo nhà cung cấp.

File không được gửi lên server nào.

## Cấu trúc
- `index.html`: giao diện.
- `core.js`: đọc file, chuyển font TCVN3 sang Unicode, ghép và chấm 5 tiêu chí, dựng file Excel.
- `vendor/xlsx.bundle.js`: thư viện xlsx-js-style 1.2.0 (SheetJS có định dạng ô), Apache-2.0.

## Nguyên tắc đối chiếu
- Dung sai tiền mặc định ±1đ (chỉnh được trên giao diện). Chênh lệch = AMISS − EF.
- Số HĐ so sau khi bỏ số 0 đầu. MST chỉ khác mã chi nhánh vẫn tính khớp.
- Thứ tự ghép: (1) MST + Số HĐ; (2) Số HĐ + Doanh số; (3) MST + Doanh số + Thuế (duy nhất); (4) Số HĐ + Ngày (duy nhất).
- Tự giải thích khi EF tách 1 HĐ thành nhiều dòng, hoặc AMISS tách HĐ điều chỉnh mà EF gộp vào HĐ gốc.
- Cảnh báo khi dòng tổng in sẵn không khớp tổng chi tiết, khi STT AMISS bị hụt (file bị lọc), khi 2 file khác kỳ.

## Chạy thử tại máy
Mở `index.html` bằng trình duyệt là dùng được, không cần cài đặt.
