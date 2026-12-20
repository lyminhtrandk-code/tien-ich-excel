# Tiện ích Excel

Add-in Excel miễn phí, mã nguồn mở, giúp xử lý dữ liệu tiếng Việt. Sau khi cài, Ribbon có thêm thẻ **Tiện ích Excel** với 35 công cụ:

| Nhóm | Công cụ |
|---|---|
| Tiếng Việt | Sắp xếp theo thứ tự tiếng Việt (hộp thoại: 2 cột khoá, Tên → Họ → Chữ lót / Tên → Chữ lót → Họ / cả ô / cột số, dòng tiêu đề, thứ tự dấu thanh), đổi kiểu chữ (HOA, thường, Hoa Đầu Từ, Hoa đầu câu), xoá dấu, chuẩn hoá dữ liệu, tách họ tên, gộp cột, chuyển Unicode tổ hợp sang dựng sẵn |
| Hàm | `=DOCSO()`, `=TINHTHOIGIAN()`, `=KHONGDAU()`, chèn dòng "Ngày … tháng … năm …" |
| Dữ liệu | Xoá dòng trống hoặc theo điều kiện, tô màu và xoá giá trị trùng, so sánh hai danh sách, tô màu xen kẽ, đánh số thứ tự, hoán đổi hai cột, bật/tắt đường lưới, thống kê vùng chọn |
| Workbook | Gộp nhiều file, gộp nhiều sheet, tách mỗi sheet thành file, xuất PDF, ẩn/hiện/sắp xếp/xoá sheet trống, lưu tất cả, đóng tất cả |

## Cài đặt

**Cách nhanh (tự động):** tải [`dist/TienIchExcel-Setup.exe`](dist/TienIchExcel-Setup.exe), bấm đúp rồi bấm OK. Bộ cài chép add-in vào `%APPDATA%\Microsoft\AddIns`, bỏ chặn file và bật add-in trong Excel. Nếu Windows hiện “Windows protected your PC”, bấm **More info → Run anyway** (bộ cài chưa có chữ ký số).

**Cài thủ công:**
1. Tải [`dist/TienIchExcel.xlam`](dist/TienIchExcel.xlam) và lưu vào một thư mục cố định.
2. Nhấp phải vào file, chọn **Properties**, tích **Unblock**, rồi bấm OK.
3. Trong Excel, vào **File → Options → Add-ins → Manage: Excel Add-ins → Go… → Browse…**, chọn file vừa tải, rồi bấm OK. Đừng bấm đúp vào file .xlam, vì Excel sẽ báo lỗi Protected View.

Yêu cầu Excel 2010 trở lên trên Windows, bản 32-bit hoặc 64-bit.

## Hàm

```
=DOCSO(1250000)              -> Một triệu hai trăm năm mươi nghìn đồng
=DOCSO(25; "học sinh")       -> Hai mươi lăm học sinh
=KHONGDAU("Đặng Thị Hường")  -> Dang Thi Huong
=TINHTHOIGIAN(B2)            -> 12 năm 3 tháng 5 ngày (từ B2 đến hôm nay)
=TINHTHOIGIAN(B2; C2)        -> khoảng thời gian giữa hai ngày
```

## Cấu trúc mã nguồn

```
src/vba/        Mã VBA (UTF-8, đọc và sửa được tiếng Việt)
src/ribbon/     customUI14.xml: giao diện thẻ Ribbon
build/build.ps1 Đóng gói thành dist/TienIchExcel.xlam
build/build-setup.ps1  Tạo bộ cài dist/TienIchExcel-Setup.exe
installer/      Script mà bộ cài chạy (install.ps1)
site/           Trang giới thiệu (triển khai trên Vercel)
```

Trình soạn VBA chỉ hiểu mã ANSI. Vì vậy, khi đóng gói, `build.ps1` tự đổi mọi chuỗi có tiếng Việt thành `U("\uXXXX…")`. Hàm `U()` trong `modCommon` giải mã các chuỗi này lúc chạy.

### Đóng gói lại sau khi sửa mã

Cần Excel trên Windows. Chạy lệnh:

```powershell
powershell -ExecutionPolicy Bypass -File build\build.ps1 -TemporarilyTrustVbom
```

Sau đó tạo bộ cài `dist/TienIchExcel-Setup.exe` (dùng IExpress có sẵn trong Windows):

```powershell
powershell -ExecutionPolicy Bypass -File build\build-setup.ps1
```

Tham số `-TemporarilyTrustVbom` tạm bật tuỳ chọn *Trust access to the VBA project object model* trong lúc đóng gói, xong thì trả về như cũ. Nếu tuỳ chọn này đã bật sẵn thì bỏ tham số.

## Triển khai trang giới thiệu lên Vercel

Kho có sẵn `vercel.json` (thư mục xuất bản là `site/`). Trên Vercel, chọn **Add New → Project → Import** kho GitHub này, giữ nguyên thiết lập, rồi bấm **Deploy**.

## Lưu ý

Thao tác của tiện ích không hoàn tác được bằng Ctrl+Z. Hãy lưu file trước khi xử lý dữ liệu quan trọng.

## Giấy phép

MIT. Xem [LICENSE](LICENSE).
