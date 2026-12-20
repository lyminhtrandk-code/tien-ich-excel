Attribute VB_Name = "modRibbon"
' Single ribbon callback: every button calls OnAction, dispatched by control id.
Option Explicit

Public Sub OnAction(control As IRibbonControl)
    On Error GoTo EH
    Select Case control.ID
        ' Tieng Viet
        Case "btnSapXep": SapXepTiengViet
        Case "btnHoa": DoiChuHoa
        Case "btnThuong": DoiChuThuong
        Case "btnHoaDauTu": DoiHoaDauTu
        Case "btnHoaDauCau": DoiHoaDauCau
        Case "btnXoaDau": XoaDauTiengViet
        Case "btnChuanHoa": ChuanHoaDuLieu
        Case "btnTachTen": TachHoTen
        Case "btnGopCot": GopCot
        Case "btnUnicode": ChuyenUnicodeDungSan
        ' Ham
        Case "btnDocSo": ChenDocSo
        Case "btnThoiGian": ChenThoiGian
        Case "btnKhongDau": ChenKhongDau
        Case "btnNgayThang": ChenNgayThang
        ' Du lieu
        Case "btnXoaDongTrong": XoaDongTrong
        Case "btnXoaDongDK": XoaDongTheoDieuKien
        Case "btnDanhDauTrung": DanhDauTrung
        Case "btnXoaTrung": XoaTrung
        Case "btnSoSanh": SoSanhHaiVung
        Case "btnToMau": ToMauXenKe
        Case "btnDanhSo": DanhSoThuTu
        Case "btnHoanDoi": HoanDoiHaiCot
        Case "btnLuoi": BatTatDuongLuoi
        Case "btnDem": DemDuLieu
        ' Workbook
        Case "btnGopFile": GopNhieuFile
        Case "btnGopSheet": GopNhieuSheet
        Case "btnTachSheet": TachSheetThanhFile
        Case "btnPDF": XuatPDF
        Case "btnAnSheet": AnSheetKhac
        Case "btnHienSheet": HienTatCaSheet
        Case "btnSheetTang": SapXepSheetTang
        Case "btnSheetGiam": SapXepSheetGiam
        Case "btnXoaSheet": XoaSheetTrong
        Case "btnLuuHet": LuuTatCa
        Case "btnDongHet": DongTatCaKhongLuu
        ' Thong tin
        Case "btnGioiThieu": GioiThieu
    End Select
    EndWork
    Exit Sub
EH:
    Dim e As String
    e = Err.Description
    EndWork
    Msg "Có lỗi khi thực hiện: " & e, MB_ICONWARN
End Sub

Public Sub GioiThieu()
    Msg "Tiện ích Excel - phiên bản " & APP_VERSION & vbLf & vbLf & _
        "Bộ công cụ miễn phí, mã nguồn mở (giấy phép MIT) giúp xử lý dữ liệu tiếng Việt trong Excel:" & vbLf & _
        "  - Sắp xếp theo thứ tự tiếng Việt, tách / gộp họ tên" & vbLf & _
        "  - Đổi kiểu chữ, bỏ dấu, chuẩn hoá khoảng trắng và Unicode" & vbLf & _
        "  - Hàm =DOCSO, =KHONGDAU, =TINHTHOIGIAN" & vbLf & _
        "  - Xoá dòng, tìm trùng, so sánh hai vùng, đánh số thứ tự" & vbLf & _
        "  - Gộp / tách file và sheet, xuất PDF" & vbLf & vbLf & _
        "Lưu ý: thao tác của tiện ích không hoàn tác được bằng Ctrl+Z." & vbLf & _
        "Hãy lưu file trước khi xử lý dữ liệu quan trọng."
End Sub
