Attribute VB_Name = "modHam"
' Worksheet functions (UDF): DOCSO, KHONGDAU, TINHTHOIGIAN
' and the ribbon commands that insert them.
Option Explicit

' =DOCSO(so, [don_vi])  -> "Một trăm hai mươi lăm nghìn đồng"
Public Function DOCSO(ByVal So As Variant, Optional ByVal DonVi As Variant) As Variant
    Dim n As Double, s As String, unit As String
    On Error GoTo EH
    If IsObject(So) Then So = So.Cells(1, 1).Value
    If IsMissing(DonVi) Then unit = "đồng" Else unit = CStr(DonVi)
    If IsEmpty(So) Then DOCSO = "": Exit Function
    If VarType(So) = vbString Then
        If Len(Trim$(So)) = 0 Then DOCSO = "": Exit Function
    End If
    If Not IsNumeric(So) Then DOCSO = CVErr(xlErrValue): Exit Function
    n = Round(CDbl(So), 0)
    If Abs(n) >= 1E+15 Then DOCSO = CVErr(xlErrNum): Exit Function
    s = DocSoNguyen(Abs(n))
    If n < 0 Then s = "âm " & s
    If Len(unit) > 0 Then s = s & " " & unit
    DOCSO = UCase$(Left$(s, 1)) & Mid$(s, 2)
    Exit Function
EH:
    DOCSO = CVErr(xlErrValue)
End Function

Private Function DocSoNguyen(ByVal n As Double) As String
    Dim digits As String, k As Long, i As Long, g As Long, res As String
    Dim units As Variant, started As Boolean
    units = Array("", "nghìn", "triệu", "tỷ", "nghìn tỷ")
    digits = Format$(n, "0")
    If digits = "0" Then DocSoNguyen = "không": Exit Function
    Do While Len(digits) Mod 3 <> 0
        digits = "0" & digits
    Loop
    k = Len(digits) \ 3
    For i = 1 To k
        g = CLng(Mid$(digits, (i - 1) * 3 + 1, 3))
        If g > 0 Then
            res = res & " " & DocBaSo(g, started)
            If Len(units(k - i)) > 0 Then res = res & " " & units(k - i)
            started = True
        End If
    Next
    DocSoNguyen = Trim$(res)
End Function

Private Function DocBaSo(ByVal g As Long, ByVal full As Boolean) As String
    Dim tr As Long, ch As Long, dv As Long, s As String, so As Variant
    so = Array("không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín")
    tr = g \ 100
    ch = (g \ 10) Mod 10
    dv = g Mod 10
    If tr > 0 Or full Then s = so(tr) & " trăm"
    If ch = 0 Then
        If dv > 0 And Len(s) > 0 Then s = s & " linh"
    ElseIf ch = 1 Then
        s = s & " mười"
    Else
        s = s & " " & so(ch) & " mươi"
    End If
    Select Case dv
        Case 0
        Case 1
            If ch >= 2 Then s = s & " mốt" Else s = s & " một"
        Case 4
            If ch >= 2 Then s = s & " tư" Else s = s & " bốn"
        Case 5
            If ch >= 1 Then s = s & " lăm" Else s = s & " năm"
        Case Else
            s = s & " " & so(dv)
    End Select
    DocBaSo = Trim$(s)
End Function

' =KHONGDAU(chuoi) -> chuỗi không dấu
Public Function KHONGDAU(ByVal Chuoi As Variant) As Variant
    If IsObject(Chuoi) Then Chuoi = Chuoi.Cells(1, 1).Value
    If IsError(Chuoi) Then KHONGDAU = Chuoi: Exit Function
    KHONGDAU = BoDau(CStr(Chuoi))
End Function

' =TINHTHOIGIAN(tu_ngay, [den_ngay]) -> "x năm y tháng z ngày"
Public Function TINHTHOIGIAN(ByVal TuNgay As Variant, Optional ByVal DenNgay As Variant) As Variant
    Dim d1 As Date, d2 As Date, m As Long, y As Long, d As Long, s As String
    On Error GoTo EH
    If IsMissing(DenNgay) Then Application.Volatile
    If IsObject(TuNgay) Then TuNgay = TuNgay.Cells(1, 1).Value
    If Not IsMissing(DenNgay) Then
        If IsObject(DenNgay) Then DenNgay = DenNgay.Cells(1, 1).Value
    End If
    If IsEmpty(TuNgay) Then TINHTHOIGIAN = "": Exit Function
    If Not IsDate(TuNgay) And Not IsNumeric(TuNgay) Then TINHTHOIGIAN = CVErr(xlErrValue): Exit Function
    d1 = CDate(TuNgay)
    If IsMissing(DenNgay) Then
        d2 = Date
    ElseIf IsDate(DenNgay) Or IsNumeric(DenNgay) Then
        d2 = CDate(DenNgay)
    Else
        TINHTHOIGIAN = CVErr(xlErrValue): Exit Function
    End If
    If d2 < d1 Then TINHTHOIGIAN = CVErr(xlErrNum): Exit Function
    m = DateDiff("m", d1, d2)
    If DateAdd("m", m, d1) > d2 Then m = m - 1
    d = d2 - DateAdd("m", m, d1)
    y = m \ 12
    m = m Mod 12
    If y > 0 Then s = y & " năm"
    If m > 0 Then s = s & " " & m & " tháng"
    If d > 0 Or Len(s) = 0 Then s = s & " " & d & " ngày"
    TINHTHOIGIAN = Trim$(s)
    Exit Function
EH:
    TINHTHOIGIAN = CVErr(xlErrValue)
End Function

' ---------- ribbon commands ----------

Private Function RefText(ByVal c As Range, ByVal target As Range) As String
    If c.Worksheet Is target.Worksheet Then
        RefText = c.Address(False, False)
    Else
        RefText = "'" & Replace(c.Worksheet.Name, "'", "''") & "'!" & c.Address(False, False)
    End If
End Function

Private Sub InsertUdf(ByVal fn As String, ByVal srcPrompt As String, ByVal extraArg As String, ByVal useExtra As Boolean)
    Dim src As Range, dst As Range, ans As Long, i As Long, c As Range, outCell As Range
    Set src = AskRange(srcPrompt, DefaultSel())
    If src Is Nothing Then Exit Sub
    Set src = src.Areas(1)
    If src.Columns.Count > 1 Then Msg "Hãy chọn các ô trong MỘT cột.", MB_ICONWARN: Exit Sub
    If src.Cells.CountLarge > 1 Then
        Set src = TrimToUsed(src)
        If src Is Nothing Then Exit Sub
    End If
    Set dst = AskRange("Chọn ô đầu tiên để ghi kết quả:", src.Cells(1, 1).Offset(0, 1))
    If dst Is Nothing Then Exit Sub
    Set dst = dst.Cells(1, 1).Resize(src.Rows.Count, 1)
    If Application.WorksheetFunction.CountA(dst) > 0 Then
        If Not Hoi("Vùng kết quả " & dst.Address(False, False) & " đang có dữ liệu. Ghi đè?") Then Exit Sub
    End If
    ans = HoiBa("Giữ CÔNG THỨC =" & fn & "(...) để tự cập nhật khi dữ liệu thay đổi?" & vbLf & vbLf & _
                "  Có: giữ công thức (máy mở file cần cài Tiện ích Excel)" & vbLf & _
                "  Không: chỉ ghi kết quả (gửi cho ai cũng xem được)")
    If ans = IDCANCEL Then Exit Sub

    BeginWork
    For i = 1 To src.Rows.Count
        Set c = src.Cells(i, 1)
        Set outCell = dst.Cells(i, 1)
        If ans = IDYES Then
            If useExtra Then
                outCell.Formula = "=" & fn & "(" & RefText(c, outCell) & ",""" & extraArg & """)"
            Else
                outCell.Formula = "=" & fn & "(" & RefText(c, outCell) & ")"
            End If
        Else
            Select Case fn
                Case "DOCSO": outCell.Value = DOCSO(c.Value, extraArg)
                Case "TINHTHOIGIAN": outCell.Value = TINHTHOIGIAN(c.Value)
                Case "KHONGDAU": outCell.Value = SafeText(CStr(KHONGDAU(c.Value)))
            End Select
        End If
    Next
    EndWork
End Sub

Public Sub ChenDocSo()
    Dim unit As String, cancel As Boolean
    unit = AskText("Đơn vị tính đọc sau số (để trống nếu không cần):", "đồng", cancel)
    If cancel Then Exit Sub
    InsertUdf "DOCSO", "Chọn các ô chứa SỐ cần đọc thành chữ (một cột):", Trim$(unit), True
End Sub

Public Sub ChenThoiGian()
    InsertUdf "TINHTHOIGIAN", "Chọn các ô chứa NGÀY BẮT ĐẦU (ví dụ ngày sinh, ngày vào làm) - một cột." & vbLf & _
              "Kết quả là số năm, tháng, ngày tính đến hôm nay.", "", False
End Sub

Public Sub ChenKhongDau()
    InsertUdf "KHONGDAU", "Chọn các ô cần bỏ dấu tiếng Việt (một cột). Kết quả ghi sang cột khác, dữ liệu gốc giữ nguyên.", "", False
End Sub

Public Sub ChenNgayThang()
    Dim place As String, cancel As Boolean, ans As Long, prefix As String
    If TypeName(Selection) <> "Range" Then Msg "Hãy chọn một ô trước.", MB_ICONWARN: Exit Sub
    place = Trim$(AskText("Nhập địa danh đặt trước ngày tháng (ví dụ: Hà Nội)." & vbLf & "Để trống nếu không cần:", "", cancel))
    If cancel Then Exit Sub
    ans = HoiBa("Có: chèn công thức luôn hiện ngày HIỆN TẠI (tự đổi mỗi ngày)." & vbLf & _
                "Không: chèn ngày hôm nay cố định.")
    If ans = IDCANCEL Then Exit Sub
    If Len(place) = 0 Then prefix = "Ngày " Else prefix = place & ", ngày "
    If ans = IDYES Then
        ActiveCell.Formula = "=""" & Replace(prefix, """", """""") & """&TEXT(TODAY(),""dd"")&"" tháng ""&TEXT(TODAY(),""mm"")&"" năm ""&TEXT(TODAY(),""yyyy"")"
    Else
        ActiveCell.Value = prefix & Format$(Date, "dd") & " tháng " & Format$(Date, "mm") & " năm " & Format$(Date, "yyyy")
    End If
End Sub
