Attribute VB_Name = "modDuLieu"
' Data tools: delete rows, duplicates, compare, banding, numbering, swap, count.
Option Explicit

Private Function CellKey(ByVal v As Variant) As String
    If IsError(v) Then
        CellKey = ""
    Else
        CellKey = LCase$(CleanText(CStr(v)))
    End If
End Function

Private Sub AddRow(ByRef acc As Range, ByVal r As Range)
    If acc Is Nothing Then Set acc = r Else Set acc = Union(acc, r)
End Sub

Public Sub XoaDongTrong()
    Dim r As Range, i As Long, del As Range, n As Long
    Set r = SelectedRange()
    If r Is Nothing Then Exit Sub
    Set r = r.Areas(1)
    For i = 1 To r.Rows.Count
        If Application.WorksheetFunction.CountA(r.Rows(i)) = 0 Then
            AddRow del, r.Rows(i).EntireRow
            n = n + 1
        End If
    Next
    If n = 0 Then Msg "Không có dòng trống nào trong vùng chọn.": Exit Sub
    If Not Hoi("Tìm thấy " & n & " dòng trống trong vùng chọn." & vbLf & "Xoá các dòng này (xoá cả dòng trên trang tính)?") Then Exit Sub
    BeginWork
    del.Delete
    EndWork
End Sub

Public Sub XoaDongTheoDieuKien()
    Dim col As Range, txt As String, cancel As Boolean, mode As Long, c As Range, v As String
    Dim del As Range, n As Long, hit As Boolean
    Set col = AskRange("Chọn các ô của cột cần kiểm tra (ví dụ B2:B500):", DefaultSel())
    If col Is Nothing Then Exit Sub
    Set col = TrimToUsed(col.Areas(1).Columns(1))
    If col Is Nothing Then Msg "Vùng đã chọn không có dữ liệu.", MB_ICONWARN: Exit Sub
    txt = AskText("Xoá những dòng mà ô trong cột này có nội dung:" & vbLf & "(để trống = xoá những dòng có ô TRỐNG ở cột này)", "", cancel)
    If cancel Then Exit Sub
    If Len(txt) > 0 Then
        mode = HoiBa("Có: chỉ xoá khi ô GIỐNG HỆT """ & txt & """." & vbLf & _
                     "Không: xoá khi ô CÓ CHỨA """ & txt & """." & vbLf & "(Không phân biệt chữ hoa, chữ thường.)")
        If mode = IDCANCEL Then Exit Sub
    End If
    For Each c In col.Cells
        If IsError(c.Value) Then v = c.Text Else v = CStr(c.Value)
        If Len(txt) = 0 Then
            hit = (Len(Trim$(v)) = 0)
        ElseIf mode = IDYES Then
            hit = (StrComp(CleanText(v), CleanText(txt), vbTextCompare) = 0)
        Else
            hit = (InStr(1, v, txt, vbTextCompare) > 0)
        End If
        If hit Then
            AddRow del, c.EntireRow
            n = n + 1
        End If
    Next
    If n = 0 Then Msg "Không có dòng nào khớp điều kiện.": Exit Sub
    If Not Hoi("Sẽ xoá " & n & " dòng (xoá cả dòng trên trang tính). Tiếp tục?") Then Exit Sub
    BeginWork
    del.Delete
    EndWork
End Sub

Public Sub DanhDauTrung()
    Dim r As Range, c As Range, d As Object, k As String, nVal As Long, nCell As Long
    Set r = SelectedRange()
    If r Is Nothing Then Exit Sub
    Set d = CreateObject("Scripting.Dictionary")
    For Each c In r.Cells
        k = CellKey(c.Value)
        If Len(k) > 0 Then d(k) = d(k) + 1
    Next
    BeginWork
    For Each c In r.Cells
        k = CellKey(c.Value)
        If Len(k) > 0 Then
            If d(k) > 1 Then
                c.Interior.Color = RGB(255, 199, 206)
                c.Font.Color = RGB(156, 0, 6)
                nCell = nCell + 1
            End If
        End If
    Next
    EndWork
    Dim key As Variant
    For Each key In d.Keys
        If d(key) > 1 Then nVal = nVal + 1
    Next
    If nCell = 0 Then
        Msg "Không có giá trị trùng trong vùng chọn."
    Else
        Msg "Có " & nVal & " giá trị bị trùng, xuất hiện ở " & nCell & " ô (đã tô đỏ)."
    End If
End Sub

Public Sub XoaTrung()
    Dim r As Range, c As Range, d As Object, k As String, del As Range, n As Long, ans As Long
    Set r = SelectedRange()
    If r Is Nothing Then Exit Sub
    Set r = r.Areas(1)
    If r.Columns.Count > 1 Then Msg "Hãy chọn MỘT cột để tìm giá trị trùng.", MB_ICONWARN: Exit Sub
    Set d = CreateObject("Scripting.Dictionary")
    For Each c In r.Cells
        k = CellKey(c.Value)
        If Len(k) > 0 Then
            If d.Exists(k) Then
                AddRow del, c
                n = n + 1
            Else
                d(k) = 1
            End If
        End If
    Next
    If n = 0 Then Msg "Không có giá trị trùng trong cột đã chọn.": Exit Sub
    ans = HoiBa("Tìm thấy " & n & " ô trùng (giữ lại lần xuất hiện đầu tiên)." & vbLf & vbLf & _
                "  Có: xoá CẢ DÒNG chứa ô trùng" & vbLf & _
                "  Không: chỉ xoá nội dung ô trùng")
    If ans = IDCANCEL Then Exit Sub
    BeginWork
    If ans = IDYES Then del.EntireRow.Delete Else del.ClearContents
    EndWork
End Sub

Public Sub SoSanhHaiVung()
    Dim a As Range, b As Range, c As Range, d As Object, k As String, ans As Long, n As Long, found As Boolean
    Set a = AskRange("Chọn VÙNG 1 - vùng sẽ được tô màu kết quả:", DefaultSel())
    If a Is Nothing Then Exit Sub
    Set b = AskRange("Chọn VÙNG 2 - vùng dùng để đối chiếu (có thể ở sheet khác):")
    If b Is Nothing Then Exit Sub
    Set a = TrimToUsed(a)
    Set b = TrimToUsed(b)
    If a Is Nothing Or b Is Nothing Then Msg "Một trong hai vùng không có dữ liệu.", MB_ICONWARN: Exit Sub
    ans = HoiBa("Có: tô màu các ô của vùng 1 CÓ trong vùng 2." & vbLf & _
                "Không: tô màu các ô của vùng 1 KHÔNG có trong vùng 2.")
    If ans = IDCANCEL Then Exit Sub
    Set d = CreateObject("Scripting.Dictionary")
    For Each c In b.Cells
        k = CellKey(c.Value)
        If Len(k) > 0 Then d(k) = 1
    Next
    BeginWork
    For Each c In a.Cells
        k = CellKey(c.Value)
        If Len(k) > 0 Then
            found = d.Exists(k)
            If (ans = IDYES And found) Or (ans = IDNO And Not found) Then
                c.Interior.Color = RGB(198, 239, 206)
                n = n + 1
            End If
        End If
    Next
    EndWork
    Msg "Đã tô màu " & n & " ô."
End Sub

Public Sub ToMauXenKe()
    Dim r As Range, i As Long, ans As Long
    Set r = SelectedRange()
    If r Is Nothing Then Exit Sub
    Set r = r.Areas(1)
    ans = HoiBa("Có: tô màu xen kẽ các dòng của vùng chọn." & vbLf & "Không: xoá màu nền của vùng chọn.")
    If ans = IDCANCEL Then Exit Sub
    BeginWork
    If ans = IDNO Then
        r.Interior.Pattern = xlNone
    Else
        For i = 1 To r.Rows.Count
            If i Mod 2 = 0 Then
                r.Rows(i).Interior.Color = RGB(221, 235, 247)
            Else
                r.Rows(i).Interior.Pattern = xlNone
            End If
        Next
    End If
    EndWork
End Sub

Public Sub DanhSoThuTu()
    Dim r As Range, c As Range, k As Double, cancel As Boolean, n As Long
    If TypeName(Selection) <> "Range" Then Msg "Hãy chọn các ô cần đánh số trước.", MB_ICONWARN: Exit Sub
    Set r = Selection.Areas(1).Columns(1)
    If r.Cells.CountLarge > 100000 Then
        Set r = Application.Intersect(r, r.Worksheet.UsedRange.EntireRow)
        If r Is Nothing Then Exit Sub
    End If
    k = AskNumber("Đánh số thứ tự cho " & r.Cells.CountLarge & " ô đã chọn (bỏ qua dòng đang bị ẩn/lọc)." & vbLf & "Bắt đầu từ số:", 1, cancel)
    If cancel Then Exit Sub
    BeginWork
    For Each c In r.Cells
        If Not c.EntireRow.Hidden Then
            c.Value = k
            k = k + 1
            n = n + 1
        End If
    Next
    EndWork
End Sub

Public Sub HoanDoiHaiCot()
    Dim r As Range, a As Range, b As Range, tmp As Variant
    If TypeName(Selection) <> "Range" Then Msg "Hãy chọn hai cột cần hoán đổi.", MB_ICONWARN: Exit Sub
    Set r = Selection
    If r.Areas.Count = 2 Then
        Set a = r.Areas(1)
        Set b = r.Areas(2)
    ElseIf r.Areas.Count = 1 And r.Columns.Count = 2 Then
        Set a = r.Columns(1)
        Set b = r.Columns(2)
    Else
        Msg "Chọn một vùng gồm đúng 2 cột, hoặc giữ Ctrl để chọn 2 vùng có cùng kích thước.", MB_ICONWARN
        Exit Sub
    End If
    If a.Rows.Count <> b.Rows.Count Or a.Columns.Count <> b.Columns.Count Then
        Msg "Hai vùng phải có cùng số dòng và số cột.", MB_ICONWARN
        Exit Sub
    End If
    If a.Cells.CountLarge > 100000 Then
        Dim used As Range
        Set used = a.Worksheet.UsedRange
        Set a = a.Resize(used.Row + used.Rows.Count - a.Row)
        Set b = b.Resize(a.Rows.Count)
    End If
    BeginWork
    tmp = a.Formula
    a.Formula = b.Formula
    b.Formula = tmp
    EndWork
End Sub

Public Sub BatTatDuongLuoi()
    If ActiveWindow Is Nothing Then Exit Sub
    ActiveWindow.DisplayGridlines = Not ActiveWindow.DisplayGridlines
End Sub

Public Sub DemDuLieu()
    Dim r As Range, area As Range, v As Variant, i As Long, j As Long
    Dim nAll As Double, nEmpty As Double, nNum As Double, nText As Double, nErr As Double, total As Double
    Dim d As Object, k As String
    If TypeName(Selection) <> "Range" Then Msg "Hãy chọn vùng cần đếm.", MB_ICONWARN: Exit Sub
    Set r = TrimToUsed(Selection)
    If r Is Nothing Then Msg "Vùng chọn không có dữ liệu.": Exit Sub
    Set d = CreateObject("Scripting.Dictionary")
    For Each area In r.Areas
        v = Values2D(area)
        For i = 1 To UBound(v, 1)
            For j = 1 To UBound(v, 2)
                nAll = nAll + 1
                If IsError(v(i, j)) Then
                    nErr = nErr + 1
                ElseIf IsEmpty(v(i, j)) Then
                    nEmpty = nEmpty + 1
                ElseIf VarType(v(i, j)) = vbString Then
                    If Len(v(i, j)) = 0 Then
                        nEmpty = nEmpty + 1
                    Else
                        nText = nText + 1
                    End If
                Else
                    nNum = nNum + 1
                    If IsNumeric(v(i, j)) Then total = total + CDbl(v(i, j))
                End If
                If Not IsError(v(i, j)) Then
                    k = CellKey(v(i, j))
                    If Len(k) > 0 Then d(k) = 1
                End If
            Next
        Next
    Next
    Msg "Thống kê vùng " & r.Address(False, False) & ":" & vbLf & vbLf & _
        "Tổng số ô:" & vbTab & Format$(nAll, "#,##0") & vbLf & _
        "Ô có số:" & vbTab & vbTab & Format$(nNum, "#,##0") & vbLf & _
        "Ô có chữ:" & vbTab & vbTab & Format$(nText, "#,##0") & vbLf & _
        "Ô trống:" & vbTab & vbTab & Format$(nEmpty, "#,##0") & vbLf & _
        "Ô lỗi:" & vbTab & vbTab & Format$(nErr, "#,##0") & vbLf & _
        "Giá trị khác nhau:" & vbTab & Format$(d.Count, "#,##0") & vbLf & _
        "Tổng các số:" & vbTab & Format$(total, "#,##0.##")
End Sub
