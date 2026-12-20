Attribute VB_Name = "modWorkbook"
' Workbook tools: merge files/sheets, split sheets to files, PDF, sheet management, save/close.
Option Explicit

Private Function Fso() As Object
    Set Fso = CreateObject("Scripting.FileSystemObject")
End Function

Private Function PickFolder(ByVal title As String, ByVal initial As String) As String
    With Application.FileDialog(4) ' msoFileDialogFolderPicker
        .Title = title
        If Len(initial) > 0 Then .InitialFileName = initial & "\"
        If .Show = -1 Then PickFolder = .SelectedItems(1)
    End With
End Function

Private Sub OpenFolder(ByVal path As String)
    On Error Resume Next
    CreateObject("Shell.Application").Open CVar(path)
End Sub

Private Function FindOpenWorkbook(ByVal fullName As String) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, fullName, vbTextCompare) = 0 Then Set FindOpenWorkbook = wb: Exit Function
    Next
End Function

Public Sub GopNhieuFile()
    Dim files As Variant, f As Variant, src As Workbook, dst As Workbook, ws As Worksheet
    Dim n As Long, opened As Boolean, skipped As String
    files = Application.GetOpenFilename("Excel (*.xls;*.xlsx;*.xlsm;*.xlsb),*.xls;*.xlsx;*.xlsm;*.xlsb", , "Chọn các file cần gộp (giữ Ctrl để chọn nhiều file)", , True)
    If Not IsArray(files) Then Exit Sub
    BeginWork
    Application.DisplayAlerts = False
    Set dst = Workbooks.Add(xlWBATWorksheet)
    For Each f In files
        Set src = FindOpenWorkbook(CStr(f))
        opened = False
        If src Is Nothing Then
            On Error Resume Next
            Set src = Workbooks.Open(CStr(f), UpdateLinks:=0, ReadOnly:=True)
            On Error GoTo 0
            opened = True
        End If
        If src Is Nothing Then
            skipped = skipped & vbLf & "  " & Fso().GetFileName(CStr(f))
        Else
            For Each ws In src.Worksheets
                If ws.Visible = xlSheetVisible Then
                    ws.Copy After:=dst.Sheets(dst.Sheets.Count)
                    dst.Sheets(dst.Sheets.Count).Name = UniqueSheetName(dst, BaseName(src.Name) & "_" & ws.Name)
                    n = n + 1
                End If
            Next
            If opened Then src.Close False
        End If
        Set src = Nothing
    Next
    If dst.Sheets.Count > 1 Then dst.Sheets(1).Delete
    dst.Sheets(1).Activate
    EndWork
    If Len(skipped) > 0 Then
        Msg "Đã gộp " & n & " sheet vào workbook mới." & vbLf & "Không mở được:" & skipped, MB_ICONWARN
    Else
        Msg "Đã gộp " & n & " sheet vào workbook mới. Nhớ lưu lại workbook này."
    End If
End Sub

Public Sub GopNhieuSheet()
    Dim wb As Workbook, ws As Worksheet, dst As Worksheet, ur As Range, body As Range, vis As Range
    Dim ans As Long, addName As Boolean, rowOut As Long, col0 As Long, firstDone As Boolean, n As Long
    Dim hdrRows As Long, nRows As Long, r As Long, c As Range
    If Not NeedWorkbook() Then Exit Sub
    Set wb = ActiveWorkbook
    ans = HoiBa("Gộp dữ liệu mọi sheet đang hiện vào một sheet TỔNG HỢP mới." & vbLf & _
                "(Chỉ lấy các dòng, cột đang HIỆN; cột/dòng bị ẩn được bỏ qua.)" & vbLf & vbLf & _
                "Các sheet có cùng DÒNG TIÊU ĐỀ?" & vbLf & _
                "  Có: chỉ giữ tiêu đề của sheet đầu tiên" & vbLf & _
                "  Không: nối toàn bộ dữ liệu")
    If ans = IDCANCEL Then Exit Sub
    addName = Hoi("Thêm cột ghi TÊN SHEET nguồn ở đầu mỗi dòng?")
    BeginWork
    Set dst = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    dst.Name = UniqueSheetName(wb, "TongHop")
    If addName Then col0 = 2 Else col0 = 1
    rowOut = 1
    For Each ws In wb.Worksheets
        If Not ws Is dst And ws.Visible = xlSheetVisible Then
            If Application.WorksheetFunction.CountA(ws.UsedRange) > 0 Then
                Set ur = ws.UsedRange
                ' header height = tallest merged block in the first row (2-row headers)
                hdrRows = 1
                For Each c In ur.Rows(1).Cells
                    If c.MergeArea.Rows.Count > hdrRows Then hdrRows = c.MergeArea.Rows.Count
                Next
                If hdrRows >= ur.Rows.Count Then hdrRows = 1
                Set body = ur
                If ans = IDYES And firstDone Then
                    If ur.Rows.Count > hdrRows Then Set body = ur.Offset(hdrRows, 0).Resize(ur.Rows.Count - hdrRows) Else Set body = Nothing
                End If
                Set vis = Nothing
                If Not body Is Nothing Then
                    On Error Resume Next
                    Set vis = body.SpecialCells(xlCellTypeVisible)
                    On Error GoTo 0
                End If
                If Not vis Is Nothing Then
                    nRows = 0
                    For r = 1 To body.Rows.Count
                        If Not body.Rows(r).EntireRow.Hidden Then nRows = nRows + 1
                    Next
                    vis.Copy
                    dst.Cells(rowOut, col0).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
                    Application.CutCopyMode = False
                    If addName Then
                        If ans = IDYES And Not firstDone Then
                            dst.Cells(1, 1).Value = "Sheet nguồn"
                            If nRows > hdrRows Then dst.Cells(rowOut + hdrRows, 1).Resize(nRows - hdrRows, 1).Value = ws.Name
                        Else
                            dst.Cells(rowOut, 1).Resize(nRows, 1).Value = ws.Name
                        End If
                    End If
                    rowOut = rowOut + nRows
                    firstDone = True
                    n = n + 1
                End If
            End If
        End If
    Next
    dst.Activate
    dst.Range("A1").Select
    dst.UsedRange.Columns.AutoFit
    EndWork
    Msg "Đã gộp dữ liệu của " & n & " sheet vào sheet """ & dst.Name & """ (" & rowOut - 1 & " dòng)." & vbLf & _
        "Các cột, dòng đang ẩn ở sheet gốc không được chép."
End Sub

Public Sub TachSheetThanhFile()
    Dim wb As Workbook, ws As Worksheet, folder As String, outDir As String, n As Long, fn As String
    If Not NeedWorkbook() Then Exit Sub
    Set wb = ActiveWorkbook
    folder = PickFolder("Chọn thư mục lưu các file tách ra", wb.Path)
    If Len(folder) = 0 Then Exit Sub
    outDir = folder & "\" & SafeFileName(BaseName(wb.Name)) & "_TachSheet"
    If Not Fso().FolderExists(outDir) Then Fso().CreateFolder outDir
    BeginWork
    Application.DisplayAlerts = False
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            ws.Copy
            fn = outDir & "\" & SafeFileName(ws.Name) & ".xlsx"
            ActiveWorkbook.SaveAs fn, 51
            ActiveWorkbook.Close False
            n = n + 1
        End If
    Next
    wb.Activate
    EndWork
    If Hoi("Đã tách " & n & " sheet thành " & n & " file trong thư mục:" & vbLf & outDir & vbLf & vbLf & "Mở thư mục này?") Then OpenFolder outDir
End Sub

Public Sub XuatPDF()
    Dim wb As Workbook, ans As Long, defName As String, f As Variant
    If Not NeedWorkbook() Then Exit Sub
    Set wb = ActiveWorkbook
    ans = HoiBa("Có: xuất SHEET đang mở ra PDF." & vbLf & "Không: xuất CẢ WORKBOOK ra PDF.")
    If ans = IDCANCEL Then Exit Sub
    defName = SafeFileName(BaseName(wb.Name))
    If ans = IDYES Then defName = defName & "_" & SafeFileName(ActiveSheet.Name)
    If Len(wb.Path) > 0 Then defName = wb.Path & "\" & defName
    f = Application.GetSaveAsFilename(InitialFileName:=defName & ".pdf", FileFilter:="PDF (*.pdf),*.pdf")
    If VarType(f) = vbBoolean Then Exit Sub
    If ans = IDYES Then
        ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=f, OpenAfterPublish:=True
    Else
        wb.ExportAsFixedFormat Type:=xlTypePDF, Filename:=f, OpenAfterPublish:=True
    End If
End Sub

Public Sub AnSheetKhac()
    Dim sh As Object, n As Long, keep As String
    If Not NeedWorkbook() Then Exit Sub
    keep = ActiveSheet.Name
    If Not Hoi("Ẩn tất cả các sheet, chỉ giữ lại sheet """ & keep & """?") Then Exit Sub
    For Each sh In ActiveWorkbook.Sheets
        If sh.Name <> keep And sh.Visible = xlSheetVisible Then
            sh.Visible = xlSheetHidden
            n = n + 1
        End If
    Next
    Application.StatusBar = "Đã ẩn " & n & " sheet."
End Sub

Public Sub HienTatCaSheet()
    Dim sh As Object, n As Long
    If Not NeedWorkbook() Then Exit Sub
    For Each sh In ActiveWorkbook.Sheets
        If sh.Visible = xlSheetHidden Then
            sh.Visible = xlSheetVisible
            n = n + 1
        End If
    Next
    Msg "Đã hiện lại " & n & " sheet."
End Sub

Private Sub SapXepSheet(ByVal desc As Boolean)
    Dim wb As Workbook, i As Long, j As Long, best As Long, n As Long, keys() As String, k As String
    If Not NeedWorkbook() Then Exit Sub
    Set wb = ActiveWorkbook
    If wb.ProtectStructure Then Msg "Workbook đang khoá cấu trúc, không sắp xếp được.", MB_ICONWARN: Exit Sub
    n = wb.Sheets.Count
    BeginWork
    For i = 1 To n - 1
        best = i
        For j = i + 1 To n
            If desc Then
                If SortKey(wb.Sheets(j).Name) > SortKey(wb.Sheets(best).Name) Then best = j
            Else
                If SortKey(wb.Sheets(j).Name) < SortKey(wb.Sheets(best).Name) Then best = j
            End If
        Next
        If best <> i Then wb.Sheets(best).Move Before:=wb.Sheets(i)
    Next
    EndWork
End Sub

Public Sub SapXepSheetTang()
    SapXepSheet False
End Sub

Public Sub SapXepSheetGiam()
    SapXepSheet True
End Sub

Public Sub XoaSheetTrong()
    Dim wb As Workbook, ws As Worksheet, danhSach As String, del As Collection, item As Variant, visibleLeft As Long
    If Not NeedWorkbook() Then Exit Sub
    Set wb = ActiveWorkbook
    Set del = New Collection
    For Each ws In wb.Worksheets
        If Application.WorksheetFunction.CountA(ws.UsedRange) = 0 And ws.Shapes.Count = 0 Then
            del.Add ws.Name
            danhSach = danhSach & vbLf & "  " & ws.Name
        End If
    Next
    If del.Count = 0 Then Msg "Không có sheet trống nào.": Exit Sub
    If del.Count >= wb.Sheets.Count Then Msg "Mọi sheet đều trống - phải giữ lại ít nhất một sheet.", MB_ICONWARN: Exit Sub
    If Not Hoi("Xoá " & del.Count & " sheet trống sau đây?" & danhSach) Then Exit Sub
    BeginWork
    Application.DisplayAlerts = False
    For Each item In del
        visibleLeft = 0
        For Each ws In wb.Worksheets
            If ws.Visible = xlSheetVisible And ws.Name <> item Then visibleLeft = visibleLeft + 1
        Next
        If visibleLeft > 0 Then wb.Sheets(item).Delete
    Next
    EndWork
End Sub

Public Sub LuuTatCa()
    Dim wb As Workbook, n As Long, unsaved As String
    For Each wb In Application.Workbooks
        If Not wb.IsAddin And wb.Windows.Count > 0 Then
            If Len(wb.Path) = 0 Then
                unsaved = unsaved & vbLf & "  " & wb.Name
            ElseIf Not wb.Saved And Not wb.ReadOnly Then
                wb.Save
                n = n + 1
            End If
        End If
    Next
    If Len(unsaved) > 0 Then
        Msg "Đã lưu " & n & " workbook." & vbLf & "Các workbook chưa từng được lưu (cần tự Lưu thành):" & unsaved, MB_ICONWARN
    Else
        Msg "Đã lưu " & n & " workbook."
    End If
End Sub

Public Sub DongTatCaKhongLuu()
    Dim wb As Workbook, list As Collection, item As Variant
    If Not Hoi("Đóng TẤT CẢ workbook đang mở và KHÔNG lưu các thay đổi?" & vbLf & "Thao tác này không hoàn tác được.") Then Exit Sub
    Set list = New Collection
    For Each wb In Application.Workbooks
        If Not wb.IsAddin And wb.Windows.Count > 0 Then
            If wb.Windows(1).Visible Then list.Add wb
        End If
    Next
    For Each item In list
        item.Close SaveChanges:=False
    Next
End Sub
