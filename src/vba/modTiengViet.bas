Attribute VB_Name = "modTiengViet"
' Vietnamese text tools: case, diacritics, cleaning, name split/join, sorting.
Option Explicit

' 0: ngang, huyen, hoi, nga, sac, nang   1: ngang, sac, huyen, hoi, nga, nang
Public gToneOrder As Long

' ---------- text transforms ----------

Public Function ProperCase(ByVal s As String) As String
    Dim i As Long, ch As String, prev As String, out As String
    s = LCase$(s)
    prev = " "
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr(1, " -(/""" & vbTab & vbLf, prev) > 0 Then out = out & UCase$(ch) Else out = out & ch
        prev = ch
    Next
    ProperCase = out
End Function

Public Function SentenceCase(ByVal s As String) As String
    Dim i As Long, ch As String, out As String, cap As Boolean
    s = LCase$(s)
    cap = True
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If cap And UCase$(ch) <> LCase$(ch) Then
            out = out & UCase$(ch)
            cap = False
        Else
            out = out & ch
        End If
        If InStr(1, ".!?" & vbLf, ch) > 0 Then cap = True
    Next
    SentenceCase = out
End Function

Public Function BoDau(ByVal s As String) As String
    Dim t As String, i As Long, c As Long, out As String
    t = NormalizeText(s, NORM_D)
    For i = 1 To Len(t)
        c = AscW(Mid$(t, i, 1)) And &HFFFF&
        Select Case c
            Case &H300& To &H36F&
                ' drop combining marks
            Case &H111&
                out = out & "d"
            Case &H110&
                out = out & "D"
            Case Else
                out = out & ChrW(c)
        End Select
    Next
    BoDau = out
End Function

Public Function TransformText(ByVal s As String, ByVal mode As String) As String
    Select Case mode
        Case "upper": TransformText = UCase$(s)
        Case "lower": TransformText = LCase$(s)
        Case "proper": TransformText = ProperCase(s)
        Case "sentence": TransformText = SentenceCase(s)
        Case "nodiac": TransformText = BoDau(s)
        Case "nfc": TransformText = NormalizeText(s, NORM_C)
        Case "clean": TransformText = CleanText(s)
        Case "cleanproper": TransformText = ProperCase(CleanText(s))
        Case Else: TransformText = s
    End Select
End Function

Private Sub TransformSelection(ByVal mode As String)
    Dim r As Range, c As Range, n As Long, s As String, t As String
    Set r = SelectedRange()
    If r Is Nothing Then Exit Sub
    Set r = ConstCells(r)
    If r Is Nothing Then
        Msg "Vùng chọn không có ô văn bản nào." & vbLf & "(Các ô công thức và ô số được giữ nguyên.)", MB_ICONWARN
        Exit Sub
    End If
    BeginWork
    For Each c In r.Cells
        s = CStr(c.Value)
        t = TransformText(s, mode)
        If t <> s Then
            c.Value = SafeText(t)
            n = n + 1
        End If
    Next
    EndWork
    Application.StatusBar = "Đã đổi " & n & " ô."
End Sub

Public Sub DoiChuHoa()
    TransformSelection "upper"
End Sub

Public Sub DoiChuThuong()
    TransformSelection "lower"
End Sub

Public Sub DoiHoaDauTu()
    TransformSelection "proper"
End Sub

Public Sub DoiHoaDauCau()
    TransformSelection "sentence"
End Sub

Public Sub XoaDauTiengViet()
    TransformSelection "nodiac"
End Sub

Public Sub ChuyenUnicodeDungSan()
    TransformSelection "nfc"
End Sub

Public Sub ChuanHoaDuLieu()
    Dim ans As Long
    ans = HoiBa("Chuẩn hoá vùng chọn: bỏ khoảng trắng thừa, đưa về Unicode dựng sẵn." & vbLf & vbLf & _
                "Viết hoa chữ cái đầu mỗi từ (dùng cho cột họ tên)?" & vbLf & _
                "  Có: viết hoa đầu từ" & vbLf & "  Không: giữ nguyên kiểu chữ")
    If ans = IDCANCEL Then Exit Sub
    If ans = IDYES Then TransformSelection "cleanproper" Else TransformSelection "clean"
End Sub

' ---------- split / join names ----------

Public Sub TachHoTen()
    Dim src As Range, ws As Worksheet, body As Range, hdr As Range, dst As Range
    Dim cols As Long, n As Double, cancel As Boolean, c As Long, j As Long, i As Long, k As Long
    Dim arr As Variant, out() As Variant, w As Variant, cnt As Long, s As String, dem As String, labels As Variant

    If TypeName(Selection) <> "Range" Then Msg "Hãy chọn cột họ tên cần tách.", MB_ICONWARN: Exit Sub
    Set src = Selection.Areas(1)
    If src.Columns.Count > 1 Then
        Msg "Hãy chọn các ô của MỘT cột chứa họ và tên.", MB_ICONWARN
        Exit Sub
    End If
    Set src = TrimToUsed(src)
    If src Is Nothing Then Msg "Vùng chọn không có dữ liệu.", MB_ICONWARN: Exit Sub

    n = AskNumber("Tách họ tên thành mấy cột?" & vbLf & _
                  "   2  =  Họ và đệm | Tên" & vbLf & _
                  "   3  =  Họ | Tên đệm | Tên" & vbLf & vbLf & _
                  "Cột họ tên giữ phần đầu; chèn thêm 1 cột (hoặc 2 cột) bên phải." & vbLf & _
                  "Các cột khác tự dịch sang phải, không bị ghi đè.", 2, cancel)
    If cancel Then Exit Sub
    If n <> 2 And n <> 3 Then Msg "Chỉ nhập 2 hoặc 3.", MB_ICONWARN: Exit Sub
    cols = n
    If cols = 2 Then labels = Array("Họ và đệm", "Tên") Else labels = Array("Họ", "Tên đệm", "Tên")

    Set ws = src.Worksheet
    Set body = src
    Set hdr = FindHeader(src, body)

    BeginWork
    c = src.Column
    ws.Range(ws.Columns(c + 1), ws.Columns(c + cols - 1)).Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove

    arr = Values2D(body)
    ReDim out(1 To body.Rows.Count, 1 To cols)
    For i = 1 To body.Rows.Count
        If Not IsError(arr(i, 1)) Then
            s = CleanText(CStr(arr(i, 1)))
            If Len(s) > 0 Then
                w = Split(s, " ")
                cnt = UBound(w) + 1
                out(i, cols) = w(cnt - 1)
                If cols = 2 Then
                    If cnt > 1 Then out(i, 1) = Trim$(Left$(s, Len(s) - Len(w(cnt - 1))))
                Else
                    If cnt > 1 Then out(i, 1) = w(0)
                    dem = ""
                    For k = 1 To cnt - 2
                        dem = dem & " " & w(k)
                    Next
                    out(i, 2) = Trim$(dem)
                End If
            End If
        End If
    Next
    Set dst = ws.Cells(body.Row, c).Resize(body.Rows.Count, cols)
    dst.Value = out
    MergeHeader hdr, cols
    For j = 1 To cols - 1
        ws.Columns(c + j).AutoFit
        If ws.Columns(c + j).ColumnWidth < 8 Then ws.Columns(c + j).ColumnWidth = 8
    Next
    EndWork
    dst.Select
    Application.StatusBar = "Đã tách họ tên: thêm " & (cols - 1) & " cột bên phải."
End Sub

Public Sub GopCot()
    Dim src As Range, ws As Worksheet, body As Range, hdr As Range, dst As Range, sep As String, cancel As Boolean
    Dim arr As Variant, out() As Variant, i As Long, j As Long, s As String, v As String, c As Long
    Dim colRng As Range, inside As Range, nCols As Long, wAdd As Double

    If TypeName(Selection) <> "Range" Then Msg "Hãy chọn các cột cần gộp.", MB_ICONWARN: Exit Sub
    Set src = TrimToUsed(Selection.Areas(1))
    If src Is Nothing Then Msg "Vùng chọn không có dữ liệu.", MB_ICONWARN: Exit Sub
    If src.Columns.Count < 2 Then
        Msg "Hãy chọn một vùng gồm từ 2 cột liền nhau trở lên (ví dụ: Họ và đệm | Tên).", MB_ICONWARN
        Exit Sub
    End If
    sep = AskText("Ký tự nối giữa các cột (mặc định là một dấu cách)." & vbLf & _
                  "Kết quả ghi vào CỘT ĐẦU của vùng chọn; các cột còn lại được xoá.", " ", cancel)
    If cancel Then Exit Sub
    If Len(sep) = 0 Then sep = " "

    Set ws = src.Worksheet
    Set body = src
    Set hdr = FindHeader(src, body)
    nCols = src.Columns.Count
    c = src.Column

    arr = body.Value
    ReDim out(1 To body.Rows.Count, 1 To 1)
    For i = 1 To body.Rows.Count
        s = ""
        For j = 1 To nCols
            If Not IsError(arr(i, j)) Then
                v = Trim$(CStr(arr(i, j)))
                If Len(v) > 0 Then
                    If Len(s) > 0 Then s = s & sep
                    s = s & v
                End If
            End If
        Next
        out(i, 1) = SafeText(s)
    Next

    BeginWork
    Set dst = ws.Cells(body.Row, c).Resize(body.Rows.Count, 1)
    dst.Value = out
    ' Remove the other columns: whole column when it holds nothing outside this table block,
    ' otherwise only clear the merged cells so nothing else is lost.
    For j = nCols To 2 Step -1
        Set colRng = ws.Columns(c + j - 1)
        Set inside = body.Columns(j)
        If Not hdr Is Nothing Then Set inside = Union(inside, Intersect(hdr.EntireRow, colRng))
        If Application.WorksheetFunction.CountA(colRng) = Application.WorksheetFunction.CountA(inside) Then
            wAdd = wAdd + colRng.ColumnWidth
            colRng.Delete
        Else
            body.Columns(j).ClearContents
        End If
    Next
    If wAdd > 0 Then ws.Columns(c).ColumnWidth = Application.WorksheetFunction.Min(255, ws.Columns(c).ColumnWidth + wAdd)
    EndWork
    dst.Select
    Application.StatusBar = "Đã gộp " & nCols & " cột vào cột " & Split(ws.Cells(1, c).Address(True, False), "$")(0) & "."
End Sub

' True when a cell looks like a "Ho va ten" style header
Private Function IsNameHeader(ByVal v As Variant) As Boolean
    Dim t As String, w As Variant, k As Long, hasTen As Boolean, hasHo As Boolean
    If VarType(v) <> vbString Then Exit Function
    t = " " & LCase$(BoDau(CleanText(CStr(v)))) & " "
    hasTen = InStr(t, " ten ") > 0
    hasHo = InStr(t, " ho ") > 0
    IsNameHeader = hasTen And (hasHo Or Trim$(t) = "ten")
End Function

' Finds the header of the first column of src: either the first selected cell,
' or the cell (or merged block) just above the selection. Trims body accordingly.
Private Function FindHeader(ByVal src As Range, ByRef body As Range) As Range
    Dim h As Range, k As Long
    If src.Rows.Count > 1 Then
        If IsNameHeader(src.Cells(1, 1).Value) Or (src.Cells(1, 1).Font.Bold = True And src.Cells(2, 1).Font.Bold <> True) Then
            Set FindHeader = src.Cells(1, 1).MergeArea
            k = FindHeader.Rows.Count
            If k >= src.Rows.Count Then k = 1
            Set body = src.Offset(k, 0).Resize(src.Rows.Count - k)
            Exit Function
        End If
    End If
    If src.Row > 1 Then
        Set h = src.Cells(1, 1).Offset(-1, 0).MergeArea
        If IsNameHeader(h.Cells(1, 1).Value) Or (h.Cells(1, 1).Font.Bold = True And src.Cells(1, 1).Font.Bold <> True And VarType(h.Cells(1, 1).Value) = vbString) Then Set FindHeader = h
    End If
End Function

' Widens the header hdr (e.g. "Ho va ten") over cols columns as one merged block
Private Sub MergeHeader(ByVal hdr As Range, ByVal cols As Long)
    Dim j As Long, v As Variant, blk As Range
    If hdr Is Nothing Or cols < 2 Then Exit Sub
    v = hdr.Cells(1, 1).Value
    For j = 1 To cols - 1
        hdr.Copy Destination:=hdr.Offset(0, j)
    Next
    Set blk = hdr.Resize(hdr.Rows.Count, hdr.Columns.Count * cols)
    Application.DisplayAlerts = False
    blk.UnMerge
    blk.Merge
    Application.DisplayAlerts = True
    blk.Cells(1, 1).Value = v
    blk.HorizontalAlignment = xlCenter
    blk.VerticalAlignment = xlCenter
End Sub

' Writes labels into new header cells to the right of hdr, copying its format and merge
Private Sub WriteHeaders(ByVal hdr As Range, ByVal labels As Variant)
    Dim j As Long, d As Range
    If hdr Is Nothing Then Exit Sub
    For j = 0 To UBound(labels)
        Set d = hdr.Offset(0, j + 1)
        hdr.Copy Destination:=d
        d.Cells(1, 1).Value = labels(j)
    Next
End Sub

' ---------- Vietnamese sorting ----------

Private Function LetterRank(ByVal token As String) As String
    Static dict As Object
    Dim toks As Variant, i As Long
    If dict Is Nothing Then
        Set dict = CreateObject("Scripting.Dictionary")
        toks = Split("0 1 2 3 4 5 6 7 8 9 a a( a^ b c d DD e e^ f g h i j k l m n o o^ o+ p q r s t u u+ v w x y z", " ")
        For i = 0 To UBound(toks)
            If toks(i) = "DD" Then toks(i) = ChrW(&H111)
            dict(toks(i)) = Format$(i + 2, "00")
        Next
    End If
    If token = " " Then
        LetterRank = "01"
    ElseIf dict.Exists(token) Then
        LetterRank = dict(token)
    Else
        LetterRank = "98"
    End If
End Function

' Digits-only key: letter codes, "00" terminator, then one tone digit per letter.
' Tone order: ngang, huyen, hoi, nga, sac, nang.
Public Function SortKey(ByVal s As String) As String
    Dim t As String, i As Long, n As Long, c As Long, base As String, tone As Long
    Dim prim As String, tones As String
    t = NormalizeText(LCase$(CleanText(s)), NORM_D)
    n = Len(t)
    i = 1
    Do While i <= n
        base = Mid$(t, i, 1)
        tone = 0
        i = i + 1
        Do While i <= n
            c = AscW(Mid$(t, i, 1)) And &HFFFF&
            Select Case c
                Case &H306&: base = base & "("
                Case &H302&: base = base & "^"
                Case &H31B&: base = base & "+"
                Case &H300&: tone = 1
                Case &H309&: tone = 2
                Case &H303&: tone = 3
                Case &H301&: tone = 4
                Case &H323&: tone = 5
                Case &H300& To &H36F&
                    ' other combining marks: ignore
                Case Else: Exit Do
            End Select
            i = i + 1
        Loop
        prim = prim & LetterRank(base)
        tones = tones & CStr(ToneRank(tone))
    Loop
    SortKey = prim & "00" & tones
End Function

Private Function ToneRank(ByVal t As Long) As Long
    ' t: 0 ngang, 1 huyen, 2 hoi, 3 nga, 4 sac, 5 nang
    If gToneOrder = 1 Then
        Select Case t
            Case 4: ToneRank = 1
            Case 1: ToneRank = 2
            Case 2: ToneRank = 3
            Case 3: ToneRank = 4
            Case Else: ToneRank = t
        End Select
    Else
        ToneRank = t
    End If
End Function

' Split a full name into ho (first word), lot (middle words), ten (last word)
Public Sub SplitName(ByVal s As String, ByRef ho As String, ByRef lot As String, ByRef ten As String)
    Dim w As Variant, n As Long, k As Long
    ho = ""
    lot = ""
    ten = ""
    s = CleanText(s)
    If Len(s) = 0 Then Exit Sub
    w = Split(s, " ")
    n = UBound(w) + 1
    ten = w(n - 1)
    If n >= 2 Then ho = w(0)
    For k = 1 To n - 2
        If Len(lot) > 0 Then lot = lot & " "
        lot = lot & w(k)
    Next
End Sub

' mode: 1 Ten-Ho-Lot, 2 Ten-Lot-Ho, 3 whole cell, 4 numbers. Empty result = blank (sorted last).
Private Function MakeKey(ByVal v As Variant, ByVal mode As Long) As Variant
    Dim s As String, ho As String, lot As String, ten As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If mode = 4 Then
        If IsNumeric(v) Then MakeKey = CDbl(v)
        Exit Function
    End If
    s = CleanText(CStr(v))
    If Len(s) = 0 Then Exit Function
    If mode = 1 Or mode = 2 Then
        SplitName s, ho, lot, ten
        If mode = 1 Then
            MakeKey = SortKey(ten) & SortKey(ho) & SortKey(lot)
        Else
            MakeKey = SortKey(ten) & SortKey(lot) & SortKey(ho)
        End If
    Else
        MakeKey = SortKey(s)
    End If
End Function

' Sorts the rows of data below hdrRows header rows. Returns "" or an error message.
Public Function DoVietSort(ByVal data As Range, ByVal hdrRows As Long, ByVal key1 As Long, ByVal mode As Long, _
                           ByVal desc1 As Boolean, ByVal key2 As Long, ByVal desc2 As Boolean, ByVal toneOrder As Long) As String
    Dim ws As Worksheet, body As Range, h1 As Range, h2 As Range, nRows As Long, nH As Long, hc As Long
    Dim v As Variant, k1() As Variant, k2() As Variant, i As Long, inserted As Long, allNum As Boolean, s As String
    gToneOrder = toneOrder
    nRows = data.Rows.Count - hdrRows
    If nRows < 2 Then DoVietSort = "Không đủ dòng dữ liệu để sắp xếp.": Exit Function
    Set ws = data.Worksheet
    Set body = data.Offset(hdrRows, 0).Resize(nRows)

    v = Values2D(body.Columns(key1))
    ReDim k1(1 To nRows, 1 To 1)
    For i = 1 To nRows
        k1(i, 1) = MakeKey(v(i, 1), mode)
    Next
    If key2 > 0 Then
        v = Values2D(body.Columns(key2))
        allNum = True
        For i = 1 To nRows
            If Not IsError(v(i, 1)) Then
                If Not IsEmpty(v(i, 1)) And Not IsNumeric(v(i, 1)) Then allNum = False
            End If
        Next
        ReDim k2(1 To nRows, 1 To 1)
        For i = 1 To nRows
            If allNum Then k2(i, 1) = MakeKey(v(i, 1), 4) Else k2(i, 1) = MakeKey(v(i, 1), 3)
        Next
        nH = 2
    Else
        nH = 1
    End If

    On Error GoTo Fail
    BeginWork
    hc = data.Column + data.Columns.Count
    ws.Range(ws.Columns(hc), ws.Columns(hc + nH - 1)).Insert
    inserted = nH
    Set h1 = ws.Cells(body.Row, hc).Resize(nRows, 1)
    If mode = 4 Then h1.NumberFormat = "General" Else h1.NumberFormat = "@"
    h1.Value = k1
    If nH = 2 Then
        Set h2 = h1.Offset(0, 1)
        If allNum Then h2.NumberFormat = "General" Else h2.NumberFormat = "@"
        h2.Value = k2
    End If
    With ws.Sort
        .SortFields.Clear
        If desc1 Then
            .SortFields.Add Key:=h1, Order:=xlDescending, DataOption:=xlSortNormal
        Else
            .SortFields.Add Key:=h1, Order:=xlAscending, DataOption:=xlSortNormal
        End If
        If nH = 2 Then
            If desc2 Then
                .SortFields.Add Key:=h2, Order:=xlDescending, DataOption:=xlSortNormal
            Else
                .SortFields.Add Key:=h2, Order:=xlAscending, DataOption:=xlSortNormal
            End If
        End If
        .SetRange body.Resize(, body.Columns.Count + nH)
        .Header = xlNo
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
        .SortFields.Clear
    End With
    ws.Range(ws.Columns(hc), ws.Columns(hc + nH - 1)).Delete
    EndWork
    Exit Function
Fail:
    s = Err.Description
    On Error Resume Next
    If inserted > 0 Then ws.Range(ws.Columns(hc), ws.Columns(hc + inserted - 1)).Delete
    EndWork
    DoVietSort = "Không sắp xếp được: " & s & vbLf & vbLf & _
                 "Nếu vùng có ô gộp (merge), hãy bỏ gộp hoặc tích đúng ô ""Có dòng tiêu đề""."
End Function

Public Sub SapXepTiengViet()
    Dim data As Range, f As frmSapXep
    If TypeName(Selection) <> "Range" Then Msg "Hãy chọn vùng dữ liệu cần sắp xếp trước.", MB_ICONWARN: Exit Sub
    If Selection.Cells.CountLarge = 1 Then
        Set data = ActiveCell.CurrentRegion
    Else
        Set data = TrimToUsed(Selection.Areas(1))
    End If
    If data Is Nothing Then Msg "Vùng chọn không có dữ liệu.", MB_ICONWARN: Exit Sub
    If data.Rows.Count < 2 Then Msg "Hãy chọn vùng có ít nhất 2 dòng dữ liệu.", MB_ICONWARN: Exit Sub
    Set f = New frmSapXep
    f.Setup data
    f.Show
    Unload f
End Sub
