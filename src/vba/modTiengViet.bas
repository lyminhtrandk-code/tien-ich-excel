Attribute VB_Name = "modTiengViet"
' Vietnamese text tools: case, diacritics, cleaning, name split/join, sorting.
Option Explicit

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
    Dim src As Range, dst As Range, ans As Long, cols As Long
    Dim arr As Variant, out() As Variant, i As Long, k As Long, s As String, w As Variant, n As Long, dem As String
    Set src = SelectedRange()
    If src Is Nothing Then Exit Sub
    If src.Areas.Count > 1 Or src.Columns.Count > 1 Then
        Msg "Hãy chọn đúng MỘT cột chứa họ và tên.", MB_ICONWARN
        Exit Sub
    End If
    ans = HoiBa("Chọn kiểu tách:" & vbLf & _
                "  Có: 2 cột  ->  Họ và đệm | Tên" & vbLf & _
                "  Không: 3 cột  ->  Họ | Tên đệm | Tên")
    If ans = IDCANCEL Then Exit Sub
    If ans = IDYES Then cols = 2 Else cols = 3

    Set dst = AskRange("Chọn ô đầu tiên để ghi kết quả:", src.Cells(1, 1).Offset(0, 1))
    If dst Is Nothing Then Exit Sub
    Set dst = dst.Cells(1, 1).Resize(src.Rows.Count, cols)
    If Application.WorksheetFunction.CountA(dst) > 0 Then
        If Not Hoi("Vùng kết quả " & dst.Address(False, False) & " đang có dữ liệu. Ghi đè?") Then Exit Sub
    End If

    arr = Values2D(src)
    ReDim out(1 To src.Rows.Count, 1 To cols)
    For i = 1 To src.Rows.Count
        If Not IsError(arr(i, 1)) Then
            s = CleanText(CStr(arr(i, 1)))
            If Len(s) > 0 Then
                w = Split(s, " ")
                n = UBound(w) + 1
                out(i, cols) = w(n - 1)
                If cols = 2 Then
                    If n > 1 Then out(i, 1) = Trim$(Left$(s, Len(s) - Len(w(n - 1))))
                Else
                    If n > 1 Then out(i, 1) = w(0)
                    dem = ""
                    For k = 1 To n - 2
                        dem = dem & " " & w(k)
                    Next
                    out(i, 2) = Trim$(dem)
                End If
            End If
        End If
    Next
    BeginWork
    dst.Value = out
    EndWork
End Sub

Public Sub GopCot()
    Dim src As Range, dst As Range, sep As String, cancel As Boolean
    Dim arr As Variant, out() As Variant, i As Long, j As Long, s As String, v As String
    Set src = SelectedRange()
    If src Is Nothing Then Exit Sub
    If src.Areas.Count > 1 Or src.Columns.Count < 2 Then
        Msg "Hãy chọn một vùng gồm từ 2 cột liền nhau trở lên (ví dụ: Họ | Đệm | Tên).", MB_ICONWARN
        Exit Sub
    End If
    sep = AskText("Ký tự nối giữa các cột (mặc định là một dấu cách):", " ", cancel)
    If cancel Then Exit Sub
    If Len(sep) = 0 Then sep = " "
    Set dst = AskRange("Chọn ô đầu tiên để ghi kết quả:", src.Cells(1, src.Columns.Count).Offset(0, 1))
    If dst Is Nothing Then Exit Sub
    Set dst = dst.Cells(1, 1).Resize(src.Rows.Count, 1)
    If Application.WorksheetFunction.CountA(dst) > 0 Then
        If Not Hoi("Vùng kết quả " & dst.Address(False, False) & " đang có dữ liệu. Ghi đè?") Then Exit Sub
    End If
    arr = src.Value
    ReDim out(1 To src.Rows.Count, 1 To 1)
    For i = 1 To src.Rows.Count
        s = ""
        For j = 1 To src.Columns.Count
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
    dst.Value = out
    EndWork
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
        tones = tones & CStr(tone)
    Loop
    SortKey = prim & "00" & tones
End Function

Public Function NameSortKey(ByVal s As String) As String
    Dim p As Long
    s = CleanText(s)
    If Len(s) = 0 Then NameSortKey = "9999": Exit Function
    p = InStrRev(s, " ")
    If p = 0 Then
        NameSortKey = SortKey(s) & SortKey("")
    Else
        NameSortKey = SortKey(Mid$(s, p + 1)) & SortKey(Left$(s, p - 1))
    End If
End Function

Public Sub SapXepTiengViet()
    Dim data As Range, body As Range, keyCell As Range, ws As Worksheet, helper As Range
    Dim hasHeader As Boolean, byName As Boolean, desc As Boolean, ans As Long
    Dim helperCol As Long, keyIdx As Long, i As Long, vals As Variant, keys() As Variant, s As String
    Dim inserted As Boolean

    If TypeName(Selection) <> "Range" Then Msg "Hãy chọn một ô trong bảng dữ liệu trước.", MB_ICONWARN: Exit Sub
    Set data = AskRange("Chọn vùng dữ liệu cần sắp xếp (chọn đủ tất cả các cột của bảng):", ActiveCell.CurrentRegion)
    If data Is Nothing Then Exit Sub
    Set data = data.Areas(1)
    Set keyCell = AskRange("Chọn một ô thuộc cột dùng để sắp xếp (ví dụ cột Họ và tên):", ActiveCell)
    If keyCell Is Nothing Then Exit Sub
    If Not keyCell.Worksheet Is data.Worksheet Or keyCell.Column < data.Column Or keyCell.Column >= data.Column + data.Columns.Count Then
        Msg "Ô dùng để sắp xếp phải nằm trong vùng dữ liệu đã chọn.", MB_ICONWARN
        Exit Sub
    End If
    hasHeader = Hoi("Dòng đầu tiên của vùng là dòng tiêu đề?")
    ans = HoiBa("Cột này là HỌ VÀ TÊN đầy đủ?" & vbLf & _
                "  Có: sắp theo Tên, rồi đến Họ và đệm" & vbLf & _
                "  Không: sắp theo toàn bộ nội dung ô")
    If ans = IDCANCEL Then Exit Sub
    byName = (ans = IDYES)
    ans = HoiBa("Sắp xếp tăng dần (A -> Z)?" & vbLf & "Chọn Không để sắp giảm dần (Z -> A).")
    If ans = IDCANCEL Then Exit Sub
    desc = (ans = IDNO)

    If hasHeader Then
        If data.Rows.Count < 3 Then Exit Sub
        Set body = data.Offset(1, 0).Resize(data.Rows.Count - 1)
    Else
        If data.Rows.Count < 2 Then Exit Sub
        Set body = data
    End If
    Set ws = data.Worksheet
    keyIdx = keyCell.Column - data.Column + 1

    vals = Values2D(body.Columns(keyIdx))
    ReDim keys(1 To body.Rows.Count, 1 To 1)
    For i = 1 To body.Rows.Count
        If IsError(vals(i, 1)) Then s = "" Else s = CStr(vals(i, 1))
        If byName Then
            keys(i, 1) = NameSortKey(s)
        ElseIf Len(CleanText(s)) = 0 Then
            keys(i, 1) = "9999"
        Else
            keys(i, 1) = SortKey(s)
        End If
    Next

    On Error GoTo Fail
    BeginWork
    helperCol = data.Column + data.Columns.Count
    ws.Columns(helperCol).Insert
    inserted = True
    Set helper = ws.Cells(body.Row, helperCol).Resize(body.Rows.Count, 1)
    helper.NumberFormat = "@"
    helper.Value = keys
    With ws.Sort
        .SortFields.Clear
        If desc Then
            .SortFields.Add Key:=helper, Order:=xlDescending, DataOption:=xlSortNormal
        Else
            .SortFields.Add Key:=helper, Order:=xlAscending, DataOption:=xlSortNormal
        End If
        .SetRange body.Resize(, body.Columns.Count + 1)
        .Header = xlNo
        .MatchCase = False
        .Orientation = xlTopToBottom
        .Apply
        .SortFields.Clear
    End With
    ws.Columns(helperCol).Delete
    EndWork
    Exit Sub
Fail:
    Dim errText As String
    errText = Err.Description
    On Error Resume Next
    If inserted Then ws.Columns(helperCol).Delete
    EndWork
    Msg "Không sắp xếp được: " & errText, MB_ICONWARN
End Sub
