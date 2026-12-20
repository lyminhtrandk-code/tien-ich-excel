' UserForm "frmSapXep": the Vietnamese sort dialog.
' build.ps1 creates an empty UserForm with this name and inserts this code;
' every control is created at run time in UserForm_Initialize.
Option Explicit

Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr

Private WithEvents btnOK As MSForms.CommandButton
Private WithEvents btnClose As MSForms.CommandButton
Private WithEvents btnHelp As MSForms.CommandButton
Private WithEvents chkHeader As MSForms.CheckBox
Private cboKey1 As MSForms.ComboBox
Private cboKey2 As MSForms.ComboBox
Private optAsc1 As MSForms.OptionButton
Private optDesc1 As MSForms.OptionButton
Private optAsc2 As MSForms.OptionButton
Private optDesc2 As MSForms.OptionButton
Private optTHL As MSForms.OptionButton
Private optTLH As MSForms.OptionButton
Private optTV As MSForms.OptionButton
Private optSo As MSForms.OptionButton
Private optTone1 As MSForms.OptionButton
Private optTone2 As MSForms.OptionButton
Private lblRange As MSForms.Label
Private mData As Range
Private mTitleSet As Boolean

Private Function Ctl(ByVal parent As Object, ByVal progId As String, ByVal l As Single, ByVal t As Single, _
                     ByVal w As Single, ByVal h As Single, Optional ByVal cap As String = "") As Object
    Dim c As Object
    Set c = parent.Controls.Add(progId)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    c.Font.Name = "Segoe UI"
    c.Font.Size = 9
    If Len(cap) > 0 Then c.Caption = cap
    Set Ctl = c
End Function

Private Sub UserForm_Initialize()
    Dim f As Object, lbl As Object
    Me.Caption = "TienIchExcel_SapXep"
    Me.Width = 312
    Me.Height = 368

    Set lbl = Ctl(Me, "Forms.Label.1", 6, 6, 294, 20, "SẮP XẾP TIẾNG VIỆT")
    lbl.Font.Size = 12
    lbl.Font.Bold = True
    lbl.TextAlign = 2
    lbl.ForeColor = RGB(30, 113, 69)
    Set lblRange = Ctl(Me, "Forms.Label.1", 6, 27, 294, 14)
    lblRange.TextAlign = 2
    lblRange.ForeColor = RGB(90, 90, 90)

    Set f = Ctl(Me, "Forms.Frame.1", 6, 44, 294, 50, "Sắp xếp theo")
    Set cboKey1 = Ctl(f, "Forms.ComboBox.1", 8, 10, 170, 20)
    cboKey1.Style = 2
    Set optAsc1 = Ctl(f, "Forms.OptionButton.1", 188, 2, 100, 16, "Tăng dần (A → Z)")
    Set optDesc1 = Ctl(f, "Forms.OptionButton.1", 188, 18, 100, 16, "Giảm dần (Z → A)")

    Set f = Ctl(Me, "Forms.Frame.1", 6, 100, 294, 50, "Sau đó sắp xếp theo")
    Set cboKey2 = Ctl(f, "Forms.ComboBox.1", 8, 10, 170, 20)
    cboKey2.Style = 2
    Set optAsc2 = Ctl(f, "Forms.OptionButton.1", 188, 2, 100, 16, "Tăng dần (A → Z)")
    Set optDesc2 = Ctl(f, "Forms.OptionButton.1", 188, 18, 100, 16, "Giảm dần (Z → A)")

    Set f = Ctl(Me, "Forms.Frame.1", 6, 156, 294, 52, "Cách sắp xếp cột chính")
    Set optTHL = Ctl(f, "Forms.OptionButton.1", 8, 2, 136, 16, "Tên → Họ → Chữ lót")
    Set optTLH = Ctl(f, "Forms.OptionButton.1", 148, 2, 140, 16, "Tên → Chữ lót → Họ")
    Set optTV = Ctl(f, "Forms.OptionButton.1", 8, 20, 136, 16, "Cả ô theo tiếng Việt")
    Set optSo = Ctl(f, "Forms.OptionButton.1", 148, 20, 140, 16, "Cột chỉ chứa số")
    optSo.ForeColor = RGB(192, 0, 0)

    Set chkHeader = Ctl(Me, "Forms.CheckBox.1", 10, 216, 168, 18, "Có dòng tiêu đề")
    chkHeader.Font.Size = 10
    chkHeader.ForeColor = RGB(0, 70, 160)
    Set btnHelp = Ctl(Me, "Forms.CommandButton.1", 184, 213, 116, 22, "Xem quy tắc sắp xếp")

    Set f = Ctl(Me, "Forms.Frame.1", 6, 240, 294, 52, "Thứ tự dấu thanh (khi chữ giống nhau)")
    Set optTone1 = Ctl(f, "Forms.OptionButton.1", 8, 2, 280, 16, "ngang, huyền, hỏi, ngã, sắc, nặng")
    Set optTone2 = Ctl(f, "Forms.OptionButton.1", 8, 20, 280, 16, "ngang, sắc, huyền, hỏi, ngã, nặng")

    Set btnOK = Ctl(Me, "Forms.CommandButton.1", 56, 302, 96, 26, "Thực hiện")
    btnOK.Font.Bold = True
    btnOK.Default = True
    Set btnClose = Ctl(Me, "Forms.CommandButton.1", 160, 302, 96, 26, "Đóng lại")
    btnClose.Cancel = True

    optAsc1.Value = True
    optAsc2.Value = True
    optTHL.Value = True
    optTone1.Value = True
End Sub

Private Sub UserForm_Activate()
    Dim h As LongPtr, t As String
    If mTitleSet Then Exit Sub
    h = FindWindowA("ThunderDFrame", Me.Caption)
    t = AppTitle() & " - Sắp xếp tiếng Việt"
    If h <> 0 Then DefWindowProcW h, &HC, 0, StrPtr(t)   ' WM_SETTEXT, Unicode
    mTitleSet = True
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        Me.Hide
    End If
End Sub

Public Sub Setup(ByVal data As Range)
    Set mData = data
    chkHeader.Value = GuessHeader()
    FillColumns
End Sub

Private Function ColLetter(ByVal c As Long) As String
    ColLetter = Split(mData.Worksheet.Cells(1, c).Address(True, False), "$")(0)
End Function

Private Function HeaderRows() As Long
    Dim c As Range, n As Long, k As Long
    If chkHeader.Value <> True Then Exit Function
    n = 1
    For Each c In mData.Rows(1).Cells
        If c.MergeCells Then
            k = c.MergeArea.Row + c.MergeArea.Rows.Count - mData.Row
            If k > n Then n = k
        End If
    Next
    If n >= mData.Rows.Count Then n = 1
    HeaderRows = n
End Function

Private Function GuessHeader() As Boolean
    Dim r1 As Range
    If mData.Rows.Count < 3 Then Exit Function
    Set r1 = mData.Rows(1)
    If r1.Font.Bold = True Then
        GuessHeader = True
    ElseIf Application.WorksheetFunction.Count(r1) = 0 And Application.WorksheetFunction.Count(mData.Rows(2).Resize(2)) > 0 Then
        GuessHeader = True
    End If
End Function

Private Function GuessNameColumn() As Long
    Dim j As Long, i As Long, n As Long, bestN As Long, v As Variant, r0 As Long, r1 As Long
    GuessNameColumn = 1
    r0 = HeaderRows() + 1
    r1 = r0 + 19
    If r1 > mData.Rows.Count Then r1 = mData.Rows.Count
    For j = 1 To mData.Columns.Count
        n = 0
        For i = r0 To r1
            v = mData.Cells(i, j).Value
            If VarType(v) = vbString Then
                If InStr(Trim$(v), " ") > 0 Then n = n + 1
            End If
        Next
        If n > bestN Then
            bestN = n
            GuessNameColumn = j
        End If
    Next
End Function

Private Sub FillColumns()
    Dim j As Long, cap As String, hdr As String, best As Long, prev1 As Long, prev2 As Long
    prev1 = cboKey1.ListIndex
    prev2 = cboKey2.ListIndex
    cboKey1.Clear
    cboKey2.Clear
    cboKey2.AddItem "(Không)"
    best = -1
    For j = 1 To mData.Columns.Count
        cap = "Cột " & ColLetter(mData.Columns(j).Column)
        If chkHeader.Value = True Then
            hdr = CleanText(CStr(mData.Cells(1, j).Text))
            If Len(hdr) > 0 Then cap = cap & ": " & hdr
            If best < 0 And InStr(1, hdr, "tên", vbTextCompare) > 0 Then best = j - 1
        End If
        cboKey1.AddItem cap
        cboKey2.AddItem cap
    Next
    If best < 0 Then best = GuessNameColumn() - 1
    If prev1 >= 0 And prev1 < cboKey1.ListCount Then cboKey1.ListIndex = prev1 Else cboKey1.ListIndex = best
    If prev2 >= 0 And prev2 < cboKey2.ListCount Then cboKey2.ListIndex = prev2 Else cboKey2.ListIndex = 0
    lblRange.Caption = "Vùng dữ liệu: " & mData.Address(False, False) & "   (" & (mData.Rows.Count - HeaderRows()) & " dòng sẽ được sắp xếp)"
End Sub

Private Sub chkHeader_Click()
    If Not mData Is Nothing Then FillColumns
End Sub

Private Sub btnHelp_Click()
    Msg "Quy tắc sắp xếp:" & vbLf & vbLf & _
        "- Thứ tự chữ cái: a ă â b c d đ e ê g h i k l m n o ô ơ p q r s t u ư v x y." & vbLf & _
        "- So chữ cái trước; hai chữ giống hệt nhau mới so đến dấu thanh (theo thứ tự đã chọn)." & vbLf & vbLf & _
        "- Tên → Họ → Chữ lót: so Tên trước; trùng Tên thì so Họ, rồi Chữ lót." & vbLf & _
        "  Ví dụ: Lê Văn Anh, Trần Anh, Nguyễn Thị Ánh, Phạm Bình." & vbLf & _
        "- Tên → Chữ lót → Họ: so Tên, rồi Chữ lót, rồi Họ." & vbLf & _
        "- Cả ô theo tiếng Việt: so toàn bộ nội dung ô từ trái sang phải." & vbLf & _
        "- Cột chỉ chứa số: sắp theo giá trị số (1, 2, 10...)." & vbLf & vbLf & _
        "- Ô trống luôn được xếp cuối." & vbLf & _
        "- Cả dòng được di chuyển theo, các cột khác giữ đúng hàng."
End Sub

Private Sub btnOK_Click()
    Dim mode As Long, k2 As Long, res As String, tone As Long
    If cboKey1.ListIndex < 0 Then Msg "Hãy chọn cột cần sắp xếp.", MB_ICONWARN: Exit Sub
    If optTHL.Value = True Then
        mode = 1
    ElseIf optTLH.Value = True Then
        mode = 2
    ElseIf optTV.Value = True Then
        mode = 3
    Else
        mode = 4
    End If
    k2 = cboKey2.ListIndex
    If k2 < 0 Then k2 = 0
    If k2 = cboKey1.ListIndex + 1 Then k2 = 0
    If optTone2.Value = True Then tone = 1 Else tone = 0
    res = DoVietSort(mData, HeaderRows(), cboKey1.ListIndex + 1, mode, (optDesc1.Value = True), k2, (optDesc2.Value = True), tone)
    If Len(res) > 0 Then
        Msg res, MB_ICONWARN
    Else
        Me.Hide
    End If
End Sub

Private Sub btnClose_Click()
    Me.Hide
End Sub
