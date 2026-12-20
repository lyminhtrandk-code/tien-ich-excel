Attribute VB_Name = "modCommon"
' Common helpers: Unicode message boxes, input boxes, text normalisation.
' NOTE: source files are UTF-8. build.ps1 converts every string literal that
' contains Vietnamese characters into U("\uXXXX...") so the VBA editor
' (which is ANSI only) receives plain ASCII.
Option Explicit

Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare PtrSafe Function NormalizeString Lib "Normaliz.dll" (ByVal NormForm As Long, ByVal lpSrcString As LongPtr, ByVal cwSrcLength As Long, ByVal lpDstString As LongPtr, ByVal cwDstLength As Long) As Long

Public Const APP_VERSION As String = "1.0.0"

Public Const MB_YESNOCANCEL As Long = 3
Public Const MB_YESNO As Long = 4
Public Const MB_ICONQUESTION As Long = 32
Public Const MB_ICONWARN As Long = 48
Public Const MB_ICONINFO As Long = 64
Public Const IDCANCEL As Long = 2
Public Const IDYES As Long = 6
Public Const IDNO As Long = 7

Public Const NORM_C As Long = 1
Public Const NORM_D As Long = 2

Private mCalc As Long

Public Function AppTitle() As String
    AppTitle = "Tiện ích Excel"
End Function

' Decode \uXXXX escapes produced by build.ps1
Public Function U(ByVal s As String) As String
    Dim i As Long, n As Long, out As String, c As String
    n = Len(s)
    i = 1
    Do While i <= n
        c = Mid$(s, i, 1)
        If c = "\" And i + 5 <= n Then
            If Mid$(s, i + 1, 1) = "u" Then
                out = out & ChrW(CLng("&H" & Mid$(s, i + 2, 4)) And &HFFFF&)
                i = i + 6
            Else
                out = out & c
                i = i + 1
            End If
        Else
            out = out & c
            i = i + 1
        End If
    Loop
    U = out
End Function

Public Function Msg(ByVal text As String, Optional ByVal flags As Long = 64) As Long
    Dim title As String
    title = AppTitle()
    Msg = MessageBoxW(CLngPtr(Application.hWnd), StrPtr(text), StrPtr(title), flags)
End Function

Public Function Hoi(ByVal text As String) As Boolean
    Hoi = (Msg(text, MB_YESNO + MB_ICONQUESTION) = IDYES)
End Function

Public Function HoiBa(ByVal text As String) As Long
    HoiBa = Msg(text, MB_YESNOCANCEL + MB_ICONQUESTION)
End Function

Public Function DefaultSel() As Range
    If TypeName(Selection) = "Range" Then Set DefaultSel = Selection
End Function

Public Function AskRange(ByVal prompt As String, Optional ByVal def As Range) As Range
    Dim d As Variant
    If def Is Nothing Then d = "" Else d = def.Address(False, False)
    On Error Resume Next
    Set AskRange = Application.InputBox(prompt, AppTitle(), d, Type:=8)
    On Error GoTo 0
End Function

Public Function AskText(ByVal prompt As String, ByVal def As String, ByRef cancelled As Boolean) As String
    Dim v As Variant
    v = Application.InputBox(prompt, AppTitle(), def, Type:=2)
    If VarType(v) = vbBoolean Then
        cancelled = True
    Else
        cancelled = False
        AskText = CStr(v)
    End If
End Function

Public Function AskNumber(ByVal prompt As String, ByVal def As Double, ByRef cancelled As Boolean) As Double
    Dim v As Variant
    v = Application.InputBox(prompt, AppTitle(), def, Type:=1)
    If VarType(v) = vbBoolean Then
        cancelled = True
    Else
        cancelled = False
        AskNumber = CDbl(v)
    End If
End Function

Public Function TrimToUsed(ByVal r As Range) As Range
    If r Is Nothing Then Exit Function
    Set TrimToUsed = Application.Intersect(r, r.Worksheet.UsedRange)
End Function

' Current selection limited to the used area of the sheet
Public Function SelectedRange() As Range
    If TypeName(Selection) <> "Range" Then
        Msg "Hãy chọn một vùng ô trên bảng tính trước.", MB_ICONWARN
        Exit Function
    End If
    Set SelectedRange = TrimToUsed(Selection)
    If SelectedRange Is Nothing Then Msg "Vùng chọn không có dữ liệu.", MB_ICONWARN
End Function

Public Function Values2D(ByVal r As Range) As Variant
    Dim a() As Variant
    If r.Cells.CountLarge = 1 Then
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = r.Value
        Values2D = a
    Else
        Values2D = r.Value
    End If
End Function

' Text constants inside r (formulas are left alone)
Public Function ConstCells(ByVal r As Range) As Range
    If r.Cells.CountLarge = 1 Then
        If Not r.HasFormula And VarType(r.Value) = vbString Then Set ConstCells = r
        Exit Function
    End If
    On Error Resume Next
    Set ConstCells = r.SpecialCells(xlCellTypeConstants, xlTextValues)
    On Error GoTo 0
End Function

' Keep a value as text when Excel would otherwise convert it
Public Function SafeText(ByVal t As String) As String
    If Len(t) = 0 Then Exit Function
    If IsNumeric(t) Or IsDate(t) Or InStr(1, "=+-@", Left$(t, 1)) > 0 Then
        SafeText = "'" & t
    Else
        SafeText = t
    End If
End Function

Public Sub BeginWork()
    On Error Resume Next
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    mCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.StatusBar = AppTitle() & " ..."
End Sub

Public Sub EndWork()
    On Error Resume Next
    If mCalc <> 0 Then Application.Calculation = mCalc
    mCalc = 0
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.StatusBar = False
End Sub

Public Function NormalizeText(ByVal s As String, ByVal form As Long) As String
    Dim n As Long, buf As String
    If Len(s) = 0 Then Exit Function
    n = Len(s) * 4 + 16
    buf = String$(n, vbNullChar)
    n = NormalizeString(form, StrPtr(s), Len(s), StrPtr(buf), n)
    If n <= 0 Then NormalizeText = s Else NormalizeText = Left$(buf, n)
End Function

' Collapse spaces (incl. non-breaking) and convert to precomposed Unicode
Public Function CleanText(ByVal s As String) As String
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, vbTab, " ")
    CleanText = Application.WorksheetFunction.Trim(NormalizeText(s, NORM_C))
End Function

Public Function BaseName(ByVal fileName As String) As String
    Dim p As Long
    p = InStrRev(fileName, ".")
    If p > 1 Then BaseName = Left$(fileName, p - 1) Else BaseName = fileName
End Function

Public Function SafeFileName(ByVal s As String) As String
    Dim ch As Variant
    For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        s = Replace(s, ch, "_")
    Next
    SafeFileName = Trim$(s)
End Function

Public Function SafeSheetName(ByVal s As String) As String
    Dim ch As Variant
    For Each ch In Array("\", "/", ":", "*", "?", "[", "]")
        s = Replace(s, ch, "_")
    Next
    s = Trim$(s)
    If Len(s) = 0 Then s = "Sheet"
    SafeSheetName = Left$(s, 31)
End Function

Public Function SheetExists(ByVal wb As Workbook, ByVal nm As String) As Boolean
    Dim sh As Object
    On Error Resume Next
    Set sh = wb.Sheets(nm)
    SheetExists = Not sh Is Nothing
End Function

Public Function UniqueSheetName(ByVal wb As Workbook, ByVal nm As String) As String
    Dim k As Long, cand As String, suffix As String
    nm = SafeSheetName(nm)
    cand = nm
    k = 1
    Do While SheetExists(wb, cand)
        k = k + 1
        suffix = " (" & k & ")"
        cand = Left$(nm, 31 - Len(suffix)) & suffix
    Loop
    UniqueSheetName = cand
End Function

Public Function NeedWorkbook() As Boolean
    If ActiveWorkbook Is Nothing Then
        Msg "Hãy mở một bảng tính trước.", MB_ICONWARN
    Else
        NeedWorkbook = True
    End If
End Function
