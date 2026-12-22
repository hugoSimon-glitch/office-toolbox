Attribute VB_Name = "mod_Fill_Workdays"
' @Title: 自動填充連續日期只計工作日
' @Covers: n300_vba_128
' @Summary: 按假期表由開始日填入指定數量工作日，跳過週末同假期。
' @Category: cleaning
' @App: Excel
' @Macro: Fill_Working_Days
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select the cell with the start date and run. The next working days are
' filled in below, without Saturdays, Sundays and the dates on the
' Holidays sheet (column Date). Cells that already hold something are
' never overwritten.
'==============================================================

' ---- Settings ----
Private Const SHEET_HOL As String = "Holidays"
Private Const SATURDAY_WORKS As Long = 0 ' 1 = Saturday is a working day

Private Const MOD_NAME As String = "mod_Fill_Workdays"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Fill_Working_Days()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Fill_Working_Days

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Fill_Working_Days()
    Dim c As Range, s As String, n As Long, i As Long, d As Double, hol As Object, hw As Worksheet, r As Long, ws As Worksheet
    Set c = ActiveCell
    Set ws = ActiveSheet
    If Not IsDate(c.Value) Then Fail "Select the cell with the start date first."
    s = Ask("How many working days in total, including the start date?", "20")
    If Not IsNumeric(s) Then Fail "Please type a number."
    n = CLng(s)
    If n < 1 Or n > 2000 Then Fail "Type a number from 1 to 2000."
    If n > 1 Then
        If WorksheetFunction.CountA(c.Offset(1, 0).Resize(n - 1)) > 0 Then Fail "Some cells below are not empty. Nothing was changed."
    End If
    Set hol = Dict()
    If HasSh(SHEET_HOL) Then
        Set hw = Sh(SHEET_HOL)
        For r = 2 To LastRow(hw)
            If IsDate(hw.Cells(r, Col(hw, "Date")).Value) Then hol(CStr(Int(CDbl(CDate(hw.Cells(r, Col(hw, "Date")).Value))))) = 1
        Next r
    End If
    d = Int(CDbl(CDate(c.Value)))
    If Off(d, hol) Then
        If Not Yes(Format$(d, "yyyy-mm-dd ddd") & " is not a working day. Start from the next one?") Then Exit Sub
    End If
    For i = 0 To n - 1
        Do While Off(d, hol)
            d = d + 1
        Loop
        c.Offset(i, 0).Value = CDate(d)
        c.Offset(i, 0).NumberFormat = IIf(c.NumberFormat = "General", "yyyy-mm-dd", c.NumberFormat)
        d = d + 1
    Next i
    Say n & " working day(s) filled, last one " & Format$(c.Offset(n - 1, 0).Value, "yyyy-mm-dd") & "." & IIf(HasSh(SHEET_HOL), "", vbCrLf & "There is no Holidays sheet, so only weekends were skipped.")
End Sub

Private Function Off(ByVal d As Double, ByVal hol As Object) As Boolean
    Dim w_ As Long
    w_ = Weekday(d, vbMonday)
    Off = w_ = 7 Or (w_ = 6 And SATURDAY_WORKS = 0) Or hol.Exists(CStr(d))
End Function

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Yes(ByVal msg As String) As Boolean
    Yes = (MsgBox(msg, vbYesNo + vbQuestion, MOD_NAME) = vbYes)
End Function

Private Function Ask(ByVal msg As String, Optional ByVal def As String = "") As String
    ' Cancel stops the macro quietly
    Dim s As String
    s = InputBox(msg, MOD_NAME, def)
    If StrPtr(s) = 0 Then Fail ""
    Ask = Trim$(s)
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
End Function

Private Function HasSh(ByVal shName As String) As Boolean
    Dim w As Worksheet
    For Each w In ActiveWorkbook.Worksheets
        If StrComp(w.Name, shName, vbTextCompare) = 0 Then HasSh = True
    Next w
End Function

Private Function Sh(ByVal shName As String) As Worksheet
    If Not HasSh(shName) Then Fail "Sheet """ & shName & """ was not found. Change the name under Settings if yours is different."
    Set Sh = ActiveWorkbook.Worksheets(shName)
End Function

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function

Private Function LastCol(ByVal ws As Worksheet) As Long
    ' Counts hidden columns too, which End(xlToLeft) would skip
    Dim c As Range
    Set c = ws.Rows(1).Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByColumns, xlPrevious)
    LastCol = 1
    If Not c Is Nothing Then LastCol = c.Column
End Function

Private Function Col(ByVal ws As Worksheet, ByVal head As String, Optional ByVal must As Boolean = True) As Long
    ' Column number of a header in row 1 (0 when it is optional and missing)
    Dim c As Long
    For c = 1 To LastCol(ws)
        If StrComp(Txt(ws.Cells(1, c).Value), head, vbTextCompare) = 0 Then
            Col = c
            Exit Function
        End If
    Next c
    If must Then Fail "Sheet """ & ws.Name & """ has no column named """ & head & """ in row 1."
End Function
