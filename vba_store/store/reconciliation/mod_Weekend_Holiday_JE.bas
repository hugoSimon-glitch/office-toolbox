Attribute VB_Name = "mod_Weekend_Holiday_JE"
' @Title: 週末/公眾假期入帳交易抽查標記
' @Covers: vba2_acc_15
' @Summary: Audit 常用：自動標示星期六、日或指定假期過賬嘅傳票。
' @Category: reconciliation
' @App: Excel
' @Macro: Flag_Weekend_Holiday_Postings
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' ActiveSheet, row 1 = header, data from row 2;
'   COL_DATE = posting date (or entry date, as you choose)
' Optional sheet "Holidays": A = Date, B = Name (row 1 header).
'   Tip: the Python tool hk_holidays_calendar.py makes this list
'   from the government 1823 holiday data.
' Output: COL_FLAG = "SAT", "SUN" or "HOLIDAY: <name>", row coloured;
'   sheet "Weekend_Holiday_JE" copies the flagged rows for sampling.
' Rows with no date or text that is not a date are flagged "NO DATE".
'==============================================================

' ---- Settings ----
Private Const COL_DATE As Long = 2       ' B
Private Const COL_FLAG As Long = 0       ' 0 = first empty column after the data
Private Const SH_HOL As String = "Holidays"
Private Const SH_OUT As String = "Weekend_Holiday_JE"
Private Const FLAG_SATURDAY As Boolean = True
Private Const FIRST_ROW As Long = 2
Private Const CLR_FLAG As Long = 10079487

Public Sub Flag_Weekend_Holiday_Postings()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet, wsH As Worksheet, wsOut As Worksheet
    Dim hol As Object
    Dim lastRow As Long, lastCol As Long, flagCol As Long, i As Long, n As Long, r As Long
    Dim data As Variant, hdata As Variant
    Dim res() As Variant
    Dim d As Date
    Dim f As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, COL_DATE).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No dates in column " & COL_DATE & ".", vbExclamation, "mod_Weekend_Holiday_JE"
        GoTo CleanExit
    End If
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    flagCol = COL_FLAG
    If flagCol = 0 Then
        flagCol = lastCol + 1
        If ws.Cells(1, lastCol).Value = "Date Flag" Then flagCol = lastCol
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set hol = CreateObject("Scripting.Dictionary")
    Set wsH = GetSheet(ActiveWorkbook, SH_HOL)
    If Not wsH Is Nothing Then
        If wsH.Cells(wsH.Rows.Count, 1).End(xlUp).Row >= 2 Then
            hdata = wsH.Range("A2:B" & wsH.Cells(wsH.Rows.Count, 1).End(xlUp).Row).Value
            For i = 1 To UBound(hdata, 1)
                If IsDate(hdata(i, 1)) Then hol(CLng(CDate(hdata(i, 1)))) = CStr(hdata(i, 2))
            Next i
        End If
    End If

    data = ws.Range(ws.Cells(FIRST_ROW, COL_DATE), ws.Cells(lastRow, COL_DATE)).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 1)
    Set wsOut = GetSheet(ActiveWorkbook, SH_OUT)
    If wsOut Is Nothing Then
        Set wsOut = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsOut.Name = SH_OUT
    End If
    wsOut.Cells.Clear
    ws.Range(ws.Cells(1, 1), ws.Cells(1, flagCol)).Copy wsOut.Range("A1")
    wsOut.Cells(1, flagCol).Value = "Date Flag"
    r = 1
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, flagCol)).Interior.Pattern = xlNone
    For i = 1 To n
        f = ""
        If IsDate(data(i, 1)) Then
            d = CDate(data(i, 1))
            If hol.Exists(CLng(Int(d))) Then
                f = "HOLIDAY: " & hol(CLng(Int(d)))
            ElseIf Weekday(d, vbMonday) = 7 Then
                f = "SUN"
            ElseIf Weekday(d, vbMonday) = 6 And FLAG_SATURDAY Then
                f = "SAT"
            End If
        ElseIf Len(Trim$(CStr(data(i, 1)))) > 0 Then
            f = "NO DATE"
        End If
        res(i, 1) = f
        If Len(f) > 0 Then
            ws.Range(ws.Cells(FIRST_ROW + i - 1, 1), ws.Cells(FIRST_ROW + i - 1, flagCol)).Interior.Color = CLR_FLAG
            r = r + 1
            ws.Range(ws.Cells(FIRST_ROW + i - 1, 1), ws.Cells(FIRST_ROW + i - 1, flagCol - 1)).Copy wsOut.Cells(r, 1)
            wsOut.Cells(r, flagCol).Value = f
        End If
    Next i
    ws.Cells(1, flagCol).Value = "Date Flag"
    ws.Cells(1, flagCol).Font.Bold = True
    ws.Cells(FIRST_ROW, flagCol).Resize(n, 1).Value = res
    wsOut.Columns.AutoFit
    ws.Activate
    MsgBox (r - 1) & " of " & n & " line(s) flagged." & IIf(hol.Count = 0, vbCrLf & "No 'Holidays' sheet, so only weekends were checked.", ""), _
           vbInformation, "mod_Weekend_Holiday_JE"

CleanExit:
    Application.CutCopyMode = False
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Weekend_Holiday_JE"
    Resume CleanExit
End Sub

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function