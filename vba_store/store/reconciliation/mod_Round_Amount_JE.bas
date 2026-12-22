Attribute VB_Name = "mod_Round_Amount_JE"
' @Title: 整數大額手工傳票篩選器
' @Covers: vba2_acc_16
' @Summary: 標出尾數為 000/0000 嘅大額手工 Journal 方便審計抽樣。
' @Category: reconciliation
' @App: Excel
' @Macro: Flag_Round_Large_JE
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Journal-entry testing: large, round amounts keyed by hand are a
' common fraud-risk sample criterion.
' ActiveSheet, row 1 = header, data from row 2:
'   COL_AMT = amount (or debit; credit in COL_AMT2 if you have two)
'   COL_SRC = source / type column; only rows whose value contains
'             MANUAL_WORD are tested (set COL_SRC = 0 to test all)
' A row is flagged when |amount| >= MIN_AMOUNT and the amount is a
' whole multiple of 1,000 ("000") or 10,000 ("0000").
' Output: COL_FLAG = "ROUND 0000" / "ROUND 000", row coloured, and
'   sheet "Round_JE" with the flagged rows, largest first.
'==============================================================

' ---- Settings ----
Private Const COL_AMT As Long = 4        ' D
Private Const COL_AMT2 As Long = 5       ' E (0 if none)
Private Const COL_SRC As Long = 6        ' F (0 = test every row)
Private Const MANUAL_WORD As String = "manual"
Private Const MIN_AMOUNT As Double = 100000
Private Const SH_OUT As String = "Round_JE"
Private Const FIRST_ROW As Long = 2
Private Const CLR_FLAG As Long = 13551615

Public Sub Flag_Round_Large_JE()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet, wsOut As Worksheet
    Dim lastRow As Long, lastCol As Long, flagCol As Long, i As Long, n As Long, r As Long
    Dim data As Variant
    Dim res() As Variant
    Dim a As Double
    Dim f As String
    Dim isManual As Boolean

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No journal lines found.", vbExclamation, "mod_Round_Amount_JE"
        GoTo CleanExit
    End If
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    flagCol = IIf(ws.Cells(1, lastCol).Value = "Round Flag", lastCol, lastCol + 1)
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, MaxL(flagCol, MaxL(COL_AMT, MaxL(COL_AMT2, COL_SRC))))).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 1)
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, flagCol)).Interior.Pattern = xlNone
    Set wsOut = GetSheet(ActiveWorkbook, SH_OUT)
    If wsOut Is Nothing Then
        Set wsOut = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsOut.Name = SH_OUT
    End If
    wsOut.Cells.Clear
    ws.Range(ws.Cells(1, 1), ws.Cells(1, flagCol - 1)).Copy wsOut.Range("A1")
    wsOut.Cells(1, flagCol).Value = "Round Flag"
    wsOut.Cells(1, flagCol + 1).Value = "Abs Amount"
    r = 1
    For i = 1 To n
        a = Abs(Num(data(i, COL_AMT)))
        If COL_AMT2 > 0 Then
            If Abs(Num(data(i, COL_AMT2))) > a Then a = Abs(Num(data(i, COL_AMT2)))
        End If
        isManual = True
        If COL_SRC > 0 Then isManual = (InStr(1, CStr(data(i, COL_SRC)), MANUAL_WORD, vbTextCompare) > 0)
        f = ""
        If isManual And a >= MIN_AMOUNT Then
            If Round(a, 2) = Int(a) Then
                If a - Int(a / 10000) * 10000 = 0 Then
                    f = "ROUND 0000"
                ElseIf a - Int(a / 1000) * 1000 = 0 Then
                    f = "ROUND 000"
                End If
            End If
        End If
        res(i, 1) = f
        If Len(f) > 0 Then
            ws.Range(ws.Cells(FIRST_ROW + i - 1, 1), ws.Cells(FIRST_ROW + i - 1, flagCol)).Interior.Color = CLR_FLAG
            r = r + 1
            ws.Range(ws.Cells(FIRST_ROW + i - 1, 1), ws.Cells(FIRST_ROW + i - 1, flagCol - 1)).Copy wsOut.Cells(r, 1)
            wsOut.Cells(r, flagCol).Value = f
            wsOut.Cells(r, flagCol + 1).Value = a
        End If
    Next i
    ws.Cells(1, flagCol).Value = "Round Flag"
    ws.Cells(1, flagCol).Font.Bold = True
    ws.Cells(FIRST_ROW, flagCol).Resize(n, 1).Value = res
    If r > 2 Then
        wsOut.Range(wsOut.Cells(1, 1), wsOut.Cells(r, flagCol + 1)).Sort _
            Key1:=wsOut.Cells(2, flagCol + 1), Order1:=xlDescending, Header:=xlYes
    End If
    wsOut.Columns.AutoFit
    ws.Activate
    MsgBox (r - 1) & " round-sum line(s) of " & Format$(MIN_AMOUNT, "#,##0") & " or more.", vbInformation, "mod_Round_Amount_JE"

CleanExit:
    Application.CutCopyMode = False
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Round_Amount_JE"
    Resume CleanExit
End Sub

Private Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    MaxL = IIf(a > b, a, b)
End Function

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function