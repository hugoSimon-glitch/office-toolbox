Attribute VB_Name = "mod_Materiality_Flag"
' @Title: 大額異動交易 (Materiality) 抽樣標記
' @Category: closing
' @App: Excel
' @Macro: Flag_Material_Items
' @Summary: 按設定重要度金額閾值自動篩選並標記待抽查項目。
' @Covers: vba_acc_19
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Materiality_Flag  (covers vba_acc_19)
' Flag transactions at or above a materiality / sampling threshold.
'   ActiveSheet, row 1 = header, data from row 2.
'   You are asked for the amount column (default AMT_COL) and the
'   threshold (default DEFAULT_THRESHOLD). Absolute amounts are used,
'   so large credits are caught too.
' Output:
'   next free column "Sample Flag": "SELECT" (>= threshold) or
'   "NEAR" (>= NEAR_PCT of threshold); SELECT rows are coloured.
'   Sheet "Sample_Selection" gets a copy of all SELECT rows (values)
'   with the source row number, plus a coverage summary.
'==============================================================

Private Const AMT_COL As String = "D"
Private Const DEFAULT_THRESHOLD As Double = 100000
Private Const NEAR_PCT As Double = 0.75
Private Const FIRST_ROW As Long = 2
Private Const SH_OUT As String = "Sample_Selection"
Private Const CLR_SEL As Long = 10284031
Private Const FLAG_HEADER As String = "Sample Flag"

Public Sub Flag_Material_Items()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim wsO As Worksheet
    Dim txt As String
    Dim col As Long
    Dim thr As Double
    Dim lastRow As Long
    Dim lastCol As Long
    Dim flagCol As Long
    Dim r As Long
    Dim v As Variant
    Dim outRow As Long
    Dim nSel As Long
    Dim totAbs As Double
    Dim selAbs As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    txt = InputBox("Amount column letter:", "mod_Materiality_Flag", AMT_COL)
    If Len(Trim$(txt)) = 0 Then GoTo CleanExit
    col = ws.Range(Trim$(txt) & "1").Column
    txt = InputBox("Threshold (absolute amount):", "mod_Materiality_Flag", CStr(DEFAULT_THRESHOLD))
    If Not IsNumeric(txt) Then GoTo CleanExit
    thr = Abs(CDbl(txt))
    If thr = 0 Then GoTo CleanExit

    lastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
    If lastRow < FIRST_ROW Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' reuse an existing flag column or add one after the last header
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    flagCol = 0
    For r = 1 To lastCol
        If CStr(ws.Cells(1, r).Value) = FLAG_HEADER Then flagCol = r
    Next r
    If flagCol = 0 Then
        flagCol = lastCol + 1
        ws.Cells(1, flagCol).Value = FLAG_HEADER
        ws.Cells(1, flagCol).Font.Bold = True
        lastCol = flagCol
    End If
    ws.Range(ws.Cells(FIRST_ROW, flagCol), ws.Cells(lastRow, flagCol)).ClearContents
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, flagCol)).Interior.Pattern = xlNone

    Set wsO = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsO.Cells.Clear
    wsO.Cells(3, 1).Value = "Source row"
    ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).Copy
    wsO.Cells(3, 2).PasteSpecial xlPasteValues
    Application.CutCopyMode = False
    wsO.Rows(3).Font.Bold = True
    outRow = 3

    For r = FIRST_ROW To lastRow
        v = ws.Cells(r, col).Value
        If Not IsError(v) And Not IsEmpty(v) And IsNumeric(v) Then
            totAbs = totAbs + Abs(CDbl(v))
            If Abs(CDbl(v)) >= thr Then
                ws.Cells(r, flagCol).Value = "SELECT"
                ws.Range(ws.Cells(r, 1), ws.Cells(r, flagCol)).Interior.Color = CLR_SEL
                outRow = outRow + 1
                wsO.Cells(outRow, 1).Value = r
                wsO.Cells(outRow, 2).Resize(1, lastCol).Value = ws.Cells(r, 1).Resize(1, lastCol).Value
                nSel = nSel + 1
                selAbs = selAbs + Abs(CDbl(v))
            ElseIf Abs(CDbl(v)) >= thr * NEAR_PCT Then
                ws.Cells(r, flagCol).Value = "NEAR"
            End If
        End If
    Next r

    wsO.Range("A1").Value = "Threshold " & Format(thr, "#,##0.00") & " | items selected " & nSel & _
        " | value covered " & Format(selAbs, "#,##0.00") & " of " & Format(totAbs, "#,##0.00") & _
        IIf(totAbs > 0, " (" & Format(selAbs / totAbs, "0.0%") & ")", "")
    wsO.Range("A1").Font.Bold = True
    wsO.Columns.AutoFit
    ws.Activate

    MsgBox nSel & " item(s) selected. Coverage: " & IIf(totAbs > 0, Format(selAbs / IIf(totAbs = 0, 1, totAbs), "0.0%"), "n/a"), _
           vbInformation, "mod_Materiality_Flag"

CleanExit:
    Application.CutCopyMode = False
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Materiality_Flag"
    Resume CleanExit
End Sub

Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function