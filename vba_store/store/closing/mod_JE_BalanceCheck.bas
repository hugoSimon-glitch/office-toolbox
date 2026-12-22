Attribute VB_Name = "mod_JE_BalanceCheck"
' @Title: ERP 匯出檔自動套用 Journal Entry 檢查
' @Category: closing
' @App: Excel
' @Macro: Run_JE_BalanceCheck
' @Summary: 按 Journal No. 分組檢查每一張 JE 嘅 Debit 是否等於 Credit，標示唔平衡嘅單號俾你即刻跟進。
' @Covers: sug-006, vba_acc_02
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_JE_BalanceCheck  (covers sug-006, vba_acc_02)
' Check that every journal (Journal No.) has Debit = Credit.
'   ActiveSheet, row 1 = header, data from row 2
'   col A = Journal No.,  col D = Debit,  col E = Credit
' Output: col F "Status" on every line = "BALANCED" or the
'         difference (Dr - Cr) of that journal, unbalanced lines red.
'         Sheet "JE_Unbalanced" lists each unbalanced journal.
'==============================================================

Private Const COL_JNL As Long = 1      ' A
Private Const COL_DR As Long = 4       ' D
Private Const COL_CR As Long = 5       ' E
Private Const COL_STATUS As Long = 6   ' F
Private Const FIRST_ROW As Long = 2
Private Const SH_OUT As String = "JE_Unbalanced"
Private Const CLR_BAD As Long = 13551615   ' RGB(255,199,206)

Public Sub Run_JE_BalanceCheck()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim wsOut As Worksheet
    Dim lastRow As Long
    Dim data As Variant
    Dim dr As Object
    Dim cr As Object
    Dim i As Long
    Dim key As String
    Dim statusArr() As Variant
    Dim diff As Double
    Dim k As Variant
    Dim outRow As Long
    Dim nBad As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, COL_JNL).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No journal lines found in column A.", vbExclamation, "mod_JE_BalanceCheck"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set dr = CreateObject("Scripting.Dictionary")
    Set cr = CreateObject("Scripting.Dictionary")
    dr.CompareMode = vbTextCompare
    cr.CompareMode = vbTextCompare

    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_CR)).Value
    For i = 1 To UBound(data, 1)
        key = Trim$(CStr(data(i, COL_JNL)))
        If Len(key) > 0 Then
            dr(key) = Round(dr(key) + NumOrZero(data(i, COL_DR)), 2)
            cr(key) = Round(cr(key) + NumOrZero(data(i, COL_CR)), 2)
        End If
    Next i

    ReDim statusArr(1 To UBound(data, 1), 1 To 1)
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_STATUS)).Interior.Pattern = xlNone
    For i = 1 To UBound(data, 1)
        key = Trim$(CStr(data(i, COL_JNL)))
        If Len(key) > 0 Then
            diff = Round(dr(key) - cr(key), 2)
            If diff = 0 Then
                statusArr(i, 1) = "BALANCED"
            Else
                statusArr(i, 1) = diff
                ws.Range(ws.Cells(FIRST_ROW + i - 1, 1), ws.Cells(FIRST_ROW + i - 1, COL_STATUS)).Interior.Color = CLR_BAD
            End If
        End If
    Next i
    ws.Cells(1, COL_STATUS).Value = "Status"
    ws.Cells(1, COL_STATUS).Font.Bold = True
    ws.Cells(FIRST_ROW, COL_STATUS).Resize(UBound(statusArr, 1), 1).Value = statusArr
    ws.Columns(COL_STATUS).NumberFormat = "#,##0.00;[Red]-#,##0.00"

    Set wsOut = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsOut.Cells.Clear
    wsOut.Range("A1:D1").Value = Array("Journal No.", "Total Debit", "Total Credit", "Difference (Dr - Cr)")
    wsOut.Range("A1:D1").Font.Bold = True
    outRow = 1
    For Each k In dr.Keys
        diff = Round(dr(k) - cr(k), 2)
        If diff <> 0 Then
            outRow = outRow + 1
            wsOut.Cells(outRow, 1).NumberFormat = "@"
            wsOut.Cells(outRow, 1).Value = k
            wsOut.Cells(outRow, 2).Value = dr(k)
            wsOut.Cells(outRow, 3).Value = cr(k)
            wsOut.Cells(outRow, 4).Value = diff
            nBad = nBad + 1
        End If
    Next k
    wsOut.Columns("B:D").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    wsOut.Columns("A:D").AutoFit
    ws.Activate

    MsgBox "Journals checked: " & dr.Count & vbCrLf & "Unbalanced: " & nBad & _
           IIf(nBad > 0, " (see sheet " & SH_OUT & ")", ""), vbInformation, "mod_JE_BalanceCheck"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_JE_BalanceCheck"
    Resume CleanExit
End Sub

Private Function NumOrZero(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then NumOrZero = CDbl(v)
End Function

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