Attribute VB_Name = "mod_CashFlow_13W"
' @Title: 現金流 (Cash Flow) 週度滾動預測表
' @Category: closing
' @App: Excel
' @Macro: Build_CashFlow_13W
' @Summary: 匯總預計收款與付款日期，自動計算未來 13 週結餘。
' @Covers: vba_acc_10
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_CashFlow_13W  (covers vba_acc_10)
' 13-week rolling cash-flow forecast.
'   Sheet "CF_Items", row 1 = header, data from row 2:
'   col A = Type: "In" (receipt) or "Out" (payment)
'   col B = Description / party
'   col C = Expected date
'   col D = Amount (positive number)
' You enter the opening cash balance and the forecast start date
' (rounded back to that week's Monday).
' Items dated before week 1 are treated as overdue and put in week 1.
' Items after week 13 are ignored (count shown at the end).
' Output sheet "CF_13W": Opening, Receipts, Payments, Net, Closing per
' week; any week with a negative closing balance is red.
'==============================================================

Private Const SH_IN As String = "CF_Items"
Private Const SH_OUT As String = "CF_13W"
Private Const FIRST_ROW As Long = 2
Private Const N_WEEKS As Long = 13
Private Const CLR_BAD As Long = 13551615

Public Sub Build_CashFlow_13W()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wsI As Worksheet
    Dim wsO As Worksheet
    Dim txt As String
    Dim openCash As Double
    Dim wk1 As Date
    Dim lastRow As Long
    Dim r As Long
    Dim w As Long
    Dim rec(1 To N_WEEKS) As Double
    Dim pay(1 To N_WEEKS) As Double
    Dim dt As Date
    Dim amt As Double
    Dim typ As String
    Dim bal As Double
    Dim nLater As Long
    Dim nBad As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    txt = InputBox("Opening cash balance:", "mod_CashFlow_13W", "0")
    If Len(Trim$(txt)) = 0 Or Not IsNumeric(txt) Then GoTo CleanExit
    openCash = Round(CDbl(txt), 2)
    txt = InputBox("Forecast start date (yyyy-mm-dd):", "mod_CashFlow_13W", Format(Date, "yyyy-mm-dd"))
    If Not IsDate(txt) Then GoTo CleanExit
    wk1 = CDate(txt) - Weekday(CDate(txt), vbMonday) + 1

    Set wsI = ActiveWorkbook.Worksheets(SH_IN)
    lastRow = wsI.Cells(wsI.Rows.Count, 1).End(xlUp).Row

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    For r = FIRST_ROW To lastRow
        typ = UCase$(Trim$(CStr(wsI.Cells(r, 1).Value)))
        If (typ = "IN" Or typ = "OUT") And IsDate(wsI.Cells(r, 3).Value) And IsNumeric(wsI.Cells(r, 4).Value) _
           And Not IsEmpty(wsI.Cells(r, 4).Value) Then
            dt = CDate(wsI.Cells(r, 3).Value)
            amt = Round(Abs(CDbl(wsI.Cells(r, 4).Value)), 2)
            If dt < wk1 Then
                w = 1
            Else
                w = Int((dt - wk1) / 7) + 1
            End If
            If w > N_WEEKS Then
                nLater = nLater + 1
            ElseIf typ = "IN" Then
                rec(w) = Round(rec(w) + amt, 2)
            Else
                pay(w) = Round(pay(w) + amt, 2)
            End If
        ElseIf Len(typ) > 0 Then
            nBad = nBad + 1
        End If
    Next r

    Set wsO = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsO.Cells.Clear
    wsO.Range("A1").Value = "13-week cash-flow forecast from " & Format(wk1, "yyyy-mm-dd")
    wsO.Range("A1").Font.Bold = True
    wsO.Range("A3:A8").Value = Application.Transpose(Array("Week starting", "Opening cash", "Receipts", "Payments", "Net flow", "Closing cash"))
    wsO.Range("A3:A8").Font.Bold = True

    bal = openCash
    For w = 1 To N_WEEKS
        wsO.Cells(3, w + 1).Value = wk1 + (w - 1) * 7
        wsO.Cells(4, w + 1).Value = bal
        wsO.Cells(5, w + 1).Value = rec(w)
        wsO.Cells(6, w + 1).Value = -pay(w)
        wsO.Cells(7, w + 1).Value = Round(rec(w) - pay(w), 2)
        bal = Round(bal + rec(w) - pay(w), 2)
        wsO.Cells(8, w + 1).Value = bal
        If bal < 0 Then wsO.Cells(8, w + 1).Interior.Color = CLR_BAD
    Next w
    wsO.Range(wsO.Cells(3, 2), wsO.Cells(3, N_WEEKS + 1)).NumberFormat = "dd-mmm"
    wsO.Range(wsO.Cells(3, 2), wsO.Cells(3, N_WEEKS + 1)).Font.Bold = True
    wsO.Range(wsO.Cells(4, 2), wsO.Cells(8, N_WEEKS + 1)).NumberFormat = "#,##0;[Red](#,##0)"
    wsO.Range(wsO.Cells(8, 1), wsO.Cells(8, N_WEEKS + 1)).Borders(xlEdgeTop).LineStyle = xlContinuous
    wsO.Range(wsO.Cells(8, 1), wsO.Cells(8, N_WEEKS + 1)).Font.Bold = True
    wsO.Columns.AutoFit
    wsO.Activate

    MsgBox "Forecast built." & vbCrLf & _
           "Items after week " & N_WEEKS & " (ignored): " & nLater & vbCrLf & _
           "Rows skipped (bad type / date / amount): " & nBad, vbInformation, "mod_CashFlow_13W"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_CashFlow_13W"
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