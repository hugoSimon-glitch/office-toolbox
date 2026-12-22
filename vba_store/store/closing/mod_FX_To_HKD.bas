Attribute VB_Name = "mod_FX_To_HKD"
' @Title: 多幣別金額自動換算 HKD 總表
' @Covers: vba2_acc_13
' @Summary: 根據幣種欄讀取匯率表並填入統一港幣欄位。
' @Category: closing
' @App: Excel
' @Macro: Convert_To_HKD
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Rate sheet "FX_Rates" (same layout as mod_FX_Reval):
'   A = Currency code (USD, EUR, RMB/CNY ...), B = Rate
'   (HKD per 1 unit of currency), row 1 = header
' ActiveSheet, row 1 = header, data from row 2:
'   COL_CCY = Currency code, COL_AMT = Amount in that currency
' Output: COL_RATE = rate used, COL_HKD = Round(Amount x Rate, 2)
'   HKD rows use rate 1. Missing currencies show "NO RATE" in yellow.
'   A total in HKD is written under the HKD column.
' CNY and RMB are treated as the same currency.
'==============================================================

' ---- Settings ----
Private Const SH_RATES As String = "FX_Rates"
Private Const COL_CCY As Long = 2       ' B
Private Const COL_AMT As Long = 3       ' C
Private Const COL_RATE As Long = 4      ' D (output)
Private Const COL_HKD As Long = 5       ' E (output)
Private Const FIRST_ROW As Long = 2
Private Const CLR_MISS As Long = 10092543

Public Sub Convert_To_HKD()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet, wsR As Worksheet
    Dim rates As Object
    Dim rdata As Variant, data As Variant
    Dim res() As Variant
    Dim lastRow As Long, i As Long, n As Long, nMiss As Long
    Dim ccy As String
    Dim tot As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    Set wsR = GetSheet(ActiveWorkbook, SH_RATES)
    If wsR Is Nothing Then
        MsgBox "Add a sheet '" & SH_RATES & "' with Currency in A and HKD rate in B.", vbExclamation, "mod_FX_To_HKD"
        GoTo CleanExit
    End If
    lastRow = ws.Cells(ws.Rows.Count, COL_CCY).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No currency codes in column " & Split(ws.Cells(1, COL_CCY).Address, "$")(1) & ".", vbExclamation, "mod_FX_To_HKD"
        GoTo CleanExit
    End If
    If LCase$(CStr(ws.Cells(lastRow, COL_RATE).Value)) = "total" Then lastRow = lastRow - 1
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set rates = CreateObject("Scripting.Dictionary")
    rates.CompareMode = vbTextCompare
    rdata = wsR.Range("A1:B" & wsR.Cells(wsR.Rows.Count, 1).End(xlUp).Row).Value
    For i = 2 To UBound(rdata, 1)
        If IsNumeric(rdata(i, 2)) And Not IsEmpty(rdata(i, 2)) Then rates(Norm(CStr(rdata(i, 1)))) = CDbl(rdata(i, 2))
    Next i
    rates("HKD") = 1

    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_AMT)).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 2)
    ws.Range(ws.Cells(FIRST_ROW, COL_RATE), ws.Cells(lastRow, COL_HKD)).Interior.Pattern = xlNone
    For i = 1 To n
        ccy = Norm(CStr(data(i, COL_CCY)))
        If Len(ccy) > 0 Then
            If rates.Exists(ccy) Then
                res(i, 1) = rates(ccy)
                If IsNumeric(data(i, COL_AMT)) And Not IsEmpty(data(i, COL_AMT)) Then
                    res(i, 2) = Round(CDbl(data(i, COL_AMT)) * rates(ccy), 2)
                    tot = Round(tot + res(i, 2), 2)
                End If
            Else
                res(i, 1) = "NO RATE"
                ws.Cells(FIRST_ROW + i - 1, COL_RATE).Interior.Color = CLR_MISS
                nMiss = nMiss + 1
            End If
        End If
    Next i
    ws.Cells(1, COL_RATE).Value = "Rate to HKD"
    ws.Cells(1, COL_HKD).Value = "Amount HKD"
    ws.Range(ws.Cells(1, COL_RATE), ws.Cells(1, COL_HKD)).Font.Bold = True
    ws.Cells(FIRST_ROW, COL_RATE).Resize(n, 2).Value = res
    ws.Cells(FIRST_ROW, COL_HKD).Resize(n + 1, 1).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Cells(lastRow + 1, COL_RATE).Value = "Total"
    ws.Cells(lastRow + 1, COL_HKD).Value = tot
    ws.Cells(lastRow + 1, COL_RATE).Resize(1, 2).Font.Bold = True
    MsgBox "Total HKD " & Format$(tot, "#,##0.00") & IIf(nMiss > 0, vbCrLf & nMiss & " row(s) with no rate (yellow).", ""), _
           IIf(nMiss > 0, vbExclamation, vbInformation), "mod_FX_To_HKD"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_FX_To_HKD"
    Resume CleanExit
End Sub

Private Function Norm(ByVal c As String) As String
    c = UCase$(Trim$(c))
    If c = "CNY" Then c = "RMB"
    Norm = c
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function