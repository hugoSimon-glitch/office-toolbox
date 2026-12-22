Attribute VB_Name = "mod_Commission_Tiers"
' @Title: 員工佣金階梯比例自動計算
' @Covers: vba2_acc_09
' @Summary: 按銷售額級距自動套用對應佣金百分比並輸出總表。
' @Category: closing
' @App: Excel
' @Macro: Calc_Commission
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Commission by sales tiers.
' Tier sheet "Comm_Tiers" (created with an example on first run):
'   A = From (sales amount), B = Rate %      row 1 = header
' ActiveSheet, row 1 = header, data from row 2:
'   A = Employee, B = Sales
' MODE (setting below):
'   "SLAB"        whole sales at the rate of the highest tier reached
'   "PROGRESSIVE" each part of sales at its own tier rate
' Output: C = Top rate %, D = Commission (Round 2), E = Breakdown,
'   and a total row under the data.
'==============================================================

' ---- Settings ----
Private Const SH_TIERS As String = "Comm_Tiers"
Private Const MODE As String = "SLAB"
Private Const CAP As Double = 0               ' 0 = no maximum per person
Private Const FIRST_ROW As Long = 2

Public Sub Calc_Commission()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet, wsT As Worksheet
    Dim tiers As Variant
    Dim lastRow As Long, tLast As Long, i As Long, j As Long, n As Long
    Dim data As Variant
    Dim res() As Variant
    Dim sales As Double, com As Double, part As Double, hi As Double, topRate As Double
    Dim how As String
    Dim tot As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    Set wsT = GetSheet(ActiveWorkbook, SH_TIERS)
    If wsT Is Nothing Then
        Set wsT = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsT.Name = SH_TIERS
        wsT.Range("A1:B5").Value = TierExample()
        wsT.Columns("A:B").AutoFit
        ws.Activate
        MsgBox "Sheet '" & SH_TIERS & "' was added with an example. Enter your tiers (lowest first) and run again.", vbInformation, "mod_Commission_Tiers"
        GoTo CleanExit
    End If
    tLast = wsT.Cells(wsT.Rows.Count, 1).End(xlUp).Row
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If LCase$(CStr(ws.Cells(lastRow, 1).Value)) = "total" Then lastRow = lastRow - 1
    If tLast < 2 Or lastRow < FIRST_ROW Then
        MsgBox "Need tiers on " & SH_TIERS & " and employees in column A.", vbExclamation, "mod_Commission_Tiers"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    tiers = wsT.Range("A2:B" & tLast).Value
    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 2)).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 3)
    For i = 1 To n
        sales = 0
        If IsNumeric(data(i, 2)) And Not IsEmpty(data(i, 2)) Then sales = CDbl(data(i, 2))
        com = 0
        how = ""
        topRate = 0
        For j = 1 To UBound(tiers, 1)
            If sales >= CDbl(tiers(j, 1)) Then topRate = CDbl(tiers(j, 2))
        Next j
        If UCase$(MODE) = "PROGRESSIVE" Then
            For j = 1 To UBound(tiers, 1)
                If j < UBound(tiers, 1) Then hi = CDbl(tiers(j + 1, 1)) Else hi = sales
                part = IIf(sales < hi, sales, hi) - CDbl(tiers(j, 1))
                If part > 0 And CDbl(tiers(j, 2)) > 0 Then
                    com = com + part * CDbl(tiers(j, 2)) / 100
                    how = how & Format$(part, "#,##0") & " x " & tiers(j, 2) & "% + "
                End If
            Next j
            If Len(how) > 0 Then how = Left$(how, Len(how) - 3)
        Else
            com = sales * topRate / 100
            how = Format$(sales, "#,##0.00") & " x " & topRate & "%"
        End If
        com = Round(com, 2)
        If CAP > 0 And com > CAP Then
            com = CAP
            how = how & " (capped)"
        End If
        res(i, 1) = topRate
        res(i, 2) = com
        res(i, 3) = how
        tot = Round(tot + com, 2)
    Next i
    ws.Range("C1:E1").Value = Array("Top Rate %", "Commission", "Breakdown")
    ws.Range("C1:E1").Font.Bold = True
    ws.Cells(FIRST_ROW, 3).Resize(n, 3).Value = res
    ws.Cells(FIRST_ROW, 4).Resize(n + 1, 1).NumberFormat = "#,##0.00"
    ws.Cells(lastRow + 1, 1).Value = "Total"
    ws.Cells(lastRow + 1, 4).Value = tot
    ws.Rows(lastRow + 1).Font.Bold = True
    ws.Columns("C:E").AutoFit
    MsgBox n & " employee(s), commission " & Format$(tot, "#,##0.00") & " (" & MODE & ").", vbInformation, "mod_Commission_Tiers"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Commission_Tiers"
    Resume CleanExit
End Sub

Private Function TierExample() As Variant
    Dim a(1 To 5, 1 To 2) As Variant
    a(1, 1) = "From": a(1, 2) = "Rate %"
    a(2, 1) = 0: a(2, 2) = 0
    a(3, 1) = 100000: a(3, 2) = 2
    a(4, 1) = 300000: a(4, 2) = 3.5
    a(5, 1) = 500000: a(5, 2) = 5
    TierExample = a
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function