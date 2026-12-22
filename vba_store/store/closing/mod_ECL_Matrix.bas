Attribute VB_Name = "mod_ECL_Matrix"
' @Title: 壞帳撥備 ECL 比率自動套用
' @Covers: vba2_acc_03
' @Summary: 按帳齡 Bucket 自動 VLOOKUP/計算各客戶所需壞帳撥備。
' @Category: closing
' @App: Excel
' @Macro: Apply_ECL_Rates
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Applies expected credit loss (ECL) rates to open receivables.
' Rates sheet "ECL_Rates" (created with sample rates on first run):
'   A = From Days, B = To Days, C = Loss Rate %   (row 1 header)
'   use a negative From for "not yet due", e.g. -9999 to 0
' ActiveSheet, row 1 = header, data from row 2:
'   A = Customer, B = Amount, C = Days Overdue OR Due Date
'   (when C holds dates you are asked for the as-at date)
'   optional D = Specific % (overrides the matrix for that row)
' Output: E = Bucket, F = Rate %, G = ECL (Round 2)
' Sheet "ECL_Summary": balance, ECL and effective rate per bucket
'   and per customer, and the total allowance required.
'==============================================================

' ---- Settings ----
Private Const SH_RATES As String = "ECL_Rates"
Private Const SH_OUT As String = "ECL_Summary"
Private Const FIRST_ROW As Long = 2
Private Const NUM_FMT As String = "#,##0.00;[Red](#,##0.00)"

Public Sub Apply_ECL_Rates()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet, wsR As Worksheet, wsOut As Worksheet
    Dim lastRow As Long, i As Long, j As Long, n As Long
    Dim data As Variant, rates As Variant
    Dim res() As Variant
    Dim asAt As Variant
    Dim usesDates As Boolean
    Dim days As Double, amt As Double, rate As Double, ecl As Double
    Dim bucket As String
    Dim bBal As Object, bEcl As Object, cBal As Object, cEcl As Object
    Dim k As Variant
    Dim r As Long
    Dim totBal As Double, totEcl As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    Set wsR = GetSheet(ActiveWorkbook, SH_RATES)
    If wsR Is Nothing Then
        Set wsR = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsR.Name = SH_RATES
        wsR.Range("A1:C1").Value = Array("From Days", "To Days", "Loss Rate %")
        wsR.Range("A2:C7").Value = SampleRates()
        wsR.Columns("A:C").AutoFit
        ws.Activate
        MsgBox "Sheet '" & SH_RATES & "' was added with sample rates. Check the rates and run again.", vbInformation, "mod_ECL_Matrix"
        GoTo CleanExit
    End If
    lastRow = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No amounts in column B.", vbExclamation, "mod_ECL_Matrix"
        GoTo CleanExit
    End If
    rates = wsR.Range("A2", wsR.Cells(wsR.Cells(wsR.Rows.Count, 1).End(xlUp).Row, 3)).Value
    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 4)).Value
    n = UBound(data, 1)
    For i = 1 To n
        If IsDate(data(i, 3)) And Not IsNumeric(data(i, 3)) Then usesDates = True
        If VarType(data(i, 3)) = vbDate Then usesDates = True
    Next i
    If usesDates Then
        asAt = Application.InputBox("Column C has due dates. Enter the as-at date (dd/mm/yyyy):", "As-at date", _
                                    Format$(DateSerial(Year(Date), Month(Date), 0), "dd/mm/yyyy"), Type:=2)
        If VarType(asAt) = vbBoolean Then GoTo CleanExit
        If Not IsDate(asAt) Then
            MsgBox "Not a date: " & asAt, vbExclamation, "mod_ECL_Matrix"
            GoTo CleanExit
        End If
        asAt = CDate(asAt)
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    Set bBal = CreateObject("Scripting.Dictionary")
    Set bEcl = CreateObject("Scripting.Dictionary")
    Set cBal = CreateObject("Scripting.Dictionary")
    Set cEcl = CreateObject("Scripting.Dictionary")
    ReDim res(1 To n, 1 To 3)

    For i = 1 To n
        amt = NumOrZero(data(i, 2))
        If usesDates And IsDate(data(i, 3)) Then
            days = CDbl(CDate(asAt) - CDate(data(i, 3)))
        Else
            days = NumOrZero(data(i, 3))
        End If
        bucket = "NO BUCKET"
        rate = 0
        If Len(Trim$(CStr(data(i, 4)))) > 0 And IsNumeric(data(i, 4)) Then
            bucket = "Specific"
            rate = CDbl(data(i, 4))
        Else
            For j = 1 To UBound(rates, 1)
                If days >= NumOrZero(rates(j, 1)) And days <= NumOrZero(rates(j, 2)) Then
                    bucket = rates(j, 1) & " to " & rates(j, 2)
                    rate = NumOrZero(rates(j, 3))
                    Exit For
                End If
            Next j
        End If
        ecl = Round(amt * rate / 100, 2)
        res(i, 1) = bucket
        res(i, 2) = rate
        res(i, 3) = ecl
        bBal(bucket) = Round(bBal(bucket) + amt, 2)
        bEcl(bucket) = Round(bEcl(bucket) + ecl, 2)
        k = Trim$(CStr(data(i, 1)))
        cBal(k) = Round(cBal(k) + amt, 2)
        cEcl(k) = Round(cEcl(k) + ecl, 2)
        totBal = Round(totBal + amt, 2)
        totEcl = Round(totEcl + ecl, 2)
    Next i

    ws.Range("E1:G1").Value = Array("Bucket", "Loss Rate %", "ECL")
    ws.Range("E1:G1").Font.Bold = True
    ws.Cells(FIRST_ROW, 5).Resize(n, 3).Value = res
    ws.Cells(FIRST_ROW, 7).Resize(n, 1).NumberFormat = NUM_FMT

    Set wsOut = GetSheet(ActiveWorkbook, SH_OUT)
    If wsOut Is Nothing Then
        Set wsOut = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsOut.Name = SH_OUT
    End If
    wsOut.Cells.Clear
    wsOut.Range("A1:D1").Value = Array("Bucket", "Balance", "ECL", "Effective Rate %")
    r = 1
    For Each k In bBal.Keys
        r = r + 1
        wsOut.Cells(r, 1).Value = k
        wsOut.Cells(r, 2).Value = bBal(k)
        wsOut.Cells(r, 3).Value = bEcl(k)
        If bBal(k) <> 0 Then wsOut.Cells(r, 4).Value = Round(bEcl(k) / bBal(k) * 100, 2)
    Next k
    r = r + 1
    wsOut.Cells(r, 1).Value = "TOTAL"
    wsOut.Cells(r, 2).Value = totBal
    wsOut.Cells(r, 3).Value = totEcl
    If totBal <> 0 Then wsOut.Cells(r, 4).Value = Round(totEcl / totBal * 100, 2)
    wsOut.Rows(r).Font.Bold = True
    r = r + 2
    wsOut.Cells(r, 1).Resize(1, 3).Value = Array("Customer", "Balance", "ECL")
    wsOut.Cells(r, 1).Resize(1, 3).Font.Bold = True
    For Each k In cBal.Keys
        r = r + 1
        wsOut.Cells(r, 1).Value = k
        wsOut.Cells(r, 2).Value = cBal(k)
        wsOut.Cells(r, 3).Value = cEcl(k)
    Next k
    wsOut.Range("A1:D1").Font.Bold = True
    wsOut.Columns("B:C").NumberFormat = NUM_FMT
    wsOut.Columns("A:D").AutoFit
    ws.Activate

    MsgBox "Loss allowance required: " & Format$(totEcl, "#,##0.00") & vbCrLf & _
           "on balances of " & Format$(totBal, "#,##0.00"), vbInformation, "mod_ECL_Matrix"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_ECL_Matrix"
    Resume CleanExit
End Sub

Private Function SampleRates() As Variant
    Dim a(1 To 6, 1 To 3) As Variant
    a(1, 1) = -9999: a(1, 2) = 0: a(1, 3) = 0.5
    a(2, 1) = 1: a(2, 2) = 30: a(2, 3) = 1.5
    a(3, 1) = 31: a(3, 2) = 60: a(3, 3) = 4
    a(4, 1) = 61: a(4, 2) = 90: a(4, 3) = 10
    a(5, 1) = 91: a(5, 2) = 180: a(5, 3) = 30
    a(6, 1) = 181: a(6, 2) = 99999: a(6, 3) = 60
    SampleRates = a
End Function

Private Function NumOrZero(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then NumOrZero = CDbl(v)
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function