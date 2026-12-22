Attribute VB_Name = "mod_IFRS16_Schedule"
' @Title: IFRS 16 租賃攤銷表自動產生器
' @Covers: vba2_acc_01
' @Summary: 輸入租期、月租同折現率，自動生成完整攤銷表同 Journal 摘要。
' @Category: closing
' @App: Excel
' @Macro: Build_IFRS16_Schedule
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Builds the lease liability and right-of-use (ROU) asset schedule
' for one lease, plus a journal summary by year.
'
' Input sheet "Lease_Input" (created with a template on first run):
'   B1 = Payment per month (HKD)        B2 = Lease term (months)
'   B3 = Annual discount rate %          B4 = Commencement date
'   B5 = Timing: Arrears or Advance      B6 = Initial direct costs
'   B7 = Lease incentives received
' Monthly rate = annual rate / 12. Last period's interest absorbs
' rounding so the liability ends at exactly 0.00.
' Output sheet "IFRS16_Schedule": period, month, opening liability,
'   interest, payment, closing liability, ROU opening NBV,
'   depreciation (straight-line), closing NBV; then a journal
'   summary by calendar year.
'==============================================================

' ---- Settings ----
Private Const SH_IN As String = "Lease_Input"
Private Const SH_OUT As String = "IFRS16_Schedule"
Private Const NUM_FMT As String = "#,##0.00;[Red](#,##0.00)"

Public Sub Build_IFRS16_Schedule()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim wsIn As Worksheet
    Dim ws As Worksheet
    Dim pay As Double, rateA As Double, r As Double
    Dim n As Long, i As Long
    Dim startDt As Date
    Dim advance As Boolean
    Dim idc As Double, incent As Double
    Dim pv As Double, bal As Double, opening As Double
    Dim interest As Double, closing As Double
    Dim rou As Double, dep As Double, nbv As Double
    Dim outArr() As Variant
    Dim yr As Object
    Dim k As Variant
    Dim y As String
    Dim rowJ As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set wsIn = GetSheet(ActiveWorkbook, SH_IN)
    If wsIn Is Nothing Then
        MakeTemplate
        MsgBox "A sheet '" & SH_IN & "' was added. Fill in B1:B7 and run the macro again.", vbInformation, "mod_IFRS16_Schedule"
        GoTo CleanExit
    End If

    pay = Val(CStr(wsIn.Range("B1").Value))
    n = CLng(Val(CStr(wsIn.Range("B2").Value)))
    rateA = Val(CStr(wsIn.Range("B3").Value)) / 100
    If Not IsDate(wsIn.Range("B4").Value) Or pay <= 0 Or n <= 0 Then
        MsgBox "Check B1 (payment), B2 (months) and B4 (start date) on " & SH_IN & ".", vbExclamation, "mod_IFRS16_Schedule"
        GoTo CleanExit
    End If
    startDt = CDate(wsIn.Range("B4").Value)
    advance = (LCase$(Trim$(CStr(wsIn.Range("B5").Value))) = "advance")
    idc = Val(CStr(wsIn.Range("B6").Value))
    incent = Val(CStr(wsIn.Range("B7").Value))

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    r = rateA / 12
    If r = 0 Then
        pv = pay * n
    Else
        pv = pay * (1 - (1 + r) ^ (-n)) / r
        If advance Then pv = pv * (1 + r)
    End If
    pv = Round(pv, 2)
    rou = Round(pv + idc - incent, 2)
    dep = Round(rou / n, 2)

    ReDim outArr(1 To n, 1 To 9)
    Set yr = CreateObject("Scripting.Dictionary")
    bal = pv
    nbv = rou
    For i = 1 To n
        opening = bal
        If advance Then
            interest = Round((opening - pay) * r, 2)
            closing = Round(opening - pay + interest, 2)
        Else
            interest = Round(opening * r, 2)
            closing = Round(opening + interest - pay, 2)
        End If
        If i = n Then
            interest = Round(interest - closing, 2)
            closing = 0
        End If
        outArr(i, 1) = i
        outArr(i, 2) = Format$(DateSerial(Year(startDt), Month(startDt) + i - 1, 1), "yyyy-mm")
        outArr(i, 3) = Round(opening, 2)
        outArr(i, 4) = interest
        outArr(i, 5) = pay
        outArr(i, 6) = closing
        outArr(i, 7) = Round(nbv, 2)
        If i = n Then
            outArr(i, 8) = Round(nbv, 2)
        Else
            outArr(i, 8) = dep
        End If
        outArr(i, 9) = Round(nbv - outArr(i, 8), 2)
        nbv = outArr(i, 9)
        bal = closing
        y = Left$(CStr(outArr(i, 2)), 4)
        If Not yr.Exists(y) Then yr(y) = Array(0#, 0#, 0#)
        yr(y) = Array(Round(yr(y)(0) + interest, 2), Round(yr(y)(1) + pay, 2), Round(yr(y)(2) + outArr(i, 8), 2))
    Next i

    Set ws = GetSheet(ActiveWorkbook, SH_OUT)
    If ws Is Nothing Then
        Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        ws.Name = SH_OUT
    End If
    ws.Cells.Clear
    ws.Range("A1").Value = "IFRS 16 lease schedule"
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Initial lease liability"
    ws.Range("C2").Value = pv
    ws.Range("A3").Value = "Initial ROU asset"
    ws.Range("C3").Value = rou
    ws.Range("A4").Value = "Monthly rate"
    ws.Range("C4").Value = r
    ws.Range("C4").NumberFormat = "0.000000%"
    ws.Range("A6:I6").Value = Array("Period", "Month", "Opening Liability", "Interest", "Payment", _
                                    "Closing Liability", "ROU Opening NBV", "Depreciation", "ROU Closing NBV")
    ws.Range("A6:I6").Font.Bold = True
    ws.Range("A7").Resize(n, 9).Value = outArr
    ws.Range("C2:C3").NumberFormat = NUM_FMT
    ws.Range("C7").Resize(n, 7).NumberFormat = NUM_FMT

    rowJ = n + 9
    ws.Cells(rowJ, 1).Value = "Journal summary"
    ws.Cells(rowJ, 1).Font.Bold = True
    rowJ = rowJ + 1
    ws.Cells(rowJ, 1).Resize(1, 4).Value = Array("Entry", "Dr/Cr", "Account", "Amount")
    ws.Cells(rowJ, 1).Resize(1, 4).Font.Bold = True
    rowJ = AddJ(ws, rowJ, "Initial recognition", "Dr", "Right-of-use asset", rou)
    rowJ = AddJ(ws, rowJ, "Initial recognition", "Cr", "Lease liability", pv)
    If Round(rou - pv, 2) <> 0 Then
        rowJ = AddJ(ws, rowJ, "Initial recognition", IIf(rou > pv, "Cr", "Dr"), "Cash / accruals (IDC, incentives)", Abs(Round(rou - pv, 2)))
    End If
    For Each k In yr.Keys
        rowJ = AddJ(ws, rowJ, "Year " & k, "Dr", "Interest expense on lease", yr(k)(0))
        rowJ = AddJ(ws, rowJ, "Year " & k, "Dr", "Lease liability", Round(yr(k)(1) - yr(k)(0), 2))
        rowJ = AddJ(ws, rowJ, "Year " & k, "Cr", "Cash", yr(k)(1))
        rowJ = AddJ(ws, rowJ, "Year " & k, "Dr", "Depreciation - ROU asset", yr(k)(2))
        rowJ = AddJ(ws, rowJ, "Year " & k, "Cr", "Accumulated depreciation - ROU", yr(k)(2))
    Next k
    ws.Columns("A:I").AutoFit
    ws.Activate
    ws.Range("A7").Select
    ActiveWindow.FreezePanes = True

    MsgBox "Lease liability " & Format$(pv, "#,##0.00") & vbCrLf & "ROU asset " & Format$(rou, "#,##0.00"), _
           vbInformation, "mod_IFRS16_Schedule"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_IFRS16_Schedule"
    Resume CleanExit
End Sub

Private Function AddJ(ByVal ws As Worksheet, ByVal rowJ As Long, ByVal entry As String, ByVal drcr As String, _
                      ByVal acct As String, ByVal amt As Double) As Long
    rowJ = rowJ + 1
    ws.Cells(rowJ, 1).Value = entry
    ws.Cells(rowJ, 2).Value = drcr
    ws.Cells(rowJ, 3).Value = acct
    ws.Cells(rowJ, 4).Value = Round(amt, 2)
    ws.Cells(rowJ, 4).NumberFormat = NUM_FMT
    AddJ = rowJ
End Function

Private Sub MakeTemplate()
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
    ws.Name = SH_IN
    ws.Range("A1:A7").Value = Application.Transpose(Array("Payment per month (HKD)", "Lease term (months)", _
        "Annual discount rate %", "Commencement date", "Timing (Arrears / Advance)", "Initial direct costs", _
        "Lease incentives received"))
    ws.Range("B1:B7").Value = Application.Transpose(Array(50000, 36, 5, DateSerial(Year(Date), 1, 1), "Arrears", 0, 0))
    ws.Range("B4").NumberFormat = "dd/mm/yyyy"
    ws.Columns("A:B").AutoFit
End Sub

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function