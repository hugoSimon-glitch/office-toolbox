Attribute VB_Name = "mod_Salaries_Tax"
' @Title: 香港薪俸稅標準 vs 累進試算
' @Covers: vba2_acc_04
' @Summary: 自動套用免稅額與稅階計出最低應繳薪俸稅。
' @Category: closing
' @App: Excel
' @Macro: Calc_Salaries_Tax / HKSalariesTax
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Hong Kong salaries tax estimate, year of assessment 2025/26
' (same figures as 2024/25), checked against IRD "A Brief Guide to
' Taxes" 2025/26 and IRD PAM 38 on 2026-12-19:
'   Progressive 2% / 6% / 10% / 14% on each $50,000, then 17%
'   Standard rate 15% on first $5,000,000 net income, 16% above
'   Basic 132,000  Married 264,000  Single parent 132,000
'   Child 130,000 each (+130,000 in year of birth)
'   Dependent parent 60+ 50,000 (55-59 25,000), same again if
'   living with you; Personal disability 75,000;
'   Disabled dependant 75,000; MPF deduction cap 18,000
'   One-off reduction: 2024/25 was 100% capped at 1,500;
'   2025/26 not stated in the guide, so REDUCTION_PCT = 0.
' Input sheet "SalTax_Input" (created on first run): fill column B.
' Output: the calculation in columns D:E of the same sheet.
' Also a worksheet function: =HKSalariesTax(NetIncome, Allowances)
' returns the lower of progressive and standard-rate tax.
'==============================================================

' ---- Settings ----
Private Const SH_IN As String = "SalTax_Input"
Private Const BASIC As Double = 132000
Private Const MARRIED As Double = 264000
Private Const SINGLE_PARENT As Double = 132000
Private Const CHILD As Double = 130000
Private Const PARENT60 As Double = 50000
Private Const PARENT55 As Double = 25000
Private Const DISABLED As Double = 75000
Private Const MPF_CAP As Double = 18000
Private Const STD_LOW As Double = 0.15
Private Const STD_HIGH As Double = 0.16
Private Const STD_THRESHOLD As Double = 5000000
Private Const REDUCTION_PCT As Double = 0      ' e.g. 100 when announced
Private Const REDUCTION_CAP As Double = 0      ' e.g. 1500
Private Const NUM_FMT As String = "#,##0.00;[Red](#,##0.00)"

Public Sub Calc_Salaries_Tax()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim income As Double, mpf As Double, ded As Double, netInc As Double
    Dim allow As Double, nci As Double
    Dim prog As Double, std As Double, tax As Double, red As Double
    Dim lines As Variant
    Dim i As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler

    Set ws = GetSheet(ActiveWorkbook, SH_IN)
    If ws Is Nothing Then
        MakeTemplate
        MsgBox "Sheet '" & SH_IN & "' was added. Fill in column B and run again.", vbInformation, "mod_Salaries_Tax"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    income = V(ws, "B2")
    mpf = V(ws, "B3")
    If mpf > MPF_CAP Then mpf = MPF_CAP
    ded = V(ws, "B4")
    netInc = Round(income - mpf - ded, 2)
    allow = IIf(V(ws, "B5") <> 0, MARRIED, BASIC) + IIf(V(ws, "B6") <> 0, SINGLE_PARENT, 0) _
          + CHILD * V(ws, "B7") + CHILD * V(ws, "B8") _
          + PARENT60 * (V(ws, "B9") + 2 * V(ws, "B10")) _
          + PARENT55 * (V(ws, "B11") + 2 * V(ws, "B12")) _
          + IIf(V(ws, "B13") <> 0, DISABLED, 0) + DISABLED * V(ws, "B14")
    nci = netInc - allow
    If nci < 0 Then nci = 0
    prog = ProgressiveTax(nci)
    std = StandardTax(netInc)
    tax = IIf(prog <= std, prog, std)
    red = 0
    If REDUCTION_PCT > 0 Then
        red = Round(tax * REDUCTION_PCT / 100, 2)
        If REDUCTION_CAP > 0 And red > REDUCTION_CAP Then red = REDUCTION_CAP
    End If

    lines = Array("Assessable income", income, "Less MPF (cap 18,000)", -mpf, "Less other deductions", -ded, _
                  "Net income", netInc, "Less allowances", -allow, "Net chargeable income", nci, _
                  "Tax at progressive rates", prog, "Tax at standard rate", std, _
                  "Tax charged (" & IIf(prog <= std, "progressive", "standard rate") & ")", tax, _
                  "Less one-off reduction", -red, "TAX PAYABLE", Round(tax - red, 2))
    ws.Range("D1:E1").Value = Array("Calculation (YA 2025/26)", "HKD")
    ws.Range("D1:E1").Font.Bold = True
    ws.Range("D2:E30").ClearContents
    For i = 0 To UBound(lines) Step 2
        ws.Cells(2 + i \ 2, 4).Value = lines(i)
        ws.Cells(2 + i \ 2, 5).Value = lines(i + 1)
    Next i
    ws.Range("E2:E20").NumberFormat = NUM_FMT
    ws.Cells(2 + UBound(lines) \ 2, 4).Resize(1, 2).Font.Bold = True
    ws.Columns("D:E").AutoFit

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Salaries_Tax"
    Resume CleanExit
End Sub

Public Function HKSalariesTax(ByVal netIncome As Double, ByVal allowances As Double) As Double
    Dim nci As Double, p As Double, s As Double
    nci = netIncome - allowances
    If nci < 0 Then nci = 0
    p = ProgressiveTax(nci)
    s = StandardTax(netIncome)
    HKSalariesTax = IIf(p <= s, p, s)
End Function

Private Function ProgressiveTax(ByVal nci As Double) As Double
    Dim bands As Variant, i As Long, part As Double, t As Double
    bands = Array(0.02, 0.06, 0.1, 0.14)
    For i = 0 To 3
        part = IIf(nci > 50000, 50000, nci)
        If part < 0 Then part = 0
        t = t + part * bands(i)
        nci = nci - part
    Next i
    If nci > 0 Then t = t + nci * 0.17
    ProgressiveTax = Round(t, 2)
End Function

Private Function StandardTax(ByVal netIncome As Double) As Double
    If netIncome <= 0 Then Exit Function
    If netIncome <= STD_THRESHOLD Then
        StandardTax = Round(netIncome * STD_LOW, 2)
    Else
        StandardTax = Round(STD_THRESHOLD * STD_LOW + (netIncome - STD_THRESHOLD) * STD_HIGH, 2)
    End If
End Function

Private Function V(ByVal ws As Worksheet, ByVal addr As String) As Double
    Dim x As Variant
    x = ws.Range(addr).Value
    If IsNumeric(x) And Not IsEmpty(x) Then V = CDbl(x)
End Function

Private Sub MakeTemplate()
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
    ws.Name = SH_IN
    ws.Range("A1:B1").Value = Array("Item", "Your figure")
    ws.Range("A2:A14").Value = Application.Transpose(Array("Assessable income", "Your MPF mandatory contributions", _
        "Other deductions (already capped)", "Married person's allowance (1 = yes)", "Single parent (1 = yes)", _
        "Number of children", "Children born in the year (also in the count above)", "Parents 60+ NOT living with you", _
        "Parents 60+ living with you", "Parents 55-59 NOT living with you", "Parents 55-59 living with you", _
        "Personal disability (1 = yes)", "Disabled dependants"))
    ws.Range("B2").Value = 600000
    ws.Range("B3").Value = 18000
    ws.Range("A1:B1").Font.Bold = True
    ws.Columns("A:B").AutoFit
End Sub

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function