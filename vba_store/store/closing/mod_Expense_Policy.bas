Attribute VB_Name = "mod_Expense_Policy"
' @Title: 費用報銷超額政策檢查
' @Covers: vba2_acc_19
' @Summary: 對照各級員工餐飲/差旅上限自動標示超標項目。
' @Category: closing
' @App: Excel
' @Macro: Check_Expense_Policy
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Limits sheet "Policy_Limits" (created with examples on first run):
'   A = Grade, B = Category, C = Limit per claim line (HKD)
'   Grade "*" applies to every grade not listed for that category.
' ActiveSheet (claims), row 1 = header, data from row 2:
'   A = Employee, B = Grade, C = Category, D = Date, E = Amount
'   optional F = Receipt (Y / N)
' Output: G = Limit, H = Over by, I = Check:
'   "OVER LIMIT", "NO RECEIPT", "NO POLICY", "WEEKEND", row coloured.
'==============================================================

' ---- Settings ----
Private Const SH_LIM As String = "Policy_Limits"
Private Const FIRST_ROW As Long = 2
Private Const CHECK_WEEKEND As Boolean = True
Private Const CLR_BAD As Long = 13551615

Public Sub Check_Expense_Policy()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet, wsL As Worksheet
    Dim lim As Object
    Dim ldata As Variant, data As Variant
    Dim res() As Variant
    Dim lastRow As Long, i As Long, n As Long, nBad As Long
    Dim key As String, chk As String
    Dim limit As Variant
    Dim a As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    Set wsL = GetSheet(ActiveWorkbook, SH_LIM)
    If wsL Is Nothing Then
        Set wsL = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsL.Name = SH_LIM
        wsL.Range("A1:C1").Value = Array("Grade", "Category", "Limit")
        wsL.Range("A2:C5").Value = Examples()
        wsL.Columns("A:C").AutoFit
        ws.Activate
        MsgBox "Sheet '" & SH_LIM & "' was added with examples. Enter your policy and run again.", vbInformation, "mod_Expense_Policy"
        GoTo CleanExit
    End If
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No claim lines in column A.", vbExclamation, "mod_Expense_Policy"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set lim = CreateObject("Scripting.Dictionary")
    lim.CompareMode = vbTextCompare
    ldata = wsL.Range("A2:C" & wsL.Cells(wsL.Rows.Count, 2).End(xlUp).Row).Value
    For i = 1 To UBound(ldata, 1)
        If IsNumeric(ldata(i, 3)) And Not IsEmpty(ldata(i, 3)) Then
            lim(Trim$(CStr(ldata(i, 1))) & "|" & Trim$(CStr(ldata(i, 2)))) = CDbl(ldata(i, 3))
        End If
    Next i
    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 6)).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 3)
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 9)).Interior.Pattern = xlNone
    For i = 1 To n
        chk = ""
        a = 0
        If IsNumeric(data(i, 5)) And Not IsEmpty(data(i, 5)) Then a = CDbl(data(i, 5))
        key = Trim$(CStr(data(i, 2))) & "|" & Trim$(CStr(data(i, 3)))
        limit = Empty
        If lim.Exists(key) Then
            limit = lim(key)
        ElseIf lim.Exists("*|" & Trim$(CStr(data(i, 3)))) Then
            limit = lim("*|" & Trim$(CStr(data(i, 3))))
        End If
        If IsEmpty(limit) Then
            chk = "NO POLICY"
        ElseIf a > limit Then
            chk = "OVER LIMIT"
            res(i, 2) = Round(a - limit, 2)
        End If
        res(i, 1) = limit
        If UCase$(Trim$(CStr(data(i, 6)))) = "N" Then chk = Trim$(chk & " NO RECEIPT")
        If CHECK_WEEKEND And IsDate(data(i, 4)) Then
            If Weekday(CDate(data(i, 4)), vbMonday) >= 6 Then chk = Trim$(chk & " WEEKEND")
        End If
        res(i, 3) = chk
        If InStr(chk, "OVER") > 0 Or InStr(chk, "NO RECEIPT") > 0 Then
            ws.Range(ws.Cells(FIRST_ROW + i - 1, 1), ws.Cells(FIRST_ROW + i - 1, 9)).Interior.Color = CLR_BAD
            nBad = nBad + 1
        End If
    Next i
    ws.Range("G1:I1").Value = Array("Limit", "Over By", "Check")
    ws.Range("G1:I1").Font.Bold = True
    ws.Cells(FIRST_ROW, 7).Resize(n, 3).Value = res
    ws.Cells(FIRST_ROW, 7).Resize(n, 2).NumberFormat = "#,##0.00"
    ws.Columns("G:I").AutoFit
    MsgBox n & " line(s) checked, " & nBad & " over limit or without receipt.", IIf(nBad > 0, vbExclamation, vbInformation), "mod_Expense_Policy"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Expense_Policy"
    Resume CleanExit
End Sub

Private Function Examples() As Variant
    Dim a(1 To 4, 1 To 3) As Variant
    a(1, 1) = "*": a(1, 2) = "Meals": a(1, 3) = 300
    a(2, 1) = "Manager": a(2, 2) = "Meals": a(2, 3) = 600
    a(3, 1) = "*": a(3, 2) = "Taxi": a(3, 3) = 200
    a(4, 1) = "*": a(4, 2) = "Hotel per night": a(4, 3) = 1500
    Examples = a
End Function

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function