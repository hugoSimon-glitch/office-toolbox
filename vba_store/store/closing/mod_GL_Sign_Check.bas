Attribute VB_Name = "mod_GL_Sign_Check"
' @Title: GL 科目餘額變動方向異常檢查
' @Covers: vba2_acc_14
' @Summary: 檢查資產變負數、負債變正數等不尋常餘額並標記警告。
' @Category: closing
' @App: Excel
' @Macro: Check_Abnormal_Balances
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' ActiveSheet (trial balance), row 1 = header, data from row 2:
'   A = Account code, B = Account name, C = Balance (Dr +, Cr -)
'   optional D = Type (Asset / Liability / Equity / Income / Expense)
' When D is blank the type comes from the first digit of the code
' (TYPE_BY_DIGIT below, e.g. 1 = Asset). Normal side:
'   Asset, Expense = Debit (+);  Liability, Equity, Income = Credit (-)
' Contra accounts whose name contains a word in CONTRA_WORDS
' (accumulated depreciation, provision, allowance ...) are expected
' on the other side and are not flagged.
' Output: E = Type used, F = Flag ("ABNORMAL CR" / "ABNORMAL DR"),
'   flagged rows coloured; sheet "GL_Sign_Exceptions" lists them.
'==============================================================

' ---- Settings ----
Private Const TYPE_BY_DIGIT As String = "1=Asset;2=Liability;3=Equity;4=Income;5=Expense;6=Expense;7=Expense;8=Expense;9=Expense"
Private Const CONTRA_WORDS As String = "accumulated;provision;allowance;impairment;contra;drawings;discount;returns"
Private Const MIN_AMOUNT As Double = 0.01
Private Const SH_OUT As String = "GL_Sign_Exceptions"
Private Const FIRST_ROW As Long = 2
Private Const CLR_BAD As Long = 13551615

Public Sub Check_Abnormal_Balances()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet, wsOut As Worksheet
    Dim lastRow As Long, i As Long, n As Long, r As Long
    Dim data As Variant
    Dim res() As Variant
    Dim typ As String, nm As String, flag As String
    Dim bal As Double
    Dim map As Object
    Dim parts As Variant, p As Variant
    Dim contra As Boolean
    Dim w As Variant

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No accounts in column A.", vbExclamation, "mod_GL_Sign_Check"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set map = CreateObject("Scripting.Dictionary")
    For Each p In Split(TYPE_BY_DIGIT, ";")
        parts = Split(p, "=")
        map(Trim$(parts(0))) = Trim$(parts(1))
    Next p
    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 4)).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 2)
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 6)).Interior.Pattern = xlNone

    Set wsOut = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsOut.Cells.Clear
    wsOut.Range("A1:E1").Value = Array("Account", "Name", "Type", "Balance", "Flag")
    wsOut.Range("A1:E1").Font.Bold = True
    r = 1
    For i = 1 To n
        typ = Trim$(CStr(data(i, 4)))
        If Len(typ) = 0 Then
            If map.Exists(Left$(Trim$(CStr(data(i, 1))), 1)) Then typ = map(Left$(Trim$(CStr(data(i, 1))), 1))
        End If
        nm = LCase$(CStr(data(i, 2)))
        contra = False
        For Each w In Split(CONTRA_WORDS, ";")
            If Len(w) > 0 And InStr(1, nm, w, vbTextCompare) > 0 Then contra = True
        Next w
        bal = 0
        If IsNumeric(data(i, 3)) And Not IsEmpty(data(i, 3)) Then bal = CDbl(data(i, 3))
        flag = ""
        If Abs(bal) >= MIN_AMOUNT And Not contra Then
            Select Case LCase$(typ)
                Case "asset", "expense"
                    If bal < 0 Then flag = "ABNORMAL CR"
                Case "liability", "equity", "income", "revenue"
                    If bal > 0 Then flag = "ABNORMAL DR"
            End Select
        End If
        res(i, 1) = IIf(Len(typ) = 0, "UNKNOWN", typ) & IIf(contra, " (contra)", "")
        res(i, 2) = flag
        If Len(flag) > 0 Then
            ws.Range(ws.Cells(FIRST_ROW + i - 1, 1), ws.Cells(FIRST_ROW + i - 1, 6)).Interior.Color = CLR_BAD
            r = r + 1
            wsOut.Cells(r, 1).NumberFormat = "@"
            wsOut.Cells(r, 1).Value = CStr(data(i, 1))
            wsOut.Cells(r, 2).Value = data(i, 2)
            wsOut.Cells(r, 3).Value = typ
            wsOut.Cells(r, 4).Value = bal
            wsOut.Cells(r, 5).Value = flag
        End If
    Next i
    ws.Range("E1:F1").Value = Array("Type", "Sign Check")
    ws.Range("E1:F1").Font.Bold = True
    ws.Cells(FIRST_ROW, 5).Resize(n, 2).Value = res
    wsOut.Columns("D").NumberFormat = "#,##0.00;[Red]-#,##0.00"
    wsOut.Columns("A:E").AutoFit
    ws.Activate
    MsgBox (r - 1) & " account(s) with an unusual sign." & IIf(r > 1, " See " & SH_OUT & ".", ""), _
           IIf(r > 1, vbExclamation, vbInformation), "mod_GL_Sign_Check"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_GL_Sign_Check"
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