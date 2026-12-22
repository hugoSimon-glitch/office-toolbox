Attribute VB_Name = "mod_AR_Dunning"
' @Title: 應收帳款逾期提醒等級自動標記
' @Covers: vba2_acc_18
' @Summary: 按逾期日數自動標註「友善提醒 / 第二次追數 / 暫停放數」。
' @Category: closing
' @App: Excel
' @Macro: Mark_Dunning_Levels
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' ActiveSheet (open invoices), row 1 = header, data from row 2:
'   A = Customer, B = Invoice No., C = Due Date, D = Balance
' You are asked for the as-at date (default today).
' Output: E = Days Overdue, F = Reminder Level, row coloured:
'   1 - 30 days   "1 Friendly reminder"      (light yellow)
'   31 - 60 days  "2 Second reminder"        (orange)
'   61 - 90 days  "3 Final reminder"         (light red)
'   over 90 days  "4 Hold credit / escalate" (red, bold)
'   not yet due or zero balance: blank
' Sheet "Dunning_Summary": count and balance per level and the
' worst level per customer (useful for the credit hold list).
'==============================================================

' ---- Settings ----
Private Const FIRST_ROW As Long = 2
Private Const L1 As Long = 30
Private Const L2 As Long = 60
Private Const L3 As Long = 90
Private Const SH_SUM As String = "Dunning_Summary"

Public Sub Mark_Dunning_Levels()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet, wsS As Worksheet
    Dim lastRow As Long, i As Long, n As Long, r As Long
    Dim data As Variant
    Dim res() As Variant
    Dim asAt As Variant
    Dim days As Long, lvl As Long
    Dim bal As Double
    Dim cnt(0 To 4) As Long, amt(0 To 4) As Double
    Dim worst As Object, cbal As Object
    Dim k As Variant
    Dim names As Variant

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No due dates in column C.", vbExclamation, "mod_AR_Dunning"
        GoTo CleanExit
    End If
    asAt = Application.InputBox("As-at date (dd/mm/yyyy):", "mod_AR_Dunning", Format$(Date, "dd/mm/yyyy"), Type:=2)
    If VarType(asAt) = vbBoolean Then GoTo CleanExit
    If Not IsDate(asAt) Then
        MsgBox "Not a date: " & asAt, vbExclamation, "mod_AR_Dunning"
        GoTo CleanExit
    End If
    asAt = CDate(asAt)
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    names = Array("", "1 Friendly reminder", "2 Second reminder", "3 Final reminder", "4 Hold credit / escalate")
    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 4)).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 2)
    Set worst = CreateObject("Scripting.Dictionary")
    Set cbal = CreateObject("Scripting.Dictionary")
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 6)).Interior.Pattern = xlNone
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 6)).Font.Bold = False
    For i = 1 To n
        lvl = 0
        bal = 0
        If IsNumeric(data(i, 4)) And Not IsEmpty(data(i, 4)) Then bal = CDbl(data(i, 4))
        If IsDate(data(i, 3)) Then
            days = CLng(CDate(asAt) - CDate(data(i, 3)))
            res(i, 1) = days
            If bal > 0.005 And days > 0 Then
                If days <= L1 Then
                    lvl = 1
                ElseIf days <= L2 Then
                    lvl = 2
                ElseIf days <= L3 Then
                    lvl = 3
                Else
                    lvl = 4
                End If
            End If
        End If
        res(i, 2) = names(lvl)
        cnt(lvl) = cnt(lvl) + 1
        amt(lvl) = Round(amt(lvl) + bal, 2)
        k = Trim$(CStr(data(i, 1)))
        If lvl > 0 Then
            If worst(k) < lvl Then worst(k) = lvl
            cbal(k) = Round(cbal(k) + bal, 2)
            With ws.Range(ws.Cells(FIRST_ROW + i - 1, 1), ws.Cells(FIRST_ROW + i - 1, 6))
                .Interior.Color = Choose(lvl, RGB(255, 242, 204), RGB(252, 228, 214), RGB(255, 199, 206), RGB(255, 120, 120))
                If lvl = 4 Then .Font.Bold = True
            End With
        End If
    Next i
    ws.Range("E1:F1").Value = Array("Days Overdue", "Reminder Level")
    ws.Range("E1:F1").Font.Bold = True
    ws.Cells(FIRST_ROW, 5).Resize(n, 2).Value = res

    Set wsS = GetSheet(ActiveWorkbook, SH_SUM)
    If wsS Is Nothing Then
        Set wsS = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsS.Name = SH_SUM
    End If
    wsS.Cells.Clear
    wsS.Range("A1:C1").Value = Array("Level", "Invoices", "Balance")
    For i = 1 To 4
        wsS.Cells(i + 1, 1).Value = names(i)
        wsS.Cells(i + 1, 2).Value = cnt(i)
        wsS.Cells(i + 1, 3).Value = amt(i)
    Next i
    wsS.Range("E1:G1").Value = Array("Customer", "Worst Level", "Overdue Balance")
    r = 1
    For Each k In worst.Keys
        r = r + 1
        wsS.Cells(r, 5).Value = k
        wsS.Cells(r, 6).Value = names(worst(k))
        wsS.Cells(r, 7).Value = cbal(k)
    Next k
    wsS.Range("A1:G1").Font.Bold = True
    wsS.Range("C:C,G:G").NumberFormat = "#,##0.00"
    wsS.Columns("A:G").AutoFit
    ws.Activate
    MsgBox "As at " & Format$(asAt, "dd mmm yyyy") & ": " & (cnt(1) + cnt(2) + cnt(3) + cnt(4)) & " overdue invoice(s), " & _
           cnt(4) & " over " & L3 & " days.", vbInformation, "mod_AR_Dunning"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_AR_Dunning"
    Resume CleanExit
End Sub

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function