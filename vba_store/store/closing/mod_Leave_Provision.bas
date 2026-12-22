Attribute VB_Name = "mod_Leave_Provision"
' @Title: 年假撥備 Leave Provision 自動計算
' @Covers: vba2_acc_08
' @Summary: 根據員工結餘日數與基本月薪自動計算應計年假金額。
' @Category: closing
' @App: Excel
' @Macro: Calc_Leave_Provision
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Accrued annual leave pay at period end.
' ActiveSheet, row 1 = header, data from row 2:
'   A = Employee, B = Unused leave days, C = Monthly salary
'   optional D = Daily rate (when you already have the 12-month
'   average daily wage used for annual leave pay; it overrides
'   the calculated rate)
' Daily rate = Monthly salary x 12 / DAYS_PER_YEAR (365 by default).
' Output: E = Daily rate used, F = Provision (Round 2), G = Check
'   ("NO SALARY", "NEGATIVE DAYS", "DAYS > MAX_DAYS").
'   A total row is written under the data, and you are asked for
'   last period's provision to show the movement entry.
'==============================================================

' ---- Settings ----
Private Const FIRST_ROW As Long = 2
Private Const DAYS_PER_YEAR As Double = 365
Private Const MAX_DAYS As Double = 40
Private Const NUM_FMT As String = "#,##0.00;[Red](#,##0.00)"

Public Sub Calc_Leave_Provision()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long, n As Long
    Dim data As Variant
    Dim res() As Variant
    Dim rate As Double, days As Double, prov As Double, tot As Double
    Dim chk As String
    Dim opening As Variant
    Dim mv As Double
    Dim msg As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No employees in column A.", vbExclamation, "mod_Leave_Provision"
        GoTo CleanExit
    End If
    If LCase$(CStr(ws.Cells(lastRow, 1).Value)) = "total" Then lastRow = lastRow - 1
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 4)).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 3)
    For i = 1 To n
        chk = ""
        days = Num(data(i, 2))
        rate = 0
        If IsNumeric(data(i, 4)) And Not IsEmpty(data(i, 4)) Then
            rate = Round(CDbl(data(i, 4)), 2)
        ElseIf IsNumeric(data(i, 3)) And Not IsEmpty(data(i, 3)) Then
            rate = Round(CDbl(data(i, 3)) * 12 / DAYS_PER_YEAR, 2)
        Else
            chk = "NO SALARY"
        End If
        If days < 0 Then chk = Trim$(chk & " NEGATIVE DAYS")
        If days > MAX_DAYS Then chk = Trim$(chk & " DAYS > " & MAX_DAYS)
        prov = Round(days * rate, 2)
        res(i, 1) = rate
        res(i, 2) = prov
        res(i, 3) = chk
        tot = Round(tot + prov, 2)
    Next i
    ws.Range("E1:G1").Value = Array("Daily Rate", "Provision", "Check")
    ws.Range("E1:G1").Font.Bold = True
    ws.Cells(FIRST_ROW, 5).Resize(n, 3).Value = res
    ws.Cells(FIRST_ROW, 5).Resize(n + 1, 2).NumberFormat = NUM_FMT
    ws.Cells(lastRow + 1, 1).Value = "Total"
    ws.Cells(lastRow + 1, 6).Value = tot
    ws.Rows(lastRow + 1).Font.Bold = True
    Application.ScreenUpdating = True

    msg = "Leave provision: " & Format$(tot, "#,##0.00")
    opening = Application.InputBox("Provision at the last period end (leave blank to skip):", "Opening provision", Type:=2)
    If VarType(opening) <> vbBoolean Then
        If Len(Trim$(CStr(opening))) > 0 And IsNumeric(opening) Then
            mv = Round(tot - CDbl(opening), 2)
            If mv >= 0 Then
                msg = msg & vbCrLf & "Entry: Dr Staff cost - leave pay / Cr Accrued leave pay  " & Format$(mv, "#,##0.00")
            Else
                msg = msg & vbCrLf & "Entry: Dr Accrued leave pay / Cr Staff cost - leave pay  " & Format$(-mv, "#,##0.00")
            End If
        End If
    End If
    MsgBox msg, vbInformation, "mod_Leave_Provision"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Leave_Provision"
    Resume CleanExit
End Sub

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
End Function