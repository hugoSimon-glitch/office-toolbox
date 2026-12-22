Attribute VB_Name = "mod_Accrual_Aging"
' @Title: 應計費用 (Accrual) 到期未沖銷標紅
' @Category: reconciliation
' @App: Excel
' @Macro: Flag_Overdue_Accruals
' @Summary: 自動標示超過 30 日未沖銷嘅 Accrual 項目。
' @Covers: vba_acc_05
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Accrual_Aging  (covers vba_acc_05)
' Flag accruals that are still not reversed after MAX_DAYS days.
'   ActiveSheet, row 1 = header, data from row 2:
'   col A = Ref,  col B = Description,  col C = Accrual date,
'   col D = Amount,  col E = Reversal date (blank = not yet reversed)
' You are asked for the "as at" date (default = today).
' Output: col F = Days outstanding, col G = Status
'   "Reversed", "Open", or "OVERDUE" (red row) when not reversed and
'   days outstanding > MAX_DAYS.
'==============================================================

Private Const FIRST_ROW As Long = 2
Private Const COL_DATE As Long = 3     ' C
Private Const COL_AMT As Long = 4      ' D
Private Const COL_REV As Long = 5      ' E
Private Const COL_DAYS As Long = 6     ' F
Private Const COL_STATUS As Long = 7   ' G
Private Const MAX_DAYS As Long = 30
Private Const CLR_BAD As Long = 13551615   ' RGB(255,199,206)

Public Sub Flag_Overdue_Accruals()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim asAtTxt As String
    Dim asAt As Date
    Dim dAcc As Variant
    Dim nOver As Long
    Dim amtOver As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    asAtTxt = InputBox("As-at date (yyyy-mm-dd):", "mod_Accrual_Aging", Format(Date, "yyyy-mm-dd"))
    If Len(Trim$(asAtTxt)) = 0 Then GoTo CleanExit
    If Not IsDate(asAtTxt) Then
        MsgBox "Not a valid date: " & asAtTxt, vbExclamation, "mod_Accrual_Aging"
        GoTo CleanExit
    End If
    asAt = CDate(asAtTxt)

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ws.Cells(1, COL_DAYS).Value = "Days Outstanding"
    ws.Cells(1, COL_STATUS).Value = "Status"
    ws.Range(ws.Cells(1, COL_DAYS), ws.Cells(1, COL_STATUS)).Font.Bold = True
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_STATUS)).Interior.Pattern = xlNone

    For r = FIRST_ROW To lastRow
        dAcc = ws.Cells(r, COL_DATE).Value
        If IsDate(dAcc) And Not IsError(dAcc) Then
            If Len(Trim$(CStr(ws.Cells(r, COL_REV).Value))) > 0 Then
                ws.Cells(r, COL_DAYS).ClearContents
                ws.Cells(r, COL_STATUS).Value = "Reversed"
            Else
                ws.Cells(r, COL_DAYS).Value = CLng(asAt - CDate(dAcc))
                If asAt - CDate(dAcc) > MAX_DAYS Then
                    ws.Cells(r, COL_STATUS).Value = "OVERDUE"
                    ws.Range(ws.Cells(r, 1), ws.Cells(r, COL_STATUS)).Interior.Color = CLR_BAD
                    nOver = nOver + 1
                    If IsNumeric(ws.Cells(r, COL_AMT).Value) Then amtOver = Round(amtOver + CDbl(ws.Cells(r, COL_AMT).Value), 2)
                Else
                    ws.Cells(r, COL_STATUS).Value = "Open"
                End If
            End If
        End If
    Next r
    ws.Range(ws.Cells(1, COL_DAYS), ws.Cells(1, COL_STATUS)).EntireColumn.AutoFit

    MsgBox "Overdue accruals (> " & MAX_DAYS & " days, not reversed): " & nOver & vbCrLf & _
           "Total amount: " & Format(amtOver, "#,##0.00"), vbInformation, "mod_Accrual_Aging"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Accrual_Aging"
    Resume CleanExit
End Sub