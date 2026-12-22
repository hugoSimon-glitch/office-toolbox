Attribute VB_Name = "mod_Budget_Variance"
' @Title: Budget vs Actual 超支項目自動標色
' @Category: closing
' @App: Excel
' @Macro: Run_Budget_Variance
' @Summary: 自動計算差異金額與 %，超過閾值標紅提醒。
' @Covers: vba_acc_07
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Budget_Variance  (covers vba_acc_07)
' Budget vs Actual: variance amount, variance % and red flags.
'   ActiveSheet, row 1 = header, data from row 2:
'   col A = Account / cost centre,  col B = Budget,  col C = Actual
'   optional col F = Type: "Rev" for revenue lines (else expense)
' Output:
'   col D = Variance = Actual - Budget
'   col E = Variance % = Variance / |Budget|  (blank if Budget = 0)
'   Row turns red when the line is ADVERSE and
'     |Variance %| >= PCT_LIMIT  and  |Variance| >= AMT_LIMIT
'   (Adverse = Actual > Budget for expenses, Actual < Budget for revenue.
'    Budget 0 with Actual <> 0 counts as adverse when |Variance| >= AMT_LIMIT.)
'==============================================================

Private Const FIRST_ROW As Long = 2
Private Const COL_BUD As Long = 2
Private Const COL_ACT As Long = 3
Private Const COL_VAR As Long = 4
Private Const COL_PCT As Long = 5
Private Const COL_TYPE As Long = 6
Private Const PCT_LIMIT As Double = 0.1      ' 10%
Private Const AMT_LIMIT As Double = 1000     ' HK$1,000
Private Const CLR_BAD As Long = 13551615     ' RGB(255,199,206)

Public Sub Run_Budget_Variance()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim bud As Double
    Dim act As Double
    Dim vari As Double
    Dim pct As Variant
    Dim isRev As Boolean
    Dim adverse As Boolean
    Dim nFlag As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ws.Cells(1, COL_VAR).Value = "Variance"
    ws.Cells(1, COL_PCT).Value = "Variance %"
    ws.Range(ws.Cells(1, COL_VAR), ws.Cells(1, COL_PCT)).Font.Bold = True
    ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_PCT)).Interior.Pattern = xlNone

    For r = FIRST_ROW To lastRow
        If IsNum(ws.Cells(r, COL_BUD).Value) Or IsNum(ws.Cells(r, COL_ACT).Value) Then
            bud = Round(NumOrZero(ws.Cells(r, COL_BUD).Value), 2)
            act = Round(NumOrZero(ws.Cells(r, COL_ACT).Value), 2)
            vari = Round(act - bud, 2)
            isRev = (UCase$(Left$(Trim$(CStr(ws.Cells(r, COL_TYPE).Value)), 3)) = "REV")
            If bud <> 0 Then
                pct = vari / Abs(bud)
            Else
                pct = Empty
            End If

            If isRev Then
                adverse = (vari < 0)
            Else
                adverse = (vari > 0)
            End If

            ws.Cells(r, COL_VAR).Value = vari
            ws.Cells(r, COL_PCT).Value = pct

            If adverse And Abs(vari) >= AMT_LIMIT Then
                If IsEmpty(pct) Then
                    Flag ws, r: nFlag = nFlag + 1
                ElseIf Abs(pct) >= PCT_LIMIT Then
                    Flag ws, r: nFlag = nFlag + 1
                End If
            End If
        End If
    Next r

    ws.Columns(COL_VAR).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Columns(COL_PCT).NumberFormat = "0.0%;[Red]-0.0%"
    ws.Range(ws.Cells(1, COL_VAR), ws.Cells(1, COL_PCT)).EntireColumn.AutoFit

    MsgBox nFlag & " line(s) flagged (adverse, >= " & Format(PCT_LIMIT, "0%") & _
           " and >= " & Format(AMT_LIMIT, "#,##0") & ").", vbInformation, "mod_Budget_Variance"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Budget_Variance"
    Resume CleanExit
End Sub

Private Sub Flag(ByVal ws As Worksheet, ByVal r As Long)
    ws.Range(ws.Cells(r, 1), ws.Cells(r, COL_PCT)).Interior.Color = CLR_BAD
End Sub

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    IsNum = IsNumeric(v)
End Function

Private Function NumOrZero(ByVal v As Variant) As Double
    If IsNum(v) Then NumOrZero = CDbl(v)
End Function