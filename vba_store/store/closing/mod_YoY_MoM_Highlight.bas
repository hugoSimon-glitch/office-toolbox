Attribute VB_Name = "mod_YoY_MoM_Highlight"
' @Title: YoY / MoM 財務比率變動高亮
' @Covers: vba2_acc_10
' @Summary: 自動計算同比環比百分比，異常波動（如 >20%）自動標色。
' @Category: closing
' @App: Excel
' @Macro: Highlight_Variances
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' ActiveSheet, row 1 = header, data from row 2:
'   A = Account / line item
'   B = Current month, C = Prior month, D = Same month last year
' Output: E = MoM change, F = MoM %, G = YoY change, H = YoY %
'   A % cell is coloured when |%| > PCT_LIMIT AND |change| >
'   AMT_LIMIT (red = increase, orange = decrease); I = "REVIEW".
'   Blank % when the comparison figure is 0.
'==============================================================

' ---- Settings ----
Private Const FIRST_ROW As Long = 2
Private Const PCT_LIMIT As Double = 0.2      ' 20%
Private Const AMT_LIMIT As Double = 5000
Private Const CLR_UP As Long = 13551615      ' light red
Private Const CLR_DOWN As Long = 10079487    ' light orange

Public Sub Highlight_Variances()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long, n As Long, nFlag As Long
    Dim data As Variant
    Dim res() As Variant
    Dim cur As Double, pm As Double, ly As Double
    Dim f1 As Boolean, f2 As Boolean

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No rows in column A.", vbExclamation, "mod_YoY_MoM_Highlight"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, 4)).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 5)
    ws.Range(ws.Cells(FIRST_ROW, 5), ws.Cells(lastRow, 9)).Interior.Pattern = xlNone
    For i = 1 To n
        cur = Num(data(i, 2))
        pm = Num(data(i, 3))
        ly = Num(data(i, 4))
        res(i, 1) = Round(cur - pm, 2)
        If pm <> 0 Then res(i, 2) = (cur - pm) / Abs(pm) Else res(i, 2) = Empty
        res(i, 3) = Round(cur - ly, 2)
        If ly <> 0 Then res(i, 4) = (cur - ly) / Abs(ly) Else res(i, 4) = Empty
        f1 = Big(res(i, 1), res(i, 2))
        f2 = Big(res(i, 3), res(i, 4))
        If f1 Then ws.Cells(FIRST_ROW + i - 1, 6).Interior.Color = IIf(res(i, 1) > 0, CLR_UP, CLR_DOWN)
        If f2 Then ws.Cells(FIRST_ROW + i - 1, 8).Interior.Color = IIf(res(i, 3) > 0, CLR_UP, CLR_DOWN)
        If f1 Or f2 Then
            res(i, 5) = "REVIEW" & IIf(f1, " MoM", "") & IIf(f2, " YoY", "")
            nFlag = nFlag + 1
        Else
            res(i, 5) = ""
        End If
    Next i
    ws.Range("E1:I1").Value = Array("MoM Change", "MoM %", "YoY Change", "YoY %", "Flag")
    ws.Range("E1:I1").Font.Bold = True
    ws.Cells(FIRST_ROW, 5).Resize(n, 5).Value = res
    ws.Cells(FIRST_ROW, 5).Resize(n, 1).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Cells(FIRST_ROW, 7).Resize(n, 1).NumberFormat = "#,##0.00;[Red]-#,##0.00"
    ws.Cells(FIRST_ROW, 6).Resize(n, 1).NumberFormat = "0.0%;[Red]-0.0%"
    ws.Cells(FIRST_ROW, 8).Resize(n, 1).NumberFormat = "0.0%;[Red]-0.0%"
    ws.Columns("E:I").AutoFit
    MsgBox nFlag & " of " & n & " line(s) flagged (over " & Format$(PCT_LIMIT, "0%") & " and " & _
           Format$(AMT_LIMIT, "#,##0") & ").", vbInformation, "mod_YoY_MoM_Highlight"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_YoY_MoM_Highlight"
    Resume CleanExit
End Sub

Private Function Big(ByVal chg As Variant, ByVal pct As Variant) As Boolean
    If Abs(chg) <= AMT_LIMIT Then Exit Function
    If IsEmpty(pct) Then
        Big = True
    ElseIf Abs(pct) > PCT_LIMIT Then
        Big = True
    End If
End Function

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
End Function