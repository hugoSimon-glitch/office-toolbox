Attribute VB_Name = "mod_Rounding_Plug"
' @Title: 小數尾數 Rounding 差異自動對平
' @Category: closing
' @App: Excel
' @Macro: Plug_Rounding_Difference
' @Summary: 將分攤後合計差 $0.01-$0.02 自動調整至最大金額列。
' @Covers: vba_acc_18
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Rounding_Plug  (covers vba_acc_18)
' After an allocation, make the rounded lines add up exactly to the
' total by putting the small difference on the largest line.
'   1. Select the allocated amounts (one column or row).
'   2. Run Plug_Rounding_Difference and enter the target total
'      (or the address of the cell that holds it, e.g. D20).
' Steps:
'   - constant cells in the selection are rounded to 2 dp
'   - diff = target - SUM(rounded lines)
'   - if 0 < |diff| <= MAX_PLUG, diff is added to the line with the
'     largest absolute amount. A formula cell gets "+(diff)" appended,
'     a constant cell is overwritten. The adjusted cell turns yellow
'     and gets a comment.
'   - if |diff| > MAX_PLUG nothing is changed (it is not a rounding issue)
'==============================================================

Private Const MAX_PLUG As Double = 0.05

Public Sub Plug_Rounding_Difference()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim rng As Range
    Dim c As Range
    Dim big As Range
    Dim txt As String
    Dim target As Double
    Dim total As Double
    Dim diff As Double

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    Set rng = Selection
    If rng.Cells.Count < 2 Then
        MsgBox "Select the allocated lines first (2 or more cells).", vbExclamation, "mod_Rounding_Plug"
        GoTo CleanExit
    End If

    txt = InputBox("Target total (a number, or a cell address such as D20):", "mod_Rounding_Plug")
    If Len(Trim$(txt)) = 0 Then GoTo CleanExit
    If IsNumeric(txt) Then
        target = Round(CDbl(txt), 2)
    Else
        target = Round(CDbl(rng.Worksheet.Range(Trim$(txt)).Value), 2)
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For Each c In rng.Cells
        If Not c.HasFormula And IsNum(c.Value) Then c.Value = Round(CDbl(c.Value), 2)
    Next c
    Application.Calculate

    For Each c In rng.Cells
        If IsNum(c.Value) Then
            total = total + Round(CDbl(c.Value), 2)
            If big Is Nothing Then
                Set big = c
            ElseIf Abs(CDbl(c.Value)) > Abs(CDbl(big.Value)) Then
                Set big = c
            End If
        End If
    Next c
    total = Round(total, 2)
    diff = Round(target - total, 2)

    If big Is Nothing Then
        MsgBox "No numbers in the selection.", vbExclamation, "mod_Rounding_Plug"
    ElseIf diff = 0 Then
        MsgBox "Already balanced. Total = " & Format(total, "#,##0.00"), vbInformation, "mod_Rounding_Plug"
    ElseIf Abs(diff) > MAX_PLUG + 0.0000001 Then
        MsgBox "Difference " & Format(diff, "0.00") & " is bigger than " & Format(MAX_PLUG, "0.00") & _
               "." & vbCrLf & "Nothing changed - please check the allocation.", vbExclamation, "mod_Rounding_Plug"
    Else
        If big.HasFormula Then
            big.Formula = big.Formula & "+(" & Replace(CStr(diff), ",", ".") & ")"
        Else
            big.Value = Round(CDbl(big.Value) + diff, 2)
        End If
        big.Interior.Color = vbYellow
        On Error Resume Next
        If Not big.Comment Is Nothing Then big.Comment.Delete
        big.AddComment "Rounding plug " & Format(diff, "0.00") & " on " & Format(Now, "yyyy-mm-dd hh:nn")
        On Error GoTo ErrHandler
        Application.Calculate
        MsgBox "Plugged " & Format(diff, "0.00") & " to " & big.Address(False, False) & ".", vbInformation, "mod_Rounding_Plug"
    End If

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Rounding_Plug"
    Resume CleanExit
End Sub

Private Function IsNum(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then Exit Function
    IsNum = IsNumeric(v)
End Function