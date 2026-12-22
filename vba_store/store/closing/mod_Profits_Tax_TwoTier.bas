Attribute VB_Name = "mod_Profits_Tax_TwoTier"
' @Title: 香港利得稅兩級制 (8.25% / 16.5%) 試算
' @Covers: vba2_acc_05
' @Summary: 計算首 200 萬與餘額稅款並扣除可選寬減上限。
' @Category: closing
' @App: Excel
' @Macro: Calc_Profits_Tax_Selection / HKProfitsTax
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Two-tier profits tax (IRD FAQ, checked 2026-12-19):
'   Corporation:   8.25% on first $2,000,000, 16.5% on the rest
'   Unincorporated: 7.5% on first $2,000,000, 15% on the rest
'   Only ONE nominated entity in a group of connected entities can
'   use the lower tier; the others pay the full rate (use
'   =HKProfitsTax(A2, TRUE, FALSE) for those).
' One-off reduction: 2024/25 was 100% capped at $1,500 (IRD Brief
'   Guide 2025/26). 2025/26 is not stated there, so the defaults
'   below are 0. Change REDUCTION_PCT / REDUCTION_CAP when announced.
'
' Macro: select the assessable profit cells (one column) and run.
'   It writes into the next 4 columns: Tax at 2-tier, Reduction,
'   Tax Payable, Effective Rate. Asks whether they are corporations.
' Worksheet function:
'   =HKProfitsTax(profit, [isCorporation=TRUE], [twoTier=TRUE],
'                 [reductionPct], [reductionCap])
'==============================================================

' ---- Settings ----
Private Const TIER_LIMIT As Double = 2000000
Private Const CORP_LOW As Double = 0.0825
Private Const CORP_HIGH As Double = 0.165
Private Const UNINC_LOW As Double = 0.075
Private Const UNINC_HIGH As Double = 0.15
Private Const REDUCTION_PCT As Double = 0
Private Const REDUCTION_CAP As Double = 0
Private Const NUM_FMT As String = "#,##0.00;[Red](#,##0.00)"

Public Sub Calc_Profits_Tax_Selection()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim rng As Range, c As Range
    Dim ans As VbMsgBoxResult
    Dim isCorp As Boolean
    Dim gross As Double, red As Double, profit As Double
    Dim n As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then
        MsgBox "Select the assessable profit cells first.", vbExclamation, "mod_Profits_Tax_TwoTier"
        GoTo CleanExit
    End If
    Set rng = Selection.Columns(1)
    ans = MsgBox("Are these corporations?" & vbCrLf & "Yes = 8.25% / 16.5%" & vbCrLf & "No = unincorporated 7.5% / 15%", _
                 vbYesNoCancel + vbQuestion, "mod_Profits_Tax_TwoTier")
    If ans = vbCancel Then GoTo CleanExit
    isCorp = (ans = vbYes)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    If rng.Row > 1 Then
        If IsEmpty(rng.Cells(1, 1).Offset(-1, 0).Value) Or Not IsNumeric(rng.Cells(1, 1).Offset(-1, 0).Value) Then
            rng.Cells(1, 1).Offset(-1, 1).Resize(1, 4).Value = Array("Tax (2-tier)", "Reduction", "Tax Payable", "Effective %")
            rng.Cells(1, 1).Offset(-1, 1).Resize(1, 4).Font.Bold = True
        End If
    End If
    For Each c In rng.Cells
        If IsNumeric(c.Value) And Not IsEmpty(c.Value) Then
            profit = CDbl(c.Value)
            gross = TwoTier(profit, isCorp, True)
            red = Reduction(gross, REDUCTION_PCT, REDUCTION_CAP)
            c.Offset(0, 1).Value = gross
            c.Offset(0, 2).Value = red
            c.Offset(0, 3).Value = Round(gross - red, 2)
            If profit > 0 Then c.Offset(0, 4).Value = Round((gross - red) / profit * 100, 2)
            c.Offset(0, 1).Resize(1, 3).NumberFormat = NUM_FMT
            n = n + 1
        End If
    Next c
    MsgBox n & " profit figure(s) calculated." & IIf(REDUCTION_PCT = 0, vbCrLf & "No one-off reduction applied (2025/26 not stated by IRD).", ""), _
           vbInformation, "mod_Profits_Tax_TwoTier"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Profits_Tax_TwoTier"
    Resume CleanExit
End Sub

Public Function HKProfitsTax(ByVal profit As Double, Optional ByVal isCorporation As Boolean = True, _
                             Optional ByVal twoTier As Boolean = True, Optional ByVal reductionPct As Double = REDUCTION_PCT, _
                             Optional ByVal reductionCap As Double = REDUCTION_CAP) As Double
    Dim gross As Double
    gross = TwoTier(profit, isCorporation, twoTier)
    HKProfitsTax = Round(gross - Reduction(gross, reductionPct, reductionCap), 2)
End Function

Private Function TwoTier(ByVal profit As Double, ByVal isCorp As Boolean, ByVal useTiers As Boolean) As Double
    Dim lowR As Double, highR As Double
    If profit <= 0 Then Exit Function
    lowR = IIf(isCorp, CORP_LOW, UNINC_LOW)
    highR = IIf(isCorp, CORP_HIGH, UNINC_HIGH)
    If Not useTiers Then
        TwoTier = Round(profit * highR, 2)
    ElseIf profit <= TIER_LIMIT Then
        TwoTier = Round(profit * lowR, 2)
    Else
        TwoTier = Round(TIER_LIMIT * lowR + (profit - TIER_LIMIT) * highR, 2)
    End If
End Function

Private Function Reduction(ByVal tax As Double, ByVal pct As Double, ByVal cap As Double) As Double
    If pct <= 0 Or tax <= 0 Then Exit Function
    Reduction = Round(tax * pct / 100, 2)
    If cap > 0 And Reduction > cap Then Reduction = cap
End Function