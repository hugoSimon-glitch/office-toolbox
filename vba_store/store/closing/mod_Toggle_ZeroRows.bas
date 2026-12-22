Attribute VB_Name = "mod_Toggle_ZeroRows"
' @Title: P&L / Balance Sheet 隱藏空白列 (列印前整理)
' @Category: closing
' @App: Excel
' @Macro: Hide_Zero_Rows / Show_All_Rows
' @Summary: 提供兩個宏：一鍵隱藏金額全部係 0 或空白嘅科目列（方便出 Board Pack PDF），以及一鍵全部顯示番。
' @Covers: sug-007
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Toggle_ZeroRows  (covers sug-007)
' Hide P&L / Balance Sheet lines whose amounts are all 0 or blank
' (for a clean Board Pack PDF), and show them again.
'   Hide_Zero_Rows : asks for the amount columns (default AMOUNT_COLS)
'                    and hides rows from FIRST_ROW down where every
'                    amount cell is 0, blank or "-".
'   Show_All_Rows  : unhides every row of the ActiveSheet.
' Rows whose label in col A is bold are never hidden when
' KEEP_BOLD_LABELS = True (section headings / totals stay visible).
'==============================================================

Private Const AMOUNT_COLS As String = "C:F"
Private Const FIRST_ROW As Long = 2
Private Const KEEP_BOLD_LABELS As Boolean = True
Private Const ZERO_TOL As Double = 0.004

Public Sub Hide_Zero_Rows()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim colsTxt As String
    Dim amtCols As Range
    Dim lastRow As Long
    Dim r As Long
    Dim c As Range
    Dim allZero As Boolean
    Dim toHide As Range
    Dim nHidden As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    colsTxt = InputBox("Amount columns to test (e.g. C:F):", "Hide_Zero_Rows", AMOUNT_COLS)
    If Len(Trim$(colsTxt)) = 0 Then GoTo CleanExit
    Set amtCols = ws.Range(Trim$(colsTxt))

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    lastRow = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    For r = FIRST_ROW To lastRow
        If Not (KEEP_BOLD_LABELS And ws.Cells(r, 1).Font.Bold = True) Then
            allZero = True
            For Each c In Intersect(ws.Rows(r), amtCols.EntireColumn).Cells
                If Not IsZeroLike(c.Value) Then
                    allZero = False
                    Exit For
                End If
            Next c
            If allZero Then
                If toHide Is Nothing Then
                    Set toHide = ws.Rows(r)
                Else
                    Set toHide = Union(toHide, ws.Rows(r))
                End If
                nHidden = nHidden + 1
            End If
        End If
    Next r

    If Not toHide Is Nothing Then toHide.EntireRow.Hidden = True
    MsgBox nHidden & " row(s) hidden.", vbInformation, "Hide_Zero_Rows"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Hide_Zero_Rows"
    Resume CleanExit
End Sub

Public Sub Show_All_Rows()
    Dim prevScreen As Boolean

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    ActiveSheet.Rows.Hidden = False

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "Show_All_Rows"
    Resume CleanExit
End Sub

Private Function IsZeroLike(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function          ' errors are never hidden
    If IsEmpty(v) Then
        IsZeroLike = True
    ElseIf IsNumeric(v) Then
        IsZeroLike = (Abs(CDbl(v)) < ZERO_TOL)
    Else
        Select Case Trim$(CStr(v))
            Case "", "-", "--"
                IsZeroLike = True
        End Select
    End If
End Function