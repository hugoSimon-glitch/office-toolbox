Attribute VB_Name = "mod_JE_RefNo"
' @Title: Journal Entry 自動加上標準敘述編號
' @Covers: vba2_acc_20
' @Summary: 按日期與部門自動組成統一嘅 JE Ref No. 方便歸檔。
' @Category: reconciliation
' @App: Excel
' @Macro: Assign_JE_Ref_Numbers
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Gives every journal a reference in one format:
'   JE-<Dept>-<yyyymm>-<001>     e.g. JE-FIN-202612-007
' ActiveSheet, row 1 = header, data from row 2:
'   A = Date, B = Department code, C = your temporary journal no.
'   (all lines with the same C, department and month get the same
'   reference). Leave C blank to number each line separately.
' Output: D = JE Ref No. Lines that already have a reference in D
'   are kept, and new numbers continue after the highest existing
'   number for that department and month (so re-running is safe).
'==============================================================

' ---- Settings ----
Private Const PREFIX As String = "JE"
Private Const SEQ_DIGITS As Long = 3
Private Const FIRST_ROW As Long = 2
Private Const COL_OUT As Long = 4

Public Sub Assign_JE_Ref_Numbers()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim lastRow As Long, i As Long, n As Long, nNew As Long
    Dim data As Variant
    Dim res() As Variant
    Dim seq As Object, given As Object
    Dim dept As String, ym As String, grp As String, ref As String
    Dim p As Variant
    Dim num As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If lastRow < FIRST_ROW Then
        MsgBox "No dates in column A.", vbExclamation, "mod_JE_RefNo"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    data = ws.Range(ws.Cells(FIRST_ROW, 1), ws.Cells(lastRow, COL_OUT)).Value
    n = UBound(data, 1)
    ReDim res(1 To n, 1 To 1)
    Set seq = CreateObject("Scripting.Dictionary")
    Set given = CreateObject("Scripting.Dictionary")
    For i = 1 To n
        ref = Trim$(CStr(data(i, COL_OUT)))
        If Len(ref) > 0 Then
            p = Split(ref, "-")
            If UBound(p) = 3 Then
                If IsNumeric(p(3)) Then
                    If seq(p(1) & "|" & p(2)) < CLng(p(3)) Then seq(p(1) & "|" & p(2)) = CLng(p(3))
                End If
            End If
        End If
    Next i
    For i = 1 To n
        ref = Trim$(CStr(data(i, COL_OUT)))
        If Len(ref) > 0 Then
            res(i, 1) = ref
        ElseIf IsDate(data(i, 1)) Then
            dept = UCase$(Trim$(CStr(data(i, 2))))
            If Len(dept) = 0 Then dept = "GEN"
            ym = Format$(CDate(data(i, 1)), "yyyymm")
            grp = dept & "|" & ym & "|" & Trim$(CStr(data(i, 3)))
            If Len(Trim$(CStr(data(i, 3)))) > 0 And given.Exists(grp) Then
                res(i, 1) = given(grp)
            Else
                num = seq(dept & "|" & ym) + 1
                seq(dept & "|" & ym) = num
                res(i, 1) = PREFIX & "-" & dept & "-" & ym & "-" & Format$(num, String$(SEQ_DIGITS, "0"))
                given(grp) = res(i, 1)
                nNew = nNew + 1
            End If
        Else
            res(i, 1) = "NO DATE"
        End If
    Next i
    ws.Cells(1, COL_OUT).Value = "JE Ref No."
    ws.Cells(1, COL_OUT).Font.Bold = True
    ws.Cells(FIRST_ROW, COL_OUT).Resize(n, 1).NumberFormat = "@"
    ws.Cells(FIRST_ROW, COL_OUT).Resize(n, 1).Value = res
    ws.Columns(COL_OUT).AutoFit
    MsgBox nNew & " new reference number(s) assigned.", vbInformation, "mod_JE_RefNo"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_JE_RefNo"
    Resume CleanExit
End Sub