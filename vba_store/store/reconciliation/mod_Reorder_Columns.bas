Attribute VB_Name = "mod_Reorder_Columns"
' @Title: 多工作表欄位順序自動對齊重排
' @Category: reconciliation
' @App: Excel
' @Macro: Reorder_Columns_To_Standard
' @Summary: 按照標準標題清單重新排列唔同表嘅欄位次序。
' @Covers: vba_xl_16
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Reorder_Columns  (covers vba_xl_16)
' Put the columns of several sheets into one standard order.
'   Standard header list: sheet "Std_Headers", column A from row 1
'   (one header per row, in the order you want).
'   Target sheets: the sheets you group-select (Ctrl+click); if only
'   one sheet is selected, every visible worksheet except Std_Headers.
'   Header row = row 1. Matching ignores case and extra spaces.
' For each target sheet:
'   - columns are moved (cut + insert) into the standard order, so
'     formats move with them and formulas elsewhere follow
'   - a standard header that is missing gets an empty column (yellow
'     header) so every sheet ends up with the same layout
'   - columns not in the list are kept, after the standard ones
'==============================================================

Private Const SH_STD As String = "Std_Headers"
Private Const CLR_MISSING As Long = 65535   ' yellow

Public Sub Reorder_Columns_To_Standard()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim std As Variant
    Dim targets As Collection
    Dim ws As Variant
    Dim nSheets As Long
    Dim nMissing As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    std = LoadStd(ActiveWorkbook.Worksheets(SH_STD))
    If Not IsArray(std) Then
        MsgBox "Sheet " & SH_STD & " has no headers in column A.", vbExclamation, "mod_Reorder_Columns"
        GoTo CleanExit
    End If

    Set targets = New Collection
    If ActiveWindow.SelectedSheets.Count > 1 Then
        For Each ws In ActiveWindow.SelectedSheets
            If TypeName(ws) = "Worksheet" And ws.Name <> SH_STD Then targets.Add ws
        Next ws
        If targets.Count > 0 Then ActiveWorkbook.Worksheets(targets(1).Name).Select   ' ungroup before editing
    Else
        For Each ws In ActiveWorkbook.Worksheets
            If ws.Visible = xlSheetVisible And ws.Name <> SH_STD Then targets.Add ws
        Next ws
    End If

    If targets.Count = 0 Then GoTo CleanExit
    If MsgBox("Reorder columns on " & targets.Count & " sheet(s)?", vbOKCancel + vbQuestion, "mod_Reorder_Columns") <> vbOK Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    For Each ws In targets
        nMissing = nMissing + ReorderOne(ws, std)
        nSheets = nSheets + 1
    Next ws

    MsgBox nSheets & " sheet(s) reordered. Missing headers added: " & nMissing & " (yellow).", _
           vbInformation, "mod_Reorder_Columns"

CleanExit:
    Application.CutCopyMode = False
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Reorder_Columns"
    Resume CleanExit
End Sub

Private Function ReorderOne(ByVal ws As Worksheet, ByVal std As Variant) As Long
    Dim i As Long
    Dim j As Long
    Dim target As Long
    For i = LBound(std) To UBound(std)
        target = i - LBound(std) + 1
        j = FindHeader(ws, CStr(std(i)), target)
        If j = 0 Then
            ws.Columns(target).Insert Shift:=xlToRight
            ws.Cells(1, target).Value = std(i)
            ws.Cells(1, target).Interior.Color = CLR_MISSING
            ReorderOne = ReorderOne + 1
        ElseIf j <> target Then
            ws.Columns(j).Cut
            ws.Columns(target).Insert Shift:=xlToRight
            Application.CutCopyMode = False
        End If
    Next i
End Function

' Search the header row from column "fromCol" to the right (columns
' before it are already in place).
Private Function FindHeader(ByVal ws As Worksheet, ByVal h As String, ByVal fromCol As Long) As Long
    Dim lastCol As Long
    Dim c As Long
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = fromCol To lastCol
        If Norm(ws.Cells(1, c).Value) = Norm(h) Then
            FindHeader = c
            Exit Function
        End If
    Next c
End Function

Private Function Norm(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    s = UCase$(Trim$(Replace(CStr(v), Chr$(160), " ")))
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    Norm = s
End Function

Private Function LoadStd(ByVal ws As Worksheet) As Variant
    Dim lastRow As Long
    Dim arr() As String
    Dim r As Long
    Dim n As Long
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 1 To lastRow
        If Len(Trim$(CStr(ws.Cells(r, 1).Value))) > 0 Then
            ReDim Preserve arr(0 To n)
            arr(n) = Trim$(CStr(ws.Cells(r, 1).Value))
            n = n + 1
        End If
    Next r
    If n > 0 Then LoadStd = arr
End Function