Attribute VB_Name = "mod_Random_Sample"
' @Title: 自動產生隨機審計抽樣 (Sample Rows)
' @Covers: vba2_xl_10
' @Summary: 輸入樣本數 N，自動隨機抽出 N 行貼至 `Sample` 新表。
' @Category: closing
' @App: Excel
' @Macro: Take_Random_Sample
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Click any cell in a table with a header row and run. You are
' asked for the sample size N and a seed number. The same seed and
' the same data always give the same sample, so the selection can
' be re-performed (note the seed in your working paper).
' Output sheet "Sample": header, then N rows picked without
' replacement, in their original order, with column
' "Source Row" (row number in the population) and a footnote with
' the population size, N, seed and date.
'==============================================================

' ---- Settings ----
Private Const SH_OUT As String = "Sample"

Public Sub Take_Random_Sample()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim tbl As Range
    Dim ws As Worksheet, wsOut As Worksheet
    Dim nPop As Long, nSmp As Variant, seed As Variant
    Dim idx() As Long
    Dim i As Long, j As Long, t As Long
    Dim picked() As Long
    Dim r As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    Set tbl = ActiveCell.CurrentRegion
    nPop = tbl.Rows.Count - 1
    If nPop < 1 Then
        MsgBox "Click inside a table with a header row and data.", vbExclamation, "mod_Random_Sample"
        GoTo CleanExit
    End If
    nSmp = Application.InputBox("Population: " & nPop & " rows. Sample size N:", "mod_Random_Sample", 25, Type:=1)
    If VarType(nSmp) = vbBoolean Then GoTo CleanExit
    seed = Application.InputBox("Seed number (any whole number; note it for re-performance):", "mod_Random_Sample", Year(Date), Type:=1)
    If VarType(seed) = vbBoolean Then GoTo CleanExit
    If nSmp < 1 Then GoTo CleanExit
    If nSmp > nPop Then nSmp = nPop
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Rnd -1
    Randomize CDbl(seed)
    ReDim idx(1 To nPop)
    For i = 1 To nPop
        idx(i) = i
    Next i
    For i = 1 To CLng(nSmp)
        j = i + Int(Rnd * (nPop - i + 1))
        t = idx(i): idx(i) = idx(j): idx(j) = t
    Next i
    ReDim picked(1 To CLng(nSmp))
    For i = 1 To CLng(nSmp)
        picked(i) = idx(i)
    Next i
    For i = 1 To CLng(nSmp) - 1
        For j = i + 1 To CLng(nSmp)
            If picked(j) < picked(i) Then t = picked(i): picked(i) = picked(j): picked(j) = t
        Next j
    Next i

    Set wsOut = GetSheet(ActiveWorkbook, SH_OUT)
    If wsOut Is Nothing Then
        Set wsOut = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        wsOut.Name = SH_OUT
    End If
    wsOut.Cells.Clear
    wsOut.Cells(1, 1).Value = "Source Row"
    tbl.Rows(1).Copy wsOut.Cells(1, 2)
    wsOut.Rows(1).Font.Bold = True
    r = 1
    For i = 1 To CLng(nSmp)
        r = r + 1
        wsOut.Cells(r, 1).Value = tbl.Row + picked(i)
        tbl.Rows(picked(i) + 1).Copy wsOut.Cells(r, 2)
    Next i
    wsOut.Cells(r + 2, 1).Value = "Population " & nPop & " rows (" & ws.Name & "!" & tbl.Address(False, False) & _
                                  "), sample " & nSmp & ", seed " & seed & ", " & Format$(Now, "dd/mm/yyyy hh:mm")
    wsOut.Cells(r + 2, 1).Font.Italic = True
    wsOut.Columns.AutoFit
    wsOut.Activate
    MsgBox nSmp & " row(s) copied to '" & SH_OUT & "'.", vbInformation, "mod_Random_Sample"

CleanExit:
    Application.CutCopyMode = False
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Random_Sample"
    Resume CleanExit
End Sub

Private Function GetSheet(ByVal wb As Workbook, ByVal nm As String) As Worksheet
    On Error Resume Next
    Set GetSheet = wb.Worksheets(nm)
    On Error GoTo 0
End Function