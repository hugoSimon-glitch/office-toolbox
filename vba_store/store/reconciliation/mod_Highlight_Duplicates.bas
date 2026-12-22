Attribute VB_Name = "mod_Highlight_Duplicates"
' @Title: 批量檢查重複值並自動填色標示
' @Covers: vba2_xl_09
' @Summary: 免人手設條件格式，一鍵高亮選定欄內重複項目。
' @Category: reconciliation
' @App: Excel
' @Macro: Highlight_Duplicates_In_Selection / Clear_Duplicate_Highlight
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Select one column (or a block) and run
' Highlight_Duplicates_In_Selection. Values that appear more than
' once are filled (each duplicate group gets its own colour from a
' small palette, so you can tell the groups apart). Comparison
' ignores case and leading / trailing spaces; blanks are ignored.
' A count of groups and cells is shown. No conditional formatting
' is added, so the file stays light.
' Clear_Duplicate_Highlight removes the fill from the selection.
'==============================================================

' ---- Settings ----
Private Const MAX_CELLS As Long = 200000

Public Sub Highlight_Duplicates_In_Selection()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim rng As Range, c As Range
    Dim cnt As Object, grp As Object
    Dim k As String
    Dim palette As Variant
    Dim nGroups As Long, nCells As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    Set rng = Intersect(Selection, ActiveSheet.UsedRange)
    If rng Is Nothing Then GoTo CleanExit
    If rng.Cells.CountLarge > MAX_CELLS Then
        MsgBox "Select fewer than " & MAX_CELLS & " cells.", vbExclamation, "mod_Highlight_Duplicates"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    palette = Array(RGB(255, 199, 206), RGB(255, 235, 156), RGB(198, 239, 206), RGB(189, 215, 238), _
                    RGB(226, 204, 255), RGB(252, 228, 214), RGB(204, 255, 255))
    Set cnt = CreateObject("Scripting.Dictionary")
    Set grp = CreateObject("Scripting.Dictionary")
    For Each c In rng.Cells
        If Not IsError(c.Value) Then
            k = LCase$(Trim$(CStr(c.Value)))
            If Len(k) > 0 Then cnt(k) = cnt(k) + 1
        End If
    Next c
    For Each c In rng.Cells
        If Not IsError(c.Value) Then
            k = LCase$(Trim$(CStr(c.Value)))
            If Len(k) > 0 Then
                If cnt(k) > 1 Then
                    If Not grp.Exists(k) Then
                        grp(k) = grp.Count
                        nGroups = nGroups + 1
                    End If
                    c.Interior.Color = palette(grp(k) Mod (UBound(palette) + 1))
                    nCells = nCells + 1
                End If
            End If
        End If
    Next c
    MsgBox nGroups & " duplicate value(s) in " & nCells & " cell(s).", vbInformation, "mod_Highlight_Duplicates"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Highlight_Duplicates"
    Resume CleanExit
End Sub

Public Sub Clear_Duplicate_Highlight()
    On Error GoTo ErrHandler
    If TypeName(Selection) = "Range" Then Selection.Interior.Pattern = xlNone
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Highlight_Duplicates"
End Sub