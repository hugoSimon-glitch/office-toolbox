Attribute VB_Name = "mod_Table_Numbers_Right"
' @Title: Word 表格內所有數值自動靠右對齊
' @Covers: vba2_wd_05
' @Summary: 檢查 Word 表格內數字儲存格並自動套用右對齊格式。
' @Category: export
' @App: Word
' @Macro: Align_Numbers_Right
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Run in the Word document (or select some tables first to limit
' it to them). A cell is a "number" when its text, after removing
' spaces, thousand separators, currency signs (HK$, $, HKD, RMB),
' %, brackets for negatives and a trailing "-" placeholder, is a
' valid number or a lone dash. Such cells are right-aligned; other
' cells are not touched. The first row (header) is right-aligned
' too only when every other cell in that column is a number and
' ALIGN_HEADERS = True.
' Nested tables are included.
'==============================================================

' ---- Settings ----
Private Const ALIGN_HEADERS As Boolean = True

Public Sub Align_Numbers_Right()
    Dim prevScreen As Boolean
    Dim tbls As Tables
    Dim t As Table
    Dim n As Long, nT As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    If Selection.Tables.Count > 0 Then Set tbls = Selection.Tables Else Set tbls = ActiveDocument.Tables
    If tbls.Count = 0 Then
        MsgBox "No tables found.", vbInformation, "mod_Table_Numbers_Right"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    For Each t In tbls
        n = n + DoTable(t)
        nT = nT + 1
    Next t
    MsgBox n & " number cell(s) right-aligned in " & nT & " table(s).", vbInformation, "mod_Table_Numbers_Right"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Table_Numbers_Right"
    Resume CleanExit
End Sub

Private Function DoTable(ByVal t As Table) As Long
    Dim c As Cell
    Dim nt As Table
    Dim colNum() As Long, colAll() As Long
    Dim maxCol As Long
    Dim n As Long
    maxCol = t.Columns.Count + 20
    ReDim colNum(1 To maxCol)
    ReDim colAll(1 To maxCol)
    For Each c In t.Range.Cells
        If c.RowIndex > 1 And c.ColumnIndex <= maxCol Then
            If Len(CellText(c)) > 0 Then
                colAll(c.ColumnIndex) = colAll(c.ColumnIndex) + 1
                If IsNumberText(CellText(c)) Then
                    c.Range.ParagraphFormat.Alignment = wdAlignParagraphRight
                    colNum(c.ColumnIndex) = colNum(c.ColumnIndex) + 1
                    n = n + 1
                End If
            End If
        End If
    Next c
    If ALIGN_HEADERS Then
        For Each c In t.Rows(1).Cells
            If c.ColumnIndex <= maxCol Then
                If colAll(c.ColumnIndex) > 0 And colNum(c.ColumnIndex) = colAll(c.ColumnIndex) Then
                    c.Range.ParagraphFormat.Alignment = wdAlignParagraphRight
                End If
            End If
        Next c
    End If
    For Each nt In t.Tables
        n = n + DoTable(nt)
    Next nt
    DoTable = n
End Function

Private Function CellText(ByVal c As Cell) As String
    Dim s As String
    s = c.Range.Text
    s = Replace(s, Chr$(13) & Chr$(7), "")
    s = Replace(s, Chr$(7), "")
    CellText = Trim$(Replace(s, vbCr, " "))
End Function

Private Function IsNumberText(ByVal s As String) As Boolean
    Dim t As String
    t = UCase$(s)
    t = Replace(t, "HK$", "")
    t = Replace(t, "HKD", "")
    t = Replace(t, "RMB", "")
    t = Replace(t, "US$", "")
    t = Replace(t, "$", "")
    t = Replace(t, ",", "")
    t = Replace(t, "%", "")
    t = Replace(t, "(", "")
    t = Replace(t, ")", "")
    t = Replace(t, " ", "")
    t = Replace(t, ChrW(160), "")
    If t = "-" Or t = ChrW(8211) Then
        IsNumberText = True
    ElseIf Len(t) > 0 Then
        IsNumberText = IsNumeric(t) And Not (t Like "*[!0-9.+-]*")
    End If
End Function