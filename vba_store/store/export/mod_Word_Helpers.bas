Attribute VB_Name = "mod_Word_Helpers"
' @Title: Word 常用函式集 (Helpers)
' @Summary: 12 個 Word 常用巨集同函式：更新功能變數、移除超連結、表格排版、標示未填項目、另存 PDF、書籤填字、表格欄加總等。
' @Category: export
' @Tags: Word, 函式, 表格, PDF
' @App: Word
' @Macro: Update_All_Fields / Fit_Tables_To_Window / Mark_Placeholders / Save_PDF_Copy
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Macros (run from Alt+F8 on the active document) and functions
' (call from your own code). Every procedure stands alone, so a
' single one can be copied into another module.
'==============================================================

' Update every field (page numbers, dates, cross references, table
' of contents), including headers, footers and text boxes.
Public Sub Update_All_Fields()
    Dim story As Range, r As Range, i As Long
    On Error GoTo ErrHandler
    For Each story In ActiveDocument.StoryRanges
        Set r = story
        Do While Not r Is Nothing
            r.Fields.Update
            Set r = r.NextStoryRange
        Loop
    Next story
    For i = 1 To ActiveDocument.TablesOfContents.Count
        ActiveDocument.TablesOfContents(i).Update
    Next i
    MsgBox "All fields updated.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

' Turn hyperlinks in the document body into plain text (text is kept).
Public Sub Remove_Hyperlinks()
    Dim i As Long, n As Long
    On Error GoTo ErrHandler
    n = ActiveDocument.Hyperlinks.Count
    For i = n To 1 Step -1
        ActiveDocument.Hyperlinks(i).Delete
    Next i
    MsgBox n & " hyperlink(s) removed.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

' Fit every table to the page width.
Public Sub Fit_Tables_To_Window()
    Dim t As Table
    On Error GoTo ErrHandler
    For Each t In ActiveDocument.Tables
        t.AutoFitBehavior wdAutoFitWindow
    Next t
    MsgBox ActiveDocument.Tables.Count & " table(s) fitted to the page width.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

' Repeat row 1 on every page and stop rows splitting across pages.
' Tables with vertically merged cells are skipped and counted.
Public Sub Repeat_Table_Headers()
    Dim t As Table, done As Long, skipped As Long
    On Error Resume Next
    For Each t In ActiveDocument.Tables
        Err.Clear
        t.Rows(1).HeadingFormat = True
        t.Rows.AllowBreakAcrossPages = False
        If Err.Number = 0 Then done = done + 1 Else skipped = skipped + 1
    Next t
    MsgBox done & " table(s) updated, " & skipped & " skipped (merged cells).", vbInformation
End Sub

' Turn automatic numbering into typed text, so the numbers survive
' copying into an email or another document.
Public Sub Numbering_To_Text()
    On Error GoTo ErrHandler
    ActiveDocument.ConvertNumbersToText
    MsgBox "Automatic numbering converted to text.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

' Highlight unfinished placeholders before sending. Edit MARKS
' (separated by |) to suit your templates.
Public Sub Mark_Placeholders()
    Const MARKS As String = "TBC|TBD|XXX|[ ]|[*]"
    Dim parts As Variant, i As Long, n As Long, r As Range
    On Error GoTo ErrHandler
    parts = Split(MARKS, "|")
    For i = 0 To UBound(parts)
        Set r = ActiveDocument.Content
        r.Find.ClearFormatting
        r.Find.Text = parts(i)
        r.Find.MatchCase = True
        r.Find.MatchWildcards = False
        r.Find.Forward = True
        r.Find.Wrap = wdFindStop
        Do While r.Find.Execute
            r.HighlightColorIndex = wdYellow
            n = n + 1
            r.Collapse wdCollapseEnd
        Loop
    Next i
    MsgBox n & " placeholder(s) highlighted.", vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

' Save a PDF next to the document. An existing PDF is never
' overwritten: the new one gets (2), (3) and so on.
Public Sub Save_PDF_Copy()
    Dim base As String, target As String, n As Long
    On Error GoTo ErrHandler
    If ActiveDocument.Path = "" Or InStr(ActiveDocument.Path, "://") > 0 Then
        MsgBox "Save the document to a folder on this computer first.", vbExclamation
        Exit Sub
    End If
    base = ActiveDocument.FullName
    If InStrRev(base, ".") > InStrRev(base, "\") Then base = Left(base, InStrRev(base, ".") - 1)
    target = base & ".pdf"
    n = 1
    Do While Dir(target) <> ""
        n = n + 1
        target = base & " (" & n & ").pdf"
    Loop
    ActiveDocument.ExportAsFixedFormat target, wdExportFormatPDF
    MsgBox "Saved: " & target, vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

' Use one English and one Chinese font in the document body.
' Size, bold and colour stay as they are.
Public Sub Set_Document_Font()
    Const FONT_ENGLISH As String = "Arial"
    Const FONT_CHINESE As String = "Microsoft JhengHei"
    On Error GoTo ErrHandler
    ActiveDocument.Content.Font.NameAscii = FONT_ENGLISH
    ActiveDocument.Content.Font.NameOther = FONT_ENGLISH
    ActiveDocument.Content.Font.NameFarEast = FONT_CHINESE
    MsgBox "Fonts set: " & FONT_ENGLISH & " / " & FONT_CHINESE, vbInformation
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical
End Sub

' Text of a table cell without the end-of-cell mark.
' Example: WordCellText(ActiveDocument.Tables(1).Cell(2, 3))
Public Function WordCellText(ByVal c As Cell) As String
    Dim s As String
    s = c.Range.Text
    WordCellText = Trim(Left(s, Len(s) - 2))
End Function

' Total of one table column. Understands 1,234.50, HK$ and (500);
' cells that are not numbers are ignored. Set skipLast to True when
' the last row is already a total.
' Example: SumTableColumn(ActiveDocument.Tables(1), 3, True)
Public Function SumTableColumn(ByVal t As Table, ByVal col As Long, ByVal skipLast As Boolean) As Double
    Dim c As Cell, s As String, total As Double, mark As Variant
    For Each c In t.Range.Cells
        If c.ColumnIndex = col And Not (skipLast And c.RowIndex = t.Rows.Count) Then
            s = c.Range.Text
            s = Left(s, Len(s) - 2)
            For Each mark In Array("HK$", "US$", "HKD", "USD", "$", ",", " ")
                s = Replace(s, mark, "")
            Next mark
            If Left(s, 1) = "(" And Right(s, 1) = ")" Then s = "-" & Mid(s, 2, Len(s) - 2)
            If IsNumeric(s) Then total = total + CDbl(s)
        End If
    Next c
    SumTableColumn = total
End Function

' Put text into a bookmark and keep the bookmark, so a template can
' be filled again. Returns False when the bookmark does not exist.
' Example: SetBookmarkText ActiveDocument, "ClientName", "ABC Ltd"
Public Function SetBookmarkText(ByVal doc As Document, ByVal markName As String, ByVal newText As String) As Boolean
    Dim r As Range
    If Not doc.Bookmarks.Exists(markName) Then Exit Function
    Set r = doc.Bookmarks(markName).Range
    r.Text = newText
    doc.Bookmarks.Add markName, r
    SetBookmarkText = True
End Function

' Replace text everywhere, including headers, footers and text boxes.
' Returns True when something was found. Both texts: 255 characters at most.
' Example: ReplaceAllText ActiveDocument, "2025", "2026"
Public Function ReplaceAllText(ByVal doc As Document, ByVal oldText As String, ByVal newText As String) As Boolean
    Dim story As Range, r As Range
    For Each story In doc.StoryRanges
        Set r = story
        Do While Not r Is Nothing
            r.Find.ClearFormatting
            r.Find.Replacement.ClearFormatting
            If r.Find.Execute(oldText, True, False, False, False, False, True, wdFindStop, False, newText, wdReplaceAll) Then ReplaceAllText = True
            Set r = r.NextStoryRange
        Loop
    Next story
End Function
