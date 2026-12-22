Attribute VB_Name = "mod_Table_Index"
' @Title: Word 批量建立標準表格目錄
' @Covers: vba2_wd_01
' @Summary: 掃描文件內所有表格標題並更新頁碼索引。
' @Category: export
' @App: Word
' @Macro: Build_Table_Index
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Run in the Word document. Two ways, chosen automatically:
'  1) The document already has captions made with References >
'     Insert Caption (label "Table"): a real Word "Table of Figures"
'     for tables is inserted at the cursor. Update it later with F9.
'  2) No captions: a plain list is inserted at the cursor:
'       Table 1  <title>  .......  page
'     where the title is the paragraph just above each table
'     (or the first cell of the table when that paragraph is empty).
'     Re-run after edits, because this list does not update itself.
' ADD_CAPTIONS = True instead inserts a "Table n" caption above
' every table that has none, then builds option 1.
'==============================================================

' ---- Settings ----
Private Const CAPTION_LABEL As String = "Table"
Private Const ADD_CAPTIONS As Boolean = False

Public Sub Build_Table_Index()
    Dim prevScreen As Boolean
    Dim doc As Document
    Dim t As Table
    Dim i As Long, n As Long, nCap As Long
    Dim title As String
    Dim pg As Long
    Dim rg As Range, before As Range
    Dim lines As String

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Set doc = ActiveDocument
    If doc.Tables.Count = 0 Then
        MsgBox "This document has no tables.", vbInformation, "mod_Table_Index"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    nCap = CountCaptions(doc)
    If ADD_CAPTIONS And nCap < doc.Tables.Count Then
        For Each t In doc.Tables
            If Not HasCaptionAbove(t) Then
                t.Range.InsertCaption Label:=CAPTION_LABEL, Position:=wdCaptionPositionAbove
            End If
        Next t
        nCap = CountCaptions(doc)
    End If
    Set rg = Selection.Range
    rg.Collapse wdCollapseStart
    If nCap > 0 Then
        doc.TablesOfFigures.Add Range:=rg, Caption:=CAPTION_LABEL, IncludeLabel:=True, _
                                UseHeadingStyles:=False, RightAlignPageNumbers:=True, IncludePageNumbers:=True
        n = nCap
    Else
        doc.Repaginate
        For Each t In doc.Tables
            i = i + 1
            title = ""
            Set before = t.Range
            before.Collapse wdCollapseStart
            before.Move wdParagraph, -1
            before.Expand wdParagraph
            title = CleanText(before.Text)
            If Len(title) = 0 Then title = CleanText(t.Cell(1, 1).Range.Text)
            If Len(title) > 80 Then title = Left$(title, 77) & "..."
            pg = t.Range.Information(wdActiveEndAdjustedPageNumber)
            lines = lines & "Table " & i & vbTab & title & vbTab & pg & vbCr
            n = n + 1
        Next t
        rg.InsertBefore "List of tables" & vbCr & lines
        rg.Paragraphs(1).Range.Font.Bold = True
        With doc.Range(rg.Paragraphs(2).Range.Start, rg.Paragraphs(rg.Paragraphs.Count).Range.End).ParagraphFormat.TabStops
            .ClearAll
            .Add Position:=CentimetersToPoints(2)
            .Add Position:=CentimetersToPoints(15.5), Alignment:=wdAlignTabRight, Leader:=wdTabLeaderDots
        End With
    End If
    MsgBox n & " table(s) listed.", vbInformation, "mod_Table_Index"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Table_Index"
    Resume CleanExit
End Sub

Private Function CountCaptions(ByVal doc As Document) As Long
    Dim f As Field
    For Each f In doc.Fields
        If f.Type = wdFieldSequence Then
            If InStr(1, f.Code.Text, "SEQ " & CAPTION_LABEL, vbTextCompare) > 0 Then CountCaptions = CountCaptions + 1
        End If
    Next f
End Function

Private Function HasCaptionAbove(ByVal t As Table) As Boolean
    Dim rg As Range
    Set rg = t.Range
    rg.Collapse wdCollapseStart
    rg.Move wdParagraph, -1
    rg.Expand wdParagraph
    HasCaptionAbove = (rg.Fields.Count > 0 And InStr(1, rg.Text, CAPTION_LABEL, vbTextCompare) = 1)
End Function

Private Function CleanText(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, Chr$(7), " ")
    s = Replace(s, vbTab, " ")
    CleanText = Trim$(s)
End Function