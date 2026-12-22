Attribute VB_Name = "mod_Headings_Outline"
' @Title: Word 自動提取所有標題成大綱清單
' @Covers: vba2_wd_07
' @Summary: 抽取 Heading 1 / 2 / 3 寫入新文件或貼去 Excel。
' @Category: export
' @App: Word
' @Macro: Export_Headings_Outline
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Run in the Word document. Every paragraph whose outline level is
' 1 to MAX_LEVEL (Heading 1 / 2 / 3 styles, or any style with an
' outline level) is listed with its page number.
' Output: a NEW document with
'   * the outline, indented by level, with page numbers, and
'   * below it the same list as tab-separated lines
'     "Level <tab> Heading <tab> Page" that paste straight into
'     Excel as three columns.
' The list is also copied to the clipboard as tab-separated text
' when COPY_TO_CLIPBOARD = True (paste into Excel with Ctrl+V).
'==============================================================

' ---- Settings ----
Private Const MAX_LEVEL As Long = 3
Private Const COPY_TO_CLIPBOARD As Boolean = True

Public Sub Export_Headings_Outline()
    Dim prevScreen As Boolean
    Dim src As Document, out As Document
    Dim p As Paragraph
    Dim lvl As Long, n As Long
    Dim txt As String, pg As Long
    Dim outline As String, tabbed As String
    Dim rg As Range
    Dim dataObj As Object

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Set src = ActiveDocument
    Application.ScreenUpdating = False
    src.Repaginate
    tabbed = "Level" & vbTab & "Heading" & vbTab & "Page" & vbCr
    For Each p In src.Paragraphs
        lvl = p.OutlineLevel
        If lvl >= 1 And lvl <= MAX_LEVEL Then
            txt = Trim$(Replace(Replace(p.Range.Text, vbCr, ""), Chr$(7), ""))
            If Len(txt) > 0 Then
                pg = p.Range.Information(wdActiveEndAdjustedPageNumber)
                outline = outline & String$((lvl - 1) * 4, " ") & txt & vbTab & pg & vbCr
                tabbed = tabbed & lvl & vbTab & txt & vbTab & pg & vbCr
                n = n + 1
            End If
        End If
    Next p
    If n = 0 Then
        Application.ScreenUpdating = prevScreen
        MsgBox "No headings found (use Heading 1-" & MAX_LEVEL & " styles).", vbExclamation, "mod_Headings_Outline"
        GoTo CleanExit
    End If
    Set out = Documents.Add
    Set rg = out.Content
    rg.InsertAfter "Outline of " & src.Name & vbCr & outline & vbCr & "Tab-separated (paste into Excel):" & vbCr & tabbed
    out.Paragraphs(1).Range.Font.Bold = True
    out.Paragraphs(1).Range.Font.Size = 14
    With out.Content.ParagraphFormat.TabStops
        .ClearAll
        .Add Position:=CentimetersToPoints(16), Alignment:=wdAlignTabRight, Leader:=wdTabLeaderDots
    End With
    If COPY_TO_CLIPBOARD Then
        On Error Resume Next
        Set dataObj = CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
        dataObj.SetText Replace(tabbed, vbCr, vbCrLf)
        dataObj.PutInClipboard
        On Error GoTo ErrHandler
    End If
    Application.ScreenUpdating = True
    MsgBox n & " heading(s) listed in a new document" & IIf(COPY_TO_CLIPBOARD, " and copied for Excel.", "."), _
           vbInformation, "mod_Headings_Outline"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Headings_Outline"
    Resume CleanExit
End Sub