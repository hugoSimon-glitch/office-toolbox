Attribute VB_Name = "mod_Highlight_Keywords"
' @Title: Word 自動將指定關鍵字加粗/標黃
' @Covers: vba2_wd_04
' @Summary: 快速高亮合約內關鍵字（如「違約」、「續約」、「罰款」）。
' @Category: export
' @App: Word
' @Macro: Highlight_Keywords / Clear_Keyword_Highlight
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Run in the Word document. Every match of each keyword is made
' bold and highlighted yellow, and a count per keyword is shown.
' Default English words are in KEYWORDS_EN (whole words, not case
' sensitive). Default Chinese words are built in code from Unicode
' (this .bas file is plain ASCII so it imports cleanly):
'   wei yue (breach), xu yue (renewal), fa kuan (penalty),
'   zhong zhi (termination), pei chang (compensation)
' You can add more words when asked (comma-separated, Chinese is
' fine in the box).
' Clear_Keyword_Highlight removes all yellow highlight in the
' document (other highlight colours stay); bold is not removed.
' Track Changes is paused while it runs so the formatting does not
' create revisions, then set back.
'==============================================================

' ---- Settings ----
Private Const KEYWORDS_EN As String = "breach,default,renewal,penalty,termination,terminate,liquidated damages,indemnity,exclusive,auto-renew"

Public Sub Highlight_Keywords()
    Dim prevScreen As Boolean
    Dim prevTrack As Boolean
    Dim doc As Document
    Dim words As Collection
    Dim extra As String
    Dim w As Variant
    Dim rg As Range
    Dim cnt As Long, total As Long
    Dim msg As String
    Dim isAscii As Boolean

    prevScreen = Application.ScreenUpdating
    Set doc = ActiveDocument
    prevTrack = doc.TrackRevisions
    On Error GoTo ErrHandler

    Set words = New Collection
    For Each w In Split(KEYWORDS_EN, ",")
        If Len(Trim$(w)) > 0 Then words.Add Trim$(w)
    Next w
    words.Add ChrW(&H9055) & ChrW(&H7D04)      ' breach
    words.Add ChrW(&H7E8C) & ChrW(&H7D04)      ' renewal
    words.Add ChrW(&H7F70) & ChrW(&H6B3E)      ' penalty
    words.Add ChrW(&H7D42) & ChrW(&H6B62)      ' termination
    words.Add ChrW(&H8CE0) & ChrW(&H511F)      ' compensation
    extra = InputBox("Extra keywords (comma-separated), or leave blank:", "mod_Highlight_Keywords")
    For Each w In Split(extra, ",")
        If Len(Trim$(w)) > 0 Then words.Add Trim$(w)
    Next w

    Application.ScreenUpdating = False
    doc.TrackRevisions = False
    For Each w In words
        cnt = 0
        isAscii = (AscW(Left$(w, 1)) < 128)
        Set rg = doc.Content
        With rg.Find
            .ClearFormatting
            .Text = w
            .MatchCase = False
            .MatchWholeWord = isAscii And InStr(w, " ") = 0
            .MatchWildcards = False
            .Forward = True
            .Wrap = wdFindStop
            Do While .Execute
                rg.Font.Bold = True
                rg.HighlightColorIndex = wdYellow
                cnt = cnt + 1
                rg.Collapse wdCollapseEnd
            Loop
        End With
        If cnt > 0 Then msg = msg & vbCrLf & "  " & w & ": " & cnt
        total = total + cnt
    Next w
    MsgBox total & " match(es) highlighted." & msg, vbInformation, "mod_Highlight_Keywords"

CleanExit:
    doc.TrackRevisions = prevTrack
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Highlight_Keywords"
    Resume CleanExit
End Sub

Public Sub Clear_Keyword_Highlight()
    Dim rg As Range
    Dim prevTrack As Boolean
    On Error GoTo ErrHandler
    prevTrack = ActiveDocument.TrackRevisions
    ActiveDocument.TrackRevisions = False
    Set rg = ActiveDocument.Content
    With rg.Find
        .ClearFormatting
        .Highlight = True
        .Text = ""
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            If rg.HighlightColorIndex = wdYellow Then rg.HighlightColorIndex = wdNoHighlight
            rg.Collapse wdCollapseEnd
        Loop
    End With
    ActiveDocument.TrackRevisions = prevTrack
    Exit Sub
ErrHandler:
    ActiveDocument.TrackRevisions = prevTrack
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Highlight_Keywords"
End Sub