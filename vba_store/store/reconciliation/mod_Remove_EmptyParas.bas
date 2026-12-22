Attribute VB_Name = "mod_Remove_EmptyParas"
' @Title: Word 刪除所有空白段落與多餘空行
' @Category: reconciliation
' @App: Word
' @Macro: Remove_Empty_Paragraphs
' @Summary: 快速清理複製貼上產生嘅連續空段落。
' @Covers: vba_wd_07
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Remove_EmptyParas  (covers vba_wd_07)   *** WORD module ***
' Clean text pasted from e-mails / PDFs in the active document:
'   - deletes empty paragraphs (only spaces / tabs / non-breaking
'     spaces) in the main text
'   - KEEP_ONE_BLANK = True keeps one empty line between blocks and
'     removes only the 2nd, 3rd ... in a row
'   - manual line breaks (Shift+Enter) at the very start or end of a
'     paragraph are removed; double line breaks become one
'   - optional: TRIM_SPACES = True also removes double spaces
' Paragraphs inside tables, and paragraphs that hold a picture, a
' section break or a page break, are never deleted.
' Undo (Ctrl+Z) works step by step; save a copy first for long files.
'==============================================================

Private Const KEEP_ONE_BLANK As Boolean = False
Private Const TRIM_SPACES As Boolean = True

Public Sub Remove_Empty_Paragraphs()
    Dim prevScreen As Boolean
    Dim doc As Document
    Dim i As Long
    Dim p As Paragraph
    Dim prevBlank As Boolean
    Dim nDel As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    Application.ScreenUpdating = False

    ' 1. line-break tidy-up (Find/Replace with ^l = manual line break)
    ReplaceAll doc, "^l^l", "^l"
    ReplaceAll doc, "^l^p", "^p"
    ReplaceAll doc, "^p^l", "^p"
    If TRIM_SPACES Then
        Do While ReplaceAll(doc, "  ", " ") > 0
        Loop
    End If

    ' 2. empty paragraphs, bottom-up so the index stays valid
    For i = doc.Paragraphs.Count To 1 Step -1
        Set p = doc.Paragraphs(i)
        If IsBlank(p) Then
            If KEEP_ONE_BLANK And Not prevBlank Then
                prevBlank = True            ' keep this one
            ElseIf doc.Paragraphs.Count > 1 Then
                p.Range.Delete
                nDel = nDel + 1
            End If
        Else
            prevBlank = False
        End If
    Next i

    MsgBox nDel & " empty paragraph(s) removed.", vbInformation, "mod_Remove_EmptyParas"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Remove_EmptyParas"
    Resume CleanExit
End Sub

Private Function IsBlank(ByVal p As Paragraph) As Boolean
    Dim t As String
    If p.Range.Information(wdWithInTable) Then Exit Function
    If p.Range.InlineShapes.Count > 0 Then Exit Function
    If p.Range.ShapeRange.Count > 0 Then Exit Function
    t = p.Range.Text
    If InStr(t, Chr$(12)) > 0 Then Exit Function          ' page / section break
    t = Replace(t, vbCr, "")
    t = Replace(t, Chr$(11), "")                          ' manual line break
    t = Replace(t, vbTab, "")
    t = Replace(t, " ", "")
    t = Replace(t, ChrW(160), "")
    IsBlank = (Len(t) = 0)
End Function

Private Function ReplaceAll(ByVal doc As Document, ByVal f As String, ByVal r As String) As Long
    Dim rng As Range
    Dim n As Long
    Set rng = doc.Content
    With rng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = f
        .Replacement.Text = r
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
    End With
    Do While rng.Find.Execute(Replace:=wdReplaceOne)
        n = n + 1
        rng.Collapse wdCollapseEnd
        If n > 100000 Then Exit Do
    Loop
    ReplaceAll = n
End Function