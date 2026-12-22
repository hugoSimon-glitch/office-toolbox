Attribute VB_Name = "mod_Accept_Revisions"
' @Title: Word 文件一鍵接受所有追蹤修訂
' @Covers: vba2_wd_09
' @Summary: 定稿前快速接受全部 Track Changes 並關閉修訂模式。
' @Category: export
' @App: Word
' @Macro: Accept_All_Revisions
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' For finalising a document. Run in the Word document:
'   1. counts the tracked changes (insertions, deletions,
'      formatting and others) and the comments, and asks you to
'      confirm before doing anything;
'   2. saves a backup copy "<name>_before_accept.docx" next to
'      the file when MAKE_BACKUP = True and the file has been saved;
'   3. accepts every revision in the main text, headers, footers,
'      footnotes and text boxes, and switches Track Changes off.
' Comments are NOT deleted (delete them yourself in Review >
' Delete > Delete All Comments if you need to).
' Save the document afterwards.
'==============================================================

' ---- Settings ----
Private Const MAKE_BACKUP As Boolean = True

Public Sub Accept_All_Revisions()
    Dim prevScreen As Boolean
    Dim doc As Document
    Dim rev As Revision
    Dim nIns As Long, nDel As Long, nFmt As Long, nOther As Long, total As Long
    Dim story As Range
    Dim bak As String

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Set doc = ActiveDocument
    For Each story In doc.StoryRanges
        Do
            For Each rev In story.Revisions
                Select Case rev.Type
                    Case wdRevisionInsert: nIns = nIns + 1
                    Case wdRevisionDelete: nDel = nDel + 1
                    Case wdRevisionProperty, wdRevisionParagraphProperty, wdRevisionStyle: nFmt = nFmt + 1
                    Case Else: nOther = nOther + 1
                End Select
            Next rev
            Set story = story.NextStoryRange
        Loop Until story Is Nothing
    Next story
    total = nIns + nDel + nFmt + nOther
    If total = 0 Then
        doc.TrackRevisions = False
        MsgBox "No tracked changes. Track Changes is now off. Comments: " & doc.Comments.Count, vbInformation, "mod_Accept_Revisions"
        GoTo CleanExit
    End If
    If MsgBox("Accept " & total & " tracked change(s)?" & vbCrLf & _
              "  Insertions: " & nIns & vbCrLf & "  Deletions: " & nDel & vbCrLf & _
              "  Formatting: " & nFmt & vbCrLf & "  Other: " & nOther & vbCrLf & _
              "Comments (kept): " & doc.Comments.Count, vbYesNo + vbQuestion, "mod_Accept_Revisions") <> vbYes Then GoTo CleanExit
    Application.ScreenUpdating = False
    If MAKE_BACKUP And Len(doc.Path) > 0 Then
        bak = doc.Path & "\" & Left$(doc.Name, InStrRev(doc.Name, ".") - 1) & "_before_accept.docx"
        doc.Save
        FileCopy doc.FullName, bak
    End If
    doc.TrackRevisions = False
    For Each story In doc.StoryRanges
        Do
            story.Revisions.AcceptAll
            Set story = story.NextStoryRange
        Loop Until story Is Nothing
    Next story
    Application.ScreenUpdating = True
    MsgBox total & " change(s) accepted. Track Changes is off." & IIf(Len(bak) > 0, vbCrLf & "Backup: " & bak, "") & _
           vbCrLf & "Save the document to keep the result.", vbInformation, "mod_Accept_Revisions"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Accept_Revisions"
    Resume CleanExit
End Sub