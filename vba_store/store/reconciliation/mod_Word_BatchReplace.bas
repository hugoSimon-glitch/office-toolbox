Attribute VB_Name = "mod_Word_BatchReplace"
' @Title: Word 批量文字搜尋取代（保留格式）
' @Category: reconciliation
' @App: Word
' @Macro: Batch_Replace_In_Folder
' @Summary: 一次取代資料夾內多份 Word 檔案嘅公司名或年度。
' @Covers: vba_wd_03
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Word_BatchReplace  (covers vba_wd_03)   *** WORD module ***
' Find & replace text in every Word file of a folder (e.g. company
' name, year "2025" -> "2026"), keeping the formatting of the text.
'   Run Batch_Replace_In_Folder from Word.
'   1. pick the folder
'   2. type the pairs:  old1=>new1 ;; old2=>new2
'      (example:  FY2025=>FY2026 ;; ABC Limited=>ABC Holdings Limited)
'   Searches body, headers, footers, footnotes and text boxes.
'   Match case: MATCH_CASE. Whole words only: WHOLE_WORD.
'   Originals are NOT changed: results go to sub-folder
'   "Replaced_yyyymmdd" with the same file names. A log file
'   replace_log.txt lists the count per file.
'==============================================================

Private Const MATCH_CASE As Boolean = True
Private Const WHOLE_WORD As Boolean = False
Private Const PAIR_SEP As String = ";;"
Private Const ARROW As String = "=>"
Private Const wdFindStop As Long = 0

Public Sub Batch_Replace_In_Folder()
    Dim prevScreen As Boolean
    Dim folder As String
    Dim outFolder As String
    Dim pairsTxt As String
    Dim pairs() As String
    Dim olds() As String
    Dim news() As String
    Dim nPairs As Long
    Dim i As Long
    Dim p As Long
    Dim files As Collection
    Dim f As String
    Dim item As Variant
    Dim doc As Document
    Dim cnt As Long
    Dim logTxt As String
    Dim total As Long
    Dim fNum As Integer

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Choose the folder with the Word files"
        If .Show <> -1 Then Exit Sub
        folder = .SelectedItems(1)
    End With

    pairsTxt = InputBox("Pairs to replace, e.g." & vbCr & "FY2025=>FY2026 ;; Old Co Ltd=>New Co Ltd", "mod_Word_BatchReplace")
    If Len(Trim$(pairsTxt)) = 0 Then Exit Sub
    pairs = Split(pairsTxt, PAIR_SEP)
    For i = 0 To UBound(pairs)
        p = InStr(pairs(i), ARROW)
        If p > 1 Then
            ReDim Preserve olds(0 To nPairs)
            ReDim Preserve news(0 To nPairs)
            olds(nPairs) = Trim$(Left$(pairs(i), p - 1))
            news(nPairs) = Trim$(Mid$(pairs(i), p + Len(ARROW)))
            nPairs = nPairs + 1
        End If
    Next i
    If nPairs = 0 Then
        MsgBox "No valid pair found. Use old=>new.", vbExclamation, "mod_Word_BatchReplace"
        Exit Sub
    End If

    outFolder = folder & Application.PathSeparator & "Replaced_" & Format(Date, "yyyymmdd")
    If Len(Dir(outFolder, vbDirectory)) = 0 Then MkDir outFolder

    Set files = New Collection
    f = Dir(folder & Application.PathSeparator & "*.doc*")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" And (LCase$(Right$(f, 5)) = ".docx" Or LCase$(Right$(f, 4)) = ".doc") Then files.Add f
        f = Dir()
    Loop

    Application.ScreenUpdating = False
    For Each item In files
        Set doc = Documents.Open(FileName:=folder & Application.PathSeparator & item, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
        cnt = 0
        For i = 0 To nPairs - 1
            cnt = cnt + ReplaceEverywhere(doc, olds(i), news(i))
        Next i
        doc.SaveAs2 FileName:=outFolder & Application.PathSeparator & item, FileFormat:=doc.SaveFormat
        doc.Close SaveChanges:=False
        Set doc = Nothing
        logTxt = logTxt & item & vbTab & cnt & vbCrLf
        total = total + cnt
    Next item

    fNum = FreeFile
    Open outFolder & Application.PathSeparator & "replace_log.txt" For Output As #fNum
    Print #fNum, "File" & vbTab & "Replacements"
    Print #fNum, logTxt
    Close #fNum

    MsgBox files.Count & " file(s) processed, " & total & " replacement(s)." & vbCr & "Saved to: " & outFolder, _
           vbInformation, "mod_Word_BatchReplace"

CleanExit:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close SaveChanges:=False
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Word_BatchReplace"
    Resume CleanExit
End Sub

' Replace in all stories, return how many were replaced. The found
' text's formatting is kept because only .Text of the range changes.
Private Function ReplaceEverywhere(ByVal doc As Document, ByVal findTxt As String, ByVal repTxt As String) As Long
    Dim story As Range
    Dim rng As Range
    Dim n As Long
    For Each story In doc.StoryRanges
        Do
            Set rng = story.Duplicate
            With rng.Find
                .ClearFormatting
                .Text = findTxt
                .MatchCase = MATCH_CASE
                .MatchWholeWord = WHOLE_WORD
                .MatchWildcards = False
                .Forward = True
                .Wrap = wdFindStop
            End With
            Do While rng.Find.Execute
                rng.Text = repTxt
                rng.Collapse 0
                n = n + 1
                If n > 100000 Then Exit Do
            Loop
            Set story = story.NextStoryRange
        Loop Until story Is Nothing
    Next story
    ReplaceEverywhere = n
End Function