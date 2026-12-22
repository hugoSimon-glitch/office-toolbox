Attribute VB_Name = "mod_Merge_Word_Docs"
' @Title: Word 多份文件合併成單一主報告
' @Covers: vba2_wd_06
' @Summary: 按資料夾順序將多份章節 `.docx` 合併並自動分頁。
' @Category: export
' @App: Word
' @Macro: Merge_Docs_In_Folder
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Pick a folder. Every .docx / .doc in it is added, in file-name
' order (name files 01_Intro.docx, 02_Financials.docx ... to set
' the order), to ONE new document. Each file starts on a new page
' with a "Section Break (Next Page)", so each chapter keeps its
' own page orientation and margins. Headers and footers follow the
' first file unless KEEP_OWN_HEADERS = True.
' The new document is left open and unsaved for you to check
' and save. Source files are not changed.
'==============================================================

' ---- Settings ----
Private Const KEEP_OWN_HEADERS As Boolean = False

Public Sub Merge_Docs_In_Folder()
    Dim prevScreen As Boolean
    Dim folder As String, f As String
    Dim names() As String
    Dim n As Long, i As Long, j As Long
    Dim t As String
    Dim target As Document
    Dim rg As Range
    Dim s As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Folder with the chapters"
        If .Show <> -1 Then GoTo CleanExit
        folder = .SelectedItems(1)
    End With
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    f = Dir(folder & "*.doc*")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" Then
            n = n + 1
            ReDim Preserve names(1 To n)
            names(n) = f
        End If
        f = Dir()
    Loop
    If n = 0 Then
        MsgBox "No Word files in " & folder, vbExclamation, "mod_Merge_Word_Docs"
        GoTo CleanExit
    End If
    For i = 1 To n - 1
        For j = i + 1 To n
            If LCase$(names(j)) < LCase$(names(i)) Then t = names(i): names(i) = names(j): names(j) = t
        Next j
    Next i
    Application.ScreenUpdating = False
    Set target = Documents.Add
    For i = 1 To n
        Set rg = target.Content
        rg.Collapse wdCollapseEnd
        If i > 1 Then
            rg.InsertBreak wdSectionBreakNextPage
            Set rg = target.Content
            rg.Collapse wdCollapseEnd
        End If
        rg.InsertFile FileName:=folder & names(i), ConfirmConversions:=False, Link:=False, Attachment:=False
        If i > 1 And Not KEEP_OWN_HEADERS Then
            s = target.Sections.Count
            target.Sections(s).Headers(wdHeaderFooterPrimary).LinkToPrevious = True
            target.Sections(s).Footers(wdHeaderFooterPrimary).LinkToPrevious = True
        End If
    Next i
    Application.ScreenUpdating = True
    MsgBox n & " file(s) merged into a new document (not saved yet).", vbInformation, "mod_Merge_Word_Docs"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Merge_Word_Docs"
    Resume CleanExit
End Sub