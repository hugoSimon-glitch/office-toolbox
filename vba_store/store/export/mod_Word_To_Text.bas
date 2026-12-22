Attribute VB_Name = "mod_Word_To_Text"
' @Title: Word 批量轉為純文字 `.txt` 檔案
' @Covers: vba2_wd_03
' @Summary: 將多份 `.docx` 內容快速抽出文字方便分析或備份。
' @Category: export
' @App: Word
' @Macro: Batch_Word_To_Text
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Pick a folder; every .docx / .doc / .rtf in it is opened
' read-only (no macros run, links not updated), saved as UTF-8
' .txt in a sub-folder "TXT" with the same name, and closed
' without changes. Chinese text is kept. Line breaks follow
' Windows (CRLF). Tables come out with tabs between cells.
' Existing .txt files with the same name are overwritten. Files
' that cannot be opened (password, damaged) are listed at the end.
'==============================================================

' ---- Settings ----
Private Const OUT_SUB As String = "TXT"
Private Const ENC_UTF8 As Long = 65001

Public Sub Batch_Word_To_Text()
    Dim prevScreen As Boolean
    Dim prevAlerts As WdAlertLevel
    Dim prevSec As MsoAutomationSecurity
    Dim folder As String, outFolder As String, f As String
    Dim files As Collection
    Dim item As Variant
    Dim doc As Document
    Dim n As Long
    Dim failed As String

    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevSec = Application.AutomationSecurity
    On Error GoTo ErrHandler

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Folder with the Word files"
        If .Show <> -1 Then GoTo CleanExit
        folder = .SelectedItems(1)
    End With
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    outFolder = folder & OUT_SUB & "\"
    If Dir(outFolder, vbDirectory) = "" Then MkDir outFolder
    Set files = New Collection
    f = Dir(folder & "*.*")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" Then
            Select Case LCase$(Mid$(f, InStrRev(f, ".") + 1))
                Case "docx", "doc", "rtf", "docm"
                    files.Add f
            End Select
        End If
        f = Dir()
    Loop
    If files.Count = 0 Then
        MsgBox "No Word files in " & folder, vbExclamation, "mod_Word_To_Text"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.DisplayAlerts = wdAlertsNone
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    For Each item In files
        Set doc = Nothing
        On Error Resume Next
        Set doc = Documents.Open(FileName:=folder & item, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False, _
                                 PasswordDocument:="", ConfirmConversions:=False)
        On Error GoTo ErrHandler
        If doc Is Nothing Then
            failed = failed & vbCrLf & "  " & item
        Else
            doc.SaveAs2 FileName:=outFolder & Left$(item, InStrRev(item, ".") - 1) & ".txt", _
                        FileFormat:=wdFormatEncodedText, Encoding:=ENC_UTF8, LineEnding:=wdCRLF, AddToRecentFiles:=False
            doc.Close SaveChanges:=wdDoNotSaveChanges
            Set doc = Nothing
            n = n + 1
        End If
    Next item
    MsgBox n & " file(s) saved as text in " & outFolder & IIf(Len(failed) > 0, vbCrLf & "Could not open:" & failed, ""), _
           vbInformation, "mod_Word_To_Text"

CleanExit:
    Application.AutomationSecurity = prevSec
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Word_To_Text"
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close SaveChanges:=wdDoNotSaveChanges
    Resume CleanExit
End Sub