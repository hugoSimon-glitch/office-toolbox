Attribute VB_Name = "mod_Batch_PDF"
' @Title: Word 批量另存為 PDF（附日期檔名）
' @Category: closing
' @App: Word
' @Macro: Batch_Save_As_PDF
' @Summary: 掃描資料夾內所有 `.docx` 自動轉出 PDF 檔案。
' @Covers: vba_wd_05
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Batch_PDF  (covers vba_wd_05)   *** WORD module ***
' Save every .docx / .doc in a folder as PDF.
'   PDF name: <original name>_<yyyymmdd>.pdf  (date = today, or the
'   file's last-modified date when USE_FILE_DATE = True)
'   Output: sub-folder "PDF" inside the chosen folder.
'   Existing PDFs with the same name are overwritten.
'   Originals are opened read-only and never changed.
'   Include sub-folders: no (keeps it predictable).
'==============================================================

Private Const USE_FILE_DATE As Boolean = False
Private Const OUT_SUB As String = "PDF"

Public Sub Batch_Save_As_PDF()
    Dim prevScreen As Boolean
    Dim folder As String
    Dim outFolder As String
    Dim files As Collection
    Dim f As String
    Dim item As Variant
    Dim doc As Document
    Dim stamp As String
    Dim baseName As String
    Dim n As Long
    Dim fails As String

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Choose the folder with the Word files"
        If .Show <> -1 Then Exit Sub
        folder = .SelectedItems(1)
    End With
    outFolder = folder & Application.PathSeparator & OUT_SUB
    If Len(Dir(outFolder, vbDirectory)) = 0 Then MkDir outFolder

    Set files = New Collection
    f = Dir(folder & Application.PathSeparator & "*.doc*")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" And (LCase$(Right$(f, 5)) = ".docx" Or LCase$(Right$(f, 4)) = ".doc") Then files.Add f
        f = Dir()
    Loop

    Application.ScreenUpdating = False
    For Each item In files
        If USE_FILE_DATE Then
            stamp = Format(FileDateTime(folder & Application.PathSeparator & item), "yyyymmdd")
        Else
            stamp = Format(Date, "yyyymmdd")
        End If
        baseName = Left$(item, InStrRev(item, ".") - 1)

        On Error Resume Next
        Set doc = Documents.Open(FileName:=folder & Application.PathSeparator & item, ReadOnly:=True, _
                                 AddToRecentFiles:=False, Visible:=False)
        If Err.Number = 0 Then
            doc.ExportAsFixedFormat OutputFileName:=outFolder & Application.PathSeparator & baseName & "_" & stamp & ".pdf", _
                                    ExportFormat:=wdExportFormatPDF, OptimizeFor:=wdExportOptimizeForPrint, _
                                    CreateBookmarks:=wdExportCreateHeadingBookmarks
        End If
        If Err.Number <> 0 Then
            fails = fails & vbCr & "  " & item & " (" & Err.Description & ")"
            Err.Clear
        Else
            n = n + 1
        End If
        If Not doc Is Nothing Then doc.Close SaveChanges:=False
        Set doc = Nothing
        On Error GoTo ErrHandler
    Next item

    MsgBox n & " PDF(s) saved to:" & vbCr & outFolder & IIf(Len(fails) > 0, vbCr & "Failed:" & fails, ""), _
           vbInformation, "mod_Batch_PDF"

CleanExit:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close SaveChanges:=False
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Batch_PDF"
    Resume CleanExit
End Sub