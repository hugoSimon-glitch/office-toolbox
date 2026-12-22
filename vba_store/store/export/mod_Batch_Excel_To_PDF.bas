Attribute VB_Name = "mod_Batch_Excel_To_PDF"
' @Title: 批量將資料夾所有 `.xlsx` 轉存成 PDF
' @Covers: vba2_xl_17
' @Summary: 免逐份開，自動掃描資料夾內 Excel 批量輸出 PDF。
' @Category: export
' @App: Excel
' @Macro: Batch_Excel_To_PDF
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Pick a folder; every .xlsx / .xlsm / .xls in it is opened
' READ-ONLY with macros and links disabled, saved as one PDF
' (all visible sheets, using each sheet's own print settings) in a
' sub-folder "PDF", and closed without saving. Originals are never
' changed. Existing PDFs with the same name are overwritten.
' Files that cannot be opened (password, damaged) are listed at
' the end. Set PDF_ACTIVE_SHEET_ONLY = True to print only the sheet
' that was active when the file was last saved.
'==============================================================

' ---- Settings ----
Private Const OUT_SUB As String = "PDF"
Private Const PDF_ACTIVE_SHEET_ONLY As Boolean = False

Public Sub Batch_Excel_To_PDF()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    Dim prevSec As MsoAutomationSecurity
    Dim folder As String, outFolder As String, f As String
    Dim files As Collection
    Dim item As Variant
    Dim wb As Workbook
    Dim n As Long
    Dim failed As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevSec = Application.AutomationSecurity
    On Error GoTo ErrHandler

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Folder with the Excel files"
        If .Show <> -1 Then GoTo CleanExit
        folder = .SelectedItems(1)
    End With
    If Right$(folder, 1) <> "\" Then folder = folder & "\"
    outFolder = folder & OUT_SUB & "\"
    If Dir(outFolder, vbDirectory) = "" Then MkDir outFolder
    Set files = New Collection
    f = Dir(folder & "*.xls*")
    Do While Len(f) > 0
        If Left$(f, 2) <> "~$" Then files.Add f
        f = Dir()
    Loop
    If files.Count = 0 Then
        MsgBox "No Excel files in " & folder, vbExclamation, "mod_Batch_Excel_To_PDF"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.AutomationSecurity = msoAutomationSecurityForceDisable

    For Each item In files
        Set wb = Nothing
        On Error Resume Next
        Set wb = Workbooks.Open(Filename:=folder & item, UpdateLinks:=0, ReadOnly:=True, IgnoreReadOnlyRecommended:=True, Password:="")
        On Error GoTo ErrHandler
        If wb Is Nothing Then
            failed = failed & vbCrLf & "  " & item
        Else
            On Error Resume Next
            If PDF_ACTIVE_SHEET_ONLY Then
                wb.ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=outFolder & BaseName(CStr(item)) & ".pdf", _
                    Quality:=xlQualityStandard, IgnorePrintAreas:=False, OpenAfterPublish:=False
            Else
                wb.ExportAsFixedFormat Type:=xlTypePDF, Filename:=outFolder & BaseName(CStr(item)) & ".pdf", _
                    Quality:=xlQualityStandard, IgnorePrintAreas:=False, OpenAfterPublish:=False
            End If
            If Err.Number <> 0 Then
                failed = failed & vbCrLf & "  " & item & " (" & Err.Description & ")"
                Err.Clear
            Else
                n = n + 1
            End If
            On Error GoTo ErrHandler
            wb.Close SaveChanges:=False
        End If
    Next item
    MsgBox n & " PDF(s) saved in " & outFolder & IIf(Len(failed) > 0, vbCrLf & "Not converted:" & failed, ""), _
           vbInformation, "mod_Batch_Excel_To_PDF"

CleanExit:
    Application.AutomationSecurity = prevSec
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Batch_Excel_To_PDF"
    Resume CleanExit
End Sub

Private Function BaseName(ByVal f As String) As String
    If InStrRev(f, ".") > 0 Then BaseName = Left$(f, InStrRev(f, ".") - 1) Else BaseName = f
End Function