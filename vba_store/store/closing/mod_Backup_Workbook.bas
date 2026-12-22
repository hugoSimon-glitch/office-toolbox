Attribute VB_Name = "mod_Backup_Workbook"
' @Title: 活頁簿一鍵安全備份至 Backup 子資料夾
' @Category: closing
' @App: Excel
' @Macro: Backup_Active_Workbook
' @Summary: 另存帶時間戳記副本而不影響當前編輯檔案。
' @Covers: vba_xl_20
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Backup_Workbook  (covers vba_xl_20)
' Save a time-stamped copy of the active workbook into a "Backup"
' sub-folder next to it, without changing the file you are editing
' (uses SaveCopyAs, so your open file keeps its name and is not saved).
'   Copy name: <name>_yyyymmdd_hhnnss.<ext>
'   KEEP_LAST > 0 deletes older backups of the SAME file beyond that
'   number (0 = keep everything).
' Tip: put Backup_Active_Workbook on the Quick Access Toolbar.
'==============================================================

Private Const BACKUP_SUBFOLDER As String = "Backup"
Private Const KEEP_LAST As Long = 30

Public Sub Backup_Active_Workbook()
    Dim wb As Workbook
    Dim folder As String
    Dim baseName As String
    Dim ext As String
    Dim target As String
    Dim nDeleted As Long

    On Error GoTo ErrHandler

    Set wb = ActiveWorkbook
    If Len(wb.Path) = 0 Then
        MsgBox "Save the workbook once before backing it up.", vbExclamation, "mod_Backup_Workbook"
        Exit Sub
    End If

    folder = wb.Path & Application.PathSeparator & BACKUP_SUBFOLDER
    If Len(Dir(folder, vbDirectory)) = 0 Then MkDir folder

    baseName = Left$(wb.Name, InStrRev(wb.Name, ".") - 1)
    ext = Mid$(wb.Name, InStrRev(wb.Name, "."))
    target = folder & Application.PathSeparator & baseName & "_" & Format(Now, "yyyymmdd_hhnnss") & ext

    wb.SaveCopyAs target
    If KEEP_LAST > 0 Then nDeleted = PruneOld(folder, baseName, ext)

    MsgBox "Backup saved:" & vbCrLf & target & IIf(nDeleted > 0, vbCrLf & "Old backups removed: " & nDeleted, ""), _
           vbInformation, "mod_Backup_Workbook"
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Backup_Workbook"
End Sub

' Keep only the newest KEEP_LAST backups of this workbook (by name,
' which sorts by time because of the yyyymmdd_hhnnss stamp).
Private Function PruneOld(ByVal folder As String, ByVal baseName As String, ByVal ext As String) As Long
    Dim names() As String
    Dim n As Long
    Dim f As String
    Dim i As Long
    Dim j As Long
    Dim tmp As String
    Dim stamp As String

    f = Dir(folder & Application.PathSeparator & baseName & "_*" & ext)
    Do While Len(f) > 0
        ' only files that are exactly <base>_yyyymmdd_hhnnss<ext>
        stamp = Mid$(f, Len(baseName) + 2, 15)
        If Len(f) = Len(baseName) + 1 + 15 + Len(ext) And stamp Like "########_######" Then
            ReDim Preserve names(0 To n)
            names(n) = f
            n = n + 1
        End If
        f = Dir()
    Loop
    If n <= KEEP_LAST Then Exit Function

    For i = 0 To n - 2
        For j = i + 1 To n - 1
            If names(j) < names(i) Then
                tmp = names(i): names(i) = names(j): names(j) = tmp
            End If
        Next j
    Next i
    For i = 0 To n - KEEP_LAST - 1
        Kill folder & Application.PathSeparator & names(i)
        PruneOld = PruneOld + 1
    Next i
End Function