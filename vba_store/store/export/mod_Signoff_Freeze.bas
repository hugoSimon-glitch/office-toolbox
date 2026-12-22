Attribute VB_Name = "mod_Signoff_Freeze"
' @Title: UAT 活頁簿簽核後凍結版本
' @Covers: n300_vba_098
' @Summary: 簽核後另存只讀 PDF 同 Excel 複本，將檔案時間、版本同簽核人寫入登記表。
' @Category: export
' @App: Excel
' @Macro: Freeze_Signed_Version
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' After sign-off, saves a PDF and a read-only Excel copy in a Signed Off
' folder next to this workbook, with version and time in the name, and
' records signer, files and sizes on the Sign-off Register.
' Your working file stays open and is not locked.
'==============================================================

' ---- Settings ----
Private Const FOLDER_NAME As String = "Signed Off"
Private Const SHEET_REG As String = "Sign-off Register"

Private Const MOD_NAME As String = "mod_Signoff_Freeze"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Freeze_Signed_Version()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Freeze_Signed_Version

CleanExit:
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    If Err.Number = USER_STOP Then
        If Len(Err.Description) > 0 Then MsgBox Err.Description, vbExclamation, MOD_NAME
    Else
        MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, MOD_NAME
    End If
    Resume CleanExit
End Sub

Private Sub Run_Freeze_Signed_Version()
    Dim wb As Workbook, ver As String, who As String, fd As String, base As String, x As String, p As String, rg As Worksheet, r As Long, fso As Object, ext As String, note As String, act As Worksheet
    Set wb = ActiveWorkbook
    Set act = ActiveSheet
    If Len(wb.Path) = 0 Then Fail "Save this workbook first."
    ver = Ask("Version:", "1.0")
    who = Ask("Signed off by:")
    If Len(ver) = 0 Or Len(who) = 0 Then Fail "Version and signer are needed."
    Set fso = CreateObject("Scripting.FileSystemObject")
    fd = OutFolder() & FOLDER_NAME & "\"
    If Not fso.FolderExists(fd) Then fso.CreateFolder fd
    ext = Mid$(wb.Name, InStrRev(wb.Name, "."))
    base = SafeName(Left$(wb.Name, InStrRev(wb.Name, ".") - 1) & " v" & ver & " " & Format$(Now, "yyyymmdd-hhnn"))
    x = FreePath(fd & base & ext)
    p = Left$(x, Len(x) - Len(ext)) & ".pdf"
    Set rg = GetSh(SHEET_REG, "Signed On,Version,Signed By,Excel Copy,PDF,Excel Bytes,Recorded By")
    r = LastRow(rg) + 1
    PutRow rg, r, Now, ver, who, fso.GetFileName(x), fso.GetFileName(p), Empty, Application.UserName
    rg.Columns(1).NumberFormat = "yyyy-mm-dd hh:mm"
    rg.Columns.AutoFit
    On Error Resume Next
    wb.ExportAsFixedFormat xlTypePDF, p
    If Err.Number <> 0 Then note = vbCrLf & "The PDF could not be made (" & Err.Description & ")."
    On Error GoTo 0
    If Len(note) > 0 Then rg.Cells(r, 5).Value = "(not made)"
    wb.SaveCopyAs x
    rg.Cells(r, 6).Value = fso.GetFile(x).Size
    SetAttr x, vbReadOnly
    Application.Goto act.Range("A1")
    Say "Signed-off version " & ver & " is in" & vbCrLf & fd & note & vbCrLf & "Read-only is a reminder, not a security lock."
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Ask(ByVal msg As String, Optional ByVal def As String = "") As String
    ' Cancel stops the macro quietly
    Dim s As String
    s = InputBox(msg, MOD_NAME, def)
    If StrPtr(s) = 0 Then Fail ""
    Ask = Trim$(s)
End Function

Private Function HasSh(ByVal shName As String) As Boolean
    Dim w As Worksheet
    For Each w In ActiveWorkbook.Worksheets
        If StrComp(w.Name, shName, vbTextCompare) = 0 Then HasSh = True
    Next w
End Function

Private Function NewSh(ByVal shName As String) As Worksheet
    ' Always a new sheet: an existing one is never overwritten
    Dim k As Long, s As String
    s = Left$(shName, 31)
    k = 1
    Do While HasSh(s)
        k = k + 1
        s = Left$(shName, 26) & " (" & k & ")"
    Loop
    Set NewSh = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count))
    NewSh.Name = s
End Function

Private Function GetSh(ByVal shName As String, ByVal heads As String) As Worksheet
    ' The existing sheet, or a new one with these headers
    If HasSh(shName) Then
        Set GetSh = ActiveWorkbook.Worksheets(shName)
    Else
        Set GetSh = NewSh(shName)
        Head GetSh, heads
    End If
End Function

Private Sub Head(ByVal ws As Worksheet, ByVal heads As String, Optional ByVal r As Long = 1)
    Dim a As Variant, i As Long
    a = Split(heads, ",")
    For i = 0 To UBound(a)
        ws.Cells(r, i + 1).Value = Trim$(a(i))
    Next i
    With ws.Cells(r, 1).Resize(1, UBound(a) + 1)
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = 7884319
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub PutRow(ByVal ws As Worksheet, ByVal r As Long, ParamArray v() As Variant)
    ' Text that looks like a number, date or formula stays text
    Dim i As Long, x As Variant
    For i = 0 To UBound(v)
        x = v(i)
        If VarType(x) = vbString Then
            If Len(x) > 0 Then
                If IsNumeric(x) Or IsDate(x) Or InStr("=+-@'", Left$(x, 1)) > 0 Then x = "'" & x
            End If
        End If
        If Not IsEmpty(x) And Not IsNull(x) Then ws.Cells(r, i + 1).Value = x
    Next i
End Sub

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function

Private Function PickFolder(ByVal title As String) As String
    With Application.FileDialog(4)
        .title = title
        If .Show <> -1 Then Fail ""
        PickFolder = .SelectedItems(1)
    End With
    If Right$(PickFolder, 1) <> "\" Then PickFolder = PickFolder & "\"
End Function

Private Function OutFolder() As String
    ' Folder of this workbook; asks when it is unsaved or online
    OutFolder = ActiveWorkbook.Path
    If Len(OutFolder) = 0 Or LCase$(Left$(OutFolder, 4)) = "http" Then
        OutFolder = PickFolder("Choose the output folder")
    Else
        OutFolder = OutFolder & "\"
    End If
End Function

Private Function FreePath(ByVal p As String) As String
    ' Adds (2), (3)... so an existing file is never overwritten
    Dim k As Long, dot As Long, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FreePath = p
    dot = InStrRev(p, ".")
    If dot <= InStrRev(p, "\") Then dot = Len(p) + 1
    k = 1
    Do While fso.FileExists(FreePath) Or fso.FolderExists(FreePath)
        k = k + 1
        FreePath = Left$(p, dot - 1) & " (" & k & ")" & Mid$(p, dot)
    Loop
End Function

Private Function SafeName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|", "[", "]", vbCr, vbLf, vbTab)
        s = Replace(s, c, "_")
    Next c
    SafeName = Trim$(Left$(s, 100))
    If Len(SafeName) = 0 Then SafeName = "Untitled"
End Function
