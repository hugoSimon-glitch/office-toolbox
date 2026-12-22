Attribute VB_Name = "mod_Save_Attachments"
' @Title: Outlook 附件按主旨規則另存
' @Covers: n300_vba_148
' @Summary: 只處理用戶選取郵件，將附件按日期、寄件人同主旨另存，遇重名自動加編號。
' @Category: files
' @App: Excel + Outlook
' @Macro: Save_Selected_Attachments
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select e-mails in Outlook, then run this in Excel. Attachments of the
' selected e-mails only are saved as "date sender subject - file name".
' Attachment Rules (Subject Contains, Folder) sends matching ones to a
' subfolder. Existing files are never overwritten. Files are saved, not
' opened. Small pictures from signatures (image001.png) are skipped.
'==============================================================

' ---- Settings ----
Private Const SHEET_RULE As String = "Attachment Rules"
Private Const SHEET_LOG As String = "Saved Attachments"

Private Const MOD_NAME As String = "mod_Save_Attachments"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Save_Selected_Attachments()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Save_Selected_Attachments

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

Private Sub Run_Save_Selected_Attachments()
    Dim ol As Object, sel As Object, m As Object, at_ As Object, fd As String, sb As String, ru As Worksheet, lg As Worksheet, r As Long, n As Long, sk As Long, p As String, s As String, dt As String, fso As Object, i As Long
    Set ol = OutlookApp()
    If ol.ActiveExplorer Is Nothing Then Fail "Open Outlook and select the e-mails first."
    Set sel = ol.ActiveExplorer.Selection
    If sel.Count = 0 Then Fail "No e-mail is selected in Outlook."
    fd = PickFolder("Choose the folder for the attachments")
    Set ru = GetSh(SHEET_RULE, "Subject Contains,Folder")
    Set lg = GetSh(SHEET_LOG, "Saved On,Received,Sender,Subject,Saved File")
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each m In sel
        If m.Class = 43 Then
            s = Txt(m.Subject)
            sb = ""
            For r = 2 To LastRow(ru)
                If Len(sb) = 0 And Len(Txt(ru.Cells(r, 1).Value)) > 0 Then
                    If InStr(1, s, Txt(ru.Cells(r, 1).Value), vbTextCompare) > 0 Then sb = SafeName(Txt(ru.Cells(r, 2).Value)) & "\"
                End If
            Next r
            If sb = "\" Then sb = ""
            If Len(sb) > 0 And Not fso.FolderExists(fd & sb) Then fso.CreateFolder fd & sb
            dt = Format$(m.ReceivedTime, "yyyy-mm-dd")
            For i = 1 To m.Attachments.Count
                Set at_ = m.Attachments(i)
                If LCase$(at_.FileName) Like "image###.*" Then
                    sk = sk + 1
                Else
                    p = FreePath(fd & sb & dt & " " & SafeName(Left$(Txt(m.SenderName), 30)) & " " & SafeName(Left$(s, 60)) & " - " & SafeName(at_.FileName))
                    at_.SaveAsFile p
                    r = LastRow(lg) + 1
                    PutRow lg, r, Now, m.ReceivedTime, Txt(m.SenderName), s, p
                    n = n + 1
                End If
            Next i
        End If
    Next m
    lg.Range("A:B").NumberFormat = "yyyy-mm-dd hh:mm"
    lg.Columns.AutoFit
    Say n & " attachment(s) saved from " & sel.Count & " selected item(s), " & sk & " signature picture(s) skipped."
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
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

Private Function OutlookApp() As Object
    On Error Resume Next
    Set OutlookApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    If OutlookApp Is Nothing Then Fail "Outlook (desktop version) could not be started."
End Function
