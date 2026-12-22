Attribute VB_Name = "mod_Defect_Owner_Drafts"
' @Title: 缺陷跟進 Outlook 草稿按負責人分組
' @Covers: n300_vba_053
' @Summary: 為每位負責人整理未關閉缺陷表，建立一封 Outlook 草稿俾你檢查，唔會自動寄出。
' @Category: export
' @App: Excel + Outlook
' @Macro: Draft_Owner_Mails
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Makes one Outlook draft per owner with a table of their open defects,
' late ones in red. E-mail addresses come from the Contacts sheet (Name,
' Email). Drafts are saved and shown for you to check. This macro has no
' send command: nothing leaves until you press Send yourself.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_CONTACTS As String = "Contacts"
Private Const SHOW_MAX As Long = 5 ' open this many on screen; the rest stay in Drafts

Private Const MOD_NAME As String = "mod_Defect_Owner_Drafts"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Draft_Owner_Mails()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Draft_Owner_Mails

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

Private Sub Run_Draft_Owner_Mails()
    Dim ws As Worksheet, ct As Worksheet, mail As Object, own As Object, r As Long, x As Variant, m As Object, ol As Object, n As Long, s As String, late As Boolean, none As String, h As Variant, a As Variant
    Set ws = Sh(SHEET_DEFECTS)
    Set mail = Dict()
    Set own = Dict()
    Set ct = Sh(SHEET_CONTACTS)
    For r = 2 To LastRow(ct)
        mail(Txt(ct.Cells(r, Col(ct, "Name")).Value)) = Txt(ct.Cells(r, Col(ct, "Email")).Value)
    Next r
    For r = 2 To LastRow(ws)
        x = Txt(ws.Cells(r, Col(ws, "Owner")).Value)
        If Len(x) > 0 And Not IsClosed(ws.Cells(r, Col(ws, "Status")).Value) Then
            late = False
            If IsDate(Cel(ws, r, Col(ws, "Due", False))) Then late = CDate(Cel(ws, r, Col(ws, "Due", False))) < Date
            s = "<tr" & IIf(late, " style='color:#C00000'", "") & ">"
            For Each h In Array("Defect ID", "Title", "Severity", "Status", "Due")
                a = Cel(ws, r, Col(ws, h, False))
                If VarType(a) = vbDate Then a = Format$(a, "yyyy-mm-dd")
                s = s & "<td style='border:1px solid #999;padding:4px'>" & Html(a) & "</td>"
            Next h
            own(x) = own(x) & s & "</tr>"
        End If
    Next r
    If own.Count = 0 Then Fail "There is no open defect with an owner."
    If Not Yes("Make " & own.Count & " Outlook draft(s)? Nothing will be sent.") Then Exit Sub
    Set ol = OutlookApp()
    For Each x In own.Keys
        Set m = ol.CreateItem(0)
        If Len(mail(x)) > 0 Then
            For Each a In Split(mail(x), ";")
                If Len(Trim$(a)) > 0 Then m.Recipients.Add Trim$(a)
            Next a
        Else
            none = none & " " & x
        End If
        m.Subject = "UAT open defects - " & x & " - " & Format$(Date, "yyyy-mm-dd")
        m.HTMLBody = "<p>Dear " & Html(x) & ",</p><p>These defects are open under your name. Items in red are overdue.</p><table style='border-collapse:collapse;font-family:Calibri'><tr><th>Defect ID</th><th>Title</th><th>Severity</th><th>Status</th><th>Due</th></tr>" & own(x) & "</table>"
        m.Save
        n = n + 1
        If n <= SHOW_MAX Then m.Display
    Next x
    Say n & " draft(s) saved in Outlook Drafts." & IIf(Len(none) > 0, vbCrLf & "No e-mail address for:" & none, "")
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Yes(ByVal msg As String) As Boolean
    Yes = (MsgBox(msg, vbYesNo + vbQuestion, MOD_NAME) = vbYes)
End Function

Private Function Txt(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    Txt = Trim$(CStr(v))
End Function

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
End Function

Private Function HasSh(ByVal shName As String) As Boolean
    Dim w As Worksheet
    For Each w In ActiveWorkbook.Worksheets
        If StrComp(w.Name, shName, vbTextCompare) = 0 Then HasSh = True
    Next w
End Function

Private Function Sh(ByVal shName As String) As Worksheet
    If Not HasSh(shName) Then Fail "Sheet """ & shName & """ was not found. Change the name under Settings if yours is different."
    Set Sh = ActiveWorkbook.Worksheets(shName)
End Function

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function

Private Function LastCol(ByVal ws As Worksheet) As Long
    ' Counts hidden columns too, which End(xlToLeft) would skip
    Dim c As Range
    Set c = ws.Rows(1).Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByColumns, xlPrevious)
    LastCol = 1
    If Not c Is Nothing Then LastCol = c.Column
End Function

Private Function Col(ByVal ws As Worksheet, ByVal head As String, Optional ByVal must As Boolean = True) As Long
    ' Column number of a header in row 1 (0 when it is optional and missing)
    Dim c As Long
    For c = 1 To LastCol(ws)
        If StrComp(Txt(ws.Cells(1, c).Value), head, vbTextCompare) = 0 Then
            Col = c
            Exit Function
        End If
    Next c
    If must Then Fail "Sheet """ & ws.Name & """ has no column named """ & head & """ in row 1."
End Function

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function

Private Function OutlookApp() As Object
    On Error Resume Next
    Set OutlookApp = CreateObject("Outlook.Application")
    On Error GoTo 0
    If OutlookApp Is Nothing Then Fail "Outlook (desktop version) could not be started."
End Function

Private Function Html(ByVal v As Variant) As String
    Html = Replace(Replace(Replace(Replace(Txt(v), "&", "&amp;"), "<", "&lt;"), ">", "&gt;"), vbLf, "<br>")
End Function
