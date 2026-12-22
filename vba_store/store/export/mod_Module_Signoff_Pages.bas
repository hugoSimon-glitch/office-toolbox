Attribute VB_Name = "mod_Module_Signoff_Pages"
' @Title: 模組負責人簽收頁批量產生
' @Covers: n300_vba_109
' @Summary: 按模組建立簽收頁，填入個案數、通過數、未關閉缺陷同簽名位置，再匯出 PDF。
' @Category: export
' @App: Excel
' @Macro: Make_Signoff_Pages
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Makes a new workbook with one sign-off page per module (cases, passed,
' failed, open defects, signature lines) and one PDF with all pages,
' saved next to this workbook. Owners come from the Sign-off sheet when
' it exists.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_SIGN As String = "Sign-off"

Private Const MOD_NAME As String = "mod_Module_Signoff_Pages"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Signoff_Pages()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Signoff_Pages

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

Private Sub Run_Make_Signoff_Pages()
    Dim ws As Worksheet, d As Worksheet, so As Worksheet, m As Object, own As Object, wb As Workbook, o As Worksheet, r As Long, k As Variant, a As Variant, i As Long, p As String, s As String, note As String, fd As String, n As Long, t As String
    Set ws = Sh(SHEET_CASES)
    Set d = Sh(SHEET_DEFECTS)
    Set m = Dict()
    Set own = Dict()
    For r = 2 To LastRow(ws)
        s = Txt(ws.Cells(r, Col(ws, "Module")).Value)
        If Len(s) > 0 Then
            If Not m.Exists(s) Then m(s) = Array(0, 0, 0, 0, "")
            a = m(s)
            a(0) = a(0) + 1
            If Verdict(ws.Cells(r, Col(ws, "Status")).Value) = "Pass" Then a(1) = a(1) + 1
            If Verdict(ws.Cells(r, Col(ws, "Status")).Value) = "Fail" Then a(2) = a(2) + 1
            m(s) = a
        End If
    Next r
    If m.Count = 0 Then Fail "No case has a module."
    For r = 2 To LastRow(d)
        s = Txt(d.Cells(r, Col(d, "Module")).Value)
        If m.Exists(s) And Not IsClosed(d.Cells(r, Col(d, "Status")).Value) Then
            a = m(s)
            a(3) = a(3) + 1
            If a(3) <= 15 Then a(4) = a(4) & vbLf & d.Cells(r, Col(d, "Defect ID")).Value & "  " & Txt(Cel(d, r, Col(d, "Severity", False))) & "  " & Txt(Cel(d, r, Col(d, "Title", False)))
            m(s) = a
        End If
    Next r
    If HasSh(SHEET_SIGN) Then
        Set so = Sh(SHEET_SIGN)
        For r = 2 To LastRow(so)
            own(Txt(so.Cells(r, Col(so, "Module")).Value)) = Txt(Cel(so, r, Col(so, "Owner", False)))
        Next r
    End If
    fd = OutFolder()
    Set wb = Workbooks.Add(xlWBATWorksheet)
    For Each k In m.Keys
        n = n + 1
        If n = 1 Then Set o = wb.Worksheets(1) Else Set o = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        o.Name = Left$(n & " " & Replace(Replace(SafeName(k), "[", "("), "]", ")"), 31)
        a = m(k)
        o.Range("A1").Value = "UAT Module Sign-off"
        o.Range("A1").Font.Size = 18
        o.Range("A1").Font.Bold = True
        o.Range("B3:B8").NumberFormat = "@"
        For i = 0 To 5
            o.Cells(i + 3, 1).Value = Array("Module", "Owner", "Cases", "Passed", "Failed", "Open defects")(i)
            If i < 2 Then o.Cells(i + 3, 2).Value = Array(k, own(k))(i) Else o.Cells(i + 3, 2).Value = CStr(a(i - 2))
        Next i
        o.Range("A3:B8").Borders.Color = 12566463
        o.Range("B7:B8").Interior.Color = IIf(a(2) + a(3) > 0, 13551615, 13561798)
        o.Range("A10").Value = "Open defects"
        t = Mid$(a(4), 2)
        If a(3) > 15 Then t = t & vbLf & "... and " & a(3) - 15 & " more"
        o.Range("B10").NumberFormat = "@"
        o.Range("B10").Value = IIf(Len(t) > 0, t, "None")
        o.Range("B10").WrapText = True
        For i = 0 To 3
            o.Cells(13 + i * 2, 1).Value = Array("Decision", "Conditions", "Name and signature", "Date")(i)
            o.Cells(13 + i * 2, 2).Borders(xlEdgeBottom).LineStyle = xlContinuous
        Next i
        o.Range("B13").Value = "[  ] Accepted    [  ] Accepted with conditions    [  ] Not accepted"
        o.Columns(1).ColumnWidth = 22
        o.Columns(2).ColumnWidth = 66
        o.Range("A:B").VerticalAlignment = xlTop
        On Error Resume Next ' page setup may need a printer
        o.PageSetup.Zoom = False
        o.PageSetup.FitToPagesWide = 1
        o.PageSetup.FitToPagesTall = 1
        On Error GoTo 0
    Next k
    p = FreePath(fd & "Module Sign-off " & Format$(Date, "yyyy-mm-dd") & ".xlsx")
    wb.SaveAs p, 51
    On Error Resume Next
    wb.ExportAsFixedFormat xlTypePDF, Left$(p, Len(p) - 5) & ".pdf"
    If Err.Number <> 0 Then note = vbCrLf & "The PDF could not be made: " & Err.Description
    On Error GoTo 0
    wb.Close False
    Say n & " sign-off page(s) saved to" & vbCrLf & p & note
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

Private Function Verdict(ByVal v As Variant) As String
    ' Pass / Fail / Blocked / Not Run, English or Chinese
    Dim s As String
    s = LCase$(Txt(v))
    Select Case s
        Case "pass", "passed", "ok", "p", ChrW(&H901A) & ChrW(&H904E): Verdict = "Pass"
        Case "fail", "failed", "f", ChrW(&H5931) & ChrW(&H6557): Verdict = "Fail"
        Case "blocked", "block", "b", ChrW(&H963B) & ChrW(&H585E): Verdict = "Blocked"
        Case Else: Verdict = "Not Run"
    End Select
End Function

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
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
