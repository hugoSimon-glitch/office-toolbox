Attribute VB_Name = "mod_Closure_Report_Word"
' @Title: UAT 結案報告 Word 自動填表
' @Covers: n300_vba_118
' @Summary: 將範圍、結果、缺陷、例外同簽收資料填入 Word 書籤，保留範本格式。
' @Category: export
' @App: Excel + Word
' @Macro: Make_Closure_Template / Make_Closure_Report
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Make_Closure_Template saves a starter Word template with bookmarks;
' or add the same bookmarks to your own template: UAT_DATE, UAT_SCOPE,
' UAT_RESULTS, UAT_DEFECTS, UAT_EXCEPTIONS, UAT_SIGNOFF.
' Make_Closure_Report fills a copy and keeps the bookmarks and format.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_REQ As String = "Requirements"
Private Const SHEET_EXC As String = "Exceptions"
Private Const SHEET_SIGN As String = "Sign-off"

Private Const MOD_NAME As String = "mod_Closure_Report_Word"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Closure_Template()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Closure_Template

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

Private Sub Run_Make_Closure_Template()
    Dim wd As Object, doc As Object, p As String, a As Variant, i As Long, rg As Object
    p = FreePath(OutFolder() & "UAT Closure Template.docx")
    a = Array("UAT Closure Report", "UAT_DATE", "Scope", "UAT_SCOPE", "Results", "UAT_RESULTS", "Defects", "UAT_DEFECTS", "Exceptions", "UAT_EXCEPTIONS", "Sign-off", "UAT_SIGNOFF")
    Set wd = WordApp()
    On Error GoTo Tidy
    Set doc = wd.Documents.Add
    For i = 0 To UBound(a) Step 2
        Set rg = doc.Paragraphs(doc.Paragraphs.Count).Range
        rg.Text = a(i)
        rg.Style = IIf(i = 0, -63, -2)
        doc.Content.InsertParagraphAfter
        Set rg = doc.Paragraphs(doc.Paragraphs.Count).Range
        rg.Style = -1
        rg.InsertBefore "[" & a(i + 1) & "]"
        doc.Bookmarks.Add a(i + 1), doc.Range(rg.Start, rg.Start + Len(a(i + 1)) + 2)
        doc.Content.InsertParagraphAfter
    Next i
    doc.SaveAs2 p, 16
    doc.Close False
    wd.Quit
    Say "Template saved to" & vbCrLf & p
    Exit Sub
Tidy:
    p = Err.Description
    On Error Resume Next
    wd.Quit False
    On Error GoTo 0
    Fail "Word could not make the file: " & p
End Sub

Public Sub Make_Closure_Report()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Closure_Report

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

Private Sub Run_Make_Closure_Report()
    Dim v As Object, t As String, p As String, wd As Object, doc As Object, k As Variant, rg As Object, miss As String, n As Long
    Set v = Gather()
    t = PickFile("Choose the Word template", "*.docx;*.dotx")
    p = FreePath(OutFolder() & "UAT Closure Report " & Format$(Date, "yyyy-mm-dd") & ".docx")
    Set wd = WordApp()
    On Error GoTo Tidy
    Set doc = wd.Documents.Add(t)
    For Each k In v.Keys
        If doc.Bookmarks.Exists(k) Then
            Set rg = doc.Bookmarks(k).Range
            rg.Text = v(k)
            doc.Bookmarks.Add k, rg
            n = n + 1
        Else
            miss = miss & " " & k
        End If
    Next k
    doc.SaveAs2 p, 16
    doc.Close False
    wd.Quit
    Say n & " bookmark(s) filled. Saved to" & vbCrLf & p & IIf(Len(miss) > 0, vbCrLf & "Not in the template:" & miss, "")
    Exit Sub
Tidy:
    p = Err.Description
    On Error Resume Next
    wd.Quit False
    On Error GoTo 0
    Fail "Word could not make the file: " & p
End Sub

Private Function Gather() As Object
    Dim v As Object, ws As Worksheet, r As Long, n(0 To 4) As Long, a As Long, b As Long, s As String, c As Long
    Set v = Dict()
    v("UAT_DATE") = Format$(Date, "yyyy-mm-dd")
    Set ws = Sh(SHEET_CASES)
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Case ID")).Value)) > 0 Then
            n(0) = n(0) + 1
            Select Case Verdict(ws.Cells(r, Col(ws, "Status")).Value)
                Case "Pass": n(1) = n(1) + 1
                Case "Fail": n(2) = n(2) + 1
                Case "Blocked": n(3) = n(3) + 1
                Case Else: n(4) = n(4) + 1
            End Select
        End If
    Next r
    v("UAT_RESULTS") = "Cases: " & n(0) & vbCr & "Passed: " & n(1) & vbCr & "Failed: " & n(2) & vbCr & "Blocked: " & n(3) & vbCr & "Not run: " & n(4)
    v("UAT_SCOPE") = "(no Requirements sheet)"
    If HasSh(SHEET_REQ) Then
        Set ws = Sh(SHEET_REQ)
        c = Col(ws, "Scope", False)
        For r = 2 To LastRow(ws)
            If Len(Txt(ws.Cells(r, Col(ws, "Req ID")).Value)) > 0 Then
                If LCase$(Left$(Txt(Cel(ws, r, c)), 3)) = "out" Then
                    b = b + 1
                    s = s & vbCr & "Out of scope: " & Txt(ws.Cells(r, Col(ws, "Req ID")).Value) & " " & Txt(Cel(ws, r, Col(ws, "Title", False)))
                Else
                    a = a + 1
                End If
            End If
        Next r
        v("UAT_SCOPE") = a & " requirement(s) in scope, " & b & " out of scope." & s
    End If
    Set ws = Sh(SHEET_DEFECTS)
    s = ""
    a = 0
    b = 0
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Defect ID")).Value)) > 0 Then
            a = a + 1
            If Not IsClosed(ws.Cells(r, Col(ws, "Status")).Value) Then
                b = b + 1
                s = s & vbCr & ws.Cells(r, Col(ws, "Defect ID")).Value & " (" & Txt(Cel(ws, r, Col(ws, "Severity", False))) & ") " & Txt(Cel(ws, r, Col(ws, "Title", False)))
            End If
        End If
    Next r
    v("UAT_DEFECTS") = a & " defect(s) raised, " & b & " still open." & s
    v("UAT_EXCEPTIONS") = Lines(SHEET_EXC, "Exception ID,Reason,Approved By,Expires")
    v("UAT_SIGNOFF") = Lines(SHEET_SIGN, "Module,Owner,Decision,Signed By,Signed On")
    Set Gather = v
End Function

Private Function Lines(ByVal shName As String, ByVal cols As String) As String
    Dim ws As Worksheet, r As Long, h As Variant, s As String, x As Variant
    If Not HasSh(shName) Then
        Lines = "None"
        Exit Function
    End If
    Set ws = Sh(shName)
    For r = 2 To LastRow(ws)
        s = ""
        For Each h In Split(cols, ",")
            x = Cel(ws, r, Col(ws, h, False))
            If VarType(x) = vbDate Then x = Format$(x, "yyyy-mm-dd")
            If Len(Txt(x)) > 0 Then s = s & IIf(Len(s) > 0, " - ", "") & Replace(Txt(x), vbLf, " ")
        Next h
        If Len(s) > 0 Then Lines = Lines & IIf(Len(Lines) > 0, vbCr, "") & s
    Next r
    If Len(Lines) = 0 Then Lines = "None"
End Function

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

Private Function PickFile(ByVal title As String, ByVal exts As String) As String
    ' exts like "*.xlsx;*.csv"
    With Application.FileDialog(3)
        .title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Files", exts
        If .Show <> -1 Then Fail ""
        PickFile = .SelectedItems(1)
    End With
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

Private Function WordApp() As Object
    ' A separate Word, so documents you have open are not touched
    Set WordApp = CreateObject("Word.Application")
    WordApp.DisplayAlerts = 0
End Function
