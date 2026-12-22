Attribute VB_Name = "mod_Fail_To_Word"
' @Title: 失敗個案截圖及步驟轉 Word 證據頁
' @Covers: n300_vba_041
' @Summary: 選取失敗個案後，產生附步驟、截圖、實際結果同環境嘅 Word 證據文件。
' @Category: export
' @App: Excel + Word
' @Macro: Failed_Cases_To_Word
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select failed cases and run. A Word evidence file is saved next to this
' workbook with environment, steps, expected and actual result, and the
' pictures listed in the Evidence column (paths separated by ;).
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_STEPS As String = "Steps"

Private Const MOD_NAME As String = "mod_Fail_To_Word"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Failed_Cases_To_Word()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Failed_Cases_To_Word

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

Private Sub Run_Failed_Cases_To_Word()
    Dim ws As Worksheet, st As Worksheet, wd As Object, doc As Object, r As Variant, rows_ As Collection, all_ As Collection, p As String, n As Long, msg As String, pics As Long
    Set ws = Sh(SHEET_CASES)
    Set st = Sh(SHEET_STEPS)
    Set all_ = SelRows(ws)
    Set rows_ = New Collection
    For Each r In all_
        If Verdict(ws.Cells(r, Col(ws, "Status")).Value) = "Fail" Then rows_.Add r
    Next r
    If rows_.Count = 0 Then Fail "None of the selected cases has failed."
    p = FreePath(OutFolder() & "Failed Cases " & Format$(Date, "yyyy-mm-dd") & ".docx")
    Set wd = WordApp()
    On Error GoTo Tidy
    Set doc = wd.Documents.Add
    For Each r In rows_
        n = n + 1
        If n > 1 Then doc.Range(doc.Content.End - 1).InsertBreak 7
        OneFail doc, ws, st, CLng(r), pics
    Next r
    doc.SaveAs2 p, 16
    doc.Close False
    wd.Quit
    Say n & " failed case(s) and " & pics & " picture(s) saved to" & vbCrLf & p
    Exit Sub
Tidy:
    msg = Err.Description
    On Error Resume Next
    wd.Quit False
    On Error GoTo 0
    Fail "Word could not make the file: " & msg
End Sub

Private Sub OneFail(ByVal doc As Object, ByVal ws As Worksheet, ByVal st As Worksheet, ByVal r As Long, ByRef pics As Long)
    Dim id As String, h As Variant, i As Long, t As Object, k As Long, f As Variant, p As String, ip As Object, fso As Object
    id = Txt(ws.Cells(r, Col(ws, "Case ID")).Value)
    AddLine doc, id & "  " & Txt(ws.Cells(r, Col(ws, "Title")).Value), -2
    For Each h In Array("Module", "Tester", "Executed On", "Environment", "Defect ID", "Expected", "Actual Result")
        If Len(Txt(Cel(ws, r, Col(ws, h, False)))) > 0 Then AddLine doc, h & ": " & Txt(Cel(ws, r, Col(ws, h, False))), -1
    Next h
    Set t = doc.Tables.Add(doc.Range(doc.Content.End - 1), 1, 4)
    t.Borders.Enable = True
    For i = 0 To 3
        t.Cell(1, i + 1).Range.Text = Array("Step", "Action", "Expected", "Result")(i)
    Next i
    k = 1
    For i = 2 To LastRow(st)
        If StrComp(Txt(st.Cells(i, Col(st, "Case ID")).Value), id, vbTextCompare) = 0 Then
            t.Rows.Add
            k = k + 1
            t.Cell(k, 1).Range.Text = Txt(st.Cells(i, Col(st, "Step")).Value)
            t.Cell(k, 2).Range.Text = Txt(st.Cells(i, Col(st, "Action")).Value)
            t.Cell(k, 3).Range.Text = Txt(st.Cells(i, Col(st, "Expected")).Value)
            t.Cell(k, 4).Range.Text = Txt(Cel(st, i, Col(st, "Result", False)))
        End If
    Next i
    AddLine doc, "", -1
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each f In Split(Txt(Cel(ws, r, Col(ws, "Evidence", False))), ";")
        p = Trim$(f)
        If Len(p) > 0 Then
            If Mid$(p, 2, 1) <> ":" And Left$(p, 2) <> "\\" Then p = ActiveWorkbook.Path & "\" & p
            If fso.FileExists(p) And InStr("|png|jpg|jpeg|gif|bmp|", "|" & LCase$(fso.GetExtensionName(p)) & "|") > 0 Then
                AddLine doc, "Evidence: " & fso.GetFileName(p), -1
                Set ip = doc.InlineShapes.AddPicture(p, False, True, doc.Range(doc.Content.End - 1))
                ip.LockAspectRatio = True
                If ip.Width > 430 Then ip.Width = 430
                doc.Content.InsertParagraphAfter
                pics = pics + 1
            Else
                AddLine doc, "Evidence not inserted: " & Trim$(f), -1
            End If
        End If
    Next f
End Sub

Private Sub AddLine(ByVal doc As Object, ByVal s As String, ByVal sty As Long)
    With doc.Paragraphs(doc.Paragraphs.Count).Range
        .Text = s
        .Style = sty
    End With
    doc.Content.InsertParagraphAfter
    doc.Paragraphs(doc.Paragraphs.Count).Range.Style = -1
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

Private Function SelRows(ByVal ws As Worksheet) As Collection
    ' Visible data rows covered by the selection on this sheet
    Dim a As Range, r As Long, n As Long, seen As Object
    Set SelRows = New Collection
    If TypeName(Selection) <> "Range" Then Fail "Select one or more rows on sheet """ & ws.Name & """ first."
    If Not Selection.Worksheet Is ws Then Fail "Go to sheet """ & ws.Name & """ and select the rows first."
    Set seen = Dict()
    n = LastRow(ws)
    For Each a In Selection.Areas
        For r = a.Row To WorksheetFunction.Min(a.Row + a.Rows.Count - 1, n)
            If r > 1 And Not seen.Exists(r) Then
                If Not ws.Rows(r).Hidden Then SelRows.Add r
                seen(r) = 1
            End If
        Next r
    Next a
    If SelRows.Count = 0 Then Fail "No data row is selected on sheet """ & ws.Name & """."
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
