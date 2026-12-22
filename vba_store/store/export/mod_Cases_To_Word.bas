Attribute VB_Name = "mod_Cases_To_Word"
' @Title: 測試個案匯出 Word 測試腳本
' @Covers: n300_vba_012
' @Summary: 將選取個案轉成 Word 表格，每案附目的、前置條件、步驟同簽署位置。
' @Category: export
' @App: Excel + Word
' @Macro: Cases_To_Word
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select cases on the Cases sheet and run. A Word test script is saved
' next to this workbook: one page per case with purpose, precondition,
' steps, result column and signature lines.
' mod_Word_To_Cases can read this layout back.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_STEPS As String = "Steps"

Private Const MOD_NAME As String = "mod_Cases_To_Word"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Cases_To_Word()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Cases_To_Word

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

Private Sub Run_Cases_To_Word()
    Dim ws As Worksheet, st As Worksheet, wd As Object, doc As Object, r As Variant, rows_ As Collection, p As String, n As Long
    Set ws = Sh(SHEET_CASES)
    Set st = Sh(SHEET_STEPS)
    Set rows_ = SelRows(ws)
    p = FreePath(OutFolder() & "Test Script " & Format$(Date, "yyyy-mm-dd") & ".docx")
    Set wd = WordApp()
    On Error GoTo Tidy
    Set doc = wd.Documents.Add
    For Each r In rows_
        n = n + 1
        If n > 1 Then doc.Range(doc.Content.End - 1).InsertBreak 7
        OneCase doc, ws, st, CLng(r)
    Next r
    doc.SaveAs2 p, 16
    doc.Close False
    wd.Quit
    Say n & " case(s) saved to" & vbCrLf & p
    Exit Sub
Tidy:
    p = Err.Description
    On Error Resume Next
    wd.Quit False
    On Error GoTo 0
    Fail "Word could not make the file: " & p
End Sub

Private Sub OneCase(ByVal doc As Object, ByVal ws As Worksheet, ByVal st As Worksheet, ByVal r As Long)
    Dim a As Variant, i As Long, t As Object, id As String, k As Long, hits As Collection, s As Variant, c As Long
    id = Txt(ws.Cells(r, Col(ws, "Case ID")).Value)
    AddLine doc, id & "  " & Txt(ws.Cells(r, Col(ws, "Title")).Value), -2
    a = Array("Case ID", "Title", "Module", "Req ID", "Purpose", "Precondition", "Priority", "Tester")
    Set t = doc.Tables.Add(doc.Range(doc.Content.End - 1), UBound(a) + 1, 2)
    t.Borders.Enable = True
    For i = 0 To UBound(a)
        t.Cell(i + 1, 1).Range.Text = a(i)
        t.Cell(i + 1, 1).Range.Font.Bold = True
        t.Cell(i + 1, 2).Range.Text = Txt(Cel(ws, r, Col(ws, a(i), False)))
    Next i
    AddLine doc, "", -1
    Set hits = New Collection
    c = Col(st, "Case ID")
    For i = 2 To LastRow(st)
        If StrComp(Txt(st.Cells(i, c).Value), id, vbTextCompare) = 0 Then hits.Add i
    Next i
    Set t = doc.Tables.Add(doc.Range(doc.Content.End - 1), hits.Count + 1, 4)
    t.Borders.Enable = True
    a = Array("Step", "Action", "Expected", "Result")
    For i = 0 To 3
        t.Cell(1, i + 1).Range.Text = a(i)
    Next i
    t.Rows(1).Range.Font.Bold = True
    t.Rows(1).HeadingFormat = True
    k = 1
    For Each s In hits
        k = k + 1
        For i = 0 To 2
            t.Cell(k, i + 1).Range.Text = Txt(st.Cells(s, Col(st, a(i))).Value)
        Next i
    Next s
    AddLine doc, "", -1
    AddLine doc, "Tester signature: ____________________   Date: ______________", -1
    AddLine doc, "Reviewer signature: __________________   Date: ______________", -1
End Sub

Private Sub AddLine(ByVal doc As Object, ByVal s As String, ByVal sty As Long)
    ' Last paragraph gets the text, then a new empty one follows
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
