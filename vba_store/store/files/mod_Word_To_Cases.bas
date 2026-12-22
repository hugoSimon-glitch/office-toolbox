Attribute VB_Name = "mod_Word_To_Cases"
' @Title: 由 Word 測試腳本讀回 Excel 個案表
' @Covers: n300_vba_013
' @Summary: 讀取固定格式 Word 測試腳本表格，匯入個案同步驟，格式唔符就列入錯誤清單。
' @Category: files
' @App: Excel + Word
' @Macro: Word_To_Cases
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Reads a Word test script made by mod_Cases_To_Word, or one with the
' same layout: a two-column table that starts with "Case ID", followed
' by a table headed Step, Action, Expected. New cases are added to the
' Cases and Steps sheets. A case already on the sheet, or a table that
' does not fit, goes to the Import Errors sheet instead.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_STEPS As String = "Steps"

Private Const MOD_NAME As String = "mod_Word_To_Cases"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Word_To_Cases()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Word_To_Cases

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

Private Sub Run_Word_To_Cases()
    Dim cs As Worksheet, st As Worksheet, er As Worksheet, wd As Object, doc As Object, t As Object, i As Long, j As Long, r As Long, id As String, p As String, h As String, n As Long, m As Long, bad As Long, open_ As Boolean, have As Object, msg As String
    p = PickFile("Choose the Word test script", "*.docx;*.docm;*.doc")
    Set cs = GetSh(SHEET_CASES, "Case ID,Req ID,Module,Title,Precondition,Priority,Tester,Status")
    Set st = GetSh(SHEET_STEPS, "Case ID,Step,Action,Expected,Result")
    Set have = Dict()
    For r = 2 To LastRow(cs)
        have(Txt(cs.Cells(r, Col(cs, "Case ID")).Value)) = 1
    Next r
    Set wd = WordApp()
    On Error GoTo Tidy
    Set doc = wd.Documents.Open(p, False, True)
    For i = 1 To doc.Tables.Count
        Set t = doc.Tables(i)
        h = Clean(t, 1, 1)
        If StrComp(h, "Case ID", vbTextCompare) = 0 And t.Columns.Count = 2 Then
            id = Clean(t, 1, 2)
            open_ = Len(id) > 0 And Not have.Exists(id)
            If open_ Then
                have(id) = 1
                r = LastRow(cs) + 1
                For j = 1 To t.Rows.Count
                    m = Col(cs, Clean(t, j, 1), False)
                    If m > 0 Then cs.Cells(r, m).Value = Clean(t, j, 2)
                Next j
                n = n + 1
            Else
                Note er, bad, i, id, IIf(Len(id) = 0, "Case ID is blank", "This case is already on the sheet")
            End If
        ElseIf StrComp(h, "Step", vbTextCompare) = 0 And t.Columns.Count >= 3 Then
            If Len(id) = 0 Then
                Note er, bad, i, "", "Steps found before any case"
            ElseIf open_ Then
                For j = 2 To t.Rows.Count
                    If Len(Clean(t, j, 2)) > 0 Then
                        r = LastRow(st) + 1
                        st.Cells(r, Col(st, "Case ID")).Value = id
                        st.Cells(r, Col(st, "Step")).Value = Clean(t, j, 1)
                        st.Cells(r, Col(st, "Action")).Value = Clean(t, j, 2)
                        st.Cells(r, Col(st, "Expected")).Value = Clean(t, j, 3)
                    End If
                Next j
                open_ = False
            End If
        Else
            Note er, bad, i, "", "Table layout not recognised (starts with """ & Left$(h, 30) & """)"
        End If
    Next i
    doc.Close False
    wd.Quit
    Say n & " case(s) imported, " & bad & " problem(s)" & IIf(bad > 0, " listed on sheet Import Errors.", ".")
    Exit Sub
Tidy:
    msg = Err.Description
    On Error Resume Next
    wd.Quit False
    On Error GoTo 0
    Fail "Import stopped: " & msg & vbCrLf & n & " case(s) had been added."
End Sub

Private Sub Note(ByRef er As Worksheet, ByRef bad As Long, ByVal i As Long, ByVal id As String, ByVal why As String)
    If er Is Nothing Then
        Set er = NewSh("Import Errors")
        Head er, "Table No.,Case ID,Problem"
    End If
    bad = bad + 1
    PutRow er, bad + 1, i, id, why
End Sub

Private Function Clean(ByVal t As Object, ByVal r As Long, ByVal c As Long) As String
    ' Merged cells give an empty text instead of an error
    On Error Resume Next
    Clean = t.Cell(r, c).Range.Text
    Clean = Trim$(Replace(Replace(Clean, Chr$(13) & Chr$(7), ""), Chr$(13), vbLf))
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

Private Function WordApp() As Object
    ' A separate Word, so documents you have open are not touched
    Set WordApp = CreateObject("Word.Application")
    WordApp.DisplayAlerts = 0
End Function
