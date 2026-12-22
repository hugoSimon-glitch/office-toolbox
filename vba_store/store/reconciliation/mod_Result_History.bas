Attribute VB_Name = "mod_Result_History"
' @Title: 執行結果改動歷史紀錄
' @Covers: n300_vba_038
' @Summary: 將每個個案結果同上次記錄比較，有改動就將舊值、新值、使用者同時間寫入歷史表；說明附有自動記錄要貼嘅三行程式碼。
' @Category: reconciliation
' @App: Excel
' @Macro: Record_Result_Changes
' @Tags: UAT, 執行與證據
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Run Record_Result_Changes after updating results: it compares every
' Status with the last recorded one and writes old value, new value,
' user and time to the Result History sheet.
' To record automatically, right-click the Cases tab, View Code, paste:
'   Private Sub Worksheet_Change(ByVal Target As Range)
'       Record_Result_Changes
'   End Sub
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_HIST As String = "Result History"
Private Const SHEET_LAST As String = "_LastResults"

Private Const MOD_NAME As String = "mod_Result_History"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Record_Result_Changes()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Record_Result_Changes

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

Private Sub Run_Record_Result_Changes()
    Dim ws As Worksheet, ls As Worksheet, hs As Worksheet, was As Object, r As Long, id As String, s As String, n As Long, k As Long, act As Worksheet, first As Boolean, x As Variant
    Set act = ActiveSheet
    Set ws = Sh(SHEET_CASES)
    first = Not HasSh(SHEET_LAST)
    Set ls = GetSh(SHEET_LAST, "Case ID,Status")
    Set hs = GetSh(SHEET_HIST, "Time,User,Case ID,Old,New")
    Set was = Dict()
    For r = 2 To LastRow(ls)
        was(Txt(ls.Cells(r, 1).Value)) = Txt(ls.Cells(r, 2).Value)
    Next r
    k = LastRow(hs)
    For r = 2 To LastRow(ws)
        id = Txt(ws.Cells(r, Col(ws, "Case ID")).Value)
        s = Verdict(ws.Cells(r, Col(ws, "Status")).Value)
        If Len(id) > 0 Then
            If Not first And IIf(was.Exists(id), was(id), "Not Run") <> s Then
                k = k + 1
                PutRow hs, k, Now, Application.UserName, id, IIf(Len(was(id)) > 0, was(id), "Not Run"), s
                If was(id) = "Pass" And s = "Fail" Then hs.Cells(k, 5).Interior.Color = 13551615
                n = n + 1
            End If
            was(id) = s
        End If
    Next r
    ls.Cells.ClearContents
    Head ls, "Case ID,Status"
    r = 1
    For Each x In was.Keys
        r = r + 1
        PutRow ls, r, x, was(x)
    Next x
    ls.Visible = xlSheetVeryHidden
    hs.Columns(1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    hs.Columns.AutoFit
    If Not ActiveSheet Is act Then Application.Goto act.Range("A1")
    Application.StatusBar = IIf(first, "Starting point recorded", n & " result change(s) recorded")
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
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
