Attribute VB_Name = "mod_Req_To_Cases"
' @Title: 雙擊需求編號跳去相關測試個案
' @Covers: n300_vba_004
' @Summary: 喺需求表揀一個編號就跳到個案表並只顯示相關個案，再一撳返回原位；說明附有雙擊功能要貼嘅三行程式碼。
' @Category: files
' @App: Excel
' @Macro: Show_Cases_For_Req / Back_To_Req
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Click a requirement and run Show_Cases_For_Req: the Cases sheet
' opens showing only its cases. Back_To_Req clears that filter and
' returns you to the requirement.
' For double-click, right-click the Requirements tab, View Code, and
' paste these three lines:
'   Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
'       Cancel = True: Show_Cases_For_Req
'   End Sub
'==============================================================

' ---- Settings ----
Private Const SHEET_REQ As String = "Requirements"
Private Const SHEET_CASES As String = "Cases"

Private Const MOD_NAME As String = "mod_Req_To_Cases"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Show_Cases_For_Req()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Cases_For_Req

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

Private Sub Run_Show_Cases_For_Req()
    Dim rq As Worksheet, ws As Worksheet, id As String, r As Long, c As Long, p As Variant, hit As Object, s As String
    Set rq = Sh(SHEET_REQ)
    Set ws = Sh(SHEET_CASES)
    id = Txt(rq.Cells(SelRows(rq)(1), Col(rq, "Req ID")).Value)
    If Len(id) = 0 Then Fail "This row has no Req ID."
    c = Col(ws, "Req ID")
    Set hit = Dict()
    For r = 2 To LastRow(ws)
        s = Txt(ws.Cells(r, c).Value)
        For Each p In Split(Replace(Replace(s, ",", ";"), vbLf, ";"), ";")
            If StrComp(Trim$(p), id, vbTextCompare) = 0 Then hit(ws.Cells(r, c).Text) = 1
        Next p
    Next r
    If hit.Count = 0 Then Fail "No test case is linked to " & id & "."
    BackTo ActiveCell.Address
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range("A1").Resize(LastRow(ws), LastCol(ws)).AutoFilter c, hit.Keys, xlFilterValues
    Application.Goto ws.Range("A1")
End Sub

Public Sub Back_To_Req()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Back_To_Req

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

Private Sub Run_Back_To_Req()
    Dim ws As Worksheet
    Set ws = Sh(SHEET_CASES)
    If ws.FilterMode Then ws.ShowAllData
    If Len(BackTo()) = 0 Then Fail "Run Show_Cases_For_Req first."
    Application.Goto Sh(SHEET_REQ).Range(BackTo())
End Sub

Private Function BackTo(Optional ByVal addr As String = "") As String
    Static kept As String
    If Len(addr) > 0 Then kept = addr
    BackTo = kept
End Function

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
