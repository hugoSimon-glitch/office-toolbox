Attribute VB_Name = "mod_Role_Views"
' @Title: 不同角色測試資料篩選檢視
' @Covers: n300_vba_021
' @Summary: 按測試員角色顯示佢需要嘅資料同輸入欄，再一撳還原。只係隱藏，唔係保安控制。
' @Category: files
' @App: Excel
' @Macro: Show_Role_View / Show_Full_View
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs a Role Views sheet with Role, Columns (headers separated by ;),
' Filter Column and Filter Value. On the data sheet, run Show_Role_View
' and type a role: only its columns and rows are shown.
' Show_Full_View shows everything again. Data is only hidden, so this
' is a convenience and not a security control.
'==============================================================

' ---- Settings ----
Private Const SHEET_VIEWS As String = "Role Views"

Private Const MOD_NAME As String = "mod_Role_Views"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Show_Role_View()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Role_View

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

Private Sub Run_Show_Role_View()
    Dim ws As Worksheet, vw As Worksheet, role As String, r As Long, hit As Long, c As Long, keep As Object, h As Variant, f As String, names_ As String
    Set ws = ActiveSheet
    Set vw = Sh(SHEET_VIEWS)
    If ws Is vw Then Fail "Go to the data sheet first."
    For r = 2 To LastRow(vw)
        names_ = names_ & IIf(Len(names_) > 0, ", ", "") & Txt(vw.Cells(r, Col(vw, "Role")).Value)
    Next r
    role = Ask("Role (" & names_ & "):")
    For r = 2 To LastRow(vw)
        If StrComp(Txt(vw.Cells(r, Col(vw, "Role")).Value), role, vbTextCompare) = 0 Then hit = r
    Next r
    If hit = 0 Then Fail "Role """ & role & """ is not on the " & SHEET_VIEWS & " sheet."
    Set keep = Dict()
    For Each h In Split(Txt(vw.Cells(hit, Col(vw, "Columns")).Value), ";")
        c = Col(ws, Trim$(h))
        keep(c) = 1
    Next h
    If keep.Count = 0 Then Fail "This role has no columns listed."
    f = Txt(vw.Cells(hit, Col(vw, "Filter Column")).Value)
    If Len(f) > 0 Then r = Col(ws, f)
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    For c = 1 To LastCol(ws)
        ws.Columns(c).Hidden = Not keep.Exists(c)
    Next c
    If Len(f) > 0 Then ws.Range("A1").Resize(LastRow(ws), LastCol(ws)).AutoFilter r, Txt(vw.Cells(hit, Col(vw, "Filter Value")).Value)
End Sub

Public Sub Show_Full_View()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Show_Full_View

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

Private Sub Run_Show_Full_View()
    With ActiveSheet
        If .FilterMode Then .ShowAllData
        .Cells.EntireColumn.Hidden = False
    End With
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Function Ask(ByVal msg As String, Optional ByVal def As String = "") As String
    ' Cancel stops the macro quietly
    Dim s As String
    s = InputBox(msg, MOD_NAME, def)
    If StrPtr(s) = 0 Then Fail ""
    Ask = Trim$(s)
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
