Attribute VB_Name = "mod_Role_Matrix"
' @Title: 角色權限交叉矩陣產生器
' @Covers: n300_vba_091
' @Summary: 將角色權限長清單轉為矩陣，用符號顯示可睇、可改、可批同可刪。
' @Category: closing
' @App: Excel
' @Macro: Make_Role_Matrix
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Turns the long list on Role Permissions (Role, Function, Permission)
' into a matrix: roles across, functions down, with letters
' V view, E edit, A approve, D delete, X anything else.
' A function that no role can use, or only one role, is easy to see.
'==============================================================

' ---- Settings ----
Private Const SHEET_PERM As String = "Role Permissions"

Private Const MOD_NAME As String = "mod_Role_Matrix"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Role_Matrix()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Role_Matrix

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

Private Sub Run_Make_Role_Matrix()
    Dim ws As Worksheet, o As Worksheet, ro As Object, fu As Object, r As Long, a As String, b As String, p As String, k As Long, c As Long, s As String
    Set ws = Sh(SHEET_PERM)
    Set ro = Dict()
    Set fu = Dict()
    Set o = NewSh("Role Matrix")
    o.Cells(1, 1).Value = "Function"
    For r = 2 To LastRow(ws)
        a = Txt(ws.Cells(r, Col(ws, "Role")).Value)
        b = Txt(ws.Cells(r, Col(ws, "Function")).Value)
        If Len(a) > 0 And Len(b) > 0 Then
            If Not ro.Exists(a) Then
                ro(a) = ro.Count + 2
                o.Cells(1, ro(a)).Value = a
            End If
            If Not fu.Exists(b) Then
                fu(b) = fu.Count + 2
                PutRow o, fu(b), b
            End If
            Select Case LCase$(Left$(Txt(ws.Cells(r, Col(ws, "Permission")).Value), 3))
                Case "vie", "rea", "dis": p = "V"
                Case "edi", "cre", "cha", "wri", "ent": p = "E"
                Case "app", "aut", "rel": p = "A"
                Case "del", "rem": p = "D"
                Case Else: p = "X"
            End Select
            s = Txt(o.Cells(fu(b), ro(a)).Value)
            If InStr(s, p) = 0 Then o.Cells(fu(b), ro(a)).Value = s & p
        End If
    Next r
    If ro.Count = 0 Then Fail "The permission list is empty."
    For k = 2 To fu.Count + 1
        For c = 2 To ro.Count + 1
            s = Txt(o.Cells(k, c).Value)
            If InStr(s, "A") > 0 And InStr(s, "E") > 0 Then
                o.Cells(k, c).Interior.Color = 13551615
            ElseIf InStr(s, "A") > 0 Then
                o.Cells(k, c).Interior.Color = 13561798
            ElseIf Len(s) > 0 Then
                o.Cells(k, c).Interior.Color = 16247773
            End If
        Next c
    Next k
    With o.Range("A1").Resize(fu.Count + 1, ro.Count + 1)
        .Borders.Color = 12566463
        .Rows(1).Font.Bold = True
        .Offset(0, 1).Resize(, ro.Count).HorizontalAlignment = xlCenter
    End With
    o.Cells(fu.Count + 3, 1).Value = "V view, E edit, A approve, D delete, X other. Red = can both edit and approve."
    o.Range("A1").Resize(1, ro.Count + 1).EntireColumn.ColumnWidth = 16
    o.Columns(1).ColumnWidth = 34
    Freeze o, 1, 1
    Say ro.Count & " role(s) and " & fu.Count & " function(s)."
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

Private Sub Freeze(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long)
    ' Freezes the top rows / left columns; ignored when the window cannot do it
    If Not ActiveSheet Is ws Then Exit Sub
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitRow = r
    ActiveWindow.SplitColumn = c
    ActiveWindow.FreezePanes = True
End Sub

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
