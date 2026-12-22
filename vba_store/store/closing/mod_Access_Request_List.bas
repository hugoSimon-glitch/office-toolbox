Attribute VB_Name = "mod_Access_Request_List"
' @Title: 權限申請表轉帳戶設定清單
' @Covers: n300_vba_097
' @Summary: 由多份權限申請列整成管理員用嘅新增、修改同移除清單，並標示未批核申請。
' @Category: closing
' @App: Excel
' @Macro: Make_Admin_List
' @Tags: UAT, 權限與控制
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Turns Access Requests (Request No, User, Role, Action, Approved By)
' into a to-do list for the administrator, sorted into Add, Change and
' Remove. Requests without an approver are put in a separate section and
' must not be set up yet. Repeated requests are pointed out.
'==============================================================

' ---- Settings ----
Private Const SHEET_REQ As String = "Access Requests"

Private Const MOD_NAME As String = "mod_Access_Request_List"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Admin_List()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Admin_List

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

Private Sub Run_Make_Admin_List()
    Dim ws As Worksheet, o As Worksheet, r As Long, k As Long, g_ As Variant, a As String, s As String, seen As Object, key As String, un As Long, n As Long, dup As String
    Set ws = Sh(SHEET_REQ)
    Set o = NewSh("Admin List")
    Head o, "Section,Request No,User,Role,Action,Approved By,Note,Done By,Done On"
    k = 1
    Set seen = Dict()
    For Each g_ In Array("Add", "Change", "Remove", "Unknown action", "NOT APPROVED")
        For r = 2 To LastRow(ws)
            If Len(Txt(ws.Cells(r, Col(ws, "User")).Value)) > 0 Then
                a = LCase$(Left$(Txt(ws.Cells(r, Col(ws, "Action")).Value), 3))
                If Len(Txt(ws.Cells(r, Col(ws, "Approved By")).Value)) = 0 Then
                    s = "NOT APPROVED"
                ElseIf a = "add" Or a = "new" Or a = "cre" Then
                    s = "Add"
                ElseIf a = "cha" Or a = "mod" Or a = "upd" Then
                    s = "Change"
                ElseIf a = "rem" Or a = "del" Or a = "dis" Then
                    s = "Remove"
                Else
                    s = "Unknown action"
                End If
                If s = g_ Then
                    dup = ""
                    key = Txt(ws.Cells(r, Col(ws, "User")).Value) & "|" & Txt(ws.Cells(r, Col(ws, "Role")).Value)
                    If seen.Exists(key) Then dup = "Same user and role as request " & seen(key)
                    seen(key) = Txt(ws.Cells(r, Col(ws, "Request No")).Value)
                    If StrComp(Txt(ws.Cells(r, Col(ws, "User")).Value), Txt(ws.Cells(r, Col(ws, "Approved By")).Value), vbTextCompare) = 0 Then dup = dup & IIf(Len(dup) > 0, "; ", "") & "User approved own request"
                    k = k + 1
                    PutRow o, k, g_, ws.Cells(r, Col(ws, "Request No")).Value, ws.Cells(r, Col(ws, "User")).Value, ws.Cells(r, Col(ws, "Role")).Value, ws.Cells(r, Col(ws, "Action")).Value, ws.Cells(r, Col(ws, "Approved By")).Value, dup
                    If g_ = "NOT APPROVED" Then
                        o.Cells(k, 1).Resize(1, 9).Interior.Color = 13551615
                        un = un + 1
                    Else
                        n = n + 1
                    End If
                    If Len(dup) > 0 Then o.Cells(k, 7).Interior.Color = 10284031
                End If
            End If
        Next r
    Next g_
    Look o
    Say n & " request(s) ready for the administrator, " & un & " not approved yet."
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

Private Sub Look(ByVal ws As Worksheet)
    ' Column widths, wrapping and a filter on row 1
    Dim c As Long, n As Long
    n = LastCol(ws)
    ws.Range(ws.Columns(1), ws.Columns(n)).AutoFit
    For c = 1 To n
        If ws.Columns(c).ColumnWidth > 50 Then
            ws.Columns(c).ColumnWidth = 50
            ws.Columns(c).WrapText = True
        End If
    Next c
    If Not ws.AutoFilterMode And LastRow(ws) > 1 Then ws.Cells(1, 1).Resize(LastRow(ws), n).AutoFilter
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
