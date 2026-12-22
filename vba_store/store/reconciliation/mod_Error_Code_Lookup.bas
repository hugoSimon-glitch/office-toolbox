Attribute VB_Name = "mod_Error_Code_Lookup"
' @Title: 介面錯誤碼中文解釋查詢
' @Covers: n300_vba_087
' @Summary: 由錯誤碼表填入中文意思、負責隊伍同建議處理方法，未知代碼另列。
' @Category: reconciliation
' @App: Excel
' @Macro: Explain_Error_Codes
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs an Error Codes sheet: Code, Meaning, Team, Action. Go to the
' sheet with the interface errors (column Error Code) and run: meaning,
' team and action are filled in. Unknown codes are added once at the
' bottom of Error Codes in amber, ready for you to describe.
'==============================================================

' ---- Settings ----
Private Const SHEET_CODES As String = "Error Codes"
Private Const COL_ERR As String = "Error Code"

Private Const MOD_NAME As String = "mod_Error_Code_Lookup"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Explain_Error_Codes()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Explain_Error_Codes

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

Private Sub Run_Explain_Error_Codes()
    Dim ws As Worksheet, ec As Worksheet, m As Object, r As Long, i As Long, k As String, c As Long, n As Long, u As Long, h As Variant, nw As Object
    Set ws = ActiveSheet
    Set ec = Sh(SHEET_CODES)
    If ws Is ec Then Fail "Go to the sheet with the interface errors first."
    Set m = Dict()
    Set nw = Dict()
    For r = 2 To LastRow(ec)
        k = Txt(ec.Cells(r, Col(ec, "Code")).Value)
        If Len(k) > 0 Then m(k) = r
    Next r
    c = Col(ws, COL_ERR)
    For r = 2 To LastRow(ws)
        k = Txt(ws.Cells(r, c).Value)
        If Len(k) > 0 Then
            If Not m.Exists(k) Then
                i = LastRow(ec) + 1
                ec.Cells(i, Col(ec, "Code")).NumberFormat = "@"
                ec.Cells(i, Col(ec, "Code")).Value = k
                ec.Cells(i, Col(ec, "Code")).Interior.Color = 10284031
                m(k) = i
                nw(k) = 1
            End If
            For Each h In Array("Meaning", "Team", "Action")
                ws.Cells(r, AddCol(ws, h)).Value = Txt(ec.Cells(m(k), Col(ec, h)).Value)
            Next h
            If Len(Txt(ec.Cells(m(k), Col(ec, "Meaning")).Value)) = 0 Then
                ws.Cells(r, AddCol(ws, "Meaning")).Value = "(unknown code)"
                ws.Cells(r, c).Interior.Color = 10284031
                u = u + 1
            Else
                n = n + 1
            End If
        End If
    Next r
    Say n & " line(s) explained, " & u & " with an unknown code (" & nw.Count & " new code(s) added to " & SHEET_CODES & ")."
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

Private Function AddCol(ByVal ws As Worksheet, ByVal head As String) As Long
    ' Like Col, but adds the header at the right when it is missing
    AddCol = Col(ws, head, False)
    If AddCol = 0 Then
        AddCol = LastCol(ws)
        If Len(Txt(ws.Cells(1, AddCol).Value)) > 0 Then AddCol = AddCol + 1
        ws.Cells(1, AddCol).Value = head
        ws.Cells(1, AddCol).Font.Bold = True
    End If
End Function
