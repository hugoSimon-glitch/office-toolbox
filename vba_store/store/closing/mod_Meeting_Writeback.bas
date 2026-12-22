Attribute VB_Name = "mod_Meeting_Writeback"
' @Title: 缺陷會議決定寫回主表
' @Covers: n300_vba_050
' @Summary: 將會議檢視頁決定按缺陷編號更新主表，保留原來意見並加上日期。
' @Category: closing
' @App: Excel
' @Macro: Write_Back_Decisions
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Takes every line on the Meeting Decisions sheet that is not yet
' written back and updates the Defects sheet by Defect ID: owner and due
' date are replaced, and the decision is added under the existing
' Comments with the date. Old comments are always kept.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_LOG As String = "Meeting Decisions"

Private Const MOD_NAME As String = "mod_Meeting_Writeback"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Write_Back_Decisions()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Write_Back_Decisions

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

Private Sub Run_Write_Back_Decisions()
    Dim lg As Worksheet, ws As Worksheet, at_ As Object, r As Long, k As Long, id As String, n As Long, miss As Long, c As Long, s As String, cW As Long, d As String
    Set lg = Sh(SHEET_LOG)
    Set ws = Sh(SHEET_DEFECTS)
    Set at_ = Dict()
    For r = 2 To LastRow(ws)
        at_(Txt(ws.Cells(r, Col(ws, "Defect ID")).Value)) = r
    Next r
    c = AddCol(ws, "Comments")
    cW = AddCol(lg, "Written Back")
    For r = 2 To LastRow(lg)
        id = Txt(lg.Cells(r, Col(lg, "Defect ID")).Value)
        If Len(id) > 0 And Len(Txt(lg.Cells(r, cW).Value)) = 0 Then
            If Not at_.Exists(id) Then
                lg.Cells(r, cW).Value = "Defect ID not found"
                lg.Cells(r, cW).Interior.Color = 13551615
                miss = miss + 1
            Else
                k = at_(id)
                If Len(Txt(lg.Cells(r, Col(lg, "Owner")).Value)) > 0 Then ws.Cells(k, AddCol(ws, "Owner")).Value = lg.Cells(r, Col(lg, "Owner")).Value
                If IsDate(lg.Cells(r, Col(lg, "Due")).Value) Then ws.Cells(k, AddCol(ws, "Due")).Value = lg.Cells(r, Col(lg, "Due")).Value
                s = Txt(lg.Cells(r, Col(lg, "Decision")).Value)
                If Len(s) > 0 Then
                    d = Format$(Date, "yyyy-mm-dd")
                    If IsDate(lg.Cells(r, 1).Value) Then d = Format$(lg.Cells(r, 1).Value, "yyyy-mm-dd")
                    ws.Cells(k, c).Value = Txt(ws.Cells(k, c).Value) & IIf(Len(Txt(ws.Cells(k, c).Value)) > 0, vbLf, "") & "[" & d & "] Meeting: " & s
                End If
                lg.Cells(r, cW).Value = Now
                n = n + 1
            End If
        End If
    Next r
    Say n & " decision(s) written back, " & miss & " Defect ID(s) not found."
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
