Attribute VB_Name = "mod_Step_Renumber"
' @Title: 測試步驟自動重新編號
' @Covers: n300_vba_003
' @Summary: 插入或刪除步驟後，按個案重新排步驟號，唔改動已填執行結果。
' @Category: cleaning
' @App: Excel
' @Macro: Renumber_Steps
' @Tags: UAT, 計劃與個案
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Renumbers the Step column 1, 2, 3... inside each Case ID, in the
' order the rows appear. Only the Step column changes, so results
' stay on their own row. A blank Case ID below a case is treated as
' part of that case.
'==============================================================

' ---- Settings ----
Private Const SHEET_STEPS As String = "Steps"

Private Const MOD_NAME As String = "mod_Step_Renumber"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Renumber_Steps()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Renumber_Steps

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

Private Sub Run_Renumber_Steps()
    Dim ws As Worksheet, r As Long, cId As Long, cStep As Long, cAct As Long, id As String, k As Object, n As Long
    Set ws = Sh(SHEET_STEPS)
    cId = Col(ws, "Case ID")
    cStep = Col(ws, "Step")
    cAct = Col(ws, "Action")
    Set k = Dict()
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, cId).Value)) > 0 Then id = Txt(ws.Cells(r, cId).Value)
        If Len(id) > 0 And Len(Txt(ws.Cells(r, cAct).Value)) > 0 Then
            k(id) = k(id) + 1
            If Num(ws.Cells(r, cStep).Value) <> k(id) Then
                ws.Cells(r, cStep).Value = k(id)
                n = n + 1
            End If
        End If
    Next r
    Say k.Count & " case(s) checked, " & n & " step number(s) changed."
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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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
