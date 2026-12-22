Attribute VB_Name = "mod_Defect_Required_Check"
' @Title: 缺陷清單欄位完整提示
' @Covers: n300_vba_058
' @Summary: 儲存前檢查標題、步驟、環境、嚴重程度同證據，跳到第一個漏填格。
' @Category: cleaning
' @App: Excel
' @Macro: Check_Defect_Fields
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Checks every open defect for a title, steps, environment, severity and
' evidence, colours the empty cells red and jumps to the first one.
' To check on every save, open ThisWorkbook in the VBA editor and paste:
'   Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
'       Check_Defect_Fields
'   End Sub
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const MUST_HAVE As String = "Title,Steps,Environment,Severity,Evidence"

Private Const MOD_NAME As String = "mod_Defect_Required_Check"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Check_Defect_Fields()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Check_Defect_Fields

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

Private Sub Run_Check_Defect_Fields()
    Dim ws As Worksheet, r As Long, h As Variant, c As Long, n As Long, d As Long, bad As Boolean, first As Range
    Set ws = Sh(SHEET_DEFECTS)
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, Col(ws, "Defect ID")).Value)) > 0 And Not IsClosed(ws.Cells(r, Col(ws, "Status")).Value) Then
            bad = False
            For Each h In Split(MUST_HAVE, ",")
                c = Col(ws, h)
                If Len(Txt(ws.Cells(r, c).Value)) = 0 Then
                    ws.Cells(r, c).Interior.Color = 13551615
                    If first Is Nothing Then Set first = ws.Cells(r, c)
                    n = n + 1
                    bad = True
                ElseIf ws.Cells(r, c).Interior.Color = 13551615 Then
                    ws.Cells(r, c).Interior.Pattern = xlNone
                End If
            Next h
            If bad Then d = d + 1
        End If
    Next r
    If n > 0 Then
        Application.Goto first
        Say n & " required cell(s) are empty in " & d & " defect(s). The first one is selected."
    Else
        Application.StatusBar = "All open defects are complete."
    End If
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

Private Function IsClosed(ByVal v As Variant) As Boolean
    Select Case LCase$(Txt(v))
        Case "closed", "done", "completed", "complete", "resolved", "cancelled", "canceled", "rejected", ChrW(&H5DF2) & ChrW(&H95DC) & ChrW(&H9589), ChrW(&H95DC) & ChrW(&H9589), ChrW(&H5B8C) & ChrW(&H6210)
            IsClosed = True
    End Select
End Function
