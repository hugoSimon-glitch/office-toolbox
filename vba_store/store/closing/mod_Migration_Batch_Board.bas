Attribute VB_Name = "mod_Migration_Batch_Board"
' @Title: 遷移批次簽核進度板
' @Covers: n300_vba_073
' @Summary: 按主檔、餘額同交易批次顯示載入、核對、修正同簽核階段。
' @Category: closing
' @App: Excel
' @Macro: Make_Batch_Board / Stage_Done / Undo_Stage / Board_Summary
' @Tags: UAT, 數據遷移與對數
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Keeps one row per migration batch with the stages Loaded, Reconciled,
' Corrected and Signed. Click a stage cell and run Stage_Done to stamp
' date and name. A stage cannot be done before the one to its left.
' Undo_Stage clears the last stage of the row; Board_Summary counts.
'==============================================================

' ---- Settings ----
Private Const SHEET_BOARD As String = "Batch Board"
Private Const STAGES As String = "Loaded,Reconciled,Corrected,Signed"

Private Const MOD_NAME As String = "mod_Migration_Batch_Board"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_Batch_Board()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_Batch_Board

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

Private Sub Run_Make_Batch_Board()
    Dim ws As Worksheet
    Set ws = GetSh(SHEET_BOARD, "Batch,Type," & STAGES)
    Drop ws.Range("B2:B200"), "Master,Balance,Transaction"
    ws.Range("A:B").ColumnWidth = 18
    ws.Range("C:F").ColumnWidth = 24
    Application.Goto ws.Range("A2")
End Sub

Public Sub Stage_Done()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Stage_Done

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

Private Sub Run_Stage_Done()
    Dim ws As Worksheet, c As Long
    Set ws = Sh(SHEET_BOARD)
    If Not ActiveSheet Is ws Or ActiveCell.Row < 2 Or ActiveCell.Column < 3 Or ActiveCell.Column > 6 Then Fail "Click a stage cell on the board first."
    If Len(Txt(ws.Cells(ActiveCell.Row, 1).Value)) = 0 Then Fail "This row has no batch name."
    For c = 3 To ActiveCell.Column - 1
        If Len(Txt(ws.Cells(ActiveCell.Row, c).Value)) = 0 Then Fail ws.Cells(1, c).Value & " is not done yet."
    Next c
    If Len(Txt(ActiveCell.Value)) > 0 Then Fail "This stage is already done."
    ActiveCell.Value = Format$(Now, "yyyy-mm-dd hh:nn") & "  " & Application.UserName
    ActiveCell.Interior.Color = 13561798
End Sub

Public Sub Undo_Stage()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Undo_Stage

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

Private Sub Run_Undo_Stage()
    Dim ws As Worksheet, c As Long
    Set ws = Sh(SHEET_BOARD)
    If Not ActiveSheet Is ws Or ActiveCell.Row < 2 Then Fail "Click the batch row first."
    For c = 6 To 3 Step -1
        If Len(Txt(ws.Cells(ActiveCell.Row, c).Value)) > 0 Then
            If Yes("Clear """ & ws.Cells(1, c).Value & """ of " & ws.Cells(ActiveCell.Row, 1).Value & "?") Then
                ws.Cells(ActiveCell.Row, c).ClearContents
                ws.Cells(ActiveCell.Row, c).Interior.Pattern = xlNone
            End If
            Exit Sub
        End If
    Next c
End Sub

Public Sub Board_Summary()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Board_Summary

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

Private Sub Run_Board_Summary()
    Dim ws As Worksheet, r As Long, c As Long, n As Long, s As String, d As Long
    Set ws = Sh(SHEET_BOARD)
    For r = 2 To LastRow(ws)
        If Len(Txt(ws.Cells(r, 1).Value)) > 0 Then n = n + 1
    Next r
    For c = 3 To 6
        d = WorksheetFunction.CountA(ws.Cells(2, c).Resize(500))
        s = s & vbCrLf & ws.Cells(1, c).Value & ": " & d & " / " & n
    Next c
    Say "Batches: " & n & s
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Yes(ByVal msg As String) As Boolean
    Yes = (MsgBox(msg, vbYesNo + vbQuestion, MOD_NAME) = vbYes)
End Function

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

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function

Private Sub Drop(ByVal rng As Range, ByVal list As String)
    ' Drop-down list; existing values stay
    With rng.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=list
        .IgnoreBlank = True
        .ErrorMessage = "Please choose a value from the list."
    End With
End Sub
