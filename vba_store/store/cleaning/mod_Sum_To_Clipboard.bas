Attribute VB_Name = "mod_Sum_To_Clipboard"
' @Title: 選取範圍總和複製到剪貼簿
' @Covers: n300_vba_122
' @Summary: 將選取可見格總和、平均或數量複製成純數字，方便貼去電郵或系統。
' @Category: cleaning
' @App: Excel
' @Macro: Copy_Sum / Copy_Average / Copy_Count
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select cells and run Copy_Sum, Copy_Average or Copy_Count. Only
' visible number cells are used. The plain number (no commas) goes to
' the clipboard, ready to paste into e-mail or another system.
'==============================================================

' ---- Settings ----
Private Const DECIMALS As Long = 2

Private Const MOD_NAME As String = "mod_Sum_To_Clipboard"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Copy_Sum()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Copy_Sum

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

Private Sub Run_Copy_Sum()
    Copy_ "sum"
End Sub

Public Sub Copy_Average()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Copy_Average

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

Private Sub Run_Copy_Average()
    Copy_ "average"
End Sub

Public Sub Copy_Count()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Copy_Count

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

Private Sub Run_Copy_Count()
    Copy_ "count"
End Sub

Private Sub Copy_(ByVal what As String)
    Dim c As Range, rg As Range, t As Variant, n As Long, s As String, bad As Long, v As Double
    If TypeName(Selection) <> "Range" Then Fail "Select some cells first."
    Set rg = Intersect(Selection, ActiveSheet.UsedRange)
    If rg Is Nothing Then Fail "The selected cells are empty."
    t = CDec(0)
    For Each c In rg.Cells
        If Not c.EntireRow.Hidden And Not c.EntireColumn.Hidden Then
            If IsError(c.Value) Then
                bad = bad + 1
            ElseIf VarType(c.Value) = vbDouble Or VarType(c.Value) = vbCurrency Then
                n = n + 1
                t = t + CDec(c.Value2)
            End If
        End If
    Next c
    If n = 0 And what <> "count" Then Fail "There is no number in the visible cells."
    Select Case what
        Case "sum": v = t
        Case "average": v = t / n
        Case Else: v = n
    End Select
    v = WorksheetFunction.Round(v, DECIMALS)
    s = Trim$(Str$(v))
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    SetClip s
    Application.StatusBar = "Copied " & what & " of " & n & " cell(s): " & s
    If bad > 0 Then Say bad & " cell(s) with an Excel error were left out. Copied: " & s
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Sub SetClip(ByVal s As String)
    ' Puts plain text on the clipboard
    CreateObject("htmlfile").parentWindow.clipboardData.setData "text", s
End Sub
