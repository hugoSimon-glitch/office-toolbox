Attribute VB_Name = "mod_Paste_Keep_Zeros"
' @Title: 貼入資料保留前置零工具
' @Covers: n300_vba_025
' @Summary: 貼入帳號、部門碼同產品碼時保留文字格式，並標示已經變成科學記數法嘅值。
' @Category: cleaning
' @App: Excel
' @Macro: Paste_Keep_Zeros / Mark_Damaged_Codes
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Copy cells or text first, click the top-left target cell, then run
' Paste_Keep_Zeros: everything is pasted as text, so 00123 stays 00123
' and long numbers are not shortened. It asks before overwriting.
' Mark_Damaged_Codes marks numbers already shown like 1.23E+11 or
' longer than 15 digits (their last digits may be lost).
'==============================================================

Private Const MOD_NAME As String = "mod_Paste_Keep_Zeros"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Paste_Keep_Zeros()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Paste_Keep_Zeros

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

Private Sub Run_Paste_Keep_Zeros()
    Dim a As Variant, b As Variant, i As Long, j As Long, w_ As Long, t As String, out() As Variant, rg As Range
    t = Replace(Replace(ClipText(), vbCrLf, vbLf), vbCr, vbLf)
    If Right$(t, 1) = vbLf Then t = Left$(t, Len(t) - 1)
    If Len(t) = 0 Then Fail "There is no text on the clipboard."
    a = Split(t, vbLf)
    For i = 0 To UBound(a)
        If UBound(Split(a(i), vbTab)) > w_ Then w_ = UBound(Split(a(i), vbTab))
    Next i
    ReDim out(0 To UBound(a), 0 To w_)
    For i = 0 To UBound(a)
        b = Split(a(i), vbTab)
        For j = 0 To UBound(b)
            out(i, j) = b(j)
        Next j
    Next i
    Set rg = ActiveCell.Resize(UBound(a) + 1, w_ + 1)
    If WorksheetFunction.CountA(rg) > 0 Then
        If Not Yes(rg.Address(0, 0) & " already has data. Replace it?") Then Exit Sub
    End If
    rg.NumberFormat = "@"
    rg.Value = out
    Say UBound(a) + 1 & " row(s) pasted as text at " & rg.Address(0, 0) & "."
End Sub

Public Sub Mark_Damaged_Codes()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Mark_Damaged_Codes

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

Private Sub Run_Mark_Damaged_Codes()
    Dim c As Range, n As Long, rg As Range
    If TypeName(Selection) <> "Range" Then Fail "Select the cells to check first."
    Set rg = Intersect(Selection, ActiveSheet.UsedRange)
    If rg Is Nothing Then Fail "The selected cells are empty."
    For Each c In rg.Cells
        If VarType(c.Value) = vbDouble Then
            If InStr(c.Text, "E+") > 0 Or Abs(c.Value) >= 1E+15 Then
                c.Interior.Color = 10284031
                n = n + 1
            End If
        End If
    Next c
    Say n & " cell(s) marked amber. Take these codes from the source again and paste them as text."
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

Private Function ClipText() As String
    ' Text on the clipboard ("" when there is none)
    Dim v As Variant
    v = CreateObject("htmlfile").parentWindow.clipboardData.GetData("text")
    If Not IsNull(v) Then ClipText = CStr(v)
End Function
