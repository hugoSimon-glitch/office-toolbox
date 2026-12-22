Attribute VB_Name = "mod_Word_Fill_Next"
' @Title: Word 合約填表位置跳格助手
' @Covers: n300_vba_144
' @Summary: 逐個跳去未填方括號或內容控制項，顯示剩餘數量，避免漏填。
' @Category: export
' @App: Word
' @Macro: Next_Blank / Count_Blanks
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Jumps to the next place to fill in: text in [square brackets] or a
' content control that still shows its prompt. Give Next_Blank a
' shortcut key and press it after each answer. Count_Blanks tells how
' many are left. Text in headers and text boxes is not searched.
'==============================================================

' ---- Settings ----
Private Const MAX_BRACKET As Long = 120

Private Const MOD_NAME As String = "mod_Word_Fill_Next"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Next_Blank()
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Run_Next_Blank

CleanExit:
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

Private Sub Run_Next_Blank()
    Dim a As Collection, x As Variant, p As Long, best As Variant, i As Long, at_ As Long
    Set a = Blanks()
    If a.Count = 0 Then Fail "Nothing is left to fill in."
    p = Selection.Start
    For Each x In a
        i = i + 1
        If IsEmpty(best) And x(0) > p Then
            best = x
            at_ = i
        End If
    Next x
    If IsEmpty(best) Then
        best = a(1)
        at_ = 1
    End If
    ActiveDocument.Range(best(0), best(1)).Select
    Application.StatusBar = "Blank " & at_ & " of " & a.Count
End Sub

Public Sub Count_Blanks()
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Run_Count_Blanks

CleanExit:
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

Private Sub Run_Count_Blanks()
    Dim a As Collection, x As Variant, s As String, n As Long
    Set a = Blanks()
    For Each x In a
        n = n + 1
        If n <= 15 Then s = s & vbCrLf & "  " & Left$(ActiveDocument.Range(x(0), x(1)).Text, 60)
    Next x
    Say a.Count & " place(s) are still to be filled in." & s
End Sub

Private Function Blanks() As Collection
    ' Start and end of every blank, in document order
    Dim rg As Object, cc As Object, a As Collection, i As Long, ok As Boolean
    Set a = New Collection
    Set rg = ActiveDocument.Content
    With rg.Find
        .ClearFormatting
        .Text = "\[*\]"
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
    End With
    Do While rg.Find.Execute
        If rg.End - rg.Start <= MAX_BRACKET And InStr(rg.Text, vbCr) = 0 Then
            Put_ a, rg.Start, rg.End
        End If
        rg.Collapse wdCollapseEnd
    Loop
    For Each cc In ActiveDocument.ContentControls
        If cc.ShowingPlaceholderText Then
            ok = True
            For i = 1 To a.Count
                If a(i)(0) >= cc.Range.Start And a(i)(1) <= cc.Range.End Then ok = False
            Next i
            If ok Then Put_ a, cc.Range.Start, cc.Range.End
        End If
    Next cc
    Set Blanks = a
End Function

Private Sub Put_(ByVal a As Collection, ByVal s As Long, ByVal e As Long)
    Dim i As Long
    For i = 1 To a.Count
        If a(i)(0) > s Then
            a.Add Array(s, e), Before:=i
            Exit Sub
        End If
    Next i
    a.Add Array(s, e)
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub
