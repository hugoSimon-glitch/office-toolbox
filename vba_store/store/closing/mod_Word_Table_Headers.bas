Attribute VB_Name = "mod_Word_Table_Headers"
' @Title: Word 表格跨頁標題列統一設定
' @Covers: n300_vba_146
' @Summary: 為長表格設定標題列重複同避免單列拆頁，完成後列出處理數量。
' @Category: closing
' @App: Word
' @Macro: Fix_Long_Tables
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' For every table with at least MIN_ROWS rows, or that runs over more
' than one page: the first row repeats on each page and rows do not
' split across pages. Tables with vertically merged cells cannot be set
' this way in Word and are reported.
'==============================================================

' ---- Settings ----
Private Const MIN_ROWS As Long = 8

Private Const MOD_NAME As String = "mod_Word_Table_Headers"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Fix_Long_Tables()
    Dim prevScreen As Boolean
    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Run_Fix_Long_Tables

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

Private Sub Run_Fix_Long_Tables()
    Dim t As Object, i As Long, n As Long, sk As Long, bad As String, p1 As Long, p2 As Long
    If ActiveDocument.Tables.Count = 0 Then Fail "There is no table in this document."
    For Each t In ActiveDocument.Tables
        i = i + 1
        p2 = t.Range.Information(wdActiveEndPageNumber)
        p1 = ActiveDocument.Range(t.Range.Start, t.Range.Start).Information(wdActiveEndPageNumber)
        If t.Rows.Count >= MIN_ROWS Or p2 > p1 Then
            On Error Resume Next
            t.Rows.AllowBreakAcrossPages = False
            t.Rows(1).HeadingFormat = True
            If Err.Number <> 0 Then
                bad = bad & " " & i
            Else
                n = n + 1
            End If
            On Error GoTo 0
        Else
            sk = sk + 1
        End If
    Next t
    Say n & " table(s) set, " & sk & " short table(s) left as they were." & IIf(Len(bad) > 0, vbCrLf & "Merged cells, please set by hand: table" & bad, "")
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub
