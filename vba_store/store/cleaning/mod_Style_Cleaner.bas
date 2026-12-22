Attribute VB_Name = "mod_Style_Cleaner"
' @Title: 儲存格樣式過多清理工具
' @Covers: n300_vba_125
' @Summary: 列出未使用自訂樣式數量，確認後喺複本清理，解決格式太多問題。
' @Category: cleaning
' @App: Excel
' @Macro: Clean_Unused_Styles
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Counts the custom cell styles that no cell uses. After you agree, a
' copy of the workbook is saved and the unused styles are removed in the
' copy only. This solves "Too many different cell formats".
' Checking a very large workbook can take a few minutes.
'==============================================================

Private Const MOD_NAME As String = "mod_Style_Cleaner"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Clean_Unused_Styles()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Clean_Unused_Styles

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

Private Sub Run_Clean_Unused_Styles()
    Dim wb As Workbook, cp As Workbook, used As Object, ws As Worksheet, c As Range, st As Object, n As Long, tot As Long, p As String, i As Long, d As Long, f As Long
    Set wb = ActiveWorkbook
    If Len(wb.Path) = 0 Then Fail "Save the workbook first."
    Set used = Dict()
    For Each ws In wb.Worksheets
        For Each c In ws.UsedRange.Cells
            used(c.Style.Name) = 1
        Next c
    Next ws
    For Each st In wb.Styles
        If Not st.BuiltIn Then
            tot = tot + 1
            If Not used.Exists(st.Name) Then n = n + 1
        End If
    Next st
    If n = 0 Then Fail "There are " & tot & " custom style(s) and all are used. Nothing to clean."
    If Not Yes(n & " of " & tot & " custom style(s) are not used. Make a cleaned copy? This workbook stays as it is.") Then Exit Sub
    p = FreePath(OutFolder() & Left$(wb.Name, InStrRev(wb.Name, ".") - 1) & " cleaned" & Mid$(wb.Name, InStrRev(wb.Name, ".")))
    wb.SaveCopyAs p
    Set cp = Workbooks.Open(p, 0)
    For i = cp.Styles.Count To 1 Step -1
        If Not cp.Styles(i).BuiltIn Then
            If Not used.Exists(cp.Styles(i).Name) Then
                On Error Resume Next
                cp.Styles(i).Delete
                If Err.Number = 0 Then d = d + 1 Else f = f + 1
                On Error GoTo 0
            End If
        End If
    Next i
    cp.Save
    cp.Close False
    Say d & " style(s) removed in the copy" & IIf(f > 0, ", " & f & " could not be removed", "") & ":" & vbCrLf & p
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

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
End Function

Private Function PickFolder(ByVal title As String) As String
    With Application.FileDialog(4)
        .title = title
        If .Show <> -1 Then Fail ""
        PickFolder = .SelectedItems(1)
    End With
    If Right$(PickFolder, 1) <> "\" Then PickFolder = PickFolder & "\"
End Function

Private Function OutFolder() As String
    ' Folder of this workbook; asks when it is unsaved or online
    OutFolder = ActiveWorkbook.Path
    If Len(OutFolder) = 0 Or LCase$(Left$(OutFolder, 4)) = "http" Then
        OutFolder = PickFolder("Choose the output folder")
    Else
        OutFolder = OutFolder & "\"
    End If
End Function

Private Function FreePath(ByVal p As String) As String
    ' Adds (2), (3)... so an existing file is never overwritten
    Dim k As Long, dot As Long, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    FreePath = p
    dot = InStrRev(p, ".")
    If dot <= InStrRev(p, "\") Then dot = Len(p) + 1
    k = 1
    Do While fso.FileExists(FreePath) Or fso.FolderExists(FreePath)
        k = k + 1
        FreePath = Left$(p, dot - 1) & " (" & k & ")" & Mid$(p, dot)
    Loop
End Function
