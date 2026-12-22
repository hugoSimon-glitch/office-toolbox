Attribute VB_Name = "mod_CF_Cleanup"
' @Title: 一鍵移除所有重複條件格式規則
' @Category: closing
' @App: Excel
' @Macro: Report_CF_Rules / Remove_Duplicate_CF / Clear_CF_ActiveSheet
' @Summary: 清理複製貼上累積嘅大量無用 Conditional Formatting。
' @Covers: vba_xl_17
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_CF_Cleanup  (covers vba_xl_17)
' Clean up conditional-formatting rules that pile up after lots of
' copy / paste.
'   Report_CF_Rules        : count rules per sheet (sheet "CF_Report")
'   Remove_Duplicate_CF    : on every worksheet, delete a rule when an
'                            earlier rule has the SAME type, operator,
'                            formulas, colours AND applies to the same
'                            range (exact duplicates only - safe).
'   Clear_CF_ActiveSheet   : remove ALL rules on the active sheet
'                            (asks first).
' Merging rules that differ only in their "Applies to" range is not done
' automatically, because relative formulas would then point to the wrong
' cells. Use Home > Conditional Formatting > Manage Rules for those.
'==============================================================

Private Const SH_OUT As String = "CF_Report"

Public Sub Report_CF_Rules()
    Dim ws As Worksheet
    Dim wsO As Worksheet
    Dim r As Long
    Dim total As Long

    On Error GoTo ErrHandler
    Set wsO = GetOrCreateSheet(ActiveWorkbook, SH_OUT)
    wsO.Cells.Clear
    wsO.Range("A1:B1").Value = Array("Sheet", "Conditional-format rules")
    wsO.Range("A1:B1").Font.Bold = True
    r = 1
    For Each ws In ActiveWorkbook.Worksheets
        If ws.Name <> SH_OUT Then
            r = r + 1
            wsO.Cells(r, 1).Value = ws.Name
            wsO.Cells(r, 2).Value = ws.Cells.FormatConditions.Count
            total = total + ws.Cells.FormatConditions.Count
        End If
    Next ws
    wsO.Cells(r + 1, 1).Value = "TOTAL"
    wsO.Cells(r + 1, 2).Value = total
    wsO.Rows(r + 1).Font.Bold = True
    wsO.Columns("A:B").AutoFit
    wsO.Activate
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_CF_Cleanup"
End Sub

Public Sub Remove_Duplicate_CF()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim ws As Worksheet
    Dim seen As Object
    Dim i As Long
    Dim fc As Object
    Dim k As String
    Dim nDel As Long
    Dim before As Long
    Dim after As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents

    On Error GoTo ErrHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For Each ws In ActiveWorkbook.Worksheets
        If Not ws.ProtectContents Then
            before = before + ws.Cells.FormatConditions.Count
            Set seen = CreateObject("Scripting.Dictionary")
            ' go forward to find the first copy, but delete from the back
            For i = 1 To ws.Cells.FormatConditions.Count
                Set fc = ws.Cells.FormatConditions(i)
                k = RuleKey(fc)
                If Len(k) > 0 Then
                    If seen.Exists(k) Then
                        seen(k) = seen(k) & "," & i
                    Else
                        seen.Add k, ""
                    End If
                End If
            Next i
            nDel = nDel + DeleteListed(ws, seen)
            after = after + ws.Cells.FormatConditions.Count
        End If
    Next ws

    MsgBox "Duplicate rules deleted: " & nDel & vbCrLf & _
           "Rules before: " & before & ", after: " & after, vbInformation, "mod_CF_Cleanup"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_CF_Cleanup"
    Resume CleanExit
End Sub

Public Sub Clear_CF_ActiveSheet()
    On Error GoTo ErrHandler
    If MsgBox("Remove ALL " & ActiveSheet.Cells.FormatConditions.Count & _
              " conditional-format rule(s) on '" & ActiveSheet.Name & "'?", vbOKCancel + vbExclamation, "mod_CF_Cleanup") = vbOK Then
        ActiveSheet.Cells.FormatConditions.Delete
    End If
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_CF_Cleanup"
End Sub

' Delete the rule numbers collected in "seen", highest index first.
Private Function DeleteListed(ByVal ws As Worksheet, ByVal seen As Object) As Long
    Dim all() As Long
    Dim n As Long
    Dim k As Variant
    Dim parts() As String
    Dim j As Long
    Dim i As Long
    Dim tmp As Long

    ReDim all(0 To 0)
    For Each k In seen.Keys
        If Len(seen(k)) > 0 Then
            parts = Split(Mid$(seen(k), 2), ",")
            For j = 0 To UBound(parts)
                ReDim Preserve all(0 To n)
                all(n) = CLng(parts(j))
                n = n + 1
            Next j
        End If
    Next k
    If n = 0 Then Exit Function

    ' sort descending
    For i = 0 To n - 2
        For j = i + 1 To n - 1
            If all(j) > all(i) Then
                tmp = all(i): all(i) = all(j): all(j) = tmp
            End If
        Next j
    Next i
    For i = 0 To n - 1
        ws.Cells.FormatConditions(all(i)).Delete
    Next i
    DeleteListed = n
End Function

' Build a text key describing the rule; "" if it cannot be read.
Private Function RuleKey(ByVal fc As Object) As String
    Dim k As String
    On Error Resume Next
    k = fc.Type & "|" & fc.AppliesTo.Address
    If Err.Number <> 0 Then Exit Function
    k = k & "|" & fc.Operator
    k = k & "|" & fc.Formula1
    k = k & "|" & fc.Formula2
    k = k & "|" & fc.Interior.Color
    k = k & "|" & fc.Font.Color
    k = k & "|" & fc.Font.Bold
    k = k & "|" & fc.NumberFormat
    k = k & "|" & fc.StopIfTrue
    If Len(k) = 0 Or InStr(k, "|") = 0 Then k = ""
    RuleKey = k
End Function

Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = sheetName
    End If
    Set GetOrCreateSheet = ws
End Function