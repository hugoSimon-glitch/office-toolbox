Attribute VB_Name = "mod_Button_List"
' @Title: 活頁簿巨集與按鈕清單
' @Covers: n300_vba_130
' @Summary: 列出所有圖形按鈕、指向巨集同失效連結，方便整理舊巨集檔。
' @Category: files
' @App: Excel
' @Macro: List_Macro_Buttons
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Lists every button, shape or picture that runs a macro, with the macro
' it calls and whether that macro still exists. Checking existence needs
' "Trust access to the VBA project object model"; without it the list is
' still made and marked as not checked. Nothing is changed.
'==============================================================

Private Const MOD_NAME As String = "mod_Button_List"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub List_Macro_Buttons()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_List_Macro_Buttons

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

Private Sub Run_List_Macro_Buttons()
    Dim ws As Worksheet, o As Worksheet, s As Shape, k As Long, mac As String, code As String, st As String, bad As Long, cp As Object, wb As Workbook, f As String
    Set wb = ActiveWorkbook
    On Error Resume Next ' needs trusted access; otherwise code stays empty
    For Each cp In wb.VBProject.VBComponents
        If cp.CodeModule.CountOfLines > 0 Then code = code & vbLf & cp.CodeModule.Lines(1, cp.CodeModule.CountOfLines)
    Next cp
    On Error GoTo 0
    code = LCase$(Replace(code, vbCr, ""))
    Set o = NewSh("Button List")
    Head o, "Sheet,Shape,Text,Cell,Macro,Result"
    k = 1
    For Each ws In wb.Worksheets
        If Not ws Is o Then
            For Each s In ws.Shapes
                mac = ""
                st = ""
                If s.Type = msoOLEControlObject Then
                    mac = "(ActiveX control, code is in the sheet)"
                    st = "Not checked"
                Else
                    On Error Resume Next
                    mac = s.OnAction
                    On Error GoTo 0
                End If
                If Len(mac) > 0 Then
                    If Len(st) = 0 Then
                        f = ""
                        If InStr(mac, "!") > 0 Then f = Replace(Left$(mac, InStrRev(mac, "!") - 1), "'", "")
                        If Len(f) > 0 And StrComp(Mid$(f, InStrRev(f, "\") + 1), wb.Name, vbTextCompare) <> 0 Then
                            st = "Runs a macro in another file"
                        ElseIf Len(code) = 0 Then
                            st = "Not checked (no access to the code)"
                        ElseIf code Like "*sub " & LCase$(Last_(mac)) & "[( " & vbLf & "]*" Then
                            st = "OK"
                        Else
                            st = "MACRO NOT FOUND"
                        End If
                    End If
                    k = k + 1
                    PutRow o, k, ws.Name, s.Name, Caption(s), s.TopLeftCell.Address(0, 0), mac, st
                    If st <> "OK" And Left$(st, 11) <> "Not checked" Then
                        o.Cells(k, 6).Interior.Color = IIf(st = "MACRO NOT FOUND", 13551615, 10284031)
                        bad = bad + 1
                    End If
                End If
            Next s
        End If
    Next ws
    Look o
    Say k - 1 & " button(s), " & bad & " to check."
End Sub

Private Function Last_(ByVal s As String) As String
    ' Macro name without file and module
    s = Mid$(s, InStrRev(s, "!") + 1)
    Last_ = Replace(Mid$(s, InStrRev(s, ".") + 1), "'", "")
End Function

Private Function Caption(ByVal s As Shape) As String
    On Error Resume Next
    Caption = s.TextFrame.Characters.Text
End Function

' ---- Shared helpers ----

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function HasSh(ByVal shName As String) As Boolean
    Dim w As Worksheet
    For Each w In ActiveWorkbook.Worksheets
        If StrComp(w.Name, shName, vbTextCompare) = 0 Then HasSh = True
    Next w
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

Private Sub PutRow(ByVal ws As Worksheet, ByVal r As Long, ParamArray v() As Variant)
    ' Text that looks like a number, date or formula stays text
    Dim i As Long, x As Variant
    For i = 0 To UBound(v)
        x = v(i)
        If VarType(x) = vbString Then
            If Len(x) > 0 Then
                If IsNumeric(x) Or IsDate(x) Or InStr("=+-@'", Left$(x, 1)) > 0 Then x = "'" & x
            End If
        End If
        If Not IsEmpty(x) And Not IsNull(x) Then ws.Cells(r, i + 1).Value = x
    Next i
End Sub

Private Sub Look(ByVal ws As Worksheet)
    ' Column widths, wrapping and a filter on row 1
    Dim c As Long, n As Long
    n = LastCol(ws)
    ws.Range(ws.Columns(1), ws.Columns(n)).AutoFit
    For c = 1 To n
        If ws.Columns(c).ColumnWidth > 50 Then
            ws.Columns(c).ColumnWidth = 50
            ws.Columns(c).WrapText = True
        End If
    Next c
    If Not ws.AutoFilterMode And LastRow(ws) > 1 Then ws.Cells(1, 1).Resize(LastRow(ws), n).AutoFilter
End Sub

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
