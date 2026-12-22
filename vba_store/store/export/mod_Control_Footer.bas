Attribute VB_Name = "mod_Control_Footer"
' @Title: 匯入檔控制總數頁尾產生器
' @Covers: n300_vba_030
' @Summary: 計算匯入表列數、總金額同檢查日期，按設定格式加控制頁尾再另存文字檔。
' @Category: export
' @App: Excel
' @Macro: Export_With_Footer
' @Tags: UAT, 測試資料
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Saves the active sheet as a delimited text file with a control line at
' the end: row count, total amount and today's date.
' Change FOOTER to match your interface. {ROWS}, {TOTAL}, {DATE} and
' {TIME} are replaced. The sheet itself is not changed.
'==============================================================

' ---- Settings ----
Private Const AMOUNT_COL As String = "Amount"
Private Const SEP As String = "|"
Private Const FOOTER As String = "TRL|{ROWS}|{TOTAL}|{DATE}"
Private Const DATE_FORMAT As String = "yyyymmdd"
Private Const WITH_HEADER As Long = 1
Private Const WITH_BOM As Long = 0 ' 1 only when the system asks for UTF-8 with BOM

Private Const MOD_NAME As String = "mod_Control_Footer"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Export_With_Footer()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Export_With_Footer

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

Private Sub Run_Export_With_Footer()
    Dim ws As Worksheet, r As Long, c As Long, n As Long, w_ As Long, cA As Long, tot As Variant, s As String, v As Variant, p As String, line_ As String, t As String
    Set ws = ActiveSheet
    cA = Col(ws, AMOUNT_COL)
    w_ = LastCol(ws)
    tot = CDec(0)
    For r = IIf(WITH_HEADER = 1, 1, 2) To LastRow(ws)
        If WorksheetFunction.CountA(ws.Cells(r, 1).Resize(1, w_)) > 0 Then
            line_ = ""
            For c = 1 To w_
                v = ws.Cells(r, c).Value
                If IsError(v) Then Fail "Cell " & ws.Cells(r, c).Address(0, 0) & " has an Excel error. No file was made."
                If VarType(v) = vbDate Then t = Format$(v, DATE_FORMAT) Else t = Replace(Replace(CStr(v), vbCr, " "), vbLf, " ")
                If InStr(t, SEP) > 0 Then Fail "Cell " & ws.Cells(r, c).Address(0, 0) & " contains the separator " & SEP & ". No file was made."
                If c = cA And r > 1 Then
                    If Not IsNumeric(v) Or VarType(v) = vbString Then Fail "Cell " & ws.Cells(r, c).Address(0, 0) & " is not a number. No file was made."
                    tot = tot + CDec(v)
                    t = Format$(v, "0.00")
                End If
                line_ = line_ & IIf(c > 1, SEP, "") & t
            Next c
            s = s & line_ & vbCrLf
            If r > 1 Then n = n + 1
        End If
    Next r
    If n = 0 Then Fail "There are no data rows."
    t = Replace(Replace(FOOTER, "{ROWS}", n), "{TOTAL}", Format$(tot, "0.00"))
    t = Replace(Replace(t, "{DATE}", Format$(Date, DATE_FORMAT)), "{TIME}", Format$(Now, "hhnnss"))
    p = FreePath(OutFolder() & SafeName(ws.Name) & "_" & Format$(Date, "yyyymmdd") & ".txt")
    WriteText p, s & t & vbCrLf, WITH_BOM = 1
    Say n & " row(s), total " & Format$(tot, "#,##0.00") & vbCrLf & p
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

Private Function SafeName(ByVal s As String) As String
    Dim c As Variant
    For Each c In Array("\", "/", ":", "*", "?", """", "<", ">", "|", "[", "]", vbCr, vbLf, vbTab)
        s = Replace(s, c, "_")
    Next c
    SafeName = Trim$(Left$(s, 100))
    If Len(SafeName) = 0 Then SafeName = "Untitled"
End Function

Private Sub WriteText(ByVal p As String, ByVal s As String, Optional ByVal bom As Boolean = True)
    ' UTF-8. With BOM Excel shows Chinese correctly; interface files usually want none
    Dim st As Object, o As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText s
    If bom Then
        st.SaveToFile p, 2
    Else
        st.Position = 3
        Set o = CreateObject("ADODB.Stream")
        o.Type = 1
        o.Open
        st.CopyTo o
        o.SaveToFile p, 2
        o.Close
    End If
    st.Close
End Sub
