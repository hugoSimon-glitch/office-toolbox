Attribute VB_Name = "mod_Note_Links"
' @Title: 月結附註編號與報表交叉連結
' @Covers: n300_vba_143
' @Summary: 為財務報表附註建立雙向超連結，檢查缺少、重複同斷號附註。
' @Category: closing
' @App: Excel
' @Macro: Link_Notes
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Statements have a Note column with note numbers; the Notes sheet has a
' Note column with each note's number at its heading. Link_Notes makes
' links both ways and reports missing, repeated and skipped numbers.
' A cell like 3, 5 is linked to the first number.
'==============================================================

' ---- Settings ----
Private Const SHEETS_FS As String = "Balance Sheet,Income Statement"
Private Const SHEET_NOTES As String = "Notes"

Private Const MOD_NAME As String = "mod_Note_Links"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Link_Notes()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Link_Notes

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

Private Sub Run_Link_Notes()
    Dim nt As Worksheet, fs As Worksheet, h As Variant, r As Long, c As Long, cN As Long, at_ As Object, ref As Object, s As String, x As Variant, k As Long, w_ As String, n As Long, mx As Long, i As Long, cB As Long, p As Variant, first As Boolean
    Set nt = Sh(SHEET_NOTES)
    cN = Col(nt, "Note")
    Set at_ = Dict()
    Set ref = Dict()
    For r = 2 To LastRow(nt)
        s = Txt(nt.Cells(r, cN).Value)
        If Len(s) > 0 Then
            If at_.Exists(s) Then
                w_ = w_ & vbCrLf & "  Note " & s & " appears twice (rows " & at_(s) & " and " & r & ")"
            Else
                at_(s) = r
            End If
            If IsNumeric(s) Then mx = WorksheetFunction.Max(mx, CLng(Val(s)))
        End If
    Next r
    For i = 1 To mx
        If Not at_.Exists(CStr(i)) Then w_ = w_ & vbCrLf & "  Note number " & i & " is skipped"
    Next i
    cB = AddCol(nt, "Back To")
    For Each h In Split(SHEETS_FS, ",")
        If Not HasSh(Trim$(h)) Then
            w_ = w_ & vbCrLf & "  There is no sheet " & Trim$(h)
        Else
            Set fs = Sh(Trim$(h))
            c = Col(fs, "Note")
            For r = 2 To LastRow(fs)
                s = Replace(Replace(Txt(fs.Cells(r, c).Value), "&", ","), "/", ",")
                first = True
                For Each p In Split(s, ",")
                    x = Trim$(p)
                    If Len(x) > 0 Then
                        If Not at_.Exists(x) Then
                            w_ = w_ & vbCrLf & "  " & fs.Name & " row " & r & ": note " & x & " does not exist"
                            fs.Cells(r, c).Interior.Color = 13551615
                        Else
                            If first Then
                                fs.Hyperlinks.Add fs.Cells(r, c), "", "'" & nt.Name & "'!" & nt.Cells(at_(x), cN).Address(0, 0), "Go to note " & x
                                first = False
                                n = n + 1
                            End If
                            If Not ref.Exists(x) Then
                                nt.Hyperlinks.Add nt.Cells(at_(x), cB), "", "'" & Replace(fs.Name, "'", "''") & "'!" & fs.Cells(r, c).Address(0, 0), , fs.Name & " " & fs.Cells(r, c).Address(0, 0)
                                ref(x) = 1
                            End If
                        End If
                    End If
                Next p
            Next r
        End If
    Next h
    For Each x In at_.Keys
        If Not ref.Exists(x) Then w_ = w_ & vbCrLf & "  Note " & x & " is not used in any statement"
    Next x
    Say n & " link(s) made." & IIf(Len(w_) > 0, vbCrLf & "Please check:" & w_, " Every note is in order.")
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

Private Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
    Dict.CompareMode = vbTextCompare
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

Private Function AddCol(ByVal ws As Worksheet, ByVal head As String) As Long
    ' Like Col, but adds the header at the right when it is missing
    AddCol = Col(ws, head, False)
    If AddCol = 0 Then
        AddCol = LastCol(ws)
        If Len(Txt(ws.Cells(1, AddCol).Value)) > 0 Then AddCol = AddCol + 1
        ws.Cells(1, AddCol).Value = head
        ws.Cells(1, AddCol).Font.Bold = True
    End If
End Function
