Attribute VB_Name = "mod_Vendor_Reply_Compare"
' @Title: 供應商回覆逐欄差異匯入
' @Covers: n300_vba_052
' @Summary: 比較供應商回覆同主表，將改動欄位標色，確認後先更新。
' @Category: reconciliation
' @App: Excel
' @Macro: Compare_Vendor_Reply / Apply_Vendor_Changes
' @Tags: UAT, 缺陷 Defect
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Choose the file a vendor sent back. It is compared with the Defects
' sheet by Defect ID, column by column, and every difference is listed
' on Vendor Changes. Clear the Apply box for changes you refuse, then
' run Apply_Vendor_Changes. Nothing changes before that.
'==============================================================

' ---- Settings ----
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SKIP_COLS As String = "Case ID,Vendor,Reopen Count"
Private Const REPLY_COL As String = "Vendor Reply"

Private Const MOD_NAME As String = "mod_Vendor_Reply_Compare"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Compare_Vendor_Reply()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Compare_Vendor_Reply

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

Private Sub Run_Compare_Vendor_Reply()
    Dim ws As Worksheet, wb As Workbook, vw As Worksheet, o As Worksheet, at_ As Object, r As Long, c As Long, k As Long, id As String, h As String, a As String, b As String, p As String, nw As Long, me_ As Workbook, j As Long
    p = PickFile("Choose the vendor's reply", "*.xlsx;*.xls;*.xlsm;*.csv")
    Set me_ = ActiveWorkbook
    Set ws = Sh(SHEET_DEFECTS)
    Set at_ = Dict()
    For r = 2 To LastRow(ws)
        at_(Txt(ws.Cells(r, Col(ws, "Defect ID")).Value)) = r
    Next r
    Set o = NewSh("Vendor Changes")
    Head o, "Defect ID,Column,Ours,Vendor,Apply"
    k = 1
    Set wb = Workbooks.Open(p, 0, True)
    Set vw = wb.Worksheets(1)
    If Col(vw, "Defect ID", False) = 0 Then
        wb.Close False
        Fail "The vendor file has no Defect ID column in row 1."
    End If
    For r = 2 To LastRow(vw)
        id = Txt(vw.Cells(r, Col(vw, "Defect ID")).Value)
        If Len(id) > 0 Then
            If Not at_.Exists(id) Then
                k = k + 1
                PutRow o, k, id, "(not on our sheet)"
                nw = nw + 1
            Else
                For c = 1 To LastCol(vw)
                    h = Txt(vw.Cells(1, c).Value)
                    j = Col(ws, h, False)
                    If Len(h) > 0 And StrComp(h, "Defect ID", vbTextCompare) <> 0 And InStr(1, "," & SKIP_COLS & ",", "," & h & ",", vbTextCompare) = 0 And (j > 0 Or h = REPLY_COL) Then
                        a = Norm(Cel(ws, at_(id), j))
                        b = Norm(vw.Cells(r, c).Value)
                        If a <> b And Not (h = REPLY_COL And Len(b) = 0) Then
                            k = k + 1
                            PutRow o, k, id, h, a, b, "Y"
                            If Len(b) = 0 Then
                                o.Cells(k, 5).Value = ""
                                o.Cells(k, 4).Value = "(blank)"
                            End If
                            o.Cells(k, 4).Interior.Color = 10284031
                        End If
                    End If
                Next c
            End If
        End If
    Next r
    wb.Close False
    Look o
    Application.Goto o.Range("A1")
    Say k - 1 - nw & " difference(s), " & nw & " unknown Defect ID(s). Check the Apply column, then run Apply_Vendor_Changes." & vbCrLf & "Blank vendor values are not applied unless you type Y."
End Sub

Public Sub Apply_Vendor_Changes()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Apply_Vendor_Changes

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

Private Sub Run_Apply_Vendor_Changes()
    Dim o As Worksheet, ws As Worksheet, r As Long, i As Long, n As Long, h As String, v As String, c As Long
    Set o = ActiveSheet
    If Col(o, "Apply", False) = 0 Then Fail "Go to the Vendor Changes sheet first."
    Set ws = Sh(SHEET_DEFECTS)
    For r = 2 To LastRow(o)
        If UCase$(Txt(o.Cells(r, 5).Value)) = "Y" Then
            h = Txt(o.Cells(r, 2).Value)
            v = Txt(o.Cells(r, 4).Value)
            If v = "(blank)" Then v = ""
            For i = 2 To LastRow(ws)
                If StrComp(Txt(ws.Cells(i, Col(ws, "Defect ID")).Value), Txt(o.Cells(r, 1).Value), vbTextCompare) = 0 Then
                    c = AddCol(ws, h)
                    If v Like "####-##-##" Then
                        ws.Cells(i, c).Value = DateSerial(Left$(v, 4), Mid$(v, 6, 2), Right$(v, 2))
                    Else
                        If Len(v) > 0 And InStr("=+-@", Left$(v & " ", 1)) > 0 Then v = "'" & v
                        ws.Cells(i, c).Value = v
                    End If
                    ws.Cells(i, c).Interior.Color = 10284031
                    o.Cells(r, 5).Value = "done"
                    n = n + 1
                End If
            Next i
        End If
    Next r
    Say n & " change(s) applied and marked amber on " & SHEET_DEFECTS & "."
End Sub

Private Function Norm(ByVal v As Variant) As String
    If VarType(v) = vbDate Then Norm = Format$(v, "yyyy-mm-dd") Else Norm = Replace(Txt(v), vbCrLf, vbLf)
End Function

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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
End Function

Private Function PickFile(ByVal title As String, ByVal exts As String) As String
    ' exts like "*.xlsx;*.csv"
    With Application.FileDialog(3)
        .title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Files", exts
        If .Show <> -1 Then Fail ""
        PickFile = .SelectedItems(1)
    End With
End Function
