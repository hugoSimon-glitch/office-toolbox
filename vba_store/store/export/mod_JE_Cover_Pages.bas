Attribute VB_Name = "mod_JE_Cover_Pages"
' @Title: 月結分錄審批封面頁產生器
' @Covers: n300_vba_141
' @Summary: 為每張手工分錄產生封面，列出摘要、總額、附件數、編制人同批核簽名位置，再匯出 PDF。
' @Category: export
' @App: Excel
' @Macro: Make_JE_Covers
' @Tags: 會計與文件
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Needs JE Lines: JE No, Date, Account, Debit, Credit, Description, and
' if used Attachments and Prepared By. Makes one cover page per manual
' entry with summary, totals and signature lines, as a workbook and one
' PDF. Entries that do not balance are marked on the page.
'==============================================================

' ---- Settings ----
Private Const SHEET_JE As String = "JE Lines"

Private Const MOD_NAME As String = "mod_JE_Cover_Pages"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_JE_Covers()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_JE_Covers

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

Private Sub Run_Make_JE_Covers()
    Dim ws As Worksheet, d As Object, r As Long, k As Variant, x As Variant, wb As Workbook, o As Worksheet, n As Long, i As Long, dr As Variant, cr As Variant, p As String, bad As Long, note As String, rows_ As Variant, fd As String, m As Long, top_ As Long
    Set ws = Sh(SHEET_JE)
    Set d = Dict()
    For r = 2 To LastRow(ws)
        k = Txt(ws.Cells(r, Col(ws, "JE No")).Value)
        If Len(k) > 0 Then d(k) = d(k) & IIf(Len(d(k)) > 0, ",", "") & r
    Next r
    If d.Count = 0 Then Fail "There are no entries."
    fd = OutFolder()
    Set wb = Workbooks.Add(xlWBATWorksheet)
    For Each k In d.Keys
        rows_ = Split(d(k), ",")
        n = n + 1
        If n = 1 Then Set o = wb.Worksheets(1) Else Set o = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        o.Name = Left$(n & " " & Replace(Replace(SafeName(k), "[", "("), "]", ")"), 31)
        dr = CDec(0)
        cr = CDec(0)
        For Each x In rows_
            dr = dr + CDec(Num(ws.Cells(CLng(x), Col(ws, "Debit")).Value))
            cr = cr + CDec(Num(ws.Cells(CLng(x), Col(ws, "Credit")).Value))
        Next x
        r = CLng(rows_(0))
        o.Range("A1").Value = "Journal Entry Approval"
        o.Range("A1").Font.Size = 18
        o.Range("A1").Font.Bold = True
        o.Columns(2).NumberFormat = "@"
        PutRow o, 3, "JE No", k
        o.Range("A4").Value = "Date"
        o.Range("B4").Value = IIf(IsDate(ws.Cells(r, Col(ws, "Date")).Value), Format$(ws.Cells(r, Col(ws, "Date")).Value, "yyyy-mm-dd"), "")
        o.Range("A5").Value = "Description"
        o.Range("B5").Value = Txt(ws.Cells(r, Col(ws, "Description")).Value)
        o.Range("A6").Value = "Lines"
        o.Range("B6").Value = CStr(UBound(rows_) + 1)
        o.Range("A7").Value = "Total debit"
        o.Range("B7").Value = Format$(dr, "#,##0.00")
        o.Range("A8").Value = "Total credit"
        o.Range("B8").Value = Format$(cr, "#,##0.00")
        o.Range("A9").Value = "Attachments (pages)"
        o.Range("B9").Value = Txt(Cel(ws, r, Col(ws, "Attachments", False)))
        o.Range("A10").Value = "Prepared by"
        o.Range("B10").Value = Txt(Cel(ws, r, Col(ws, "Prepared By", False)))
        If Round(dr - cr, 2) <> 0 Then
            o.Range("A11").Value = "NOT BALANCED"
            o.Range("B11").Value = Format$(dr - cr, "#,##0.00")
            o.Range("A11:B11").Interior.Color = 13551615
            bad = bad + 1
        End If
        Head o, "Account,Description,Debit,Credit", 13
        i = 13
        For Each x In rows_
            If i < 33 Then
                i = i + 1
                PutRow o, i, ws.Cells(CLng(x), Col(ws, "Account")).Value, Txt(ws.Cells(CLng(x), Col(ws, "Description")).Value), ws.Cells(CLng(x), Col(ws, "Debit")).Value, ws.Cells(CLng(x), Col(ws, "Credit")).Value
            End If
        Next x
        If UBound(rows_) + 1 > 20 Then o.Cells(34, 1).Value = "... " & UBound(rows_) - 19 & " more line(s), see the entry"
        For m = 0 To 2
            top_ = i + 4 + m * 3
            o.Cells(top_, 1).Value = Array("Prepared by", "Reviewed by", "Approved by")(m)
            o.Cells(top_, 2).Value = "____________________________"
            o.Cells(top_, 3).Value = "Date: ____________"
        Next m
        o.Range("A3:B10").Borders.Color = 12566463
        o.Range("C:D").NumberFormat = "#,##0.00"
        o.Columns(1).ColumnWidth = 24
        o.Columns(2).ColumnWidth = 50
        o.Range("C:D").ColumnWidth = 18
        o.Columns(2).WrapText = True
        On Error Resume Next ' page setup may need a printer
        o.PageSetup.Zoom = False
        o.PageSetup.FitToPagesWide = 1
        o.PageSetup.FitToPagesTall = 1
        On Error GoTo 0
    Next k
    p = FreePath(fd & "JE Covers " & Format$(Date, "yyyy-mm-dd") & ".xlsx")
    wb.SaveAs p, 51
    On Error Resume Next
    wb.ExportAsFixedFormat xlTypePDF, Left$(p, Len(p) - 5) & ".pdf"
    If Err.Number <> 0 Then note = vbCrLf & "The PDF could not be made: " & Err.Description
    On Error GoTo 0
    wb.Close False
    Say n & " cover page(s), " & bad & " not balanced. Saved to" & vbCrLf & p & note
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

Private Function Num(ByVal v As Variant) As Double
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then Num = CDbl(v)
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

Private Function Cel(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Variant
    ' Cell value, or empty when the optional column is missing
    If c > 0 Then Cel = ws.Cells(r, c).Value
    If IsError(Cel) Then Cel = Empty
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
