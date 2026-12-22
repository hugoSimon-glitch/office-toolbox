Attribute VB_Name = "mod_XML_Tree"
' @Title: XML 樣本檔讀入樹狀清單
' @Covers: n300_vba_084
' @Summary: 選 XML 測試檔後列出節點路徑同值，搜尋交易編號時跳到對應位置。
' @Category: files
' @App: Excel
' @Macro: Read_XML / Find_In_XML
' @Tags: UAT, 報表與介面
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Read_XML lists every element of an XML file with its path, value and
' attributes on a new sheet. Find_In_XML searches path, value and
' attributes and jumps to the next match each time you run it.
' The file is only read. External links inside the XML are not loaded.
'==============================================================

' ---- Settings ----
Private Const MAX_NODES As Long = 50000

Private Const MOD_NAME As String = "mod_XML_Tree"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Read_XML()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Read_XML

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

Private Sub Run_Read_XML()
    Dim x As Object, p As String, o As Worksheet, a() As Variant, n As Long, r As Long
    p = PickFile("Choose the XML file", "*.xml;*.txt")
    Set x = CreateObject("MSXML2.DOMDocument.6.0")
    x.async = False
    x.resolveExternals = False
    x.validateOnParse = False
    If Not x.Load(p) Then Fail "Not valid XML. Line " & x.parseError.Line & ", position " & x.parseError.linepos & ": " & x.parseError.reason
    ReDim a(1 To MAX_NODES, 1 To 5)
    Walk x.documentElement, "", 1, a, n
    Set o = NewSh("XML Tree")
    Head o, "Level,Element,Value,Attributes,Path"
    o.Range("B:E").NumberFormat = "@"
    o.Range("A2").Resize(n, 5).Value = a
    For r = 2 To WorksheetFunction.Min(n + 1, 5000)
        o.Cells(r, 2).IndentLevel = WorksheetFunction.Min(o.Cells(r, 1).Value - 1, 15)
    Next r
    Look o
    Say n & " element(s) read." & IIf(n = MAX_NODES, " The limit was reached, so the list is not complete.", "")
End Sub

Public Sub Find_In_XML()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Find_In_XML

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

Private Sub Run_Find_In_XML()
    Dim o As Worksheet, s As String, c As Range
    Static last As String
    Set o = ActiveSheet
    If Txt(o.Cells(1, 5).Value) <> "Path" Then Fail "Go to the XML Tree sheet first."
    s = Ask("Find (for example a transaction number):", last)
    If Len(s) = 0 Then Fail "Type something to find."
    last = s
    Set c = o.Range("C2:E" & LastRow(o)).Find(s, IIf(ActiveCell.Row > 1 And ActiveCell.Column > 2 And ActiveCell.Column < 6 And ActiveCell.Row <= LastRow(o), ActiveCell, o.Cells(LastRow(o), 5)), xlFormulas, xlPart, xlByRows, xlNext, False)
    If c Is Nothing Then Fail """" & s & """ was not found."
    Application.Goto c
End Sub

Private Sub Walk(ByVal nd As Object, ByVal path As String, ByVal lv As Long, ByRef a() As Variant, ByRef n As Long)
    Dim k As Variant, at_ As Variant, s As String, t As String, i As Long, seen As Object
    If n >= MAX_NODES Then Exit Sub
    n = n + 1
    path = path & "/" & nd.nodeName
    For Each at_ In nd.Attributes
        s = s & IIf(Len(s) > 0, "; ", "") & at_.nodeName & "=" & at_.nodeValue
    Next at_
    For Each k In nd.childNodes
        If k.nodeType = 3 Or k.nodeType = 4 Then t = t & k.nodeValue
    Next k
    a(n, 1) = lv
    a(n, 2) = nd.nodeName
    a(n, 3) = Left$(Trim$(t), 5000)
    a(n, 4) = Left$(s, 5000)
    a(n, 5) = path
    Set seen = Dict()
    For Each k In nd.childNodes
        If k.nodeType = 1 Then
            seen(k.nodeName) = seen(k.nodeName) + 1
            i = n + 1
            Walk k, path, lv + 1, a, n
            If i <= MAX_NODES And seen(k.nodeName) > 1 Then a(i, 5) = a(i, 5) & "[" & seen(k.nodeName) & "]"
        End If
    Next k
End Sub

' ---- Shared helpers ----

Private Sub Fail(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Function Ask(ByVal msg As String, Optional ByVal def As String = "") As String
    ' Cancel stops the macro quietly
    Dim s As String
    s = InputBox(msg, MOD_NAME, def)
    If StrPtr(s) = 0 Then Fail ""
    Ask = Trim$(s)
End Function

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
