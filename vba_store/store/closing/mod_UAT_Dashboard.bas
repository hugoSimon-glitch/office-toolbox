Attribute VB_Name = "mod_UAT_Dashboard"
' @Title: UAT 一頁式儀表板
' @Covers: n300_vba_106
' @Summary: 顯示執行率、通過率、阻塞、嚴重缺陷同模組進度，全部公式連返主表。
' @Category: closing
' @App: Excel
' @Macro: Build_UAT_Dashboard
' @Tags: UAT, 匯報與簽收
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Builds a one-page dashboard from the Cases and Defects sheets. Every
' figure is a formula, so it follows your data. Run it again only when a
' new module is added. Executed = passed + failed. Open defects = all
' defects except those with status Closed.
'==============================================================

' ---- Settings ----
Private Const SHEET_CASES As String = "Cases"
Private Const SHEET_DEFECTS As String = "Defects"
Private Const SHEET_DASH As String = "UAT Dashboard"

Private Const MOD_NAME As String = "mod_UAT_Dashboard"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Build_UAT_Dashboard()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Build_UAT_Dashboard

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

Private Sub Run_Build_UAT_Dashboard()
    Dim c As Worksheet, d As Worksheet, o As Worksheet, m As Object, r As Long, k As Variant, i As Long, a As Variant, st As String, mo As String, id As String, ds As String, dv As String, di As String, dm As String, co As Object
    Set c = Sh(SHEET_CASES)
    Set d = Sh(SHEET_DEFECTS)
    st = Ref(c, "Status")
    mo = Ref(c, "Module")
    id = Ref(c, "Case ID")
    ds = Ref(d, "Status")
    dv = Ref(d, "Severity")
    di = Ref(d, "Defect ID")
    dm = Ref(d, "Module")
    Set m = Dict()
    For r = 2 To LastRow(c)
        If Len(Txt(c.Cells(r, Col(c, "Module")).Value)) > 0 Then m(Txt(c.Cells(r, Col(c, "Module")).Value)) = 1
    Next r
    If m.Count = 0 Then Fail "No case has a module."
    If HasSh(SHEET_DASH) Then
        Set o = Sh(SHEET_DASH)
        o.Cells.Clear
        For i = o.ChartObjects.Count To 1 Step -1
            o.ChartObjects(i).Delete
        Next i
    Else
        Set o = NewSh(SHEET_DASH)
    End If
    o.Range("A1").Value = "UAT Dashboard"
    o.Range("A1").Font.Size = 18
    o.Range("A1").Font.Bold = True
    o.Range("A2").Formula = "=""As of ""&TEXT(TODAY(),""yyyy-mm-dd"")"
    a = Array("Total cases", "=COUNTA(" & id & ")-1", "Executed", "=COUNTIF(" & st & ",""Pass*"")+COUNTIF(" & st & ",""Fail*"")", "Executed %", "=IF(B4=0,0,B5/B4)", "Pass % of executed", "=IF(B5=0,0,COUNTIF(" & st & ",""Pass*"")/B5)", "Blocked", "=COUNTIF(" & st & ",""Block*"")", "Open defects", "=COUNTA(" & di & ")-1-COUNTIFS(" & di & ",""?*""," & ds & ",""Closed"")", "Open Critical defects", "=COUNTIFS(" & dv & ",""Critical""," & ds & ",""<>Closed"")")
    For i = 0 To UBound(a) Step 2
        o.Cells(4 + i / 2, 1).Value = a(i)
        o.Cells(4 + i / 2, 2).Formula = a(i + 1)
    Next i
    o.Range("B4:B10").Font.Bold = True
    o.Range("B4:B10").Font.Size = 14
    o.Range("B6:B7").NumberFormat = "0%"
    Head o, "Module,Cases,Passed,Failed,Blocked,Not Run,Passed %,Open Defects", 13
    i = 13
    For Each k In m.Keys
        i = i + 1
        o.Cells(i, 1).NumberFormat = "@"
        o.Cells(i, 1).Value = k
        o.Cells(i, 2).Formula = "=COUNTIF(" & mo & ",A" & i & ")"
        o.Cells(i, 3).Formula = "=COUNTIFS(" & mo & ",A" & i & "," & st & ",""Pass*"")"
        o.Cells(i, 4).Formula = "=COUNTIFS(" & mo & ",A" & i & "," & st & ",""Fail*"")"
        o.Cells(i, 5).Formula = "=COUNTIFS(" & mo & ",A" & i & "," & st & ",""Block*"")"
        o.Cells(i, 6).Formula = "=B" & i & "-C" & i & "-D" & i & "-E" & i
        o.Cells(i, 7).Formula = "=IF(B" & i & "=0,0,C" & i & "/B" & i & ")"
        o.Cells(i, 8).Formula = "=COUNTIFS(" & dm & ",A" & i & "," & ds & ",""<>Closed"")"
    Next k
    o.Range("G14:G" & i).NumberFormat = "0%"
    o.Range("G14:G" & i).FormatConditions.AddDatabar
    o.Range("A13:H" & i).Borders.Color = 12566463
    o.Columns(1).ColumnWidth = 24
    o.Range("B:H").ColumnWidth = 12
    Set co = o.Shapes.AddChart2(297, xlBarStacked100, 300, 40, 430, 150)
    co.Chart.SetSourceData Union(o.Range("A13:A" & i), o.Range("C13:F" & i)), xlColumns
    co.Chart.HasTitle = True
    co.Chart.ChartTitle.Text = "Result by module"
    For i = 1 To 4
        co.Chart.FullSeriesCollection(i).Format.Fill.ForeColor.RGB = Choose(i, 5287936, 5263615, 49407, 12566463)
    Next i
    On Error Resume Next ' page setup may need a printer
    o.PageSetup.Orientation = xlLandscape
    o.PageSetup.Zoom = False
    o.PageSetup.FitToPagesWide = 1
    o.PageSetup.FitToPagesTall = 1
    On Error GoTo 0
    Application.Goto o.Range("A1")
    Say "The dashboard shows " & m.Count & " module(s)."
End Sub

Private Function Ref(ByVal ws As Worksheet, ByVal h As String) As String
    Ref = "'" & Replace(ws.Name, "'", "''") & "'!" & ws.Columns(Col(ws, h)).Address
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
