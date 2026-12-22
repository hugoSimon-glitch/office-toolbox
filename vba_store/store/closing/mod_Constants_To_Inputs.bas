Attribute VB_Name = "mod_Constants_To_Inputs"
' @Title: 快速建立參數輸入頁
' @Covers: n300_vba_131
' @Summary: 掃描公式中所選常數，逐項建立名稱、說明同數值參數頁，由用戶確認替換。
' @Category: closing
' @App: Excel
' @Macro: List_Formula_Constants / Apply_Formula_Inputs
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select formulas and run List_Formula_Constants: typed-in numbers (not
' 0 or 1) are listed on the Inputs sheet, one line per number and
' column. Give each a name and description, type Y in Replace, then run
' Apply_Formula_Inputs. A cell whose result would change is put back.
'==============================================================

' ---- Settings ----
Private Const SHEET_IN As String = "Inputs"

Private Const MOD_NAME As String = "mod_Constants_To_Inputs"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub List_Formula_Constants()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_List_Formula_Constants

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

Private Sub Run_List_Formula_Constants()
    Dim ws As Worksheet, rg As Range, c As Range, o As Worksheet, d As Object, f As Object, k As Variant, x As Variant, r As Long, n As Long, area As Range, p As Variant
    If TypeName(Selection) <> "Range" Then Fail "Select the formulas first."
    Set ws = ActiveSheet
    Set rg = Intersect(Selection, ws.UsedRange)
    If rg Is Nothing Then Fail "The selection is empty."
    Set d = Dict()
    Set f = Dict()
    For Each c In rg.Cells
        If c.HasFormula And Not c.HasArray Then
            For Each x In Numbers(c.Formula)
                k = c.Column & "|" & x
                d(k) = d(k) + 1
                If Not f.Exists(k) Then f(k) = c.Address(0, 0) & ": " & c.Formula
            Next x
        End If
    Next c
    If d.Count = 0 Then Fail "These formulas hold no typed-in number other than 0 and 1."
    Set o = GetSh(SHEET_IN, "Name,Description,Value,Sheet,Range,Times Used,Example,Replace")
    r = LastRow(o)
    For Each k In d.Keys
        r = r + 1
        p = Split(k, "|")
        Set area = Intersect(rg, ws.Columns(CLng(p(0))))
        PutRow o, r, "Input_" & r - 1, "", Val(p(1)), ws.Name, area.Address(0, 0), d(k), f(k), ""
        o.Cells(r, 1).Resize(1, 3).Interior.Color = 13431551
        o.Cells(r, 8).Interior.Color = 13431551
        n = n + 1
    Next k
    Look o
    Application.Goto o.Range("A2")
    Say n & " number(s) listed. Give them names, type Y in Replace, then run Apply_Formula_Inputs."
End Sub

Public Sub Apply_Formula_Inputs()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Apply_Formula_Inputs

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

Private Sub Run_Apply_Formula_Inputs()
    Dim o As Worksheet, ws As Worksheet, r As Long, nm As String, c As Range, old As Variant, f As String, v As Variant, n As Long, back As Long, w_ As String, same_ As Boolean, ex As Object
    Set o = Sh(SHEET_IN)
    For r = 2 To LastRow(o)
        If UCase$(Txt(o.Cells(r, 8).Value)) = "Y" Then
            nm = Txt(o.Cells(r, 1).Value)
            Set ws = Sh(Txt(o.Cells(r, 4).Value))
            Set ex = Nothing
            On Error Resume Next
            Set ex = ActiveWorkbook.Names(nm)
            On Error GoTo 0
            If Not ex Is Nothing Then
                w_ = w_ & vbCrLf & "  Row " & r & ": name " & nm & " already exists"
            Else
                On Error Resume Next
                ActiveWorkbook.Names.Add nm, "='" & SHEET_IN & "'!$C$" & r
                If Err.Number <> 0 Then w_ = w_ & vbCrLf & "  Row " & r & ": """ & nm & """ is not a valid name"
                same_ = Err.Number = 0
                On Error GoTo 0
                If same_ Then
                    For Each c In ws.Range(Txt(o.Cells(r, 5).Value)).Cells
                        If c.HasFormula And Not c.HasArray Then
                            f = Swap(c.Formula, Num(o.Cells(r, 3).Value), nm)
                            If f <> c.Formula Then
                                old = c.Formula
                                v = c.Value
                                c.Formula = f
                                c.Calculate
                                If IsError(v) Or IsError(c.Value) Then
                                    same_ = IsError(v) And IsError(c.Value)
                                ElseIf VarType(v) = vbDouble And VarType(c.Value) = vbDouble Then
                                    same_ = Abs(v - c.Value) <= Abs(v) * 0.000000001 + 0.000000001
                                Else
                                    same_ = CStr(v) = CStr(c.Value)
                                End If
                                If same_ Then
                                    n = n + 1
                                Else
                                    c.Formula = old
                                    back = back + 1
                                End If
                            End If
                        End If
                    Next c
                    o.Cells(r, 8).Value = "done"
                End If
            End If
        End If
    Next r
    Say n & " formula(s) now use the inputs, " & back & " put back because the result changed." & IIf(Len(w_) > 0, vbCrLf & "Not done:" & w_, "")
End Sub

Private Function Numbers(ByVal f As String) As Collection
    Dim s As String, x As Variant
    Set Numbers = New Collection
    s = Scan(f, False, 0, "")
    For Each x In Split(s, "|")
        If Len(x) > 0 Then Numbers.Add x
    Next x
End Function

Private Function Swap(ByVal f As String, ByVal v As Double, ByVal nm As String) As String
    Swap = Scan(f, True, v, nm)
End Function

Private Function Scan(ByVal f As String, ByVal rep As Boolean, ByVal v As Double, ByVal nm As String) As String
    ' Walks through a formula, leaving text, sheet names, cell and row references alone
    Dim i As Long, j As Long, ch As String, q As String, pv As String, nx As String, tk As String, res As String, found As String, depth As Long, ok As Boolean
    i = 1
    Do While i <= Len(f)
        ch = Mid$(f, i, 1)
        If Len(q) > 0 Then
            If ch = q Then q = ""
            res = res & ch
            i = i + 1
        ElseIf ch = """" Or ch = "'" Then
            q = ch
            res = res & ch
            i = i + 1
        ElseIf ch = "[" Or ch = "]" Then
            depth = depth + IIf(ch = "[", 1, -1)
            res = res & ch
            i = i + 1
        ElseIf depth = 0 And (ch Like "#" Or (ch = "." And Mid$(f, i + 1, 1) Like "#")) Then
            If i > 1 Then pv = Mid$(f, i - 1, 1)
            j = i
            Do While Mid$(f, j, 1) Like "[0-9.]" And j <= Len(f)
                j = j + 1
            Loop
            tk = Mid$(f, i, j - i)
            nx = Mid$(f, j, 1)
            ok = Not (pv Like "[A-Za-z0-9_.$!:\]" Or Wide(pv)) And Not (nx Like "[A-Za-z_(!:$]" Or Wide(nx))
            If UCase$(nx) = "E" And Mid$(f, j + 1, 1) Like "[+0-9-]" Then
                j = j + 2
                Do While Mid$(f, j, 1) Like "#" And j <= Len(f)
                    j = j + 1
                Loop
                tk = Mid$(f, i, j - i)
                ok = False
            End If
            If ok And Val(tk) <> 0 And Val(tk) <> 1 Then
                If rep Then
                    If Val(tk) = v Then tk = nm
                Else
                    found = found & "|" & Trim$(Str$(Val(tk)))
                End If
            End If
            res = res & tk
            i = j
        Else
            res = res & ch
            i = i + 1
        End If
    Loop
    Scan = IIf(rep, res, found)
End Function

Private Function Wide(ByVal s As String) As Boolean
    If Len(s) > 0 Then Wide = (AscW(s) And &HFFFF&) > 127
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

Private Function GetSh(ByVal shName As String, ByVal heads As String) As Worksheet
    ' The existing sheet, or a new one with these headers
    If HasSh(shName) Then
        Set GetSh = ActiveWorkbook.Worksheets(shName)
    Else
        Set GetSh = NewSh(shName)
        Head GetSh, heads
    End If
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
