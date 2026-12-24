Attribute VB_Name = "mod_Formula_Trace"
' @Title: 公式來源追蹤器（逐層跳去來源，一鍵返回）
' @Summary: 列出一格公式用到嘅所有來源，揀號碼就跳過去，再逐層追落去；隨時返上一格或者起點。
' @Category: reconciliation
' @App: Excel
' @Macro: Trace_Source / Trace_Back / Trace_Home / Trace_List
' @Tags: 公式, 查數, 覆核
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select a cell with a formula and run Trace_Source. It lists the cells,
' ranges, names and table columns the formula uses, on any sheet or in any
' open file. Type a number to jump there; the next level is listed at once.
' B = back one step, H = back to the start, N = next page, empty = stay here.
'
' Trace_Back   back one step without the list
' Trace_Home   back to the cell where the trail started
' Trace_List   writes the whole tree to a new sheet "Formula Trace"
' Only Trace_List adds anything to the file; no existing cell is changed.
'
' Not followed: closed files, INDIRECT / OFFSET results, and references over
' several sheets (Jan:Mar!A1). They are listed with a note.
'==============================================================

Private Const MOD_NAME As String = "mod_Formula_Trace"
Private Const SH_OUT As String = "Formula Trace"
Private Const PER_PAGE As Long = 7
Private Const MAX_LEVEL As Long = 8        ' Trace_List: levels to follow
Private Const MAX_ROWS As Long = 1000      ' Trace_List: rows to write
Private Const MAX_EXPAND As Long = 100     ' Trace_List: look inside ranges up to this many cells
Private Const USER_STOP As Long = vbObjectError + 513

Private Type TSource
    Token As String
    Target As Range
    Note As String
End Type

Private mTrail As Collection
Private mHere As Range
Private mRows() As Variant
Private mCount As Long
Private mSeen As String

Public Sub Trace_Source()
    Dim prevScreen As Boolean, prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    Run_Trace

CleanExit:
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

Public Sub Trace_Back()
    Dim prevScreen As Boolean, prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    If Not Step_Back(False) Then Say "There is no earlier cell."

CleanExit:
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

Public Sub Trace_Home()
    Dim prevScreen As Boolean, prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    If Not Step_Back(True) Then Say "There is no trail to go back on."

CleanExit:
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

Public Sub Trace_List()
    Dim prevScreen As Boolean, prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Run_List

CleanExit:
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

' ---- Jump step by step ----

Private Sub Run_Trace()
    Dim src() As TSource, n As Long, page As Long, i As Long, ans As String, msg As String, c As Range
    Need_Cell
    If Not On_Trail() Then
        Set mTrail = New Collection
        Set mHere = Nothing
    End If
    Do
        Set c = ActiveCell
        n = Find_Sources(c, src)
        msg = Short(Label(c, Nothing), 60) & "  " & Short(Describe(c), 60) & vbLf
        If c.HasFormula Then msg = msg & Short(c.Formula, 150) & vbLf
        msg = msg & vbLf
        If n = 0 Then msg = msg & IIf(c.HasFormula, "This formula uses no other cell.", "No formula here: this is where the trail ends.") & vbLf
        For i = page * PER_PAGE + 1 To Smaller(n, (page + 1) * PER_PAGE)
            msg = msg & Short(i & ") " & Source_Text(src(i), c), 85) & vbLf
        Next i
        msg = msg & vbLf & IIf(n > 0, "Number = jump, ", "") & IIf(n > PER_PAGE, "N = next page, ", "") & IIf(mTrail.Count > 0, "B = back, H = start, ", "") & "empty = stay here"
        ans = UCase$(Trim$(InputBox(msg, "Trace source, step " & mTrail.Count)))
        If Len(ans) = 0 Then Exit Sub
        If ans = "B" Or ans = "H" Then
            If Not Step_Back(ans = "H") Then Say "This is where the trail started."
            page = 0
        ElseIf ans = "N" Then
            page = page + 1
            If page * PER_PAGE >= n Then page = 0
        ElseIf ans Like "#" Or ans Like "##" Or ans Like "###" Then
            i = CLng(ans)
            If i < 1 Or i > n Then
                Say "Type a number from 1 to " & n & "."
            ElseIf src(i).Target Is Nothing Then
                Say Source_Text(src(i), c)
            ElseIf src(i).Target.Worksheet.Visible <> xlSheetVisible Then
                Say "The sheet """ & src(i).Target.Worksheet.Name & """ is hidden. Unhide it first."
            Else
                mTrail.Add c
                Set mHere = src(i).Target
                Application.Goto mHere
                page = 0
            End If
        End If
    Loop
End Sub

Private Function Step_Back(ByVal toStart As Boolean) As Boolean
    Dim c As Range
    If mTrail Is Nothing Then Exit Function
    If mTrail.Count = 0 Then Exit Function
    If toStart Then
        Set c = mTrail(1)
        Set mTrail = New Collection
    Else
        Set c = mTrail(mTrail.Count)
        mTrail.Remove mTrail.Count
    End If
    Set mHere = c
    Application.Goto c
    Step_Back = True
End Function

Private Function On_Trail() As Boolean
    ' Still inside the range we jumped to? Otherwise a new trail starts
    Dim x As Range
    If mTrail Is Nothing Or mHere Is Nothing Then Exit Function
    On Error Resume Next ' the sheet or file may be gone, or be another one
    Set x = Application.Intersect(ActiveCell, mHere)
    On Error GoTo 0
    On_Trail = Not x Is Nothing
End Function

Private Sub Need_Cell()
    If ActiveWorkbook Is Nothing Then Halt "Open a file first."
    If TypeName(ActiveSheet) <> "Worksheet" Then Halt "Select a cell on a worksheet first."
End Sub

' ---- Write the whole tree ----

Private Sub Run_List()
    Dim start As Range, o As Worksheet, i As Long, t As Range
    Need_Cell
    Set start = ActiveCell
    If Not start.HasFormula Then Halt "Select a cell with a formula first."
    ReDim mRows(1 To MAX_ROWS, 1 To 3)
    mCount = 0
    mSeen = vbLf
    Add_Row 0, start, "", "Start"
    Walk start, 1
    Set o = NewSh(SH_OUT)
    Head o, "Level,Cell,Value,Formula,Note"
    For i = 1 To mCount
        Set t = Nothing
        If IsObject(mRows(i, 2)) Then Set t = mRows(i, 2)
        If t Is Nothing Then
            PutRow o, i + 1, mRows(i, 1), CStr(mRows(i, 2)), "", "", mRows(i, 3)
        Else
            PutRow o, i + 1, mRows(i, 1), Label(t, Nothing), Describe(t), "", mRows(i, 3)
            If t.CountLarge = 1 Then
                If t.HasFormula Then PutRow o, i + 1, mRows(i, 1), Label(t, Nothing), Describe(t), t.Formula, mRows(i, 3)
            End If
            If t.Worksheet.Parent.Name = o.Parent.Name Then
                o.Hyperlinks.Add Anchor:=o.Cells(i + 1, 2), Address:="", SubAddress:="'" & Replace(t.Worksheet.Name, "'", "''") & "'!" & t.Address(0, 0), TextToDisplay:=Label(t, Nothing)
            End If
        End If
        o.Cells(i + 1, 2).IndentLevel = Smaller(mRows(i, 1), 15)
        If InStr(mRows(i, 3), "#REF!") > 0 Then o.Cells(i + 1, 5).Interior.Color = 13551615
    Next i
    Look o
    Say mCount & " row(s) written to """ & o.Name & """. Click a cell address to go there." & IIf(mCount >= MAX_ROWS, vbLf & "The list stopped at " & MAX_ROWS & " rows.", "")
End Sub

Private Sub Walk(ByVal c As Range, ByVal lvl As Long)
    Dim src() As TSource, n As Long, i As Long, part As Range, one As Range
    If Was_Seen(c) Then Exit Sub ' circular formulas cannot loop for ever
    mSeen = mSeen & Cell_Key(c) & vbLf
    n = Find_Sources(c, src)
    For i = 1 To n
        If src(i).Target Is Nothing Then
            Add_Row lvl, Nothing, src(i).Token, src(i).Note
        ElseIf src(i).Target.CountLarge = 1 Then
            Follow src(i).Target, lvl, src(i).Note
        Else
            Add_Row lvl, src(i).Target, "", src(i).Note
            Set part = Application.Intersect(src(i).Target, src(i).Target.Worksheet.UsedRange)
            If Not part Is Nothing Then
                If part.CountLarge <= MAX_EXPAND Then
                    For Each one In part.Cells
                        If one.HasFormula Then Follow one, lvl + 1, ""
                    Next one
                ElseIf mCount > 0 Then
                    mRows(mCount, 3) = Trim$(mRows(mCount, 3) & " Large range: formulas inside are not listed")
                End If
            End If
        End If
    Next i
End Sub

Private Sub Follow(ByVal t As Range, ByVal lvl As Long, ByVal note As String)
    If t.HasFormula Then
        If Was_Seen(t) Then
            Add_Row lvl, t, "", Trim$(note & " Already listed above")
        ElseIf lvl >= MAX_LEVEL Then
            Add_Row lvl, t, "", Trim$(note & " Level limit reached")
        Else
            Add_Row lvl, t, "", note
            Walk t, lvl + 1
        End If
    Else
        Add_Row lvl, t, "", note
    End If
End Sub

Private Sub Add_Row(ByVal lvl As Long, ByVal t As Range, ByVal token As String, ByVal note As String)
    If mCount >= MAX_ROWS Then Exit Sub
    mCount = mCount + 1
    mRows(mCount, 1) = lvl
    If t Is Nothing Then
        mRows(mCount, 2) = token
    Else
        Set mRows(mCount, 2) = t
    End If
    mRows(mCount, 3) = note
End Sub

Private Function Was_Seen(ByVal c As Range) As Boolean
    Was_Seen = InStr(mSeen, vbLf & Cell_Key(c) & vbLf) > 0
End Function

Private Function Cell_Key(ByVal c As Range) As String
    Cell_Key = c.Worksheet.Parent.Name & "|" & c.Worksheet.Name & "|" & c.Address
End Function

' ---- Find what a formula uses ----

Private Function Find_Sources(ByVal c As Range, ByRef src() As TSource) As Long
    Dim toks As Collection, i As Long, n As Long, t As Range, note As String
    If Not c.HasFormula Then Exit Function
    Set toks = Ref_Tokens(c.Formula)
    If toks.Count = 0 Then Exit Function
    ReDim src(1 To toks.Count)
    For i = 1 To toks.Count
        note = ""
        Set t = Resolve(Full_Token(toks(i), c), c, note)
        If Not t Is Nothing Or Len(note) > 0 Then ' neither = a LET / LAMBDA variable
            n = n + 1
            src(n).Token = toks(i) & IIf(Right$(toks(i), 1) = "(", "...)", "")
            Set src(n).Target = t
            src(n).Note = note
        End If
    Next i
    Find_Sources = n
End Function

Private Function Resolve(ByVal tok As String, ByVal c As Range, ByRef note As String) As Range
    Dim t As Range, def As String, bang As Long
    bang = InStrRev(tok, "!")
    If Right$(tok, 1) = "(" Then
        note = Left$(tok, Len(tok) - 1) & " builds its address while calculating: check it by hand"
        Exit Function
    End If
    If InStr(1, tok, "#REF!", vbTextCompare) > 0 Then
        note = "BROKEN: #REF!"
        Exit Function
    End If
    Set t = This_Row(tok, c)
    If t Is Nothing Then
        On Error Resume Next ' not a range = error, t stays Nothing
        Set t = c.Worksheet.Evaluate(tok)
        On Error GoTo 0
    End If
    If Not t Is Nothing Then
        def = Name_Def(tok, c)
        If Len(def) > 0 Then note = "Name " & tok
        If t.Worksheet.Visible <> xlSheetVisible Then
            note = Trim$(note & " Hidden sheet")
        ElseIf t.Cells(1, 1).EntireRow.Hidden Or t.Cells(1, 1).EntireColumn.Hidden Then
            note = Trim$(note & " Hidden row or column")
        End If
        Set Resolve = t
    ElseIf bang > 0 And (InStr(tok, "[") > 0 Or InStr(tok, "\") > 0 Or InStr(tok, "//") > 0) Then
        note = "In another file that is not open"
    ElseIf bang > 0 And InStr(Left$(tok, bang), ":") > 0 Then
        note = "Same cell on several sheets"
    ElseIf bang > 0 Then
        note = "Could not be opened"
    Else
        def = Name_Def(tok, c)
        If Len(def) > 0 Then
            note = "Name, defined as " & Short(def, 60)
        ElseIf InStr(tok, "[") > 0 Then
            note = "Table reference that could not be read: check it by hand"
        End If
    End If
End Function

Private Function Full_Token(ByVal tok As String, ByVal c As Range) As String
    ' Inside a table Excel leaves the table name out: [@Amount] = Table1[@Amount]
    Full_Token = tok
    If Left$(tok, 1) <> "[" Then Exit Function
    If End_Bracket(tok, 1) < Len(tok) Then Exit Function ' [Book.xlsx]Sheet1!A1
    If Not c.ListObject Is Nothing Then Full_Token = c.ListObject.Name & tok
End Function

Private Function Name_Def(ByVal tok As String, ByVal c As Range) As String
    If InStr(tok, "[") > 0 Or InStr(tok, ":") > 0 Then Exit Function
    On Error Resume Next ' no such name = stays empty
    Name_Def = c.Worksheet.Names(tok).RefersTo
    If Len(Name_Def) = 0 Then Name_Def = c.Worksheet.Parent.Names(tok).RefersTo
End Function

Private Function This_Row(ByVal tok As String, ByVal c As Range) As Range
    ' Table1[@Amount] and Table1[[#This Row],[Amount]] = that column on the row of the formula
    Dim full As String, t As Range
    full = Whole_Column(tok)
    If Len(full) = 0 Then Exit Function
    On Error Resume Next ' unknown table = stays Nothing
    Set t = c.Worksheet.Evaluate(full)
    If Not t Is Nothing Then Set This_Row = Application.Intersect(t, c.EntireRow)
End Function

Private Function Whole_Column(ByVal tok As String) As String
    ' Table1[@Amount] becomes Table1[Amount]; "" when the reference is not about this row
    Dim p As Long, body As String
    p = InStr(tok, "[")
    If p < 2 Or InStr(tok, "!") > 0 Then Exit Function
    body = Mid$(tok, p + 1, Len(tok) - p - 1)
    If Left$(body, 1) = "@" Then
        body = Mid$(body, 2)
    ElseIf LCase$(Left$(body, 11)) = "[#this row]" Then
        body = Mid$(body, 12)
        If Left$(body, 1) = "," Then body = Trim$(Mid$(body, 2))
    ElseIf LCase$(body) = "#this row" Then
        body = ""
    Else
        Exit Function
    End If
    Whole_Column = Left$(tok, p - 1)
    If Len(body) > 0 Then Whole_Column = Whole_Column & "[" & body & "]"
End Function

Private Function Ref_Tokens(ByVal f As String) As Collection
    ' Splits a formula into possible references: skips text, numbers and function
    ' names, keeps 'quoted sheets' and [brackets] whole
    Dim out As New Collection, i As Long, j As Long, ch As String, cur As String, delims As String, fn As String
    delims = " +-*/^&=<>(),;{}%@" & vbCr & vbLf & vbTab
    f = f & " "
    i = 1
    Do While i <= Len(f)
        ch = Mid$(f, i, 1)
        If ch = """" Then
            cur = ""
            i = End_Quote(f, i)
        ElseIf ch = "'" Then
            j = End_Quote(f, i)
            cur = cur & Mid$(f, i, j - i + 1)
            i = j
        ElseIf ch = "[" Then
            j = End_Bracket(f, i)
            cur = cur & Mid$(f, i, j - i + 1)
            i = j
        ElseIf ch = "#" Then
            If UCase$(Mid$(f, i, 5)) = "#REF!" Then
                cur = cur & "#REF!"
                i = i + 4
            ElseIf Len(cur) > 0 Then
                cur = cur & ch ' A1# = spilled range
            End If
        ElseIf InStr(delims, ch) > 0 Then
            If ch = "(" And Len(cur) > 0 Then
                fn = UCase$(Mid$(cur, InStrRev(cur, ":") + 1)) ' A1:OFFSET( = OFFSET
                If fn = "INDIRECT" Or fn = "OFFSET" Then Add_Token out, fn & "("
                If InStr(cur, ":") > 1 Then Add_Token out, Left$(cur, InStrRev(cur, ":") - 1) ' A1:INDEX(...)
            Else
                Add_Token out, cur
            End If
            cur = ""
        Else
            cur = cur & ch
        End If
        i = i + 1
    Loop
    Set Ref_Tokens = out
End Function

Private Sub Add_Token(ByVal out As Collection, ByVal tok As String)
    Dim i As Long
    If Left$(tok, 1) = ":" Then tok = Mid$(tok, 2)
    If Len(tok) = 0 Then Exit Sub
    If UCase$(tok) = "TRUE" Or UCase$(tok) = "FALSE" Then Exit Sub
    If InStr("0123456789.", Left$(tok, 1)) > 0 And InStr(tok, ":") = 0 Then Exit Sub ' a number; 1:5 = rows
    For i = 1 To out.Count
        If StrComp(Replace(out(i), "$", ""), Replace(tok, "$", ""), vbTextCompare) = 0 Then Exit Sub
    Next i
    out.Add tok
End Sub

Private Function End_Quote(ByVal f As String, ByVal i As Long) As Long
    ' Position of the closing quote; a doubled quote is part of the text
    Dim q As String
    q = Mid$(f, i, 1)
    i = i + 1
    Do While i <= Len(f)
        If Mid$(f, i, 1) = q Then
            If Mid$(f, i + 1, 1) <> q Then Exit Do
            i = i + 1
        End If
        i = i + 1
    Loop
    End_Quote = Smaller(i, Len(f))
End Function

Private Function End_Bracket(ByVal f As String, ByVal i As Long) As Long
    ' Position of the matching ]; an apostrophe escapes the next character
    Dim depth As Long, ch As String
    Do While i <= Len(f)
        ch = Mid$(f, i, 1)
        If ch = "'" Then
            i = i + 1
        ElseIf ch = "[" Then
            depth = depth + 1
        ElseIf ch = "]" Then
            depth = depth - 1
            If depth = 0 Then Exit Do
        End If
        i = i + 1
    Loop
    End_Bracket = Smaller(i, Len(f))
End Function

' ---- Texts ----

Private Function Source_Text(ByRef s As TSource, ByVal c As Range) As String
    If s.Target Is Nothing Then
        Source_Text = s.Token & "  (" & s.Note & ")"
    Else
        Source_Text = Label(s.Target, c) & "  " & Describe(s.Target) & IIf(Len(s.Note) > 0, "  (" & s.Note & ")", "")
    End If
End Function

Private Function Label(ByVal t As Range, ByVal c As Range) As String
    ' Address; the sheet and file are left out when they are the same as for c
    Label = t.Address(0, 0)
    If Not c Is Nothing Then
        If t.Worksheet.Name = c.Worksheet.Name And t.Worksheet.Parent.Name = c.Worksheet.Parent.Name Then Exit Function
    End If
    Label = t.Worksheet.Name & "!" & Label
    If t.Worksheet.Parent.Name <> ActiveWorkbook.Name Then Label = "[" & t.Worksheet.Parent.Name & "]" & Label
End Function

Private Function Describe(ByVal t As Range) As String
    Dim v As Variant
    If t.CountLarge > 1 Then
        Describe = Format$(t.CountLarge, "#,##0") & " cells"
        v = Application.Sum(t)
        If IsError(v) Then
            Describe = Describe & ", contains errors"
        ElseIf Application.Count(t) > 0 Then
            Describe = Describe & ", total " & Format$(v, "#,##0.00")
        End If
        Exit Function
    End If
    v = t.Value
    If IsError(v) Then
        Describe = "= " & t.Text
    ElseIf IsEmpty(v) Then
        Describe = "(empty)"
    ElseIf InStr(t.Text, "##") > 0 Or Len(t.Text) = 0 Then
        Describe = "= " & CStr(v)
    Else
        Describe = "= " & t.Text
    End If
    If Not IsEmpty(v) Then Describe = Describe & IIf(t.HasFormula, " [formula]", " [typed in]")
End Function

Private Function Short(ByVal s As String, ByVal n As Long) As String
    s = Replace(Replace(s, vbCr, " "), vbLf, " ")
    Short = IIf(Len(s) > n, Left$(s, n - 3) & "...", s)
End Function

Private Function Smaller(ByVal a As Long, ByVal b As Long) As Long
    Smaller = IIf(a < b, a, b)
End Function

Private Sub Halt(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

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
