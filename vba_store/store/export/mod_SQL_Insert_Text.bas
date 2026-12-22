Attribute VB_Name = "mod_SQL_Insert_Text"
' @Title: 表格轉可匯入 INSERT SQL 文字
' @Covers: n300_vba_132
' @Summary: 將選取表格轉成 SQL INSERT 文字，處理引號、日期同空值，只輸出文字而唔連資料庫。
' @Category: export
' @App: Excel
' @Macro: Make_SQL_Insert
' @Tags: Excel 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Select a table with its header row and run. A .sql text file with one
' INSERT per row is saved next to the workbook. Quotes are doubled,
' blanks become NULL, dates become yyyy-mm-dd. This only writes text; it
' never connects to a database. Please check it before anyone runs it.
'==============================================================

' ---- Settings ----
Private Const NAME_OPEN As String = "["
Private Const NAME_CLOSE As String = "]"
Private Const TEXT_PREFIX As String = "N" ' N'...' for SQL Server; use "" for MySQL and others

Private Const MOD_NAME As String = "mod_SQL_Insert_Text"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Make_SQL_Insert()
    Dim prevScreen As Boolean, prevEvents As Boolean, prevAlerts As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Run_Make_SQL_Insert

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

Private Sub Run_Make_SQL_Insert()
    Dim rg As Range, t As String, c As Long, r As Long, cols As String, s As String, v As Variant, n As Long, er As Long, p As String, h As String, seen As Object, all_ As Long
    If TypeName(Selection) <> "Range" Then Fail "Select the table with its header row first."
    If Selection.Areas.Count > 1 Then Fail "Select one block of cells."
    Set rg = Selection
    If rg.Cells.Count = 1 Then Set rg = rg.CurrentRegion
    Set rg = Intersect(rg, ActiveSheet.UsedRange)
    If rg Is Nothing Then Fail "The selection is empty."
    If rg.Rows.Count < 2 Then Fail "There is no data row."
    t = Ask("Table name (for example dbo.Customer):")
    If Len(t) = 0 Or t Like "*[!A-Za-z0-9_.]*" Then Fail "Use only letters, numbers, _ and . in the table name."
    Set seen = Dict()
    For c = 1 To rg.Columns.Count
        h = Txt(rg.Cells(1, c).Value)
        If Len(h) = 0 Then Fail "Column " & c & " has no header."
        If seen.Exists(h) Then Fail "Header """ & h & """ appears twice."
        seen(h) = 1
        cols = cols & IIf(c > 1, ", ", "") & NAME_OPEN & Replace(h, NAME_CLOSE, NAME_CLOSE & NAME_CLOSE) & NAME_CLOSE
    Next c
    Dim out() As String
    ReDim out(1 To rg.Rows.Count)
    For r = 2 To rg.Rows.Count
        If Not rg.Rows(r).Hidden And WorksheetFunction.CountA(rg.Rows(r)) > 0 Then
            s = ""
            For c = 1 To rg.Columns.Count
                v = rg.Cells(r, c).Value
                If IsError(v) Then er = er + 1
                s = s & IIf(c > 1, ", ", "") & Lit(v)
            Next c
            n = n + 1
            out(n) = "INSERT INTO " & t & " (" & cols & ") VALUES (" & s & ");"
        End If
    Next r
    If n = 0 Then Fail "There is no visible data row."
    ReDim Preserve out(1 To n)
    p = FreePath(OutFolder() & SafeName(t) & " insert " & Format$(Date, "yyyy-mm-dd") & ".sql")
    WriteText p, Join(out, vbCrLf) & vbCrLf
    Say n & " INSERT line(s) saved to" & vbCrLf & p & IIf(er > 0, vbCrLf & er & " Excel error(s) were written as NULL.", "")
End Sub

Private Function Lit(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then
        Lit = "NULL"
    ElseIf VarType(v) = vbDate Then
        Lit = "'" & Format$(v, IIf(CDbl(v) = Int(CDbl(v)), "yyyy-mm-dd", "yyyy-mm-dd hh:nn:ss")) & "'"
    ElseIf VarType(v) = vbBoolean Then
        Lit = IIf(v, "1", "0")
    ElseIf VarType(v) = vbString Then
        If Len(v) = 0 Then Lit = "NULL" Else Lit = TEXT_PREFIX & "'" & Replace(v, "'", "''") & "'"
    Else
        Lit = Trim$(Str$(v))
        If Left$(Lit, 1) = "." Then Lit = "0" & Lit
        If Left$(Lit, 2) = "-." Then Lit = "-0" & Mid$(Lit, 2)
    End If
End Function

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
