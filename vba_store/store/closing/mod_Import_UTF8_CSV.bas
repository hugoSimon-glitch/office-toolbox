Attribute VB_Name = "mod_Import_UTF8_CSV"
' @Title: CSV / 文字檔批次轉 Excel (UTF-8 安全)
' @Category: closing
' @App: Excel
' @Macro: Import_UTF8_CSV / Batch_CSV_To_XLSX
' @Summary: 解決中文公司名 CSV 直接用 Excel 雙擊會變亂碼嘅問題，用 UTF-8 安全讀入並自動轉存為 .xlsx。
' @Covers: sug-008, vba_xl_02
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Import_UTF8_CSV  (covers sug-008, vba_xl_02)
' Read CSV files as UTF-8 (Chinese names stay readable) and keep
' leading zeros, instead of double-clicking the CSV in Excel.
'   Import_UTF8_CSV       : pick one CSV -> new sheet in this workbook
'   Batch_CSV_To_XLSX     : pick a folder -> every *.csv saved as .xlsx
'                           in sub-folder "xlsx" (same file name)
' Rules when writing cells:
'   - text with a leading zero (e.g. 00123), or longer than 15 digits,
'     stays as text (no scientific notation, no lost zeros)
'   - plain numbers like -1234.56 become numbers (dot = decimal point,
'     independent of the PC's regional setting)
'   - everything else stays as text (dates are NOT auto-converted;
'     use mod_Fix_BankDates afterwards)
' Handles quoted fields, commas / line breaks inside quotes, "" escapes.
'==============================================================

Private Const DELIM As String = ","
Private Const OUT_SUBFOLDER As String = "xlsx"

Public Sub Import_UTF8_CSV()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevCalc As XlCalculation
    Dim f As Variant
    Dim ws As Worksheet
    Dim nRows As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    f = Application.GetOpenFilename("CSV / text files (*.csv;*.txt),*.csv;*.txt", , "Choose a UTF-8 CSV")
    If VarType(f) = vbBoolean Then GoTo CleanExit

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
    On Error Resume Next
    ws.Name = Left$(SafeSheetName(BaseName(CStr(f))), 31)
    On Error GoTo ErrHandler

    nRows = WriteCsvToSheet(CStr(f), ws)
    ws.Activate
    MsgBox nRows & " row(s) imported into sheet '" & ws.Name & "'.", vbInformation, "mod_Import_UTF8_CSV"

CleanExit:
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Import_UTF8_CSV"
    Resume CleanExit
End Sub

Public Sub Batch_CSV_To_XLSX()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    Dim prevCalc As XlCalculation
    Dim folder As String
    Dim outFolder As String
    Dim f As String
    Dim wb As Workbook
    Dim nFiles As Long

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Choose the folder that holds the CSV files"
        If .Show <> -1 Then GoTo CleanExit
        folder = .SelectedItems(1)
    End With

    outFolder = folder & Application.PathSeparator & OUT_SUBFOLDER
    If Len(Dir(outFolder, vbDirectory)) = 0 Then MkDir outFolder

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    f = Dir(folder & Application.PathSeparator & "*.csv")
    Do While Len(f) > 0
        Set wb = Workbooks.Add(xlWBATWorksheet)
        On Error Resume Next
        wb.Worksheets(1).Name = Left$(SafeSheetName(BaseName(f)), 31)
        On Error GoTo ErrHandler
        WriteCsvToSheet folder & Application.PathSeparator & f, wb.Worksheets(1)
        wb.SaveAs Filename:=outFolder & Application.PathSeparator & BaseName(f) & ".xlsx", FileFormat:=xlOpenXMLWorkbook
        wb.Close SaveChanges:=False
        Set wb = Nothing
        nFiles = nFiles + 1
        f = Dir()
    Loop

    MsgBox nFiles & " CSV file(s) converted into:" & vbCrLf & outFolder, vbInformation, "mod_Import_UTF8_CSV"

CleanExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.Calculation = prevCalc
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Import_UTF8_CSV"
    Resume CleanExit
End Sub

' Parse the file and write it to ws starting at A1. Returns row count.
Private Function WriteCsvToSheet(ByVal path As String, ByVal ws As Worksheet) As Long
    Dim txt As String
    Dim rows As Collection
    Dim maxCols As Long
    Dim arr() As Variant
    Dim r As Long
    Dim c As Long
    Dim fields As Variant
    Dim v As String

    txt = ReadUtf8(path)
    Set rows = ParseCsv(txt, maxCols)
    If rows.Count = 0 Or maxCols = 0 Then Exit Function

    ReDim arr(1 To rows.Count, 1 To maxCols)
    For r = 1 To rows.Count
        fields = rows(r)
        For c = 0 To UBound(fields)
            v = fields(c)
            If IsPlainNumber(v) Then
                arr(r, c + 1) = Val(v)
            ElseIf Len(v) > 0 Then
                ' leading apostrophe = store as text (keeps 00123, stops
                ' "=..." being read as a formula, stops date guessing)
                arr(r, c + 1) = "'" & v
            End If
        Next c
    Next r

    ws.Range("A1").Resize(rows.Count, maxCols).Value = arr
    ws.Rows(1).Font.Bold = True
    ws.Columns.AutoFit
    WriteCsvToSheet = rows.Count
End Function

Private Function ReadUtf8(ByVal path As String) As String
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2              ' adTypeText
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile path
    ReadUtf8 = stm.ReadText(-1)
    stm.Close
    If Len(ReadUtf8) > 0 Then
        If AscW(Left$(ReadUtf8, 1)) = &HFEFF Then ReadUtf8 = Mid$(ReadUtf8, 2)
    End If
End Function

' RFC-4180 style parser. Each item of the returned Collection is a
' zero-based String array (one row).
Private Function ParseCsv(ByVal txt As String, ByRef maxCols As Long) As Collection
    Dim rows As New Collection
    Dim fields() As String
    Dim nF As Long
    Dim cur As String
    Dim i As Long
    Dim n As Long
    Dim ch As String
    Dim inQ As Boolean

    n = Len(txt)
    ReDim fields(0 To 15)
    nF = 0
    i = 1
    Do While i <= n
        ch = Mid$(txt, i, 1)
        If inQ Then
            If ch = """" Then
                If i < n And Mid$(txt, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                cur = cur & ch
            End If
        Else
            Select Case ch
                Case """"
                    inQ = True
                Case DELIM
                    AddField fields, nF, cur
                    cur = vbNullString
                Case vbCr, vbLf
                    If ch = vbCr And i < n Then
                        If Mid$(txt, i + 1, 1) = vbLf Then i = i + 1
                    End If
                    AddField fields, nF, cur
                    cur = vbNullString
                    AddRow rows, fields, nF, maxCols
                Case Else
                    cur = cur & ch
            End Select
        End If
        i = i + 1
    Loop
    If nF > 0 Or Len(cur) > 0 Then
        AddField fields, nF, cur
        AddRow rows, fields, nF, maxCols
    End If
    Set ParseCsv = rows
End Function

Private Sub AddField(ByRef fields() As String, ByRef nF As Long, ByVal v As String)
    If nF > UBound(fields) Then ReDim Preserve fields(0 To UBound(fields) * 2 + 1)
    fields(nF) = v
    nF = nF + 1
End Sub

Private Sub AddRow(ByVal rows As Collection, ByRef fields() As String, ByRef nF As Long, ByRef maxCols As Long)
    Dim rowArr() As String
    Dim j As Long
    If nF = 1 And Len(fields(0)) = 0 Then      ' skip blank lines
        nF = 0
        Exit Sub
    End If
    ReDim rowArr(0 To nF - 1)
    For j = 0 To nF - 1
        rowArr(j) = fields(j)
    Next j
    rows.Add rowArr
    If nF > maxCols Then maxCols = nF
    nF = 0
End Sub

' True for -123, 123.45, .5 ; False for 00123, 1,234, 1E5, >15 digits
Private Function IsPlainNumber(ByVal s As String) As Boolean
    Dim t As String
    Dim i As Long
    Dim dots As Long
    Dim digits As Long
    Dim ch As String

    t = Trim$(s)
    If Len(t) = 0 Then Exit Function
    If Left$(t, 1) = "-" Then t = Mid$(t, 2)
    If Len(t) = 0 Then Exit Function
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch = "." Then
            dots = dots + 1
        ElseIf ch >= "0" And ch <= "9" Then
            digits = digits + 1
        Else
            Exit Function
        End If
    Next i
    If dots > 1 Or digits = 0 Or digits > 15 Then Exit Function
    If Len(t) > 1 And Left$(t, 1) = "0" And Mid$(t, 2, 1) <> "." Then Exit Function
    IsPlainNumber = True
End Function

Private Function BaseName(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, Application.PathSeparator)
    If p > 0 Then path = Mid$(path, p + 1)
    p = InStrRev(path, ".")
    If p > 0 Then path = Left$(path, p - 1)
    BaseName = path
End Function

Private Function SafeSheetName(ByVal s As String) As String
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", ":", "*", "?", "[", "]")
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, bad(i), "_")
    Next i
    If Len(s) = 0 Then s = "CSV"
    SafeSheetName = s
End Function