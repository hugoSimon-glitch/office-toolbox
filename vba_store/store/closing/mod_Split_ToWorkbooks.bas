Attribute VB_Name = "mod_Split_ToWorkbooks"
' @Title: 按供應商拆分 AP 明細並另存獨立 xlsx
' @Category: closing
' @App: Excel
' @Macro: Split_To_Workbooks
' @Summary: 唔單止拆分成工作表，而係直接按 Vendor 另存為獨立 .xlsx 檔案（附當日日期），方便直接寄俾 Vendor 對數。
' @Covers: sug-005, vba_xl_01
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Split_ToWorkbooks  (covers sug-005, vba_xl_01)
' Split the ActiveSheet by the values in one column and save each
' group as its own .xlsx file in a folder you pick.
'   Row 1 = header (copied to every file), data from row 2.
'   You are asked for the column letter (default SPLIT_COL_DEFAULT).
'   File name = <value>_<yyyymmdd>.xlsx, illegal characters removed.
'   Existing files with the same name are overwritten.
' Uses AutoFilter + copy visible cells, so formats are kept and
' formulas become values in the new files.
'==============================================================

Private Const SPLIT_COL_DEFAULT As String = "A"
Private Const HEADER_ROW As Long = 1

Public Sub Split_To_Workbooks()
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim prevAlerts As Boolean
    Dim prevCalc As XlCalculation
    Dim ws As Worksheet
    Dim colLetter As String
    Dim splitCol As Long
    Dim lastRow As Long
    Dim lastCol As Long
    Dim dataRng As Range
    Dim keys As Object
    Dim r As Long
    Dim k As Variant
    Dim folder As String
    Dim wbNew As Workbook
    Dim fName As String
    Dim nFiles As Long
    Dim hadFilter As Boolean

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    prevCalc = Application.Calculation

    On Error GoTo ErrHandler

    Set ws = ActiveSheet
    colLetter = InputBox("Split by which column letter?", "mod_Split_ToWorkbooks", SPLIT_COL_DEFAULT)
    If Len(Trim$(colLetter)) = 0 Then GoTo CleanExit
    splitCol = ws.Range(Trim$(colLetter) & "1").Column

    folder = PickFolder()
    If Len(folder) = 0 Then GoTo CleanExit

    lastRow = ws.Cells(ws.Rows.Count, splitCol).End(xlUp).Row
    lastCol = ws.Cells(HEADER_ROW, ws.Columns.Count).End(xlToLeft).Column
    If lastRow <= HEADER_ROW Then
        MsgBox "No data under the header row.", vbExclamation, "mod_Split_ToWorkbooks"
        GoTo CleanExit
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

    Set keys = CreateObject("Scripting.Dictionary")
    keys.CompareMode = vbTextCompare
    For r = HEADER_ROW + 1 To lastRow
        k = ws.Cells(r, splitCol).Text
        If Len(Trim$(k)) > 0 Then
            If Not keys.Exists(k) Then keys.Add k, 1
        End If
    Next r

    hadFilter = ws.AutoFilterMode
    If hadFilter Then ws.AutoFilterMode = False
    Set dataRng = ws.Range(ws.Cells(HEADER_ROW, 1), ws.Cells(lastRow, lastCol))

    For Each k In keys.Keys
        dataRng.AutoFilter Field:=splitCol, Criteria1:="=" & k
        Set wbNew = Workbooks.Add(xlWBATWorksheet)
        dataRng.SpecialCells(xlCellTypeVisible).Copy
        wbNew.Worksheets(1).Range("A1").PasteSpecial xlPasteColumnWidths
        wbNew.Worksheets(1).Range("A1").PasteSpecial xlPasteValuesAndNumberFormats
        wbNew.Worksheets(1).Range("A1").PasteSpecial xlPasteFormats
        Application.CutCopyMode = False
        wbNew.Worksheets(1).Name = Left$(CleanName(CStr(k)), 31)
        wbNew.Worksheets(1).Range("A1").Select
        fName = folder & Application.PathSeparator & CleanName(CStr(k)) & "_" & Format(Date, "yyyymmdd") & ".xlsx"
        wbNew.SaveAs Filename:=fName, FileFormat:=xlOpenXMLWorkbook
        wbNew.Close SaveChanges:=False
        Set wbNew = Nothing
        nFiles = nFiles + 1
    Next k

    ws.AutoFilterMode = False
    ws.Activate

    MsgBox nFiles & " file(s) saved to:" & vbCrLf & folder, vbInformation, "mod_Split_ToWorkbooks"

CleanExit:
    On Error Resume Next
    If Not wbNew Is Nothing Then wbNew.Close SaveChanges:=False
    If Not ws Is Nothing Then
        If ws.AutoFilterMode And Not hadFilter Then ws.AutoFilterMode = False
    End If
    Application.CutCopyMode = False
    Application.Calculation = prevCalc
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Split_ToWorkbooks"
    Resume CleanExit
End Sub

Private Function PickFolder() As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Choose the output folder"
        If .Show = -1 Then PickFolder = .SelectedItems(1)
    End With
End Function

' Remove characters that are not allowed in file / sheet names.
Private Function CleanName(ByVal s As String) As String
    Dim bad As Variant
    Dim i As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|", "[", "]", vbTab, vbCr, vbLf)
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, bad(i), "_")
    Next i
    s = Trim$(s)
    Do While Right$(s, 1) = "."
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) = 0 Then s = "Blank"
    If Len(s) > 100 Then s = Left$(s, 100)
    CleanName = s
End Function