Attribute VB_Name = "mod_Split_ByColumn"
' @Title: 按指定欄位自動拆分工作表 (如 Department / Vendor)
' @Category: files
' @Summary: 讀取指定欄位嘅所有唯一值，為每個值建立一張獨立工作表並複製標題同對應資料列（自動清理非法工作表字元）。
' @Tags: Split, 拆分, Department, Vendor, AutoFilter
' @Status: ready
' @Updated: 2026-12-20
Option Explicit

Public Sub Split_Sheet_By_Column()
    Dim wsSrc As Worksheet, wsNew As Worksheet
    Dim wb As Workbook
    Dim colInput As String, keyCol As Long
    Dim lastRow As Long, lastCol As Long, i As Long
    Dim dict As Object, keyVal As Variant
    Dim cleanName As String
    Dim prevScreen As Boolean, prevCalc As XlCalculation

    colInput = InputBox("請輸入要用嚟拆分嘅欄位字母（例如 A、B、C）：", "按欄位拆分工作表", "A")
    If Len(Trim$(colInput)) = 0 Then Exit Sub

    On Error GoTo ErrHandler
    Set wb = ActiveWorkbook
    Set wsSrc = ActiveSheet
    keyCol = wsSrc.Columns(UCase$(Trim$(colInput))).Column

    lastRow = wsSrc.Cells(wsSrc.Rows.Count, keyCol).End(xlUp).Row
    lastCol = wsSrc.Cells(1, wsSrc.Columns.Count).End(xlToLeft).Column

    If lastRow < 2 Then
        MsgBox "找不到資料列。", vbExclamation, "Split Sheet"
        Exit Sub
    End If

    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    For i = 2 To lastRow
        Dim rawKey As String
        rawKey = Trim$(wsSrc.Cells(i, keyCol).Value & "")
        If Len(rawKey) = 0 Then rawKey = "BLANK"
        If Not dict.Exists(rawKey) Then dict.Add rawKey, True
    Next i

    If wsSrc.AutoFilterMode Then wsSrc.AutoFilterMode = False

    For Each keyVal In dict.Keys
        cleanName = SanitizeSheetName(CStr(keyVal))
        On Error Resume Next
        Application.DisplayAlerts = False
        wb.Worksheets(cleanName).Delete
        Application.DisplayAlerts = True
        On Error GoTo ErrHandler

        Set wsNew = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wsNew.Name = cleanName

        wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastRow, lastCol)).AutoFilter Field:=keyCol, Criteria1:=CStr(keyVal)
        wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(lastRow, lastCol)).SpecialCells(xlCellTypeVisible).Copy Destination:=wsNew.Cells(1, 1)
        wsNew.Columns.AutoFit
    Next keyVal

    wsSrc.AutoFilterMode = False
    wsSrc.Activate
    MsgBox "拆分完成！共建立 " & dict.Count & " 張工作表。", vbInformation, "Split Sheet"

CleanExit:
    Application.CutCopyMode = False
    Application.DisplayAlerts = True
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "拆分失敗 (Error " & Err.Number & "): " & Err.Description, vbCritical, "Split Error"
    Resume CleanExit
End Sub

Private Function SanitizeSheetName(ByVal s As String) As String
    Dim badChars As Variant, ch As Variant
    badChars = Array("\", "/", "?", "*", "[", "]", ":")
    For Each ch In badChars
        s = Replace$(s, CStr(ch), "_")
    Next ch
    If Len(s) > 31 Then s = Left$(s, 31)
    If Len(Trim$(s)) = 0 Then s = "Sheet_Blank"
    SanitizeSheetName = s
End Function
