Attribute VB_Name = "mod_Save_UTF8_CSV"
' @Title: 快速將工作表另存為 UTF-8 CSV
' @Covers: vba2_xl_18
' @Summary: 避免 Excel 預設 ANSI 存檔令中文字變亂碼。
' @Category: export
' @App: Excel
' @Macro: Save_Sheet_As_UTF8_CSV
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Writes the active sheet's used range to a CSV file encoded in
' UTF-8 with BOM, so Chinese text opens correctly in Excel and
' imports correctly into systems. The workbook itself is not
' re-saved or renamed (unlike File > Save As CSV).
' Each cell is written as it is SHOWN (.Text), so dates and
' leading zeros come out as you see them; set USE_VALUES = True to
' write raw values instead (dates as yyyy-mm-dd).
' Fields with commas, quotes or line breaks are quoted.
' You choose the file name; default = <workbook>_<sheet>.csv
' next to the workbook.
'==============================================================

' ---- Settings ----
Private Const USE_VALUES As Boolean = False
Private Const DELIM As String = ","

Public Sub Save_Sheet_As_UTF8_CSV()
    Dim prevScreen As Boolean
    Dim ws As Worksheet
    Dim rng As Range
    Dim fName As Variant
    Dim stm As Object
    Dim r As Long, c As Long
    Dim line As String, v As String
    Dim lastR As Long, lastC As Long
    Dim startPath As String

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler
    Set ws = ActiveSheet
    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
        MsgBox "The sheet is empty.", vbExclamation, "mod_Save_UTF8_CSV"
        GoTo CleanExit
    End If
    lastR = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    lastC = ws.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(lastR, lastC))
    startPath = ActiveWorkbook.Path
    If Len(startPath) = 0 Then startPath = CurDir$
    fName = Application.GetSaveAsFilename(InitialFileName:=startPath & "\" & BaseName(ActiveWorkbook.Name) & "_" & ws.Name & ".csv", _
                                          FileFilter:="CSV UTF-8 (*.csv), *.csv")
    If VarType(fName) = vbBoolean Then GoTo CleanExit
    Application.ScreenUpdating = False

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    For r = 1 To lastR
        line = ""
        For c = 1 To lastC
            If USE_VALUES Then
                If VarType(rng.Cells(r, c).Value) = vbDate Then
                    v = Format$(rng.Cells(r, c).Value, "yyyy-mm-dd")
                ElseIf IsError(rng.Cells(r, c).Value) Then
                    v = rng.Cells(r, c).Text
                Else
                    v = CStr(rng.Cells(r, c).Value)
                End If
            Else
                v = rng.Cells(r, c).Text
            End If
            If InStr(v, DELIM) > 0 Or InStr(v, """") > 0 Or InStr(v, vbLf) > 0 Or InStr(v, vbCr) > 0 Then
                v = """" & Replace(v, """", """""") & """"
            End If
            line = line & IIf(c > 1, DELIM, "") & v
        Next c
        stm.WriteText line & vbCrLf
    Next r
    stm.SaveToFile CStr(fName), 2
    stm.Close
    MsgBox lastR & " row(s) saved to" & vbCrLf & fName, vbInformation, "mod_Save_UTF8_CSV"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Save_UTF8_CSV"
    Resume CleanExit
End Sub

Private Function BaseName(ByVal f As String) As String
    If InStrRev(f, ".") > 0 Then BaseName = Left$(f, InStrRev(f, ".") - 1) Else BaseName = f
End Function