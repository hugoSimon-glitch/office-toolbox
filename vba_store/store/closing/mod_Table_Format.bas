Attribute VB_Name = "mod_Table_Format"
' @Title: Word 內所有表格自動統一字體與邊框
' @Category: closing
' @App: Word
' @Macro: Format_All_Tables
' @Summary: 一鍵將長報告入面所有 Table 設成相同字體、行距同邊框。
' @Covers: vba_wd_04
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Table_Format  (covers vba_wd_04)   *** WORD module ***
' Give every table in the active document the same look:
'   font TBL_FONT / TBL_SIZE, single line spacing, 0 pt before /
'   2 pt after, thin black borders, first row = bold header with
'   light grey shading that repeats on each page, width 100% of page,
'   rows not split across pages.
'   Cells whose text looks like a number (1,234.56 / (1,234.56) / -5 / 12%)
'   are right-aligned when RIGHT_ALIGN_NUMBERS = True.
'   Nested tables are included.
'==============================================================

Private Const TBL_FONT As String = "Arial"
Private Const TBL_SIZE As Single = 9
Private Const RIGHT_ALIGN_NUMBERS As Boolean = True
Private Const HEADER_SHADE As Long = 14277081      ' RGB(217,217,217)

Public Sub Format_All_Tables()
    Dim prevScreen As Boolean
    Dim tbl As Table
    Dim n As Long

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    If Documents.Count = 0 Then Exit Sub
    Application.ScreenUpdating = False

    For Each tbl In ActiveDocument.Tables
        n = n + FormatOne(tbl)
    Next tbl

    MsgBox n & " table(s) formatted.", vbInformation, "mod_Table_Format"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Table_Format"
    Resume CleanExit
End Sub

Private Function FormatOne(ByVal tbl As Table) As Long
    Dim c As Cell
    Dim t As Table
    Dim txt As String

    With tbl
        .Range.Font.Name = TBL_FONT
        .Range.Font.Size = TBL_SIZE
        With .Range.ParagraphFormat
            .LineSpacingRule = wdLineSpaceSingle
            .SpaceBefore = 0
            .SpaceAfter = 2
        End With
        .Borders.Enable = True
        .Borders.InsideLineStyle = wdLineStyleSingle
        .Borders.OutsideLineStyle = wdLineStyleSingle
        .Borders.InsideColor = wdColorBlack
        .Borders.OutsideColor = wdColorBlack
        .PreferredWidthType = wdPreferredWidthPercent
        .PreferredWidth = 100
        .Rows.AllowBreakAcrossPages = False
    End With

    On Error Resume Next            ' tables with merged cells reject some row settings
    tbl.Rows(1).HeadingFormat = True
    tbl.Rows(1).Range.Font.Bold = True
    tbl.Rows(1).Shading.BackgroundPatternColor = HEADER_SHADE
    On Error GoTo 0

    If RIGHT_ALIGN_NUMBERS Then
        For Each c In tbl.Range.Cells
            If c.RowIndex > 1 Then
                txt = CellText(c)
                If LooksNumeric(txt) Then c.Range.ParagraphFormat.Alignment = wdAlignParagraphRight
            End If
        Next c
    End If

    FormatOne = 1
    For Each t In tbl.Tables
        FormatOne = FormatOne + FormatOne(t)
    Next t
End Function

Private Function CellText(ByVal c As Cell) As String
    Dim s As String
    s = c.Range.Text
    If Len(s) >= 2 Then s = Left$(s, Len(s) - 2)     ' drop end-of-cell mark
    CellText = Trim$(Replace(s, ChrW(160), " "))
End Function

Private Function LooksNumeric(ByVal s As String) As Boolean
    Dim t As String
    t = s
    If Len(t) = 0 Then Exit Function
    t = Replace(t, ",", "")
    t = Replace(t, "$", "")
    t = Replace(t, "HK", "")
    t = Replace(t, "%", "")
    If Left$(t, 1) = "(" And Right$(t, 1) = ")" Then t = Mid$(t, 2, Len(t) - 2)
    t = Trim$(t)
    If t = "-" Then
        LooksNumeric = True
    ElseIf Len(t) > 0 Then
        LooksNumeric = IsNumeric(t) And Not (t Like "*[!0-9.-]*")
    End If
End Function