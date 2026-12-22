Attribute VB_Name = "mod_Change_Case"
' @Title: 一鍵批量轉成純大寫 / 首字大寫 / 小寫
' @Covers: vba2_xl_03
' @Summary: 快速統一公司名、供應商名或編碼大小寫格式。
' @Category: cleaning
' @App: Excel
' @Macro: Make_Upper / Make_Proper / Make_Lower
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Select cells, then run one of:
'   Make_Upper   ABC TRADING LIMITED
'   Make_Proper  Abc Trading (HK) Limited  (words listed in
'                KEEP_UPPER, such as HK, PRC, USD, HKD, MPF, CPA,
'                stay in capitals)
'   Make_Lower   abc trading limited
' Formulas, numbers, dates and blanks are left alone; only text
' constants change. Chinese text is not affected.
'==============================================================

' ---- Settings ----
Private Const KEEP_UPPER As String = "HK,PRC,USD,HKD,RMB,MPF,CPA,HKICPA,IT,HR,VAT,UK,US,PO,GRN,II,III,IV"

Public Sub Make_Upper()
    ChangeCase 1
End Sub

Public Sub Make_Proper()
    ChangeCase 2
End Sub

Public Sub Make_Lower()
    ChangeCase 3
End Sub

Private Sub ChangeCase(ByVal how As Long)
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim rng As Range, c As Range
    Dim n As Long
    Dim s As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then GoTo CleanExit
    On Error Resume Next
    Set rng = Selection.SpecialCells(xlCellTypeConstants, xlTextValues)
    On Error GoTo ErrHandler
    If rng Is Nothing Then
        MsgBox "No text cells in the selection.", vbInformation, "mod_Change_Case"
        GoTo CleanExit
    End If
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    For Each c In rng.Cells
        s = CStr(c.Value)
        Select Case how
            Case 1: s = UCase$(s)
            Case 2: s = ProperKeep(s)
            Case 3: s = LCase$(s)
        End Select
        If s <> CStr(c.Value) Then
            c.Value = s
            n = n + 1
        End If
    Next c
    MsgBox n & " cell(s) changed.", vbInformation, "mod_Change_Case"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Change_Case"
    Resume CleanExit
End Sub

Private Function ProperKeep(ByVal s As String) As String
    Dim w As Variant
    Dim parts() As String
    Dim i As Long
    s = Application.WorksheetFunction.Proper(s)
    parts = Split(s, " ")
    For i = 0 To UBound(parts)
        For Each w In Split(KEEP_UPPER, ",")
            If StrComp(StripPunct(parts(i)), w, vbTextCompare) = 0 Then
                parts(i) = Replace(parts(i), StripPunct(parts(i)), UCase$(w), , , vbTextCompare)
            End If
        Next w
    Next i
    ProperKeep = Join(parts, " ")
End Function

Private Function StripPunct(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Za-z0-9]" Then StripPunct = StripPunct & ch
    Next i
End Function