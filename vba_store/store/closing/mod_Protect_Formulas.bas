Attribute VB_Name = "mod_Protect_Formulas"
' @Title: 一鍵鎖定公式格並只開放輸入格
' @Category: closing
' @App: Excel
' @Macro: Protect_Formulas_ActiveSheet / Protect_Formulas_AllSheets / Unprotect_All_Sheets
' @Summary: 自動保護含公式儲存格，防同事誤刪重要公式。
' @Covers: vba_xl_12
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' mod_Protect_Formulas  (covers vba_xl_12)
' Lock formula cells and leave input cells open, then protect.
'   Protect_Formulas_ActiveSheet : active sheet only
'   Protect_Formulas_AllSheets   : every visible worksheet
'   Unprotect_All_Sheets         : remove protection again
' For each sheet: all cells unlocked -> formula cells locked (and
' shaded light grey if SHADE_FORMULAS) -> sheet protected with the
' password you type (blank = no password). Users can still select
' cells, format columns, sort and use AutoFilter.
' Excel sheet protection stops mistakes, not determined people.
' Keep the password somewhere safe - Excel cannot recover it.
'==============================================================

Private Const SHADE_FORMULAS As Boolean = False
Private Const CLR_FORMULA As Long = 15921906   ' RGB(242,242,242)

Public Sub Protect_Formulas_ActiveSheet()
    RunProtect False
End Sub

Public Sub Protect_Formulas_AllSheets()
    RunProtect True
End Sub

Public Sub Unprotect_All_Sheets()
    Dim pwd As String
    Dim ws As Worksheet
    Dim n As Long
    Dim fails As String

    On Error GoTo ErrHandler
    pwd = InputBox("Password (blank if none):", "mod_Protect_Formulas")
    For Each ws In ActiveWorkbook.Worksheets
        If ws.ProtectContents Then
            On Error Resume Next
            ws.Unprotect Password:=pwd
            If Err.Number <> 0 Then
                fails = fails & vbCrLf & "  " & ws.Name
                Err.Clear
            Else
                n = n + 1
            End If
            On Error GoTo ErrHandler
        End If
    Next ws
    MsgBox n & " sheet(s) unprotected." & IIf(Len(fails) > 0, vbCrLf & "Wrong password for:" & fails, ""), _
           vbInformation, "mod_Protect_Formulas"
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Protect_Formulas"
End Sub

Private Sub RunProtect(ByVal allSheets As Boolean)
    Dim prevScreen As Boolean
    Dim prevEvents As Boolean
    Dim pwd As String
    Dim ws As Worksheet
    Dim n As Long
    Dim nF As Long
    Dim skipped As String

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents

    On Error GoTo ErrHandler

    pwd = InputBox("Protection password (blank = no password):", "mod_Protect_Formulas")
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    If allSheets Then
        For Each ws In ActiveWorkbook.Worksheets
            If ws.Visible = xlSheetVisible Then
                If ws.ProtectContents Then
                    skipped = skipped & vbCrLf & "  " & ws.Name
                Else
                    nF = nF + ProtectOne(ws, pwd)
                    n = n + 1
                End If
            End If
        Next ws
    Else
        If ActiveSheet.ProtectContents Then
            MsgBox "This sheet is already protected. Unprotect it first.", vbExclamation, "mod_Protect_Formulas"
            GoTo CleanExit
        End If
        nF = ProtectOne(ActiveSheet, pwd)
        n = 1
    End If

    MsgBox n & " sheet(s) protected, " & nF & " formula cell(s) locked." & _
           IIf(Len(skipped) > 0, vbCrLf & "Already protected (skipped):" & skipped, ""), _
           vbInformation, "mod_Protect_Formulas"

CleanExit:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Protect_Formulas"
    Resume CleanExit
End Sub

Private Function ProtectOne(ByVal ws As Worksheet, ByVal pwd As String) As Long
    Dim f As Range
    ws.Cells.Locked = False
    On Error Resume Next
    Set f = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0
    If Not f Is Nothing Then
        f.Locked = True
        If SHADE_FORMULAS Then f.Interior.Color = CLR_FORMULA
        ProtectOne = f.Cells.Count
    End If
    ws.Protect Password:=pwd, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
               AllowFormattingColumns:=True, AllowFormattingRows:=True, _
               AllowSorting:=True, AllowFiltering:=True
    ws.EnableSelection = xlNoRestrictions
End Function