Attribute VB_Name = "mod_Sheets_By_Keyword"
' @Title: 批量隱藏或顯示所有含特定字眼工作表
' @Covers: vba2_xl_05
' @Summary: 例如一鍵隱藏所有 `Backup` / `Temp` 分頁，方便交數。
' @Category: export
' @App: Excel
' @Macro: Hide_Sheets_Containing / Show_Sheets_Containing
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Hide_Sheets_Containing: asks for a word (default "Backup") and
'   hides every sheet whose name contains it (not case-sensitive).
'   Several words: separate with commas, e.g. "Backup,Temp,Old".
'   The last visible sheet is never hidden (Excel needs one).
'   VERY_HIDDEN = True hides them so they only come back by macro
'   or the VBA editor.
' Show_Sheets_Containing: shows them again (use * for every sheet).
'==============================================================

' ---- Settings ----
Private Const DEFAULT_WORDS As String = "Backup,Temp"
Private Const VERY_HIDDEN As Boolean = False

Public Sub Hide_Sheets_Containing()
    SetVisibility False
End Sub

Public Sub Show_Sheets_Containing()
    SetVisibility True
End Sub

Private Sub SetVisibility(ByVal makeVisible As Boolean)
    Dim prevScreen As Boolean
    Dim words As Variant
    Dim w As Variant
    Dim sh As Object
    Dim hit As Boolean
    Dim n As Long, visibleCount As Long
    Dim kept As String

    prevScreen = Application.ScreenUpdating
    On Error GoTo ErrHandler

    words = Application.InputBox("Sheet names containing (comma-separated, * = all):", _
                                 IIf(makeVisible, "Show sheets", "Hide sheets"), IIf(makeVisible, "*", DEFAULT_WORDS), Type:=2)
    If VarType(words) = vbBoolean Then GoTo CleanExit
    Application.ScreenUpdating = False
    For Each sh In ActiveWorkbook.Sheets
        If sh.Visible = xlSheetVisible Then visibleCount = visibleCount + 1
    Next sh
    For Each sh In ActiveWorkbook.Sheets
        hit = False
        For Each w In Split(CStr(words), ",")
            w = Trim$(w)
            If w = "*" Then hit = True
            If Len(w) > 0 And InStr(1, sh.Name, w, vbTextCompare) > 0 Then hit = True
        Next w
        If hit Then
            If makeVisible Then
                If sh.Visible <> xlSheetVisible Then
                    sh.Visible = xlSheetVisible
                    n = n + 1
                End If
            ElseIf sh.Visible = xlSheetVisible Then
                If visibleCount > 1 Then
                    sh.Visible = IIf(VERY_HIDDEN, xlSheetVeryHidden, xlSheetHidden)
                    visibleCount = visibleCount - 1
                    n = n + 1
                Else
                    kept = sh.Name
                End If
            End If
        End If
    Next sh
    MsgBox n & " sheet(s) " & IIf(makeVisible, "shown.", "hidden.") & _
           IIf(Len(kept) > 0, vbCrLf & "'" & kept & "' kept visible: a workbook needs one visible sheet.", ""), _
           vbInformation, "mod_Sheets_By_Keyword"

CleanExit:
    Application.ScreenUpdating = prevScreen
    Exit Sub

ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Sheets_By_Keyword"
    Resume CleanExit
End Sub