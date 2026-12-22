Attribute VB_Name = "mod_Protect_Form"
' @Title: Word 保護文件並鎖定只允許填表單
' @Covers: vba2_wd_08
' @Summary: 保護標準申請表或確認書版面免被對方改亂。
' @Category: export
' @App: Word
' @Macro: Protect_For_Forms / Unprotect_Document
' @Updated: 2026-12-20
Option Explicit

'==============================================================
' Protect_For_Forms: locks the active document so the reader can
'   only fill in form fields (legacy form fields and content
'   controls such as text boxes, drop-downs, check boxes and date
'   pickers). Everything else cannot be edited.
'   You are asked for an optional password (leave blank for none;
'   without a password anyone can switch protection off in
'   Review > Restrict Editing, so it prevents accidents, not
'   determined changes). The password is not stored anywhere by
'   this macro: keep it somewhere safe yourself.
'   Sections listed in UNPROTECTED_SECTIONS (e.g. "3" or "3,4")
'   stay freely editable (legacy form protection only).
' Unprotect_Document: asks for the password and removes protection.
' Save the file after running either macro.
'==============================================================

' ---- Settings ----
Private Const UNPROTECTED_SECTIONS As String = ""

Public Sub Protect_For_Forms()
    Dim doc As Document
    Dim pw As String
    Dim s As Variant
    On Error GoTo ErrHandler
    Set doc = ActiveDocument
    If doc.ProtectionType <> wdNoProtection Then
        MsgBox "This document is already protected. Run Unprotect_Document first.", vbExclamation, "mod_Protect_Form"
        Exit Sub
    End If
    If doc.FormFields.Count = 0 And doc.ContentControls.Count = 0 Then
        If MsgBox("No form fields or content controls found. Protect anyway?", vbYesNo + vbQuestion, "mod_Protect_Form") <> vbYes Then Exit Sub
    End If
    pw = InputBox("Password (optional, leave blank for none):", "mod_Protect_Form")
    If Len(UNPROTECTED_SECTIONS) > 0 Then
        For Each s In Split(UNPROTECTED_SECTIONS, ",")
            If IsNumeric(s) Then
                If CLng(s) >= 1 And CLng(s) <= doc.Sections.Count Then doc.Sections(CLng(s)).ProtectedForForms = False
            End If
        Next s
    End If
    doc.Protect Type:=wdAllowOnlyFormFields, NoReset:=True, Password:=pw
    MsgBox "Protected: only form fields can be filled in." & IIf(Len(pw) = 0, vbCrLf & "No password was set.", ""), _
           vbInformation, "mod_Protect_Form"
    Exit Sub
ErrHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbCritical, "mod_Protect_Form"
End Sub

Public Sub Unprotect_Document()
    Dim pw As String
    On Error GoTo ErrHandler
    If ActiveDocument.ProtectionType = wdNoProtection Then
        MsgBox "The document is not protected.", vbInformation, "mod_Protect_Form"
        Exit Sub
    End If
    pw = InputBox("Password (leave blank if none):", "mod_Protect_Form")
    ActiveDocument.Unprotect Password:=pw
    MsgBox "Protection removed.", vbInformation, "mod_Protect_Form"
    Exit Sub
ErrHandler:
    MsgBox "Could not unprotect: " & Err.Description, vbCritical, "mod_Protect_Form"
End Sub