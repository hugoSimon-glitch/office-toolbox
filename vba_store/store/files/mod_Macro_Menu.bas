Attribute VB_Name = "mod_Macro_Menu"
' @Title: 巨集總選單（右鍵 + Ctrl+Shift+M）
' @Summary: 喺右鍵選單加「My Macros」，自己揀顯示邊啲巨集、改名同分組，唔使再入 Alt+F8 搵。
' @Category: files
' @App: Excel
' @Macro: Macro_Menu_Setup / Macro_Menu_On / Macro_Menu_Off
' @Tags: 右鍵選單, 快捷鍵, 效率
' @Updated: 2026-12-22
Option Explicit

'==============================================================
' Adds "My Macros" to the right-click menu of cells, tables, rows and
' columns, and opens the same menu with Ctrl+Shift+M.
'
' 1. Run Macro_Menu_Setup. It makes the sheet "Macro Menu" in the file that
'    holds this module and lists every macro in that file.
' 2. Column A: type Y to show the macro. Column B: group (makes a submenu,
'    may be empty). Column C: the name to show. Row order = menu order.
' 3. Run Macro_Menu_On after changing the list.
' From then on the menu comes back each time the file is opened.
' Run Macro_Menu_Setup again after adding modules: your own rows are kept.
'
' Keep this module and your other macros in PERSONAL.XLSB to have the menu
' in every file. Listing macros needs "Trust access to the VBA project
' object model"; without it, type the macro names in column D yourself.
' Auto_Open / Auto_Close are used here: a file can have only one of each.
'==============================================================

Private Const MOD_NAME As String = "mod_Macro_Menu"
Private Const SH_MENU As String = "Macro Menu"
Private Const MENU_NAME As String = "My Macros"
Private Const MENU_AT_TOP As Boolean = True
Private Const HOT_KEY As String = "^+m"        ' ^ = Ctrl, + = Shift; "" = no shortcut
Private Const SHOW_ALL_UP_TO As Long = 15      ' first setup: up to this many macros are all marked Y
Private Const MAX_ITEMS As Long = 60
Private Const MENU_TAG As String = "OfficeToolboxMacroMenu"
Private Const POPUP_BAR As String = "OfficeToolboxPopup"
Private Const MENU_BARS As String = "|Cell|List Range Popup|Row|Column|"
Private Const USER_STOP As Long = vbObjectError + 513

Public Sub Macro_Menu_Setup()
    Dim prevScreen As Boolean, prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Run_Setup

CleanExit:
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

Public Sub Macro_Menu_On()
    Dim prevScreen As Boolean, prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    Turn_On
    Say "Right-click a cell and choose " & MENU_NAME & IIf(Len(HOT_KEY) > 0, ", or press Ctrl+Shift+M.", ".")

CleanExit:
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

Public Sub Macro_Menu_Off()
    Dim prevScreen As Boolean, prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    Turn_Off
    Say "The menu is off. Run Macro_Menu_On to bring it back."

CleanExit:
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

Public Sub Macro_Menu_Popup()
    Dim prevScreen As Boolean, prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    On Error GoTo ErrHandler
    Show_Popup

CleanExit:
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

Public Sub Auto_Open()
    ' Runs when the file is opened; stays silent if the menu was never set up
    On Error GoTo Quiet
    If Not MenuSheet() Is Nothing Then Turn_On
Quiet:
End Sub

Public Sub Auto_Close()
    On Error GoTo Quiet
    Turn_Off
Quiet:
End Sub

Public Sub Menu_Window_Changed()
    ' Since Excel 2013 each window has its own right-click menus, so the menu
    ' is added again whenever another window becomes active
    On Error GoTo Quiet
    Clear_Menus
    Add_Menus
Quiet:
End Sub

' ---- Set up the list ----

Private Sub Run_Setup()
    Dim ws As Worksheet, found As Collection, i As Long, r As Long, added As Long, gone As Long, seen As String, firstTime As Boolean, trusted As Boolean, msg As String
    Set ws = MenuSheet()
    firstTime = ws Is Nothing
    If firstTime Then
        If ThisWorkbook.ProtectStructure Then Halt "This file is protected, so the sheet """ & SH_MENU & """ cannot be added."
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = SH_MENU
        Head ws, "Show,Group,Menu name,Macro,Check"
    End If
    Set found = ListMacros(trusted)
    seen = "|"
    For r = 2 To LastRow(ws)
        If Len(CellText(ws, r, 4)) > 0 Then
            seen = seen & LCase$(CellText(ws, r, 4)) & "|"
            If trusted Then
                If InList(found, CellText(ws, r, 4)) Then
                    ws.Cells(r, 5).ClearContents
                Else
                    ws.Cells(r, 5).Value = "MACRO NOT FOUND"
                    gone = gone + 1
                End If
            End If
        End If
    Next r
    r = LastRow(ws)
    For i = 1 To found.Count
        ' A row typed without the module name counts as the same macro
        If InStr(seen, "|" & LCase$(found(i)) & "|") = 0 And InStr(seen, "|" & LCase$(ShortName(found(i))) & "|") = 0 Then
            r = r + 1
            added = added + 1
            If firstTime And found.Count <= SHOW_ALL_UP_TO Then ws.Cells(r, 1).Value = "Y"
            ws.Cells(r, 3).Value = Replace(ShortName(found(i)), "_", " ")
            ws.Cells(r, 4).Value = found(i)
        End If
    Next i
    ws.Range("A:E").Columns.AutoFit
    If ws.Columns(2).ColumnWidth < 16 Then ws.Columns(2).ColumnWidth = 16
    If CountShown() > 0 Then Turn_On
    Application.ScreenUpdating = True
    ShowMenuSheet ws
    If trusted Then
        msg = added & " macro(s) added to the list" & IIf(gone > 0, ", " & gone & " row(s) with a macro that no longer exists", "") & "."
    Else
        msg = "The macros could not be listed. Either type their names in column D, or turn on:" & vbLf & _
              "File > Options > Trust Center > Trust Center Settings > Macro Settings > Trust access to the VBA project object model" & vbLf & "and run Macro_Menu_Setup again."
    End If
    Say msg & vbLf & vbLf & "Type Y in column A for each macro to show, then run Macro_Menu_On and save the file."
End Sub

Private Function ListMacros(ByRef trusted As Boolean) As Collection
    ' Every macro without arguments, as Module.Macro
    Dim out As New Collection, comps As Object, cp As Object, i As Long, nm As String
    Set ListMacros = out
    On Error Resume Next
    Set comps = ThisWorkbook.VBProject.VBComponents
    i = comps.Count
    trusted = (Err.Number = 0 And i > 0)
    On Error GoTo 0
    If Not trusted Then Exit Function
    For Each cp In comps
        If cp.Type = 1 And StrComp(cp.Name, MOD_NAME, vbTextCompare) <> 0 Then
            For i = 1 To cp.CodeModule.CountOfLines
                nm = MacroOnLine(cp.CodeModule.Lines(i, 1))
                If Len(nm) > 0 Then out.Add cp.Name & "." & nm
            Next i
        End If
    Next cp
End Function

Private Function MacroOnLine(ByVal s As String) As String
    ' "Public Sub Abc()" gives Abc; private subs, functions and subs with arguments give ""
    Dim p As Long
    s = Trim$(s)
    If LCase$(Left$(s, 7)) = "public " Then s = Trim$(Mid$(s, 8))
    If LCase$(Left$(s, 4)) <> "sub " Then Exit Function
    p = InStr(s, "(")
    If p = 0 Then Exit Function
    If Left$(Trim$(Mid$(s, p + 1)), 1) <> ")" Then Exit Function
    s = Trim$(Mid$(s, 5, p - 5))
    If InStr("|auto_open|auto_close|menu_window_changed|macro_menu_setup|macro_menu_on|macro_menu_off|macro_menu_popup|", "|" & LCase$(s) & "|") > 0 Then Exit Function
    MacroOnLine = s
End Function

Private Sub ShowMenuSheet(ByVal ws As Worksheet)
    ' PERSONAL.XLSB is hidden: show it so the list can be filled in
    If ThisWorkbook.Windows.Count > 0 Then ThisWorkbook.Windows(1).Visible = True
    If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
    Application.Goto ws.Range("A2"), True
End Sub

' ---- Build the menu ----

Private Sub Turn_On()
    If MenuSheet() Is Nothing Then Halt "Run Macro_Menu_Setup first."
    If CountShown() = 0 Then Halt "No macro is marked. Type Y in column A of the sheet """ & SH_MENU & """ first."
    Clear_Menus
    Add_Menus
    Application.OnWindow = Here("Menu_Window_Changed")
    If Len(HOT_KEY) > 0 Then Application.OnKey HOT_KEY, Here("Macro_Menu_Popup")
    If UCase$(Left$(ThisWorkbook.Name, 9)) = "PERSONAL." Then
        If ThisWorkbook.Windows.Count > 0 Then ThisWorkbook.Windows(1).Visible = False
    End If
End Sub

Private Sub Turn_Off()
    Clear_Menus
    Application.OnWindow = ""
    If Len(HOT_KEY) > 0 Then Application.OnKey HOT_KEY
End Sub

Private Sub Clear_Menus()
    Dim cb As Object, i As Long
    For Each cb In Application.CommandBars
        If InStr(MENU_BARS, "|" & cb.Name & "|") > 0 Then
            For i = cb.Controls.Count To 1 Step -1
                If cb.Controls(i).Tag = MENU_TAG Then cb.Controls(i).Delete
            Next i
        End If
    Next cb
End Sub

Private Sub Add_Menus()
    ' Some names, such as Cell, are used twice: normal view and page break preview
    Dim cb As Object, pop As Object
    For Each cb In Application.CommandBars
        If InStr(MENU_BARS, "|" & cb.Name & "|") > 0 Then
            If MENU_AT_TOP And cb.Controls.Count > 0 Then
                Set pop = cb.Controls.Add(Type:=10, Before:=1, Temporary:=True) ' 10 = submenu
            Else
                Set pop = cb.Controls.Add(Type:=10, Temporary:=True)
            End If
            pop.Caption = MENU_NAME
            pop.Tag = MENU_TAG
            Fill pop.Controls
        End If
    Next cb
End Sub

Private Sub Show_Popup()
    Dim bar As Object
    If CountShown() = 0 Then Halt "Run Macro_Menu_Setup and mark at least one macro with Y."
    On Error Resume Next
    Application.CommandBars(POPUP_BAR).Delete
    On Error GoTo 0
    Set bar = Application.CommandBars.Add(Name:=POPUP_BAR, Position:=5, MenuBar:=False, Temporary:=True) ' 5 = popup
    Fill bar.Controls
    bar.ShowPopup
End Sub

Private Sub Fill(ByVal ctrls As Object)
    Dim ws As Worksheet, r As Long, n As Long, target As Object, b As Object, grp As String, nm As String, mac As String
    Set ws = MenuSheet()
    For r = 2 To LastRow(ws)
        If IsShown(ws, r) And n < MAX_ITEMS Then
            n = n + 1
            mac = CellText(ws, r, 4)
            grp = CellText(ws, r, 2)
            nm = CellText(ws, r, 3)
            If Len(nm) = 0 Then nm = Replace(ShortName(mac), "_", " ")
            If Len(grp) = 0 Then
                Set target = ctrls
            Else
                Set target = GroupMenu(ctrls, grp).Controls
            End If
            Set b = target.Add(Type:=1, Temporary:=True) ' 1 = button
            b.Caption = Replace(nm, "&", "&&")
            b.OnAction = Here(mac)
        End If
    Next r
End Sub

Private Function GroupMenu(ByVal ctrls As Object, ByVal grp As String) As Object
    Dim c As Object
    For Each c In ctrls
        If c.Type = 10 Then
            If StrComp(c.Tag, "grp:" & grp, vbTextCompare) = 0 Then
                Set GroupMenu = c
                Exit Function
            End If
        End If
    Next c
    Set c = ctrls.Add(Type:=10, Temporary:=True)
    c.Caption = Replace(grp, "&", "&&")
    c.Tag = "grp:" & grp
    Set GroupMenu = c
End Function

' ---- Small helpers ----

Private Function MenuSheet() As Worksheet
    Dim w As Worksheet
    For Each w In ThisWorkbook.Worksheets
        If StrComp(w.Name, SH_MENU, vbTextCompare) = 0 Then Set MenuSheet = w
    Next w
End Function

Private Function IsShown(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim s As String
    s = UCase$(CellText(ws, r, 1))
    IsShown = (s = "Y" Or s = "YES" Or s = "X" Or s = "1") And Len(CellText(ws, r, 4)) > 0
End Function

Private Function CountShown() As Long
    Dim ws As Worksheet, r As Long
    Set ws = MenuSheet()
    If ws Is Nothing Then Exit Function
    For r = 2 To LastRow(ws)
        If IsShown(ws, r) Then CountShown = CountShown + 1
    Next r
End Function

Private Function CellText(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    If Not IsError(ws.Cells(r, c).Value) Then CellText = Trim$(CStr(ws.Cells(r, c).Value))
End Function

Private Function ShortName(ByVal s As String) As String
    ShortName = Mid$(s, InStrRev(s, ".") + 1)
End Function

Private Function InList(ByVal found As Collection, ByVal mac As String) As Boolean
    Dim i As Long
    For i = 1 To found.Count
        If StrComp(found(i), mac, vbTextCompare) = 0 Or StrComp(ShortName(found(i)), mac, vbTextCompare) = 0 Then InList = True
    Next i
End Function

Private Function Here(ByVal mac As String) As String
    ' Full macro address, so it also runs while another file is active
    Here = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & mac
End Function

Private Sub Halt(ByVal msg As String)
    Err.Raise USER_STOP, MOD_NAME, msg
End Sub

Private Sub Say(ByVal msg As String)
    MsgBox msg, vbInformation, MOD_NAME
End Sub

Private Sub Head(ByVal ws As Worksheet, ByVal heads As String, Optional ByVal r As Long = 1)
    Dim a As Variant, i As Long
    a = Split(heads, ",")
    For i = 0 To UBound(a)
        ws.Cells(r, i + 1).Value = Trim$(a(i))
    Next i
    With ws.Cells(r, 1).Resize(1, UBound(a) + 1)
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = 7884319
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Function LastRow(ByVal ws As Worksheet) As Long
    Dim c As Range
    Set c = ws.Cells.Find("*", ws.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    LastRow = 1
    If Not c Is Nothing Then LastRow = c.Row
End Function
