# Full-Screen Startup Logic

## Startup Sequence

When the workbook opens, the following sequence executes in order:

```
Workbook_Open()
    │
    ├── 1. Set Application-level defaults
    │       ├── Calculation = Automatic
    │       ├── CalculateBeforeSave = True
    │       ├── ScreenUpdating = True
    │       └── EnableEvents = True
    │
    ├── 2. Protect workbook structure
    │       └── ThisWorkbook.Protect Structure:=True
    │
    ├── 3. Set editable cell ranges (unlock specific cells)
    │       └── pSetEditableRanges()
    │
    ├── 4. Protect all sheets (UserInterfaceOnly:=True)
    │       └── ProtectAllSheets()
    │
    ├── 5. Apply data validation rules
    │       └── pApplyValidation()
    │
    ├── 6. Hide all sheets except MENU
    │       └── For Each ws: ws.Visible = xlSheetVeryHidden
    │           (except wsMenu)
    │
    ├── 7. Activate MENU sheet
    │       └── wsMenu.Activate
    │
    ├── 8. Enter full-screen mode
    │       └── EnterFullScreen()
    │
    ├── 9. Set keyboard shortcuts
    │       └── SetKeyboardShortcuts()
    │
    ├── 10. Load runtime state
    │        ├── g_sCurrentMonth = cfg_CurrentMonth
    │        └── g_sCurrentYear = cfg_CurrentYear
    │
    ├── 11. Disable dangerous UI elements
    │        ├── Disable right-click
    │        ├── Disable drag-and-drop
    │        └── Disable Ctrl+N, Shift+F11
    │
    └── 12. Refresh MENU dashboard stats
             └── UpdateMenuStats()
```

## Full Workbook_Open Code

```vba
Private Sub Workbook_Open()
    On Error GoTo ErrHandler
    
    Application.ScreenUpdating = False
    
    ' ─── 1. Application defaults ───
    Application.Calculation = xlCalculationAutomatic
    Application.CalculateBeforeSave = True
    Application.EnableEvents = True
    
    ' ─── 2. Workbook structure protection ───
    On Error Resume Next
    ThisWorkbook.Protect Password:=SHEET_PWD, Structure:=True, Windows:=False
    On Error GoTo ErrHandler
    
    ' ─── 3-5. Sheet setup ───
    Call pSetEditableRanges
    Call ProtectAllSheets
    Call pApplyValidation
    
    ' ─── 6. Hide all sheets except MENU ───
    Dim ws As Worksheet
    wsMenu.Visible = xlSheetVisible
    For Each ws In ThisWorkbook.Worksheets
        If ws.CodeName <> "wsMenu" Then
            ws.Visible = xlSheetVeryHidden
        End If
    Next ws
    
    ' ─── 7. Activate MENU ───
    wsMenu.Activate
    wsMenu.Range("A1").Select
    
    ' ─── 8. Full-screen mode ───
    Call modNavigation.EnterFullScreen
    
    ' ─── 9. Keyboard shortcuts ───
    Call modNavigation.SetKeyboardShortcuts
    
    ' ─── 10. Load runtime state ───
    g_sCurrentMonth = Range("cfg_CurrentMonth").Value
    g_sCurrentYear = Range("cfg_CurrentYear").Value
    
    ' ─── 11. Disable dangerous UI ───
    Application.CommandBars("Cell").Enabled = False
    Application.CellDragAndDrop = False
    Application.OnKey "^n", ""
    Application.OnKey "+{F11}", ""
    
    ' ─── 12. Refresh dashboard ───
    Call UpdateMenuStats
    
    Application.ScreenUpdating = True
    Exit Sub
    
ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Startup error: " & Err.Description, vbCritical, APP_NAME
End Sub
```

## Full-Screen Mode Details

### EnterFullScreen — What Changes

| Excel Element | Before | After |
|---|---|---|
| Title Bar | Visible | Hidden (DisplayFullScreen=True) |
| Ribbon | Visible | Hidden |
| Formula Bar | Visible | Hidden |
| Status Bar | Visible | Hidden |
| Row/Column Headers | Visible | Hidden |
| Gridlines | Visible | Hidden |
| Horizontal Scrollbar | Visible | Hidden |
| Vertical Scrollbar | Visible | Hidden |
| Sheet Tabs | Visible | Hidden |

The result: user sees ONLY the MENU sheet content. No Excel chrome visible.

### ExitFullScreen — Partial Restore for Data Sheets

When navigating to a data sheet (EMP_MASTER, ATTENDANCE, etc.):

| Excel Element | State |
|---|---|
| Title Bar | Visible |
| Ribbon | Hidden (stays hidden for keyboard-first UX) |
| Formula Bar | Visible (needed for data entry) |
| Status Bar | Visible (shows selection info) |
| Row/Column Headers | Visible |
| Gridlines | Visible |
| Horizontal Scrollbar | Visible |
| Vertical Scrollbar | Visible |
| Sheet Tabs | Hidden (navigation via F-keys only) |

### Return to MENU — Full-Screen Again

Pressing `Ctrl+Q` or `ESC` calls `GoToMenu()` which:
1. Hides all sheets (xlSheetVeryHidden)
2. Shows and activates MENU
3. Calls `EnterFullScreen()` again

## Shutdown Sequence

```vba
Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    
    ' ─── Restore Excel UI ───
    Call modNavigation.ExitFullScreen
    Application.DisplayFullScreen = False
    Application.DisplayFormulaBar = True
    Application.DisplayStatusBar = True
    
    ' ─── Clear keyboard shortcuts ───
    Call modNavigation.ClearKeyboardShortcuts
    
    ' ─── Restore UI elements ───
    Application.CommandBars("Cell").Enabled = True
    Application.CellDragAndDrop = True
    Application.OnKey "^n"
    Application.OnKey "+{F11}"
    
    ' ─── Show all sheets (for next open) ───
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Visible = xlSheetVisible
    Next ws
    
    ' ─── Restore sheet tabs ───
    ActiveWindow.DisplayWorkbookTabs = True
    
    On Error GoTo 0
End Sub
```

## MENU Sheet — Button Layout (VBA Shapes)

Buttons are created as Excel shapes with assigned macros:

```vba
Public Sub CreateMenuButtons()
    Dim ws As Worksheet
    Set ws = wsMenu
    
    ' Clear existing shapes
    Dim shp As Shape
    For Each shp In ws.Shapes
        shp.Delete
    Next shp
    
    ' Button specifications: Name, Caption, Left, Top, Width, Height, Macro
    Dim arrButtons As Variant
    arrButtons = Array( _
        Array("btnEmpMaster", "[F1] Employee Master", 50, 120, 250, 35, "NavToEmpMaster"), _
        Array("btnAttendance", "[F2] Attendance Entry", 50, 165, 250, 35, "NavToAttendance"), _
        Array("btnDeptMaster", "[F3] Departments", 50, 210, 250, 35, "NavToDeptMaster"), _
        Array("btnDesigMaster", "[F4] Designations", 50, 255, 250, 35, "NavToDesigMaster"), _
        Array("btnSalaryCalc", "[F5] Salary Calculation", 350, 120, 250, 35, "NavToSalaryCalc"), _
        Array("btnPayslip", "[F6] Payslip Print", 350, 165, 250, 35, "NavToPayslip"), _
        Array("btnSalaryReg", "[F7] Salary Register", 350, 210, 250, 35, "NavToSalaryReg"), _
        Array("btnReports", "[F8] Reports & Returns", 350, 255, 250, 35, "NavToReports"), _
        Array("btnBackup", "[F9] Backup", 50, 340, 170, 30, "BackupWorkbook"), _
        Array("btnConfig", "[F12] Config", 250, 340, 170, 30, "NavToConfig"), _
        Array("btnExit", "[Ctrl+Q] Exit to Menu", 450, 340, 170, 30, "GoToMenu") _
    )
    
    Dim i As Long, btn As Variant
    For i = 0 To UBound(arrButtons)
        btn = arrButtons(i)
        Set shp = ws.Shapes.AddShape(msoShapeRectangle, _
            btn(2), btn(3), btn(4), btn(5))
        With shp
            .Name = btn(0)
            .TextFrame2.TextRange.Text = btn(1)
            .TextFrame2.TextRange.Font.Size = 11
            .TextFrame2.TextRange.Font.Name = "Liberation Sans"
            .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 215, 0) ' Gold
            .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .Fill.ForeColor.RGB = RGB(26, 35, 126) ' Dark Blue
            .Line.ForeColor.RGB = RGB(0, 0, 0)
            .Line.Weight = 1
            .Shadow.Visible = msoFalse
            .ThreeD.Visible = msoFalse
            .OnAction = btn(6)
        End With
    Next i
End Sub
```

## UpdateMenuStats — Dashboard Refresh

```vba
Public Sub UpdateMenuStats()
    With wsMenu
        ' Current period display
        .Range("D5").Value = "Current Period: " & _
            Format(DateSerial(CInt(g_sCurrentYear), CInt(g_sCurrentMonth), 1), "MMM YYYY") & _
            "  |  FY: " & g_sCurrentYear & "-" & Right(CStr(CInt(g_sCurrentYear) + 1), 2)
        
        ' Employee counts
        Dim lTotal As Long, lActive As Long
        lTotal = WorksheetFunction.CountA(wsEmpMaster.Range("A:A")) - 1
        lActive = WorksheetFunction.CountIfs( _
            wsEmpMaster.Range("J:J"), "ACTIVE", _
            wsEmpMaster.Range("AC:AC"), "N")
        
        .Range("B22").Value = "Total Employees: " & lTotal
        .Range("D22").Value = "Active: " & lActive
        
        ' Month gross (if salary calculated)
        Dim sMonthKey As String
        sMonthKey = Format(CInt(g_sCurrentMonth), "00") & "." & g_sCurrentYear
        Dim dGross As Double
        On Error Resume Next
        dGross = WorksheetFunction.SumIfs( _
            wsSalaryCalc.Range("O:O"), _
            wsSalaryCalc.Range("A:A"), sMonthKey)
        On Error GoTo 0
        .Range("F22").Value = "This Month Gross: " & Format(dGross, CURR_FMT)
    End With
End Sub
```
