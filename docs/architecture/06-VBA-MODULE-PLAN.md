# VBA Module Plan

## Module Architecture

The VBA project is organized into **10 modules** across 3 categories: ThisWorkbook, Sheet modules, and Standard modules.

```
VBAProject (GPI_Salary_System_v1.0.xlsm)
│
├── Microsoft Excel Objects
│   ├── ThisWorkbook          ← Workbook events (Open, BeforeClose, BeforeSave)
│   ├── wsMenu (MENU)         ← Menu sheet events
│   ├── wsEmpMaster (EMP_MASTER) ← Change tracking on master
│   └── (other sheet modules)    ← Minimal or empty
│
├── Modules (Standard)
│   ├── modGlobals            ← Public constants, variables, enums
│   ├── modNavigation         ← Sheet navigation, full-screen, UI toggle
│   ├── modEmployeeMaster     ← CRUD operations for employee data
│   ├── modAttendance         ← Attendance entry and validation
│   ├── modSalaryEngine       ← Salary calculation, batch processing
│   ├── modPayslip            ← Payslip generation and printing
│   ├── modReports            ← Report generation (PF/ESI/PT/Bank)
│   ├── modAuditLog           ← Audit trail writer
│   └── modUtilities          ← Helper functions (date, format, validate)
│
└── (No Class Modules — keep it simple for Excel VBA)
```

## Module Details

---

### ThisWorkbook

**Purpose:** Workbook-level event handlers.

```vba
' ─── EVENTS ───
Private Sub Workbook_Open()
    ' 1. Set calculation mode to automatic
    ' 2. Hide all sheets except MENU
    ' 3. Activate MENU sheet
    ' 4. Call EnterFullScreen
    ' 5. Set keyboard shortcuts (OnKey)
    ' 6. Show welcome splash (optional)
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' 1. Call ExitFullScreen (restore Excel UI)
    ' 2. Clear keyboard shortcuts
    ' 3. Prompt save if dirty
End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
    ' 1. Validate no temp data left
    ' 2. Re-protect all sheets
    ' 3. Log save event to AUDIT_LOG
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    ' Delegates to modAuditLog.LogChange for tracked sheets
End Sub
```

---

### wsMenu (MENU Sheet Module)

```vba
Private Sub Worksheet_Activate()
    ' Ensure full-screen mode when returning to menu
    Call modNavigation.EnterFullScreen
End Sub
```

---

### wsEmpMaster (EMP_MASTER Sheet Module)

```vba
Private Sub Worksheet_Change(ByVal Target As Range)
    ' 1. Auto-capitalize text fields (Name, Father Name)
    ' 2. Auto-timestamp MODIFIED_ON column
    ' 3. Validate data entry (PAN format, Aadhaar length, etc.)
    ' 4. Log change to AUDIT_LOG
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    ' Open employee detail form (if implementing UserForms later)
    Cancel = True
End Sub
```

---

### modGlobals

**Purpose:** All public constants, variables, and enums in one place.

```vba
Option Explicit

' ─── APPLICATION ───
Public Const APP_NAME As String = "GPI Salary Management System"
Public Const APP_VERSION As String = "1.0"
Public Const APP_BUILD As String = "2026.04.01"

' ─── LIMITS ───
Public Const MAX_EMPLOYEES As Long = 5000
Public Const MAX_ATTENDANCE_ROWS As Long = 10000
Public Const MAX_SALARY_ROWS As Long = 10000
Public Const MAX_AUDIT_ROWS As Long = 50000

' ─── FORMATTING ───
Public Const DATE_FMT As String = "DD.MM.YY"
Public Const DATETIME_FMT As String = "DD.MM.YY HH:MM"
Public Const CURR_FMT As String = "#,##,##0"
Public Const CURR_FMT_DEC As String = "#,##,##0.00"
Public Const PCT_FMT As String = "0.00%"

' ─── SECURITY ───
Public Const SHEET_PWD As String = "GPI@2026"
Public Const VBA_PWD As String = "GPI$VBA2026"

' ─── COLORS (Long values for VBA) ───
Public Const CLR_HEADER_BG As Long = 8266522     ' RGB(26,35,126) = #1A237E
Public Const CLR_HEADER_FG As Long = 55295        ' RGB(255,215,0) = #FFD700
Public Const CLR_ROW_ODD As Long = 13434623       ' RGB(255,250,205) = #FFFACD
Public Const CLR_ROW_EVEN As Long = 16777215      ' RGB(255,255,255) = #FFFFFF
Public Const CLR_BORDER As Long = 0               ' RGB(0,0,0) = #000000
Public Const CLR_NEGATIVE As Long = 255           ' RGB(255,0,0) = Red
Public Const CLR_ACTIVE As Long = 2121504         ' RGB(27,94,32) = #1B5E20
Public Const CLR_INACTIVE As Long = 7829367       ' RGB(117,117,117) = #757575
Public Const CLR_ERROR_BG As Long = 13756927      ' RGB(255,205,210) = #FFCDD2

' ─── EMPLOYEE CODE ───
Public Const EMP_PREFIX As String = "GPI-"

' ─── ENUMS ───
Public Enum eAction
    actInsert = 1
    actUpdate = 2
    actDelete = 3
    actArchive = 4
End Enum

Public Enum eReportType
    rptPFReturn = 1
    rptESIReturn = 2
    rptBankStatement = 3
    rptPTChallan = 4
    rptBonusRegister = 5
End Enum

' ─── RUNTIME STATE ───
Public g_bFullScreen As Boolean
Public g_sCurrentMonth As String
Public g_sCurrentYear As String
```

---

### modNavigation

**Purpose:** Sheet navigation, full-screen toggle, UI state management.

```vba
Option Explicit

' ─── FULL SCREEN ───

Public Sub EnterFullScreen()
    With Application
        .DisplayFullScreen = True
        .DisplayFormulaBar = False
        .DisplayStatusBar = False
        .CommandBars("Ribbon").Visible = False  ' Hides ribbon
    End With
    With ActiveWindow
        .DisplayGridlines = False
        .DisplayHeadings = False
        .DisplayHorizontalScrollBar = False
        .DisplayVerticalScrollBar = False
        .DisplayWorkbookTabs = False
    End With
    g_bFullScreen = True
End Sub

Public Sub ExitFullScreen()
    With Application
        .DisplayFullScreen = False
        .DisplayFormulaBar = True
        .DisplayStatusBar = True
    End With
    With ActiveWindow
        .DisplayGridlines = True
        .DisplayHeadings = True
        .DisplayHorizontalScrollBar = True
        .DisplayVerticalScrollBar = True
        .DisplayWorkbookTabs = True
    End With
    g_bFullScreen = False
End Sub

' ─── SHEET NAVIGATION ───

Public Sub NavigateTo(sSheetCodeName As String)
    ' 1. Unprotect target sheet
    ' 2. Unhide target sheet
    ' 3. Activate target sheet
    ' 4. Freeze panes at Row 2 (header)
    ' 5. Exit full-screen if data sheet
    ' 6. Restore gridlines/headings for data sheets
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.CodeName = sSheetCodeName Then
            ws.Visible = xlSheetVisible
            ws.Activate
            ws.Range("A1").Select
            ActiveWindow.FreezePanes = False
            ws.Rows("2:2").Select
            ActiveWindow.FreezePanes = True
            ws.Range("A2").Select
            Exit For
        End If
    Next ws
    
    If sSheetCodeName <> "wsMenu" Then
        ExitFullScreen
        ActiveWindow.DisplayGridlines = True
        ActiveWindow.DisplayHeadings = True
    End If
End Sub

Public Sub GoToMenu()
    ' Hide all sheets except MENU, then activate MENU
    Dim ws As Worksheet
    wsMenu.Visible = xlSheetVisible
    wsMenu.Activate
    For Each ws In ThisWorkbook.Worksheets
        If ws.CodeName <> "wsMenu" Then
            ws.Visible = xlSheetVeryHidden
        End If
    Next ws
    Call EnterFullScreen
End Sub

' ─── KEYBOARD SHORTCUTS ───

Public Sub SetKeyboardShortcuts()
    Application.OnKey "{F1}", "NavToEmpMaster"
    Application.OnKey "{F2}", "NavToAttendance"
    Application.OnKey "{F3}", "NavToDeptMaster"
    Application.OnKey "{F4}", "NavToDesigMaster"
    Application.OnKey "{F5}", "NavToSalaryCalc"
    Application.OnKey "{F6}", "NavToPayslip"
    Application.OnKey "{F7}", "NavToSalaryReg"
    Application.OnKey "{F8}", "NavToReports"
    Application.OnKey "{F9}", "BackupWorkbook"
    Application.OnKey "{F12}", "NavToConfig"
    Application.OnKey "^q", "GoToMenu"  ' Ctrl+Q = back to menu
    Application.OnKey "{ESC}", "GoToMenu"
End Sub

Public Sub ClearKeyboardShortcuts()
    Application.OnKey "{F1}"
    Application.OnKey "{F2}"
    Application.OnKey "{F3}"
    Application.OnKey "{F4}"
    Application.OnKey "{F5}"
    Application.OnKey "{F6}"
    Application.OnKey "{F7}"
    Application.OnKey "{F8}"
    Application.OnKey "{F9}"
    Application.OnKey "{F12}"
    Application.OnKey "^q"
    Application.OnKey "{ESC}"
End Sub

' ─── NAV WRAPPER SUBS (called by OnKey / buttons) ───
Public Sub NavToEmpMaster():   Call NavigateTo("wsEmpMaster"):  End Sub
Public Sub NavToAttendance():  Call NavigateTo("wsAttendance"): End Sub
Public Sub NavToDeptMaster():  Call NavigateTo("wsDeptMaster"): End Sub
Public Sub NavToDesigMaster(): Call NavigateTo("wsDesigMaster"):End Sub
Public Sub NavToSalaryCalc():  Call NavigateTo("wsSalaryCalc"): End Sub
Public Sub NavToPayslip():     Call NavigateTo("wsPayslip"):    End Sub
Public Sub NavToSalaryReg():   Call NavigateTo("wsRegister"):   End Sub
Public Sub NavToReports():     Call NavigateTo("wsReports"):     End Sub
Public Sub NavToConfig():      Call NavigateTo("wsConfig"):     End Sub
```

---

### modEmployeeMaster

**Purpose:** All CRUD operations on EMP_MASTER.

```vba
Option Explicit

Public Sub AddNewEmployee()
    ' 1. Get next EMP_CODE from cfg_LastEmpCode
    ' 2. Increment: GPI-0001 → GPI-0002
    ' 3. Insert new row at bottom of tbl_EmpMaster
    ' 4. Set defaults: STATUS=ACTIVE, IS_ARCHIVED=N, CREATED_ON=Now
    ' 5. Set PF/ESI/PT applicable = Y (default)
    ' 6. Set TDS_REGIME = NEW (default)
    ' 7. Position cursor at EMP_NAME cell for entry
    ' 8. Update cfg_LastEmpCode
    ' 9. Log to AUDIT_LOG
End Sub

Public Sub ArchiveEmployee(sEmpCode As String)
    ' Soft-delete: set IS_ARCHIVED = "Y", STATUS = "INACTIVE"
    ' Never delete rows
    ' Log to AUDIT_LOG
End Sub

Public Sub CalculateSalaryStructure(lRow As Long)
    ' Given CTC_ANNUAL in Col R:
    ' BASIC = 40% of CTC/12  (or 50% if CTC < 15000*12)
    ' HRA = 50% of BASIC (metro) or 40% (non-metro)
    ' CONV = 1600 (standard)
    ' MED = 1250 (standard)
    ' SPECIAL = CTC/12 - BASIC - HRA - CONV - MED (balancing)
    '
    ' Auto-fills columns S through W
    ' Recalculates Col X (GROSS_MONTHLY)
End Sub

Public Sub ValidateEmployeeData(lRow As Long)
    ' Validates:
    '   - PAN format: AAAAA0000A (5 alpha, 4 digit, 1 alpha)
    '   - Aadhaar: exactly 12 digits
    '   - UAN: numeric, 12 digits
    '   - DOB < DOJ
    '   - BASIC + HRA + CONV + MED + SPECIAL = CTC/12
    '   - Status is valid enum
    ' Returns validation errors as collection
End Sub

Public Sub SearchEmployee()
    ' InputBox prompt for EMP_CODE or EMP_NAME
    ' Finds and selects the row
    ' If partial name match, highlights all matches
End Sub

Public Function GetNextEmpCode() As String
    Dim lLast As Long
    lLast = Val(Mid(Range("cfg_LastEmpCode").Value, 5))
    lLast = lLast + 1
    GetNextEmpCode = EMP_PREFIX & Format(lLast, "0000")
End Function

Public Function GetEmployeeRow(sEmpCode As String) As Long
    ' Returns row number for given EMP_CODE, 0 if not found
    Dim rng As Range
    Set rng = wsEmpMaster.Columns(1).Find(sEmpCode, LookAt:=xlWhole)
    If Not rng Is Nothing Then
        GetEmployeeRow = rng.Row
    Else
        GetEmployeeRow = 0
    End If
End Function
```

---

### modAttendance

**Purpose:** Monthly attendance data entry and validation.

```vba
Option Explicit

Public Sub LoadAttendanceMonth(iMonth As Integer, iYear As Integer)
    ' 1. Clear existing data in ATTENDANCE sheet (keep headers)
    ' 2. Populate one row per ACTIVE employee from EMP_MASTER
    ' 3. Set MONTH_YEAR = MM.YYYY format
    ' 4. Calculate TOTAL_DAYS (calendar days in month)
    ' 5. Calculate WEEKLY_OFF (count Sundays)
    ' 6. Set HOLIDAYS from CONFIG (if holiday calendar exists)
    ' 7. Calculate WORKING_DAYS = TOTAL - WEEKLY_OFF - HOLIDAYS
    ' 8. Default DAYS_PRESENT = WORKING_DAYS (user adjusts)
    ' 9. Default all leave columns = 0
    ' 10. Calculate PAYABLE_DAYS, LOP_DAYS
End Sub

Public Sub ValidateAttendance()
    ' For each row:
    '   DAYS_PRESENT + CL + SL + EL + LWP <= WORKING_DAYS
    '   No negative values
    '   PAYABLE_DAYS >= 0
    ' Highlight errors in CLR_ERROR_BG
End Sub

Public Sub MarkBulkPresent()
    ' Sets all employees to full present (DAYS_PRESENT = WORKING_DAYS)
    ' Quick reset for months with no leave
End Sub

Public Function GetCalendarDays(iMonth As Integer, iYear As Integer) As Integer
    GetCalendarDays = Day(DateSerial(iYear, iMonth + 1, 0))
End Function

Public Function CountSundays(iMonth As Integer, iYear As Integer) As Integer
    Dim d As Date, iCount As Integer
    iCount = 0
    For d = DateSerial(iYear, iMonth, 1) To DateSerial(iYear, iMonth + 1, 0)
        If Weekday(d, vbMonday) = 7 Then iCount = iCount + 1
    Next d
    CountSundays = iCount
End Function
```

---

### modSalaryEngine

**Purpose:** Core salary calculation — the heart of the system.

```vba
Option Explicit

Public Sub CalculateMonthlySalary(iMonth As Integer, iYear As Integer)
    ' MASTER ROUTINE — processes all active employees
    '
    ' 1. Validate attendance exists for month
    ' 2. Clear SALARY_CALC data for this month (keep headers)
    ' 3. For each active employee:
    '    a. Read salary structure from EMP_MASTER
    '    b. Read attendance from ATTENDANCE
    '    c. Calculate pro-rated earnings
    '    d. Calculate statutory deductions (PF, ESI, PT, TDS, LWF)
    '    e. Calculate net salary
    '    f. Calculate employer contributions
    '    g. Write row to SALARY_CALC
    ' 4. Add totals row at bottom
    ' 5. Format sheet
    ' 6. Log calculation event to AUDIT_LOG
    '
    ' Performance: disable events/screen updating during batch
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    
    ' ... processing loop ...
    
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Public Function CalcProratedAmount(dMonthly As Double, _
                                    iWorkingDays As Integer, _
                                    iPayableDays As Integer) As Double
    If iWorkingDays = 0 Then
        CalcProratedAmount = 0
    Else
        CalcProratedAmount = Round(dMonthly / iWorkingDays * iPayableDays, 0)
    End If
End Function

Public Function CalcPF_EE(dBasicEarned As Double) As Double
    Dim dPFWage As Double
    dPFWage = WorksheetFunction.Min(dBasicEarned, Range("cfg_PFWageCeiling").Value)
    CalcPF_EE = Round(dPFWage * Range("cfg_PFRateEE").Value / 100, 0)
End Function

Public Function CalcESI_EE(dGrossEarned As Double) As Double
    If dGrossEarned <= Range("cfg_ESICeiling").Value Then
        CalcESI_EE = Round(dGrossEarned * Range("cfg_ESIRateEE").Value / 100, 0)
    Else
        CalcESI_EE = 0
    End If
End Function

Public Function CalcPF_ER(dBasicEarned As Double) As Double
    Dim dPFWage As Double
    dPFWage = WorksheetFunction.Min(dBasicEarned, Range("cfg_PFWageCeiling").Value)
    CalcPF_ER = Round(dPFWage * 3.67 / 100, 0)
End Function

Public Function CalcPension_ER(dBasicEarned As Double) As Double
    Dim dPFWage As Double
    dPFWage = WorksheetFunction.Min(dBasicEarned, Range("cfg_PFWageCeiling").Value)
    CalcPension_ER = Round(dPFWage * 8.33 / 100, 0)
End Function

Public Function CalcESI_ER(dGrossEarned As Double) As Double
    If dGrossEarned <= Range("cfg_ESICeiling").Value Then
        CalcESI_ER = Round(dGrossEarned * Range("cfg_ESIRateER").Value / 100, 0)
    Else
        CalcESI_ER = 0
    End If
End Function

Public Sub RecalculateAll()
    ' Force recalculation of SALARY_CALC sheet
    wsSalaryCalc.Calculate
End Sub
```

---

### modPayslip

**Purpose:** Payslip generation and A4 printing.

```vba
Option Explicit

Public Sub GeneratePayslips(iMonth As Integer, iYear As Integer)
    ' 1. Validate SALARY_CALC has data for this month
    ' 2. Clear PAYSLIP sheet
    ' 3. For each employee with salary this month:
    '    a. Call pBuildPayslipBlock(lStartRow, empData)
    '    b. Increment lStartRow by 33 (half-page block)
    '    c. Every 2 employees = 1 page (66 rows per A4 page)
    ' 4. Set print area
    ' 5. Set page breaks
End Sub

Private Sub pBuildPayslipBlock(lStartRow As Long, _
                                sEmpCode As String, _
                                iMonth As Integer, _
                                iYear As Integer)
    ' Builds one payslip block (33 rows) starting at lStartRow
    ' Layout: see 07-PRINT-ARCHITECTURE.md
    '
    ' Row 1-3: Company header + pay period
    ' Row 4-5: Employee details (code, name, dept, desig)
    ' Row 6-7: Bank details, PAN, UAN
    ' Row 8: Separator
    ' Row 9: EARNINGS header | DEDUCTIONS header
    ' Row 10-20: Line items side by side
    ' Row 21: Separator
    ' Row 22: GROSS EARNED | TOTAL DEDUCTIONS
    ' Row 23: NET PAY (bold, large)
    ' Row 24: Net pay in words
    ' Row 25-28: Attendance summary
    ' Row 29-30: Employer contributions (PF/ESI)
    ' Row 31: Separator
    ' Row 32: "This is a computer-generated payslip"
    ' Row 33: Dashed line (page divider)
End Sub

Public Sub PrintPayslips()
    ' 1. Generate payslips if not already done
    ' 2. Set printer settings (A4, portrait, margins)
    ' 3. Preview or direct print
    wsPayslip.PrintOut
End Sub

Public Sub PreviewPayslips()
    wsPayslip.PrintPreview
End Sub

Public Function NumberToWords(dAmount As Double) As String
    ' Converts 25000 → "Twenty Five Thousand Only"
    ' Indian numbering: Lakh, Crore
    ' Used for net pay in words on payslip
End Function
```

---

### modReports

**Purpose:** Generate statutory reports and bank statements.

```vba
Option Explicit

Public Sub GenerateReport(eType As eReportType, _
                           iMonth As Integer, _
                           iYear As Integer)
    Select Case eType
        Case rptPFReturn:       Call pGenPFReturn(iMonth, iYear)
        Case rptESIReturn:      Call pGenESIReturn(iMonth, iYear)
        Case rptBankStatement:  Call pGenBankStatement(iMonth, iYear)
        Case rptPTChallan:      Call pGenPTChallan(iMonth, iYear)
        Case rptBonusRegister:  Call pGenBonusRegister(iMonth, iYear)
    End Select
End Sub

Private Sub pGenPFReturn(iMonth As Integer, iYear As Integer)
    ' ECR (Electronic Challan cum Return) format:
    ' UAN | Member Name | Gross Wages | EPF Wages | EPS Wages
    ' | EDLI Wages | EPF Contribution (EE) | EPS Contribution (ER)
    ' | EPF Diff (ER) | NCP Days | Refund of Advances
End Sub

Private Sub pGenESIReturn(iMonth As Integer, iYear As Integer)
    ' ESI Monthly Contribution format:
    ' IP Number | IP Name | No of Days | Total Wages
    ' | IP Contribution | Employer Contribution | Total
End Sub

Private Sub pGenBankStatement(iMonth As Integer, iYear As Integer)
    ' NEFT Payment file:
    ' Beneficiary Name | Account No | IFSC | Amount | Narration
End Sub

Private Sub pGenPTChallan(iMonth As Integer, iYear As Integer)
    ' Professional Tax challan summary:
    ' Total employees | Total PT collected | Period
End Sub

Private Sub pGenBonusRegister(iMonth As Integer, iYear As Integer)
    ' Bonus register as per Payment of Bonus Act:
    ' Employee details | Gross salary | Bonus @8.33% | Amount
End Sub

Public Sub ExportReportToCSV()
    ' Exports current REPORTS sheet data to CSV file
    ' Saves to same folder as workbook
End Sub

Public Sub GenerateSalaryRegister(iMonth As Integer, iYear As Integer)
    ' Copies SALARY_CALC data to SALARY_REG with print formatting
    ' Adds company header, period, totals row
    ' Sets landscape A4 print area
End Sub
```

---

### modAuditLog

**Purpose:** Immutable append-only change log.

```vba
Option Explicit

Public Sub LogChange(sSheet As String, _
                      sCell As String, _
                      sField As String, _
                      vOldValue As Variant, _
                      vNewValue As Variant, _
                      eAct As eAction)
    
    Dim lNextRow As Long
    lNextRow = wsAudit.Cells(wsAudit.Rows.Count, 1).End(xlUp).Row + 1
    
    If lNextRow > MAX_AUDIT_ROWS Then
        MsgBox "Audit log full. Please archive.", vbExclamation, APP_NAME
        Exit Sub
    End If
    
    With wsAudit
        .Cells(lNextRow, 1).Value = Format(Now, DATETIME_FMT)
        .Cells(lNextRow, 2).Value = Application.UserName
        .Cells(lNextRow, 3).Value = sSheet
        .Cells(lNextRow, 4).Value = sCell
        .Cells(lNextRow, 5).Value = sField
        .Cells(lNextRow, 6).Value = CStr(vOldValue)
        .Cells(lNextRow, 7).Value = CStr(vNewValue)
        .Cells(lNextRow, 8).Value = Choose(eAct, "INSERT", "UPDATE", "DELETE", "ARCHIVE")
    End With
End Sub

Public Sub ArchiveAuditLog()
    ' Exports current audit log to separate workbook
    ' Clears audit log except headers
    ' Logs the archive event itself
End Sub
```

---

### modUtilities

**Purpose:** Shared helper functions.

```vba
Option Explicit

' ─── DATE HELPERS ───

Public Function FormatDateGPI(d As Date) As String
    FormatDateGPI = Format(d, DATE_FMT)
End Function

Public Function ParseMonthYear(sMonthYear As String) As Date
    ' Parses "04.2026" → Date
    Dim parts() As String
    parts = Split(sMonthYear, ".")
    ParseMonthYear = DateSerial(CInt(parts(1)), CInt(parts(0)), 1)
End Function

Public Function GetMonthName(iMonth As Integer) As String
    GetMonthName = Format(DateSerial(2026, iMonth, 1), "MMMM")
End Function

' ─── STRING HELPERS ───

Public Function AutoCapitalize(sText As String) As String
    AutoCapitalize = StrConv(sText, vbProperCase)
End Function

Public Function PadLeft(sText As String, iLen As Integer, sChar As String) As String
    PadLeft = Right(String(iLen, sChar) & sText, iLen)
End Function

' ─── VALIDATION HELPERS ───

Public Function IsValidPAN(sPAN As String) As Boolean
    ' Pattern: AAAAA0000A
    If Len(sPAN) <> 10 Then IsValidPAN = False: Exit Function
    Dim i As Integer
    For i = 1 To 5
        If Not (Mid(sPAN, i, 1) Like "[A-Z]") Then IsValidPAN = False: Exit Function
    Next
    For i = 6 To 9
        If Not (Mid(sPAN, i, 1) Like "[0-9]") Then IsValidPAN = False: Exit Function
    Next
    IsValidPAN = (Mid(sPAN, 10, 1) Like "[A-Z]")
End Function

Public Function IsValidAadhaar(sAadhaar As String) As Boolean
    IsValidAadhaar = (Len(sAadhaar) = 12 And IsNumeric(sAadhaar))
End Function

' ─── FORMATTING HELPERS ───

Public Sub FormatHeaderRow(ws As Worksheet)
    With ws.Rows(1)
        .Font.Bold = True
        .Font.Size = 10
        .Font.Name = "Liberation Sans"
        .Font.Color = CLR_HEADER_FG
        .Interior.Color = CLR_HEADER_BG
        .RowHeight = 20
        .HorizontalAlignment = xlCenter
    End With
End Sub

Public Sub FormatDataRows(ws As Worksheet, lLastRow As Long)
    Dim i As Long
    For i = 2 To lLastRow
        If i Mod 2 = 0 Then
            ws.Rows(i).Interior.Color = CLR_ROW_EVEN
        Else
            ws.Rows(i).Interior.Color = CLR_ROW_ODD
        End If
    Next i
End Sub

Public Sub ApplyBorders(rng As Range)
    With rng.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = CLR_BORDER
    End With
End Sub

' ─── WORKBOOK HELPERS ───

Public Sub BackupWorkbook()
    Dim sBackupPath As String
    sBackupPath = ThisWorkbook.Path & "\Backup\"
    If Dir(sBackupPath, vbDirectory) = "" Then MkDir sBackupPath
    sBackupPath = sBackupPath & "GPI_Salary_Backup_" & Format(Now, "YYYYMMDD_HHMMSS") & ".xlsm"
    ThisWorkbook.SaveCopyAs sBackupPath
    MsgBox "Backup saved: " & sBackupPath, vbInformation, APP_NAME
End Sub

Public Sub ProtectAllSheets()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Protect Password:=SHEET_PWD, _
                   UserInterfaceOnly:=True, _
                   AllowFormattingCells:=False, _
                   AllowFormattingColumns:=False, _
                   AllowFormattingRows:=False, _
                   AllowInsertingColumns:=False, _
                   AllowInsertingRows:=True, _
                   AllowDeletingRows:=False, _
                   AllowSorting:=True, _
                   AllowFiltering:=True, _
                   AllowUsingPivotTables:=False
    Next ws
End Sub

Public Sub UnprotectSheet(ws As Worksheet)
    On Error Resume Next
    ws.Unprotect Password:=SHEET_PWD
    On Error GoTo 0
End Sub
```

---

## Module Dependency Map

```
modGlobals          ← used by ALL modules (constants, enums)
    │
    ├── modUtilities        ← used by ALL modules (helpers)
    │
    ├── modNavigation       ← used by ThisWorkbook, wsMenu
    │
    ├── modAuditLog         ← used by modEmployeeMaster, modSalaryEngine
    │
    ├── modEmployeeMaster   ← used by modAttendance, modSalaryEngine
    │
    ├── modAttendance       ← used by modSalaryEngine
    │
    ├── modSalaryEngine     ← used by modPayslip, modReports
    │
    ├── modPayslip          ← standalone output
    │
    └── modReports          ← standalone output
```

## Line Count Estimates

| Module | Estimated Lines | Complexity |
|---|---|---|
| ThisWorkbook | 60 | Low |
| Sheet modules (all) | 80 | Low |
| modGlobals | 80 | Low |
| modNavigation | 150 | Medium |
| modEmployeeMaster | 250 | Medium |
| modAttendance | 200 | Medium |
| modSalaryEngine | 400 | High |
| modPayslip | 350 | High |
| modReports | 500 | High |
| modAuditLog | 80 | Low |
| modUtilities | 250 | Medium |
| **Total** | **~2,400** | |
