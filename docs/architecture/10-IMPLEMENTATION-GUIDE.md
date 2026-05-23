# Step-by-Step Implementation Guide

## Prerequisites

- Microsoft Excel 2016 or later (Windows preferred — full VBA support)
- Developer tab enabled in Excel (File → Options → Customize Ribbon → Developer)
- Macro security set to "Disable with notification" or "Enable all macros" during development
- Trust access to VBA project object model (File → Options → Trust Center → Macro Settings)

## Phase 1: Workbook Foundation (Steps 1-4)

### Step 1: Create the Workbook

1. Open Excel → Blank Workbook
2. Save immediately as `GPI_Salary_System_v1.0.xlsm` (Macro-Enabled Workbook)
3. Create a `Salary_System` folder for the file
4. Create subfolders: `Backup\` and `Output\` alongside the file

### Step 2: Create All 12 Sheets

1. Right-click sheet tab → Insert → Worksheet. Repeat until you have 12 sheets.
2. Rename tabs in this exact order:

```
MENU | CONFIG | AUDIT_LOG | EMP_MASTER | DEPT_MASTER | DESIG_MASTER |
ATTENDANCE | SALARY_CALC | ARREARS | PAYSLIP | SALARY_REG | REPORTS
```

3. Set tab colors:
   - Select MENU tab → right-click → Tab Color → Black
   - Select CONFIG, AUDIT_LOG → Tab Color → Black
   - Select EMP_MASTER, DEPT_MASTER, DESIG_MASTER → Tab Color → Dark Blue
   - Select ATTENDANCE, SALARY_CALC, ARREARS → Tab Color → Dark Green
   - Select PAYSLIP, SALARY_REG, REPORTS → Tab Color → Gold

4. Open VBE (Alt+F11) → rename each sheet's `(Name)` property (CodeName):

```
Sheet1  → wsMenu
Sheet2  → wsConfig
Sheet3  → wsAudit
Sheet4  → wsEmpMaster
Sheet5  → wsDeptMaster
Sheet6  → wsDesigMaster
Sheet7  → wsAttendance
Sheet8  → wsSalaryCalc
Sheet9  → wsArrears
Sheet10 → wsPayslip
Sheet11 → wsRegister
Sheet12 → wsReports
```

### Step 3: Set Up CONFIG Sheet

1. Go to CONFIG sheet
2. Enter the key-value pairs as specified in `03-SHEET-LAYOUTS.md`
3. Fill in company details, statutory rates, PT slabs, TDS slabs
4. Format: Col A = Bold labels, Col B = Values, Col C = Notes (italic, gray)

### Step 4: Define All Named Ranges

1. Go to Formulas → Name Manager
2. Create every named range listed in `04-NAMING-STANDARDS.md`
3. Start with `cfg_` ranges (CONFIG), then `tbl_` ranges (tables), then `lst_` ranges (lists)
4. Test: In any cell, type `=cfg_CompanyName` — should return "Geep Polymers India"

**Checkpoint:** Save. Verify all named ranges resolve correctly.

---

## Phase 2: Master Sheets (Steps 5-7)

### Step 5: Build EMP_MASTER Structure

1. Go to EMP_MASTER sheet
2. Enter all column headers in Row 1 (see `03-SHEET-LAYOUTS.md`)
3. Format header row:
   - Font: Liberation Sans / Arial, 10pt, Bold
   - Background: Dark Blue (#1A237E)
   - Text: Gold (#FFD700)
   - Row Height: 20
   - Alignment: Center
4. Freeze Row 1: View → Freeze Panes → Freeze Top Row
5. Set column widths as specified
6. Set number formats for each column
7. Enter formula in Col X (Row 2): `=S2+T2+U2+V2+W2`
8. Copy formula down to Row 5000

### Step 6: Build DEPT_MASTER and DESIG_MASTER

1. Same header formatting as EMP_MASTER
2. Enter initial data:
   - Departments: PRODUCTION, QUALITY, MAINTENANCE, ADMIN, HR, ACCOUNTS, STORES, DISPATCH
   - Designations: OPERATOR, SR OPERATOR, SUPERVISOR, ENGINEER, SR ENGINEER, MANAGER, GM, VP

### Step 7: Enter Sample Employee Data

Enter at least **3 sample employees** for testing:

```
GPI-0001 | RAJESH KUMAR     | PRODUCTION | OPERATOR    | CTC 360000
GPI-0002 | SURESH SHARMA    | QUALITY    | SUPERVISOR  | CTC 480000
GPI-0003 | PRIYA PATEL      | ADMIN      | ENGINEER    | CTC 600000
```

Calculate salary structures (Basic=40% CTC/12, HRA=50% Basic, etc.)

**Checkpoint:** Save. Verify VLOOKUP from any sheet to EMP_MASTER works.

---

## Phase 3: VBA Modules (Steps 8-14)

### Step 8: Create VBA Module Structure

1. Open VBE (Alt+F11)
2. Insert → Module for each standard module:
   - `modGlobals`
   - `modNavigation`
   - `modEmployeeMaster`
   - `modAttendance`
   - `modSalaryEngine`
   - `modPayslip`
   - `modReports`
   - `modAuditLog`
   - `modUtilities`
3. Add `Option Explicit` at the top of every module

### Step 9: Code modGlobals

1. Enter all public constants, enums, and variables
2. Refer to `06-VBA-MODULE-PLAN.md` for complete code
3. This module has no procedures — only declarations

### Step 10: Code modUtilities

1. Enter all helper functions (date, string, validation, formatting)
2. Test each function in the Immediate Window:
   ```
   ? IsValidPAN("ABCDE1234F")     → True
   ? IsValidAadhaar("123456789012") → True
   ? AutoCapitalize("rajesh kumar") → "Rajesh Kumar"
   ? FormatDateGPI(Date)           → "23.05.26"
   ```

### Step 11: Code modNavigation

1. Enter EnterFullScreen, ExitFullScreen
2. Enter NavigateTo, GoToMenu
3. Enter SetKeyboardShortcuts, ClearKeyboardShortcuts
4. Enter all Nav wrapper subs
5. Test: Run `EnterFullScreen` from VBE — Excel should go full-screen
6. Test: Run `ExitFullScreen` — Excel should restore

### Step 12: Code modAuditLog

1. Enter LogChange sub
2. Test: Call from Immediate Window:
   ```
   LogChange "EMP_MASTER", "B2", "EMP_NAME", "Old Name", "New Name", actUpdate
   ```
3. Verify row appears in AUDIT_LOG sheet

### Step 13: Code modEmployeeMaster

1. Enter AddNewEmployee, ArchiveEmployee, CalculateSalaryStructure
2. Enter ValidateEmployeeData, SearchEmployee
3. Enter GetNextEmpCode, GetEmployeeRow
4. Test: Run AddNewEmployee — should create GPI-0004 row

### Step 14: Code ThisWorkbook Events

1. Enter Workbook_Open (full startup sequence)
2. Enter Workbook_BeforeClose (cleanup)
3. Enter Workbook_BeforeSave (validation + re-protect)
4. Test: Close and reopen workbook — should enter full-screen on MENU

**Checkpoint:** Save. Close and reopen. Verify full startup sequence works.

---

## Phase 4: Transaction Logic (Steps 15-17)

### Step 15: Code modAttendance

1. Enter LoadAttendanceMonth
2. Enter ValidateAttendance, MarkBulkPresent
3. Enter GetCalendarDays, CountSundays
4. Test: Run `LoadAttendanceMonth 4, 2026`
5. Verify: 3 employee rows populated with April 2026 data
6. Verify: Total days = 30, Sundays = 4 (for April 2026)

### Step 16: Code modSalaryEngine

1. Enter CalculateMonthlySalary (master routine)
2. Enter all Calc functions (PF, ESI, PT, etc.)
3. Enter the UDFs (pCalcPT, pCalcMonthlyTDS)
4. Test: Run `CalculateMonthlySalary 4, 2026`
5. Verify with manual calculation:

```
Employee GPI-0001 (CTC 360000):
  Basic = 12,000 (40% of 30,000)
  HRA = 6,000 (50% of Basic)
  Conv = 1,600
  Med = 1,250
  Special = 9,150 (balancing)
  Gross = 30,000

  PF(EE) = 12,000 * 12% = 1,440
  ESI(EE) = 30,000 * 0.75% = 225
  PT = 200 (slab dependent)
  Net = 30,000 - 1,440 - 225 - 200 = 28,135
```

6. Cross-verify every employee's calculation manually

### Step 17: Build ATTENDANCE and SALARY_CALC Formulas

1. If using formula-driven approach (vs. pure VBA):
   - Enter lookup formulas in ATTENDANCE (Col C = VLOOKUP name)
   - Enter all SALARY_CALC formulas per `05-FORMULA-ARCHITECTURE.md`
2. If using VBA-driven approach:
   - Formulas are written by VBA during calculation run
   - Values are pasted (paste-special values) after calculation

**Recommendation:** Use VBA-driven approach for SALARY_CALC (more control, better performance with 500+ employees). Use formula-driven for ATTENDANCE (user enters data, formulas auto-calculate).

**Checkpoint:** Save. Run full salary calculation. Verify all 3 employees' net salary manually.

---

## Phase 5: Output Sheets (Steps 18-20)

### Step 18: Code modPayslip

1. Enter GeneratePayslips, pBuildPayslipBlock
2. Enter PrintPayslips, PreviewPayslips
3. Enter NumberToWords function
4. Enter SetPayslipPageBreaks
5. Test: Run `GeneratePayslips 4, 2026`
6. Verify: PAYSLIP sheet has 3 payslip blocks
7. Print Preview: Check A4 layout (2 per page, so 1 full page + 1 half page)

### Step 19: Code modReports

1. Enter GenerateReport and all pGen* subs
2. Enter ExportReportToCSV
3. Enter GenerateSalaryRegister
4. Test each report type:
   ```
   GenerateReport rptPFReturn, 4, 2026
   GenerateReport rptESIReturn, 4, 2026
   GenerateReport rptBankStatement, 4, 2026
   ```
5. Verify column layouts match statutory formats

### Step 20: Set Up Print Architecture

1. Run SetPageSetup for each printable sheet
2. Configure payslip page breaks
3. Configure salary register (landscape)
4. Test Print Preview for every output
5. Export sample PDF for each output type

**Checkpoint:** Save. Print preview all outputs. Export PDFs.

---

## Phase 6: Protection & Polish (Steps 21-23)

### Step 21: Apply Protection System

1. Run pSetEditableRanges — verify correct cells are unlocked
2. Run pApplyValidation — verify dropdowns work on EMP_MASTER
3. Run ProtectAllSheets — verify:
   - Cannot edit formula cells
   - CAN edit data entry cells
   - Cannot delete rows on protected sheets
   - CAN insert rows on master sheets
   - CAN sort and filter on data sheets

### Step 22: Create MENU Dashboard

1. Go to MENU sheet
2. Merge cells for company banner (A1:J3)
3. Enter "GEEP POLYMERS INDIA" — Font 24pt, Bold, Dark Blue on Gold
4. Enter subtitle "GPI Salary Management System v1.0" — Font 14pt
5. Run CreateMenuButtons — verify all buttons appear
6. Click each button — verify navigation works
7. Test keyboard shortcuts (F1-F8, F9, F12, Ctrl+Q)

### Step 23: Final Testing — Full Workflow

Execute the complete workflow end-to-end:

```
1. Open workbook → Full-screen MENU appears
2. F1 → EMP_MASTER opens → Add employee GPI-0004
3. F3 → Verify departments list
4. F2 → Load April 2026 attendance
5. Enter attendance data for all employees
6. F5 → Run salary calculation
7. F6 → Generate and preview payslips
8. F7 → Generate salary register
9. F8 → Generate PF return, ESI return, bank statement
10. F9 → Create backup
11. Ctrl+Q → Return to MENU
12. Close workbook → Excel UI restored
```

**Checkpoint:** Save. Full workflow passes.

---

## Phase 7: Lock Down & Deploy (Steps 24-25)

### Step 24: Lock VBA Project

1. VBE → Tools → VBAProject Properties → Protection tab
2. Check "Lock project for viewing"
3. Enter password: `GPI$VBA2026`
4. Click OK
5. Save and close workbook
6. Reopen — VBE should prompt for password

### Step 25: Create Safety Tag & Deploy

```
1. Create backup copy: GPI_Salary_System_v1.0_MASTER.xlsm
2. Test on a different machine (verify no dependency issues)
3. Document: passwords, file locations, backup schedule
4. Train users: F-key navigation, data entry, payslip printing
```

---

## Post-Deployment Maintenance

### Monthly Workflow (for payroll operator)

```
1. Open workbook
2. F2 → Load month's attendance
3. Enter/adjust attendance data
4. F5 → Calculate salary
5. Review SALARY_CALC for errors
6. F6 → Generate payslips → Print
7. F7 → Generate salary register → Print
8. F8 → Generate PF/ESI returns → Export CSV
9. F8 → Generate bank statement → Send to bank
10. F9 → Backup
11. Close
```

### Annual Tasks

- Update PT slabs in CONFIG (if changed by state government)
- Update TDS slabs in CONFIG (if changed in budget)
- Update ESI ceiling in CONFIG (if revised)
- Archive audit log
- Create new FY backup

### Version Control

```
v1.0 — Initial release (basic salary + statutory)
v1.1 — Loan register addition
v1.2 — Leave encashment module
v1.3 — Form 16 generation
v2.0 — Multi-location support
```
