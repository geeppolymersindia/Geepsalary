# Naming Standards & Conventions

## 1. Employee Code Format

```
GPI-XXXX
```

- Prefix: `GPI-`
- Sequence: 4-digit zero-padded, auto-incrementing
- Examples: `GPI-0001`, `GPI-0002`, ... `GPI-9999`
- Stored in CONFIG as `cfg_LastEmpCode`
- VBA generates on new employee creation

## 2. Sheet CodeNames (VBA internal)

All sheet CodeNames use the `ws` prefix:

| CodeName | Tab Name |
|---|---|
| `wsMenu` | MENU |
| `wsConfig` | CONFIG |
| `wsAudit` | AUDIT_LOG |
| `wsEmpMaster` | EMP_MASTER |
| `wsDeptMaster` | DEPT_MASTER |
| `wsDesigMaster` | DESIG_MASTER |
| `wsAttendance` | ATTENDANCE |
| `wsSalaryCalc` | SALARY_CALC |
| `wsArrears` | ARREARS |
| `wsPayslip` | PAYSLIP |
| `wsRegister` | SALARY_REG |
| `wsReports` | REPORTS |

VBA always references sheets by CodeName, never by tab name. This prevents breakage if a user renames a tab.

## 3. Named Ranges

### Prefix Convention

| Prefix | Scope | Example |
|---|---|---|
| `cfg_` | CONFIG settings | `cfg_PFRateEE` |
| `tbl_` | Data tables (full range) | `tbl_EmpMaster` |
| `lst_` | List for dropdowns | `lst_Departments` |
| `rng_` | Specific cell ranges | `rng_SalaryData` |
| `val_` | Validation lists | `val_Gender` |
| `prn_` | Print areas | `prn_Payslip` |

### Complete Named Range Registry

```
' ─── CONFIG ───
cfg_CompanyName       = CONFIG!$B$1
cfg_CompanyAddress    = CONFIG!$B$2
cfg_FYStart           = CONFIG!$B$3
cfg_FYEnd             = CONFIG!$B$4
cfg_CurrentMonth      = CONFIG!$B$5
cfg_CurrentYear       = CONFIG!$B$6
cfg_PFRateEE          = CONFIG!$B$7
cfg_PFRateER          = CONFIG!$B$8
cfg_ESIRateEE         = CONFIG!$B$9
cfg_ESIRateER         = CONFIG!$B$10
cfg_ESICeiling        = CONFIG!$B$11
cfg_PFWageCeiling     = CONFIG!$B$12
cfg_BonusRate         = CONFIG!$B$13
cfg_LWF_EE            = CONFIG!$B$14
cfg_LWF_ER            = CONFIG!$B$15
cfg_LastEmpCode       = CONFIG!$B$41
cfg_SystemPassword    = CONFIG!$B$42
cfg_PTSlabs           = CONFIG!$A$16:$C$30
cfg_TDSSlabs          = CONFIG!$A$31:$D$40

' ─── TABLES ───
tbl_EmpMaster         = EMP_MASTER!$A$1:$AE$5000
tbl_DeptMaster        = DEPT_MASTER!$A$1:$D$100
tbl_DesigMaster       = DESIG_MASTER!$A$1:$D$100
tbl_Attendance        = ATTENDANCE!$A$1:$O$10000
tbl_SalaryCalc        = SALARY_CALC!$A$1:$AD$10000
tbl_Arrears           = ARREARS!$A$1:$H$5000
tbl_AuditLog          = AUDIT_LOG!$A$1:$H$50000

' ─── LISTS (for dropdowns) ───
lst_Departments       = DEPT_MASTER!$A$2:$A$100
lst_Designations      = DESIG_MASTER!$A$2:$A$100
lst_EmpCodes          = EMP_MASTER!$A$2:$A$5000
lst_EmpNames          = EMP_MASTER!$B$2:$B$5000

' ─── VALIDATION LISTS ───
val_Gender            = {"M","F","O"}
val_Status            = {"ACTIVE","INACTIVE","TERMINATED"}
val_YesNo             = {"Y","N"}
val_TDSRegime         = {"OLD","NEW"}
val_LeaveType         = {"CL","SL","EL","LWP","CO"}
val_ArrearType        = {"ARREARS","BONUS","INCENTIVE","ADJUSTMENT"}

' ─── PRINT AREAS ───
prn_Payslip           = PAYSLIP!$A$1:$J$66
prn_SalaryReg         = SALARY_REG!$A$1:$AD$200
prn_Report            = REPORTS!$A$1:$Z$200
```

## 4. VBA Naming Conventions

### Variables

| Type | Prefix | Example |
|---|---|---|
| String | `s` | `sEmpCode`, `sEmpName` |
| Long/Integer | `l` / `i` | `lRowCount`, `iMonth` |
| Double/Currency | `d` / `c` | `dBasic`, `cNetSalary` |
| Boolean | `b` | `bIsActive`, `bPFApplicable` |
| Range | `rng` | `rngData`, `rngCell` |
| Worksheet | `ws` | `wsSource`, `wsTarget` |
| Workbook | `wb` | `wbThis`, `wbExport` |
| Collection | `col` | `colEmployees` |
| Array | `arr` | `arrMonths` |
| Object | `obj` | `objShape` |

### Procedures

| Type | Convention | Example |
|---|---|---|
| Sub (public) | PascalCase, verb-first | `GeneratePayslips`, `CalculateSalary` |
| Sub (private) | `p` prefix + PascalCase | `pValidateInput`, `pWriteAudit` |
| Function | PascalCase, returns noun | `GetEmployeeName`, `CalcPFAmount` |
| Event handler | Sheet/Workbook event | `Worksheet_Change`, `Workbook_Open` |

### Constants

```vba
Public Const APP_NAME As String = "GPI Salary System"
Public Const APP_VERSION As String = "1.0"
Public Const MAX_EMPLOYEES As Long = 5000
Public Const SHEET_PASSWORD As String = "GPI@2026"
Public Const DATE_FORMAT As String = "DD.MM.YY"
Public Const CURRENCY_FORMAT As String = "#,##,##0"
Public Const CURRENCY_FORMAT_DEC As String = "#,##,##0.00"
```

## 5. Column Header Standards

All column headers follow these rules:

1. UPPERCASE with underscores: `EMP_CODE`, `BASIC`, `NET_SALARY`
2. No spaces in headers (use underscore)
3. Row 1 is always the header row
4. Row 1 is frozen (split pane) on all data sheets
5. Header row: Bold, Dark Blue (#1A237E) background, Gold (#FFD700) text
6. Header height: 20pt

## 6. Data Formatting Standards

| Data Type | Format Code | Example |
|---|---|---|
| Date | `DD.MM.YY` | 01.04.26 |
| DateTime | `DD.MM.YY HH:MM` | 01.04.26 09:30 |
| Currency | `#,##,##0` | 25,000 |
| Currency (paise) | `#,##,##0.00` | 25,000.75 |
| Percentage | `0.00%` | 12.00% |
| Employee Code | `@` (Text) | GPI-0001 |
| Phone | `@` (Text) | 9876543210 |
| PAN | `@` (Text) | ABCDE1234F |

## 7. Color Palette (Tally-style)

| Element | Color | Hex | RGB |
|---|---|---|---|
| Navbar / Header BG | Dark Blue | #1A237E | 26, 35, 126 |
| Header Text | Gold | #FFD700 | 255, 215, 0 |
| Data Row (odd) | Cream | #FFFACD | 255, 250, 205 |
| Data Row (even) | White | #FFFFFF | 255, 255, 255 |
| Grid Border | Black | #000000 | 0, 0, 0 |
| Negative Values | Red | #FF0000 | 255, 0, 0 |
| Active Status | Dark Green | #1B5E20 | 27, 94, 32 |
| Inactive Status | Grey | #757575 | 117, 117, 117 |
| Error Cell BG | Light Red | #FFCDD2 | 255, 205, 210 |
