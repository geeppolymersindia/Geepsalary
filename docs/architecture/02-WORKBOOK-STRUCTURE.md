# Workbook & Sheet Structure

## Sheet Index

The workbook contains exactly **12 sheets**, organized in 4 logical groups. Sheet tab colors enforce visual grouping.

### Group 1 — SYSTEM (Tab Color: Black #000000)

| # | Sheet CodeName | Tab Name | Purpose |
|---|---|---|---|
| 1 | `wsMenu` | `MENU` | Dashboard / navigation hub. Full-screen on open. |
| 2 | `wsConfig` | `CONFIG` | System settings, company info, FY dates, slab tables |
| 3 | `wsAudit` | `AUDIT_LOG` | Immutable append-only change log |

### Group 2 — MASTERS (Tab Color: Dark Blue #1A237E)

| # | Sheet CodeName | Tab Name | Purpose |
|---|---|---|---|
| 4 | `wsEmpMaster` | `EMP_MASTER` | Employee master data (one row per employee) |
| 5 | `wsDeptMaster` | `DEPT_MASTER` | Department/section lookup table |
| 6 | `wsDesigMaster` | `DESIG_MASTER` | Designation lookup table |

### Group 3 — TRANSACTIONS (Tab Color: Dark Green #1B5E20)

| # | Sheet CodeName | Tab Name | Purpose |
|---|---|---|---|
| 7 | `wsAttendance` | `ATTENDANCE` | Monthly attendance entry (one sheet, month filter) |
| 8 | `wsSalaryCalc` | `SALARY_CALC` | Monthly salary computation engine |
| 9 | `wsArrears` | `ARREARS` | Arrears / adjustments / bonus entries |

### Group 4 — OUTPUTS (Tab Color: Gold #FFD700)

| # | Sheet CodeName | Tab Name | Purpose |
|---|---|---|---|
| 10 | `wsPayslip` | `PAYSLIP` | A4 print-ready payslip template (2-per-page) |
| 11 | `wsRegister` | `SALARY_REG` | Salary register (monthly summary) |
| 12 | `wsReports` | `REPORTS` | PF return, ESI return, bank statement, PT challan |

## Sheet Ordering Rules

1. `MENU` is always Sheet(1) — activates on workbook open
2. System sheets are never reordered by VBA
3. User cannot add/delete/rename/move sheets (protected)
4. Sheet visibility: `MENU` always visible; others toggled by navigation VBA

## Sheet Tab Color Specification

```
System sheets:   RGB(0, 0, 0)        — Black
Master sheets:   RGB(26, 35, 126)    — Dark Blue (#1A237E)
Transaction sheets: RGB(27, 94, 32)  — Dark Green (#1B5E20)
Output sheets:   RGB(255, 215, 0)    — Gold (#FFD700)
```
