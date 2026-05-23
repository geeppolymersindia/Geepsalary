# Detailed Sheet Layouts

## 1. MENU Sheet

Full-screen dashboard. No grid lines, no headers, no scroll bars.

```
┌─────────────────────────────────────────────────────────────┐
│  Row 1-3:  Company banner (merged)                          │
│            "GEEP POLYMERS INDIA"                            │
│            GPI Salary Management System v1.0                │
│─────────────────────────────────────────────────────────────│
│  Row 5:    Current Period: [Apr 2026]  FY: [2026-27]        │
│─────────────────────────────────────────────────────────────│
│  Row 7-20: Navigation buttons (VBA shapes)                  │
│                                                             │
│   [F1] Employee Master    [F5] Salary Calculation           │
│   [F2] Attendance Entry   [F6] Payslip Print                │
│   [F3] Departments        [F7] Salary Register              │
│   [F4] Designations       [F8] Reports & Returns            │
│                                                             │
│─────────────────────────────────────────────────────────────│
│  Row 22:   Quick Stats (merged cells)                       │
│   Total Employees: [XX]  Active: [XX]  This Month Gross: [₹]│
│─────────────────────────────────────────────────────────────│
│  Row 25:   [Ctrl+Q] Exit  |  [F9] Backup  |  [F12] Config  │
└─────────────────────────────────────────────────────────────┘
```

## 2. CONFIG Sheet

System-wide settings. Row-based key-value layout.

| Row | Col A (Key) | Col B (Value) | Col C (Notes) |
|---|---|---|---|
| 1 | `COMPANY_NAME` | Geep Polymers India | |
| 2 | `COMPANY_ADDRESS` | [Address] | |
| 3 | `FY_START` | 01.04.2026 | DD.MM.YY |
| 4 | `FY_END` | 31.03.2027 | DD.MM.YY |
| 5 | `CURRENT_MONTH` | 04 | 01-12 |
| 6 | `CURRENT_YEAR` | 2026 | YYYY |
| 7 | `PF_RATE_EMPLOYEE` | 12 | % of Basic |
| 8 | `PF_RATE_EMPLOYER` | 13 | % of Basic (3.67 PF + 8.33 Pension + 1 Admin) |
| 9 | `ESI_RATE_EMPLOYEE` | 0.75 | % of Gross |
| 10 | `ESI_RATE_EMPLOYER` | 3.25 | % of Gross |
| 11 | `ESI_CEILING` | 21000 | Monthly gross ceiling |
| 12 | `PF_WAGE_CEILING` | 15000 | Monthly basic ceiling |
| 13 | `BONUS_RATE` | 8.33 | % minimum bonus |
| 14 | `LWF_EMPLOYEE` | 6 | Per half-year (state-specific) |
| 15 | `LWF_EMPLOYER` | 18 | Per half-year |
| 16-30 | PT slabs | [State PT slab table] | Rows for Professional Tax |
| 31-40 | TDS slabs | [Income Tax slab table] | Old/New regime |

**Named Ranges on CONFIG:**

```
cfg_CompanyName     = CONFIG!$B$1
cfg_FYStart         = CONFIG!$B$3
cfg_FYEnd           = CONFIG!$B$4
cfg_CurrentMonth    = CONFIG!$B$5
cfg_CurrentYear     = CONFIG!$B$6
cfg_PFRateEE        = CONFIG!$B$7
cfg_PFRateER        = CONFIG!$B$8
cfg_ESIRateEE       = CONFIG!$B$9
cfg_ESIRateER       = CONFIG!$B$10
cfg_ESICeiling      = CONFIG!$B$11
cfg_PFWageCeiling   = CONFIG!$B$12
cfg_BonusRate       = CONFIG!$B$13
```

## 3. EMP_MASTER Sheet

One row per employee. Header row frozen at row 1.

| Col | Header | Width | Format | Validation |
|---|---|---|---|---|
| A | `EMP_CODE` | 12 | Text | GPI-XXXX (auto-generated) |
| B | `EMP_NAME` | 25 | Text | Required, auto-capitalize |
| C | `FATHER_NAME` | 25 | Text | Auto-capitalize |
| D | `DOB` | 12 | DD.MM.YY | Date |
| E | `GENDER` | 8 | Text | List: M/F/O |
| F | `DEPT_CODE` | 12 | Text | List from DEPT_MASTER |
| G | `DESIG_CODE` | 12 | Text | List from DESIG_MASTER |
| H | `DOJ` | 12 | DD.MM.YY | Date (Date of Joining) |
| I | `DOL` | 12 | DD.MM.YY | Date (Date of Leaving, blank=active) |
| J | `STATUS` | 10 | Text | ACTIVE / INACTIVE / TERMINATED |
| K | `PAN` | 12 | Text | AAAAA0000A pattern |
| L | `AADHAAR` | 14 | Text | 12-digit |
| M | `UAN` | 14 | Text | Universal Account Number |
| N | `ESI_NO` | 18 | Text | ESI IP Number |
| O | `BANK_NAME` | 20 | Text | |
| P | `BANK_ACNO` | 20 | Text | |
| Q | `IFSC` | 12 | Text | |
| R | `CTC_ANNUAL` | 14 | #,##,##0 | Annual CTC |
| S | `BASIC` | 12 | #,##,##0 | Monthly Basic |
| T | `HRA` | 12 | #,##,##0 | Monthly HRA |
| U | `CONV_ALLOW` | 12 | #,##,##0 | Conveyance Allowance |
| V | `MED_ALLOW` | 12 | #,##,##0 | Medical Allowance |
| W | `SPECIAL_ALLOW` | 12 | #,##,##0 | Special Allowance (balancing) |
| X | `GROSS_MONTHLY` | 14 | #,##,##0 | =S+T+U+V+W |
| Y | `PF_APPLICABLE` | 4 | Text | Y/N |
| Z | `ESI_APPLICABLE` | 4 | Text | Y/N |
| AA | `PT_APPLICABLE` | 4 | Text | Y/N |
| AB | `TDS_REGIME` | 6 | Text | OLD/NEW |
| AC | `IS_ARCHIVED` | 4 | Text | N (soft-delete flag) |
| AD | `CREATED_ON` | 14 | DD.MM.YY HH:MM | Auto-timestamp |
| AE | `MODIFIED_ON` | 14 | DD.MM.YY HH:MM | Auto-timestamp |

**Key Formula (Col X):**
```
=S2+T2+U2+V2+W2
```

**Named Range:**
```
tbl_EmpMaster = EMP_MASTER!$A$1:$AE$5000
```

## 4. DEPT_MASTER Sheet

| Col | Header | Width |
|---|---|---|
| A | `DEPT_CODE` | 12 |
| B | `DEPT_NAME` | 30 |
| C | `HOD_NAME` | 25 |
| D | `IS_ARCHIVED` | 4 |

## 5. DESIG_MASTER Sheet

| Col | Header | Width |
|---|---|---|
| A | `DESIG_CODE` | 12 |
| B | `DESIG_NAME` | 30 |
| C | `GRADE` | 10 |
| D | `IS_ARCHIVED` | 4 |

## 6. ATTENDANCE Sheet

Monthly attendance. One row per employee per month.

| Col | Header | Purpose |
|---|---|---|
| A | `MONTH_YEAR` | MM.YYYY format |
| B | `EMP_CODE` | Lookup to EMP_MASTER |
| C | `EMP_NAME` | =VLOOKUP formula |
| D | `TOTAL_DAYS` | Calendar days in month |
| E | `WEEKLY_OFF` | Sundays / designated offs |
| F | `HOLIDAYS` | Declared holidays |
| G | `WORKING_DAYS` | =D-E-F |
| H | `DAYS_PRESENT` | Manual entry |
| I | `CL_TAKEN` | Casual Leave |
| J | `SL_TAKEN` | Sick Leave |
| K | `EL_TAKEN` | Earned Leave |
| L | `LWP` | Leave Without Pay |
| M | `OT_HOURS` | Overtime hours |
| N | `PAYABLE_DAYS` | =H+I+J+K (days for salary) |
| O | `LOP_DAYS` | =G-N (Loss of Pay days) |

**Key Formula (Col N):**
```
=H2+I2+J2+K2
```

**Key Formula (Col O):**
```
=G2-N2
```

## 7. SALARY_CALC Sheet

The computation engine. One row per employee per month.

| Col | Header | Formula / Source |
|---|---|---|
| A | `MONTH_YEAR` | From ATTENDANCE |
| B | `EMP_CODE` | From ATTENDANCE |
| C | `EMP_NAME` | VLOOKUP from EMP_MASTER |
| D | `DEPT` | VLOOKUP from EMP_MASTER |
| E | `WORKING_DAYS` | From ATTENDANCE.G |
| F | `PAYABLE_DAYS` | From ATTENDANCE.N |
| G | `LOP_DAYS` | From ATTENDANCE.O |
| — | **EARNINGS** | — |
| H | `BASIC` | =(EMP.BASIC / E) * F |
| I | `HRA` | =(EMP.HRA / E) * F |
| J | `CONV_ALLOW` | =(EMP.CONV / E) * F |
| K | `MED_ALLOW` | =(EMP.MED / E) * F |
| L | `SPECIAL_ALLOW` | =(EMP.SPECIAL / E) * F |
| M | `OT_AMOUNT` | =ATT.OT_HOURS * (EMP.BASIC/26/8) * 2 |
| N | `ARREARS` | SUMIFS from ARREARS sheet |
| O | `GROSS_EARNED` | =SUM(H:N) |
| — | **DEDUCTIONS** | — |
| P | `PF_EE` | =MIN(H, cfg_PFWageCeiling) * cfg_PFRateEE% |
| Q | `ESI_EE` | =IF(O<=cfg_ESICeiling, O*cfg_ESIRateEE%, 0) |
| R | `PT` | Slab lookup from CONFIG PT table |
| S | `TDS` | Monthly TDS based on projected annual income |
| T | `LWF_EE` | =IF(MOD(MONTH,6)=0, cfg_LWF_EE, 0) |
| U | `LOAN_EMI` | Lookup from loan register (if exists) |
| V | `OTHER_DED` | Manual adjustments |
| W | `TOTAL_DED` | =SUM(P:V) |
| — | **NET** | — |
| X | `NET_SALARY` | =O-W |
| — | **EMPLOYER COST** | — |
| Y | `PF_ER` | =MIN(H, cfg_PFWageCeiling) * 3.67% |
| Z | `PENSION_ER` | =MIN(H, cfg_PFWageCeiling) * 8.33% |
| AA | `PF_ADMIN` | =MIN(H, cfg_PFWageCeiling) * 1% |
| AB | `ESI_ER` | =IF(O<=cfg_ESICeiling, O*cfg_ESIRateER%, 0) |
| AC | `LWF_ER` | =IF(MOD(MONTH,6)=0, cfg_LWF_ER, 0) |
| AD | `CTC_MONTHLY` | =O+Y+Z+AA+AB+AC |

## 8. ARREARS Sheet

| Col | Header |
|---|---|
| A | `MONTH_YEAR` |
| B | `EMP_CODE` |
| C | `EMP_NAME` |
| D | `TYPE` | (ARREARS / BONUS / INCENTIVE / ADJUSTMENT) |
| E | `AMOUNT` |
| F | `REMARKS` |
| G | `ENTERED_BY` |
| H | `ENTERED_ON` |

## 9. PAYSLIP Sheet (Template)

A4 layout — 2 payslips per page. See `06-PRINT-ARCHITECTURE.md` for full spec.

## 10. SALARY_REG Sheet

Salary register — columnar summary of all employees for the month.

Same columns as SALARY_CALC but formatted for printing with totals row at bottom.

## 11. REPORTS Sheet

Multi-purpose output sheet. VBA populates based on selected report:

- PF ECR Return format
- ESI Monthly Contribution
- Bank Transfer Statement (NEFT format)
- Professional Tax Challan
- Bonus Register

## 12. AUDIT_LOG Sheet

Append-only log. VBA writes here on every master data change.

| Col | Header |
|---|---|
| A | `TIMESTAMP` | DD.MM.YY HH:MM:SS |
| B | `USER` | Application.UserName |
| C | `SHEET` | Source sheet name |
| D | `CELL_REF` | Cell address |
| E | `FIELD` | Column header |
| F | `OLD_VALUE` | Previous value |
| G | `NEW_VALUE` | New value |
| H | `ACTION` | INSERT / UPDATE / DELETE |
