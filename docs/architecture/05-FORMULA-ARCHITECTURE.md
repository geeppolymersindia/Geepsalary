# Formula Architecture

## Design Principles

1. **No circular references** — all formulas flow in one direction
2. **Named ranges only** — no hardcoded cell references in formulas where avoidable
3. **Error handling** — every VLOOKUP wrapped in IFERROR
4. **Indian number format** — `#,##,##0` (lakhs/crores grouping)
5. **All percentages stored as whole numbers** in CONFIG (12, not 0.12)

## Data Flow Diagram

```
CONFIG (rates, slabs, settings)
    │
    ├──► EMP_MASTER (static employee data + salary structure)
    │        │
    │        ├──► ATTENDANCE (monthly days worked)
    │        │        │
    │        │        └──► SALARY_CALC (computation engine)
    │        │                 │
    │        │                 ├──► PAYSLIP (print output)
    │        │                 ├──► SALARY_REG (register output)
    │        │                 └──► REPORTS (statutory returns)
    │        │
    │        └──► ARREARS ──► SALARY_CALC
    │
    └──► DEPT_MASTER / DESIG_MASTER (lookups for EMP_MASTER)
```

## Core Formulas — SALARY_CALC Sheet

All formulas below assume Row 2 (first data row). Row 1 = headers.

### Earnings

```excel
' Col C: Employee Name (lookup)
=IFERROR(VLOOKUP(B2, tbl_EmpMaster, 2, FALSE), "NOT FOUND")

' Col D: Department
=IFERROR(VLOOKUP(B2, tbl_EmpMaster, 6, FALSE), "")

' Col E: Working Days (from Attendance)
=IFERROR(VLOOKUP(B2, tbl_Attendance, 7, FALSE), 0)

' Col F: Payable Days
=IFERROR(VLOOKUP(B2, tbl_Attendance, 14, FALSE), 0)

' Col G: LOP Days
=IFERROR(VLOOKUP(B2, tbl_Attendance, 15, FALSE), 0)

' Col H: Basic Earned
=ROUND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,19,FALSE),0) / E2 * F2, 0)

' Col I: HRA Earned
=ROUND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,20,FALSE),0) / E2 * F2, 0)

' Col J: Conveyance Allowance Earned
=ROUND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,21,FALSE),0) / E2 * F2, 0)

' Col K: Medical Allowance Earned
=ROUND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,22,FALSE),0) / E2 * F2, 0)

' Col L: Special Allowance Earned
=ROUND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,23,FALSE),0) / E2 * F2, 0)

' Col M: OT Amount (Basic/26/8 * 2 * OT_Hours)
=ROUND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,19,FALSE),0)/26/8*2
       *IFERROR(VLOOKUP(B2,tbl_Attendance,13,FALSE),0), 0)

' Col N: Arrears
=SUMIFS(ARREARS!$E:$E, ARREARS!$B:$B, B2, ARREARS!$A:$A, A2)

' Col O: Gross Earned
=SUM(H2:N2)
```

### Deductions

```excel
' Col P: PF Employee Contribution
=IF(IFERROR(VLOOKUP(B2,tbl_EmpMaster,25,FALSE),"N")="Y",
    ROUND(MIN(H2, cfg_PFWageCeiling) * cfg_PFRateEE / 100, 0),
    0)

' Col Q: ESI Employee Contribution
=IF(AND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,26,FALSE),"N")="Y",
        O2 <= cfg_ESICeiling),
    ROUND(O2 * cfg_ESIRateEE / 100, 0),
    0)

' Col R: Professional Tax
=IF(IFERROR(VLOOKUP(B2,tbl_EmpMaster,27,FALSE),"N")="Y",
    pCalcPT(O2),
    0)
' Note: pCalcPT is a VBA UDF — PT slab lookup cannot be done
'       cleanly with nested IFs, so VBA handles it.

' Col S: TDS (Monthly)
=pCalcMonthlyTDS(B2, A2)
' Note: TDS requires projected annual calculation — VBA UDF.

' Col T: LWF Employee
=IF(AND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,25,FALSE),"N")="Y",
        OR(MONTH(DATEVALUE("01."&A2))=6, MONTH(DATEVALUE("01."&A2))=12)),
    cfg_LWF_EE,
    0)

' Col U: Loan EMI (manual / lookup)
=0

' Col V: Other Deductions (manual)
=0

' Col W: Total Deductions
=SUM(P2:V2)
```

### Net Pay & Employer Cost

```excel
' Col X: Net Salary
=O2 - W2

' Col Y: PF Employer (3.67% of PF-eligible basic)
=IF(IFERROR(VLOOKUP(B2,tbl_EmpMaster,25,FALSE),"N")="Y",
    ROUND(MIN(H2, cfg_PFWageCeiling) * 3.67 / 100, 0),
    0)

' Col Z: Pension Employer (8.33% of PF-eligible basic)
=IF(IFERROR(VLOOKUP(B2,tbl_EmpMaster,25,FALSE),"N")="Y",
    ROUND(MIN(H2, cfg_PFWageCeiling) * 8.33 / 100, 0),
    0)

' Col AA: PF Admin (1% of PF-eligible basic)
=IF(IFERROR(VLOOKUP(B2,tbl_EmpMaster,25,FALSE),"N")="Y",
    ROUND(MIN(H2, cfg_PFWageCeiling) * 1 / 100, 0),
    0)

' Col AB: ESI Employer
=IF(AND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,26,FALSE),"N")="Y",
        O2 <= cfg_ESICeiling),
    ROUND(O2 * cfg_ESIRateER / 100, 0),
    0)

' Col AC: LWF Employer
=IF(AND(IFERROR(VLOOKUP(B2,tbl_EmpMaster,25,FALSE),"N")="Y",
        OR(MONTH(DATEVALUE("01."&A2))=6, MONTH(DATEVALUE("01."&A2))=12)),
    cfg_LWF_ER,
    0)

' Col AD: CTC Monthly (total employer cost)
=O2 + Y2 + Z2 + AA2 + AB2 + AC2
```

## VBA User Defined Functions (UDFs)

These UDFs are called from worksheet formulas:

### pCalcPT — Professional Tax Slab Lookup

```vba
Public Function pCalcPT(dGross As Double) As Double
    ' Reads PT slab table from cfg_PTSlabs
    ' Returns monthly PT amount based on gross salary slab
    Dim rngSlabs As Range
    Set rngSlabs = Range("cfg_PTSlabs")
    Dim i As Long
    For i = rngSlabs.Rows.Count To 1 Step -1
        If dGross >= rngSlabs.Cells(i, 1).Value Then
            pCalcPT = rngSlabs.Cells(i, 3).Value
            Exit Function
        End If
    Next i
    pCalcPT = 0
End Function
```

### pCalcMonthlyTDS — Income Tax Calculation

```vba
Public Function pCalcMonthlyTDS(sEmpCode As String, sMonthYear As String) As Double
    ' 1. Get annual CTC from EMP_MASTER
    ' 2. Subtract standard deduction (₹50,000 old / ₹75,000 new)
    ' 3. Subtract exempt components (HRA exemption calc for old regime)
    ' 4. Apply tax slabs from cfg_TDSSlabs
    ' 5. Divide annual tax by 12 for monthly TDS
    ' Returns monthly TDS amount (ROUND to 0 decimals)
End Function
```

## MENU Sheet — Summary Formulas

```excel
' Total Employees
=COUNTIFS(EMP_MASTER!$J:$J, "ACTIVE", EMP_MASTER!$AC:$AC, "N")

' Total Active
=COUNTIFS(EMP_MASTER!$J:$J, "ACTIVE")

' This Month Gross (sum of gross for current month)
=SUMIFS(SALARY_CALC!$O:$O,
        SALARY_CALC!$A:$A, TEXT(cfg_CurrentMonth,"00") & "." & cfg_CurrentYear)
```

## EMP_MASTER — Validation Formulas

```excel
' Col X: Gross Monthly (auto-calculated)
=S2+T2+U2+V2+W2

' Col W: Special Allowance (balancing figure from CTC)
=ROUND(R2/12, 0) - S2 - T2 - U2 - V2
' This makes Special Allowance the "plug" that balances CTC/12 = Gross
```

## Attendance — Validation Formulas

```excel
' Col G: Working Days
=D2 - E2 - F2

' Col N: Payable Days
=H2 + I2 + J2 + K2

' Col O: LOP Days
=MAX(G2 - N2, 0)
```

## Error Handling Strategy

Every lookup formula wraps in IFERROR:

```excel
=IFERROR(<formula>, <fallback>)
```

Fallback values:
- Text lookups: `""` (empty string)
- Numeric lookups: `0`
- Name lookups: `"NOT FOUND"` (flags data issue)

## Calculation Mode

VBA sets calculation mode on workbook open:

```vba
Application.Calculation = xlCalculationAutomatic
Application.CalculateBeforeSave = True
```

Large salary runs (500+ employees) may switch to manual calculation during batch processing, then recalculate once at the end.
