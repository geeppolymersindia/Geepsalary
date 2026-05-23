# GPI Salary System — Architecture Overview

## System Identity

| Field | Value |
|---|---|
| System Name | GPI Salary Management System |
| Platform | Microsoft Excel 2016+ (.xlsm) |
| Technology | Excel VBA (no web frameworks) |
| Owner | Geep Polymers India |
| Date Format | DD.MM.YY |
| Financial Year Start | 01.04.2026 |
| Currency | INR (₹) |
| Locale | India — PF/ESI/PT/TDS compliant |

## Design Philosophy

This is a **pure Excel VBA industrial salary management system** — no web frameworks, no external databases, no cloud dependencies. Everything runs inside a single `.xlsm` workbook with structured sheets, named ranges, VBA modules, and print-ready A4 layouts.

Tally-style UI principles apply: dense data, keyboard-first, no decoration, maximum productivity.

## Core Capabilities

1. **Employee Master** — Complete employee registry with GPI-XXXX codes
2. **Attendance Tracking** — Monthly attendance with leave types
3. **Salary Calculation** — CTC → gross → net with all Indian statutory deductions
4. **Statutory Compliance** — PF, ESI, PT, TDS, LWF auto-calculated
5. **Payslip Generation** — A4 print-ready payslips (2-per-page)
6. **Reports & Registers** — Salary register, PF/ESI returns, bank statements
7. **Audit Trail** — Change log sheet for all master data modifications
8. **Protection** — Sheet-level and VBA-level password protection

## Workbook File

```
GPI_Salary_System_v1.0.xlsm
```

Single file. No external dependencies. No add-ins required.
