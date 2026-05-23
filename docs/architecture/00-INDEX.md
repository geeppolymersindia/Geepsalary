# GPI Salary System — Architecture Documentation Index

## Document Map

| # | Document | Description |
|---|---|---|
| 01 | [System Overview](01-SYSTEM-OVERVIEW.md) | Product identity, capabilities, design philosophy |
| 02 | [Workbook Structure](02-WORKBOOK-STRUCTURE.md) | 12 sheets, 4 groups, tab colors, ordering rules |
| 03 | [Sheet Layouts](03-SHEET-LAYOUTS.md) | Column definitions, data types, widths for every sheet |
| 04 | [Naming Standards](04-NAMING-STANDARDS.md) | Named ranges, VBA naming, color palette, formatting |
| 05 | [Formula Architecture](05-FORMULA-ARCHITECTURE.md) | Data flow, all formulas, UDFs, error handling |
| 06 | [VBA Module Plan](06-VBA-MODULE-PLAN.md) | 10 modules, full code structure, dependency map |
| 07 | [Protection System](07-PROTECTION-SYSTEM.md) | 5-layer security, protection matrix, validation |
| 08 | [Full-Screen Startup](08-FULLSCREEN-STARTUP.md) | Startup/shutdown sequence, MENU dashboard, buttons |
| 09 | [Print Architecture](09-PRINT-ARCHITECTURE.md) | A4 layouts, payslip template, page setup, PDF export |
| 10 | [Implementation Guide](10-IMPLEMENTATION-GUIDE.md) | 25-step build sequence, testing checkpoints |

## Quick Reference

### File

```
GPI_Salary_System_v1.0.xlsm
```

### Passwords

| Purpose | Password |
|---|---|
| Sheet protection | GPI@2026 |
| VBA project | GPI$VBA2026 |

### Key F-Keys

| Key | Action |
|---|---|
| F1 | Employee Master |
| F2 | Attendance Entry |
| F3 | Departments |
| F4 | Designations |
| F5 | Salary Calculation |
| F6 | Payslip Print |
| F7 | Salary Register |
| F8 | Reports & Returns |
| F9 | Backup |
| F12 | Config |
| Ctrl+Q | Return to Menu |
| ESC | Return to Menu |

### Statutory Rates (Default)

| Component | Employee | Employer |
|---|---|---|
| PF | 12% of Basic (ceiling ₹15,000) | 13% (3.67 PF + 8.33 Pension + 1 Admin) |
| ESI | 0.75% of Gross (ceiling ₹21,000) | 3.25% of Gross |
| PT | Slab-based | N/A |
| LWF | ₹6/half-year | ₹18/half-year |
| Bonus | 8.33% minimum | — |
