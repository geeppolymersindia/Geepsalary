# Geepsalary

GPI Salary Management System — Pure Excel VBA industrial salary management for Geep Polymers India.

## Architecture

Full architecture documentation is in [`docs/architecture/`](docs/architecture/00-INDEX.md).

| Document | Description |
|---|---|
| [00 - Index](docs/architecture/00-INDEX.md) | Master index and quick reference |
| [01 - System Overview](docs/architecture/01-SYSTEM-OVERVIEW.md) | Product identity and capabilities |
| [02 - Workbook Structure](docs/architecture/02-WORKBOOK-STRUCTURE.md) | 12 sheets, 4 groups |
| [03 - Sheet Layouts](docs/architecture/03-SHEET-LAYOUTS.md) | Column definitions for every sheet |
| [04 - Naming Standards](docs/architecture/04-NAMING-STANDARDS.md) | Named ranges, VBA naming, colors |
| [05 - Formula Architecture](docs/architecture/05-FORMULA-ARCHITECTURE.md) | All formulas and UDFs |
| [06 - VBA Module Plan](docs/architecture/06-VBA-MODULE-PLAN.md) | 10 modules with full code |
| [07 - Protection System](docs/architecture/07-PROTECTION-SYSTEM.md) | 5-layer security |
| [08 - Full-Screen Startup](docs/architecture/08-FULLSCREEN-STARTUP.md) | Startup/shutdown logic |
| [09 - Print Architecture](docs/architecture/09-PRINT-ARCHITECTURE.md) | A4 payslip and register layouts |
| [10 - Implementation Guide](docs/architecture/10-IMPLEMENTATION-GUIDE.md) | 25-step build sequence |

## Technology

- **Platform:** Microsoft Excel 2016+ (.xlsm)
- **Language:** VBA (no web frameworks, no external databases)
- **Compliance:** Indian PF/ESI/PT/TDS/LWF
- **Date Format:** DD.MM.YY
- **FY Start:** 01.04.2026
