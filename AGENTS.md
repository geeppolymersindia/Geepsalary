# Geepsalary

## Cursor Cloud specific instructions

### Project Type

This is a **pure Excel VBA** salary management system. There are no web frameworks, no runtime dependencies, and no build systems. The repository contains architecture documentation only — the actual `.xlsm` workbook is built manually in Excel following the implementation guide.

### Repository Structure

- `docs/architecture/` — Complete system architecture (10 documents)
- `README.md` — Project overview and document index
- No installable dependencies, no `package.json`, no `requirements.txt`

### Development Notes

- The workbook (`GPI_Salary_System_v1.0.xlsm`) is built in Excel, not from this repo
- All VBA code is documented in `docs/architecture/06-VBA-MODULE-PLAN.md`
- Implementation steps are in `docs/architecture/10-IMPLEMENTATION-GUIDE.md`
- No lint/test/build commands apply — this is documentation for an Excel VBA project
