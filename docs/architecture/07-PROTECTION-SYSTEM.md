# Protection System

## Multi-Layer Security Architecture

```
Layer 1: VBA Project Password       ← Prevents code inspection/modification
Layer 2: Sheet-level Protection     ← Controls cell editing per sheet
Layer 3: Workbook Structure Lock    ← Prevents add/delete/rename/move sheets
Layer 4: Application-level Controls ← Hides UI elements, disables features
Layer 5: Data Validation            ← Enforces correct data entry
```

## Layer 1: VBA Project Protection

```
Password: GPI$VBA2026
Method:   VBAProject Properties → Protection → Lock project for viewing
```

Applied via: Excel VBE → Tools → VBAProject Properties → Protection tab

This prevents users from:
- Viewing VBA code
- Modifying macros
- Adding/removing modules

## Layer 2: Sheet-Level Protection

Each sheet has specific protection settings. Applied via VBA on `Workbook_Open`.

### Protection Matrix

| Sheet | Protected | Allow Insert Rows | Allow Sort | Allow Filter | Editable Cells |
|---|---|---|---|---|---|
| MENU | Yes | No | No | No | None (display only) |
| CONFIG | Yes | No | No | No | Col B only (values) |
| AUDIT_LOG | Yes | No | No | Yes | None (VBA writes only) |
| EMP_MASTER | Yes | Yes | Yes | Yes | Col B-AC (except X, AD, AE) |
| DEPT_MASTER | Yes | Yes | No | No | Col A-C |
| DESIG_MASTER | Yes | Yes | No | No | Col A-C |
| ATTENDANCE | Yes | No | Yes | Yes | Col H-M (entry columns) |
| SALARY_CALC | Yes | No | Yes | Yes | None (all formula/VBA) |
| ARREARS | Yes | Yes | No | No | Col B-F |
| PAYSLIP | Yes | No | No | No | None (VBA generates) |
| SALARY_REG | Yes | No | Yes | Yes | None (VBA generates) |
| REPORTS | Yes | No | No | No | None (VBA generates) |

### Protection Code

```vba
Public Sub ProtectAllSheets()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        Select Case ws.CodeName
            Case "wsMenu", "wsPayslip", "wsRegister", "wsReports"
                ws.Protect Password:=SHEET_PWD, _
                    UserInterfaceOnly:=True, _
                    AllowInsertingRows:=False, _
                    AllowSorting:=False, _
                    AllowFiltering:=False
                    
            Case "wsAudit"
                ws.Protect Password:=SHEET_PWD, _
                    UserInterfaceOnly:=True, _
                    AllowInsertingRows:=False, _
                    AllowFiltering:=True
                    
            Case "wsEmpMaster"
                ws.Protect Password:=SHEET_PWD, _
                    UserInterfaceOnly:=True, _
                    AllowInsertingRows:=True, _
                    AllowSorting:=True, _
                    AllowFiltering:=True
                    
            Case "wsAttendance"
                ws.Protect Password:=SHEET_PWD, _
                    UserInterfaceOnly:=True, _
                    AllowInsertingRows:=False, _
                    AllowSorting:=True, _
                    AllowFiltering:=True
                    
            Case "wsSalaryCalc"
                ws.Protect Password:=SHEET_PWD, _
                    UserInterfaceOnly:=True, _
                    AllowSorting:=True, _
                    AllowFiltering:=True
                    
            Case Else
                ws.Protect Password:=SHEET_PWD, _
                    UserInterfaceOnly:=True, _
                    AllowInsertingRows:=True
        End Select
    Next ws
End Sub
```

### Editable Cell Ranges (Unlocked Cells)

On protected sheets, specific cells are unlocked for user input:

```vba
Private Sub pSetEditableRanges()
    ' CONFIG: Only value column
    wsConfig.Range("B1:B40").Locked = False
    
    ' EMP_MASTER: All data columns except auto-calculated
    With wsEmpMaster
        .Cells.Locked = True                    ' Lock all first
        .Range("B2:W5000").Locked = False        ' Unlock data entry columns
        ' Col X (GROSS) stays locked (formula)
        .Range("Y2:AC5000").Locked = False       ' Unlock flags
        ' Col AD, AE (timestamps) stay locked
    End With
    
    ' ATTENDANCE: Only entry columns
    With wsAttendance
        .Cells.Locked = True
        .Range("H2:M10000").Locked = False       ' Present, CL, SL, EL, LWP, OT
    End With
    
    ' ARREARS: Entry columns
    With wsArrears
        .Cells.Locked = True
        .Range("B2:F5000").Locked = False
    End With
End Sub
```

## Layer 3: Workbook Structure Lock

```vba
ThisWorkbook.Protect Password:=SHEET_PWD, Structure:=True, Windows:=False
```

This prevents:
- Adding new sheets
- Deleting sheets
- Renaming sheets
- Moving sheets
- Unhiding hidden sheets (from UI)

Note: `Windows:=False` — we don't lock window arrangement (would conflict with full-screen).

## Layer 4: Application-Level Controls

### On Workbook_Open

```vba
' Disable right-click context menu on sheets
Application.CommandBars("Cell").Enabled = False

' Disable drag-and-drop (prevents accidental data moves)
Application.CellDragAndDrop = False

' Disable cut (prevents data loss from cut-paste errors)
Application.CutCopyMode = False
' Re-enabled selectively by VBA when needed

' Disable specific ribbon commands via OnKey
Application.OnKey "^n", ""      ' Disable Ctrl+N (new workbook)
Application.OnKey "^o", ""      ' Disable Ctrl+O (open) — optional
Application.OnKey "+{F11}", ""  ' Disable Insert Sheet
```

### On Workbook_BeforeClose — Restore

```vba
Application.CommandBars("Cell").Enabled = True
Application.CellDragAndDrop = True
Application.OnKey "^n"
Application.OnKey "^o"
Application.OnKey "+{F11}"
```

## Layer 5: Data Validation

Applied via VBA on sheet initialization:

```vba
Private Sub pApplyValidation()
    ' Gender dropdown
    With wsEmpMaster.Range("E2:E5000").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:="M,F,O"
        .ErrorTitle = "Invalid Gender"
        .ErrorMessage = "Select M, F, or O"
    End With
    
    ' Status dropdown
    With wsEmpMaster.Range("J2:J5000").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:="ACTIVE,INACTIVE,TERMINATED"
    End With
    
    ' Department dropdown (from DEPT_MASTER)
    With wsEmpMaster.Range("F2:F5000").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:="=lst_Departments"
    End With
    
    ' Designation dropdown (from DESIG_MASTER)
    With wsEmpMaster.Range("G2:G5000").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:="=lst_Designations"
    End With
    
    ' Yes/No dropdowns (PF, ESI, PT applicable)
    Dim rng As Range
    For Each rng In Array(wsEmpMaster.Range("Y2:Y5000"), _
                          wsEmpMaster.Range("Z2:Z5000"), _
                          wsEmpMaster.Range("AA2:AA5000"))
        With rng.Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
                 Formula1:="Y,N"
        End With
    Next rng
    
    ' TDS Regime
    With wsEmpMaster.Range("AB2:AB5000").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Formula1:="OLD,NEW"
    End With
    
    ' Date fields — date validation
    With wsEmpMaster.Range("D2:D5000").Validation
        .Delete
        .Add Type:=xlValidateDate, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:="01/01/1950", Formula2:="31/12/2010"
        .ErrorTitle = "Invalid DOB"
        .ErrorMessage = "Enter date between 1950 and 2010"
    End With
    
    ' Numeric validation for salary columns
    With wsEmpMaster.Range("R2:W5000").Validation
        .Delete
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlGreaterThanOrEqual, Formula1:="0"
        .ErrorTitle = "Invalid Amount"
        .ErrorMessage = "Enter a positive whole number"
    End With
End Sub
```

## Password Management

| Password | Purpose | Stored In |
|---|---|---|
| `GPI@2026` | Sheet protection / workbook structure | modGlobals constant |
| `GPI$VBA2026` | VBA project lock | VBE Properties (not in code) |

**Risk note:** Storing sheet password in VBA code is a known Excel limitation. VBA project password provides the outer shield. For production, consider obfuscating or using a hash comparison if higher security is needed. This is acceptable for an internal industrial system.
