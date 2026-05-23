# A4 Print Architecture

## Print Design Philosophy

All printed output follows these rules:
- **A4 paper** (210mm x 297mm) exclusively
- **1px solid black borders** — no colored borders in print
- **No shadows, no gradients** — clean monochrome print
- **Liberation Sans / Arial 10pt** — universally available font
- **No emojis in print output**
- **Indian number format** — `#,##,##0` (lakhs grouping)
- **Company header** on every printed page

## Page Setup — Common Settings

Applied via VBA to all printable sheets:

```vba
Public Sub SetPageSetup(ws As Worksheet, _
                         Optional eOrientation As XlPageOrientation = xlPortrait)
    With ws.PageSetup
        ' Paper size
        .PaperSize = xlPaperA4
        .Orientation = eOrientation
        
        ' Margins (in inches — Excel uses inches internally)
        .LeftMargin = Application.InchesToPoints(0.5)
        .RightMargin = Application.InchesToPoints(0.5)
        .TopMargin = Application.InchesToPoints(0.75)
        .BottomMargin = Application.InchesToPoints(0.5)
        .HeaderMargin = Application.InchesToPoints(0.3)
        .FooterMargin = Application.InchesToPoints(0.3)
        
        ' Scaling
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False     ' Let it flow to multiple pages
        
        ' Headers/Footers
        .LeftHeader = ""
        .CenterHeader = ""
        .RightHeader = ""
        .LeftFooter = "&D"          ' Date
        .CenterFooter = "Page &P of &N"
        .RightFooter = APP_NAME & " v" & APP_VERSION
        
        ' Print quality
        .BlackAndWhite = False
        .Draft = False
        .PrintGridlines = False
        .PrintHeadings = False
        
        ' Repeat rows at top (header row)
        .PrintTitleRows = "$1:$1"
    End With
End Sub
```

## Payslip Layout — A4 Portrait (2 per page)

Each A4 page contains **2 payslips** stacked vertically. Each payslip occupies **33 rows**.

### Page Geometry

```
A4 Portrait: 210mm x 297mm
Usable print area: ~190mm x 267mm (after margins)
Row height: ~4mm per row (33 rows × 2 = 66 rows per page)
Columns: A through J (10 columns)
```

### Single Payslip Block (33 rows)

```
Row  Content                                    Height
─────────────────────────────────────────────────────────
 1   ┌─────────────────────────────────────┐    20pt
     │  GEEP POLYMERS INDIA                │
 2   │  [Address Line]                     │    14pt
 3   │  PAYSLIP FOR: APRIL 2026           │    16pt
     ├─────────────────────────────────────┤
 4   │  Emp Code: GPI-0001                │    14pt
     │  Name: RAJESH KUMAR                 │
 5   │  Dept: PRODUCTION   Desig: OPERATOR │    14pt
     ├─────────────────────────────────────┤
 6   │  Bank: SBI  A/C: XXXXXXXXXX        │    14pt
 7   │  PAN: ABCDE1234F  UAN: 100XXXXXXXXX│    14pt
     ├═════════════════════════════════════┤
 8   │  EARNINGS            │ DEDUCTIONS   │    16pt (bold)
     ├──────────────────────┼──────────────┤
 9   │  Basic        15,000 │ PF (EE) 1,800│    14pt
10   │  HRA           7,500 │ ESI (EE)  225│    14pt
11   │  Conv. Allow   1,600 │ Prof. Tax 200│    14pt
12   │  Med. Allow    1,250 │ TDS       850│    14pt
13   │  Special Allow 4,650 │ LWF         6│    14pt
14   │  OT Amount       500 │ Loan EMI    0│    14pt
15   │  Arrears          0  │ Other Ded   0│    14pt
16   │                      │              │    14pt
17   │                      │              │    14pt
18   │                      │              │    14pt
     ├──────────────────────┼──────────────┤
19   │  GROSS:       30,500 │ TOTAL:  3,081│    16pt (bold)
     ├══════════════════════╧══════════════┤
20   │           NET PAY: ₹ 27,419         │    20pt (bold, large)
     ├─────────────────────────────────────┤
21   │  Rupees Twenty Seven Thousand Four  │    12pt (italic)
     │  Hundred Nineteen Only              │
     ├─────────────────────────────────────┤
22   │  ATTENDANCE SUMMARY                 │    14pt (bold)
23   │  Working Days: 26  Present: 26      │    12pt
24   │  CL: 0  SL: 0  EL: 0  LWP: 0     │    12pt
25   │  OT Hours: 4                        │    12pt
     ├─────────────────────────────────────┤
26   │  EMPLOYER CONTRIBUTIONS             │    14pt (bold)
27   │  PF(ER): 551  Pension: 1,250        │    12pt
28   │  PF Admin: 150  ESI(ER): 991        │    12pt
     ├─────────────────────────────────────┤
29   │  CTC This Month: ₹ 33,392          │    14pt
     ├─────────────────────────────────────┤
30   │  This is a computer-generated       │    10pt (italic, gray)
     │  payslip. No signature required.    │
     ├─────────────────────────────────────┤
31   │                                     │    6pt
32   │  Employee Signature    Authorized   │    14pt
     │                        Signatory    │
33   │─ ─ ─ ─ ─ ─ ─ ─ ─ ─ ─ ─ ─ ─ ─ ─ ─│    4pt (page divider)
     └─────────────────────────────────────┘
```

### Column Width Distribution (Payslip)

| Column | Width (chars) | Purpose |
|---|---|---|
| A | 2 | Left margin / serial |
| B | 18 | Earning labels |
| C | 14 | Earning amounts |
| D | 2 | Separator |
| E | 18 | Deduction labels |
| F | 14 | Deduction amounts |
| G | 2 | Spacer |
| H | 14 | Extra data |
| I | 10 | |
| J | 2 | Right margin |

### Payslip VBA — Page Break Logic

```vba
Public Sub SetPayslipPageBreaks()
    wsPayslip.ResetAllPageBreaks
    
    Dim lLastRow As Long
    lLastRow = wsPayslip.Cells(wsPayslip.Rows.Count, 1).End(xlUp).Row
    
    ' Page break every 66 rows (2 payslips per page)
    Dim lRow As Long
    For lRow = 67 To lLastRow Step 66
        wsPayslip.HPageBreaks.Add Before:=wsPayslip.Rows(lRow)
    Next lRow
    
    ' Set print area
    wsPayslip.PageSetup.PrintArea = "A1:J" & lLastRow
End Sub
```

## Salary Register — A4 Landscape

The salary register prints in **landscape** orientation because it has 30 columns.

### Page Setup

```vba
Public Sub SetupSalaryRegPrint()
    Call SetPageSetup(wsRegister, xlLandscape)
    
    With wsRegister.PageSetup
        ' Smaller margins for landscape
        .LeftMargin = Application.InchesToPoints(0.3)
        .RightMargin = Application.InchesToPoints(0.3)
        .TopMargin = Application.InchesToPoints(0.5)
        .BottomMargin = Application.InchesToPoints(0.3)
        
        ' Scale to fit width
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        
        ' Repeat header rows
        .PrintTitleRows = "$1:$3"   ' Company header + column headers
    End With
End Sub
```

### Register Layout

```
Row 1: GEEP POLYMERS INDIA — SALARY REGISTER
Row 2: Period: APRIL 2026  |  FY: 2026-27
Row 3: Column Headers (frozen)
Row 4+: Employee data (one row per employee)
Last Row: TOTALS (bold, double border top)
```

### Register Columns (Landscape)

Groups of columns with section headers:

```
│ # │ Emp Code │ Name │ Dept │ W.Days │ Pay Days │ LOP │
│ EARNINGS ──────────────────────────────────────────── │
│ Basic │ HRA │ Conv │ Med │ Special │ OT │ Arrears │ Gross │
│ DEDUCTIONS ───────────────────────────────────────── │
│ PF │ ESI │ PT │ TDS │ LWF │ Loan │ Other │ Total Ded │
│ NET PAY │
│ EMPLOYER ─────────────────────────────────────────── │
│ PF(ER) │ Pension │ Admin │ ESI(ER) │ LWF(ER) │ CTC │
```

Font size scales down to **8pt** for landscape register to fit all columns.

## Reports — Print Specifications

### PF ECR Return

```
Orientation: Landscape
Font: 9pt
Columns: UAN, Name, Gross, EPF Wages, EPS Wages, EDLI Wages,
         EPF Contribution(EE), EPS Contribution(ER), EPF Diff(ER),
         NCP Days, Refund
Row height: 14pt
```

### ESI Return

```
Orientation: Portrait
Font: 10pt
Columns: IP No, Name, Days, Wages, IP Contribution, 
         Employer Contribution, Total
```

### Bank Statement (NEFT)

```
Orientation: Portrait
Font: 10pt
Columns: Sr, Beneficiary, Account No, IFSC, Amount, Narration
Total row at bottom
```

### Professional Tax Challan

```
Orientation: Portrait
Font: 10pt
Summary format: Total employees, total PT, period, challan details
```

## Print Execution

### Print Preview

```vba
Public Sub PreviewCurrentSheet()
    ActiveSheet.PrintPreview
End Sub
```

### Direct Print

```vba
Public Sub PrintCurrentSheet()
    ActiveSheet.PrintOut Copies:=1, Preview:=False
End Sub
```

### Export to PDF

```vba
Public Sub ExportToPDF(ws As Worksheet, sFileName As String)
    Dim sPath As String
    sPath = ThisWorkbook.Path & "\Output\"
    If Dir(sPath, vbDirectory) = "" Then MkDir sPath
    sPath = sPath & sFileName & "_" & Format(Now, "YYYYMMDD") & ".pdf"
    
    ws.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=sPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True
        
    MsgBox "PDF exported: " & sPath, vbInformation, APP_NAME
End Sub
```

## Print Testing Checklist

Before release, verify every print output:

| Output | Orientation | Pages (10 emp) | Font | Border Check |
|---|---|---|---|---|
| Payslip | Portrait | 5 (2/page) | 10-14pt | All cells bordered |
| Salary Register | Landscape | 1 | 8pt | Header bordered, data bordered |
| PF ECR | Landscape | 1 | 9pt | All cells bordered |
| ESI Return | Portrait | 1 | 10pt | All cells bordered |
| Bank Statement | Portrait | 1 | 10pt | All cells bordered |
| PT Challan | Portrait | 1 | 10pt | Summary bordered |
