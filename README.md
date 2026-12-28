# RTM Analysis - Real-Time Monitoring

This repository contains Excel workbooks and a case-study document for reviewing workforce attendance, shift schedules, work activity, breaks, and face-recognition event records. The workbooks are separate artifacts; this repository does not include a documented automated processing pipeline.

## Repository files

| File | Contents |
|------|----------|
| `RTM Analysis.xlsx` | Analysis workbook with `Attendance`, `Backend`, `Break Times`, `Face ID`, `SCH`, and `Work Activity` sheets. |
| `IWS_RTM_Excel_Case_Study.xlsx` | Case-study workbook with `Attendance`, `Backend`, `Face ID`, `SCH`, and `Work Activity` sheets. |
| `RTM cleaning.xlsx` | Workbook with `Attendance`, `Backend`, `Face ID`, `Labels`, `SCH`, and `Work Activity` sheets. |
| `RTM Excel Case study.pdf` | Companion case-study document. |

The workbook variants do not contain identical sheets. For example, `Break Times` is present in `RTM Analysis.xlsx` but not in the other two workbooks. Choose the workbook that matches the analysis you need rather than assuming the files are interchangeable.

## Sheet guide

| Sheet | Description |
|-------|-------------|
| `Attendance` | Attendance-related records or analysis. |
| `Backend` | Backend attendance data. |
| `Break Times` | Break interval data; available in `RTM Analysis.xlsx`. |
| `Face ID` | Face-recognition event records. |
| `Labels` | Label or lookup data; available in `RTM cleaning.xlsx`. |
| `SCH` | Schedule data. |
| `Work Activity` | Work activity records. |

Sheet descriptions are based on the workbook contents and names; verify the relevant columns and formulas in Excel before relying on a result.

## Getting started

1. Open the workbook you intend to use in Excel.
2. Review its sheet names and columns to confirm it contains the data needed for your task.
3. Before interpreting results, check that employee identifiers, dates, and time values are consistent across the relevant sheets.
4. If you edit a workbook, save a separate copy so the repository version remains unchanged.
5. Only refresh external connections or enable macros if Excel indicates they are required and you have reviewed and trust their source.

## Data handling

The workbooks include work activity and face-recognition event records. Treat workbook contents as potentially sensitive: follow applicable access and retention policies, and avoid sharing or publishing row-level data without authorization.

## Scope

The repository contains Excel workbooks and a PDF; it does not currently provide source code, a reproducible import/refresh procedure, or a documented validation process. No performance targets or outcome percentages are asserted here because they are not established by the repository contents.

## Author

**Mahmoud Abdallah**

Mahmoud_Abdallah20@outlook.com
