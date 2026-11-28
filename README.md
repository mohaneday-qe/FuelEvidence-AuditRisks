# Fuel Evidence Checks & Audit Risk

Case study for the Government of Alberta Data Scientist assessment (JR 89382).
Fuel invoices and distance logs as evidence, with intentional noise and gaps.
The proposed solution is AWS-based.

## Files

| File | What it is |
|---|---|
| `Fuel_Audit_CaseStudy_Report.docx` | The case study report (25 sections, 17 pages). The file to submit. |
| `Fuel_Audit_CaseStudy_18_Slides.pptx` | The slide deck (18 slides). |
| `fuel_audit.py` | Runnable Python script. Runs the checks from report section 7 on the real Excel log. Python 3, standard library only. No extra packages needed. |
| `Distance_log_1.xlsx` | Sample distance log (Excel, 21 rows). Read by the script. |
| `Distance_log_2.pdf` | Sample distance log (scanned PDF, 7 pages). |
| `Fuel_Invoices.docx` | Sample fuel invoices (14 receipt images). |
| `Assessment_Handout-DS-89382.pdf` | The assessment handout. |

## How to run the script

1. Put `fuel_audit.py` and `Distance_log_1.xlsx` in the same folder.
2. Run: `python fuel_audit.py`
3. The script reads the Excel log, runs the checks, and prints the results.

## Key findings

- The earlier report misread the 6 May 2022 trip. The log is internally consistent: total 820 km, Alberta 600 km, British Columbia 220 km. The correct fuel split of 500 L is Alberta 365.85 L (73.17%) and British Columbia 134.15 L (26.83%).
- Thunder Bay to Kingston: odometer distance 625 km, stated distance 1,625 km. Gap 1,000 km.
- Brooks to Edmonton: odometer distance 498 km, stated distance 450 km. Gap 48 km.
- The same 30 km odometer interval appears twice (Langley to Burnaby, 4 May 2016 and 23 August 2020).
- 9 of the 21 Excel rows have no date. 5 formulas are in the End_Odometer column.
- PDF log splits: 25 February 2022 and 31 January 2022 are both 50 km short; 1 June 2022 is missing the Alberta split.

A flag is not proof of an error or fraud. It tells the auditor what to check next.

## Source files

The four input files (`Distance_log_1.xlsx`, `Distance_log_2.pdf`, `Fuel_Invoices.docx`, `Assessment_Handout-DS-89382.pdf`) are the originals, unmodified.
