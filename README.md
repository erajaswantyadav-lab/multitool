# Full & Final (F&F) Deep Analysis

This repository contains a Python script that turns two years of Full & Final settlement data into a CHRO-ready analysis pack.

## What the script produces

Running `fnf_deep_analysis.py` creates:

- `fnf_deep_analysis_report.xlsx` with tabs for executive KPIs, leadership insights, monthly and quarterly trends, grade/designation/reason/status analysis, TAT buckets, tenure buckets, recovery mix, manager clearance, pending case analysis, and cleaned row-level data.
- `cleaned_fnf_data.csv` for validation or follow-up analysis.
- PNG charts for monthly cases, TAT distribution, recovery mix, and grade-wise cases.

## Pending F&F case treatment

For open/pending F&F cases, the department debit fields below are treated as **pending debits not booked** because the debit has been received from the department but has not been agreed by the employee:

- `IT Recovery`
- `COD Recovery`
- `Shipment debit`
- `Defcom recovery`
- `Finance - Salary Advance / Loan`
- `Relocation`

The report separates booked recovery for closed cases from pending debit not booked for open cases, and adds pending analysis tabs for debit mix, ageing, primary debit type, Level 1/Level 2 ownership, and a pending case register.

## Input columns supported

The script is designed for these columns:

`E-Code`, `Full Name`, `DOJ`, `Exit Date`, `Designation`, `Grade`, `Final Status`, `Reasons`, `Remarks-Anmol`, `F&F Amount`, `IT Recovery`, `COD Recovery`, `Shipment debit`, `Defcom recovery`, `Finance - Salary Advance / Loan`, `Relocation`, `Reporting Manager Clearance`, `F&F close Date`, `TAT`, `remarks on recovery`, `Level 1`, `Level 2`, `Level 3`, `Level 4`.

Missing columns are added automatically, and common spelling/spacing variations are normalised.

## How to run

Install dependencies:

```bash
pip install pandas numpy openpyxl matplotlib seaborn
```

Run the analysis:

```bash
python fnf_deep_analysis.py --input your_fnf_file.xlsx --output-dir fnf_analysis_output
```

For a specific Excel sheet:

```bash
python fnf_deep_analysis.py --input your_fnf_file.xlsx --sheet-name "Sheet1" --output-dir fnf_analysis_output
```
