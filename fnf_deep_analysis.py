#!/usr/bin/env python3
"""Deep Full & Final (F&F) analysis for HR/CHRO reporting.

This script reads two years of F&F data from Excel/CSV and creates an
executive-ready Excel workbook plus charts and cleaned row-level data.

Example:
    python fnf_deep_analysis.py --input fnf_data.xlsx --output-dir fnf_analysis_output
"""

from __future__ import annotations

import argparse
import re
from pathlib import Path
from typing import Iterable

import numpy as np
import pandas as pd

try:
    import matplotlib.pyplot as plt
    import seaborn as sns
except ImportError as exc:  # pragma: no cover - dependency guard for users
    raise SystemExit(
        "Missing charting libraries. Install dependencies with: "
        "pip install pandas numpy openpyxl matplotlib seaborn"
    ) from exc


DATE_COLUMNS = ["DOJ", "Exit Date", "F&F close Date"]
AMOUNT_COLUMNS = [
    "F&F Amount",
    "IT Recovery",
    "COD Recovery",
    "Shipment debit",
    "Defcom recovery",
    "Finance - Salary Advance / Loan",
    "Relocation",
]
DEPARTMENT_DEBIT_COLUMNS = AMOUNT_COLUMNS[1:]
EXPECTED_COLUMNS = [
    "E-Code",
    "Full Name",
    "DOJ",
    "Exit Date",
    "Designation",
    "Grade",
    "Final Status",
    "Reasons",
    "Remarks-Anmol",
    "F&F Amount",
    "IT Recovery",
    "COD Recovery",
    "Shipment debit",
    "Defcom recovery",
    "Finance - Salary Advance / Loan",
    "Relocation",
    "Reporting Manager Clearance",
    "F&F close Date",
    "TAT",
    "remarks on recovery",
    "Level 1",
    "Level 2",
    "Level 3",
    "Level 4",
]


CURRENCY_FORMAT = '₹#,##0;[Red]-₹#,##0;₹0'
NUMBER_FORMAT = '#,##0.0'
PERCENT_FORMAT = '0.0%'


def normalise_column_name(value: object) -> str:
    """Standardise column names while preserving business wording."""
    text = str(value).replace("\n", " ").strip()
    text = re.sub(r"\s+", " ", text)
    aliases = {
        "exit date": "Exit Date",
        "fnf close date": "F&F close Date",
        "f&f close date": "F&F close Date",
        "f & f close date": "F&F close Date",
        "f&f amount": "F&F Amount",
        "f & f amount": "F&F Amount",
        "cod recovery": "COD Recovery",
        "it recovery": "IT Recovery",
        "shipment debit": "Shipment debit",
        "defcom recovery": "Defcom recovery",
        "finance - salary advance / loan": "Finance - Salary Advance / Loan",
        "finance salary advance loan": "Finance - Salary Advance / Loan",
        "reporting manager clearance": "Reporting Manager Clearance",
        "remarks-anmol": "Remarks-Anmol",
        "remarks on recovery": "remarks on recovery",
        "e-code": "E-Code",
        "ecode": "E-Code",
        "full name": "Full Name",
        "final status": "Final Status",
        "tat": "TAT",
        "doj": "DOJ",
    }
    return aliases.get(text.lower(), text)


def read_input(path: Path, sheet_name: str | int | None) -> pd.DataFrame:
    """Read CSV/XLS/XLSX input and return a DataFrame with normalised headers."""
    if not path.exists():
        raise FileNotFoundError(f"Input file does not exist: {path}")

    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xls", ".xlsm"}:
        frame = pd.read_excel(path, sheet_name=sheet_name or 0)
    elif suffix == ".csv":
        frame = pd.read_csv(path)
    else:
        raise ValueError("Input must be .xlsx, .xls, .xlsm, or .csv")

    frame.columns = [normalise_column_name(column) for column in frame.columns]
    return frame


def parse_money(series: pd.Series) -> pd.Series:
    """Convert values such as '₹1,200', '(500)', and blanks to numeric values."""
    cleaned = (
        series.astype(str)
        .str.replace(r"[₹$,]", "", regex=True)
        .str.replace(r"^\((.*)\)$", r"-\1", regex=True)
        .str.replace(r"[^0-9.\-]", "", regex=True)
        .replace({"": np.nan, "nan": np.nan, "None": np.nan})
    )
    return pd.to_numeric(cleaned, errors="coerce").fillna(0)


def clean_data(frame: pd.DataFrame) -> pd.DataFrame:
    """Clean dates, money columns, text fields, and derived CHRO metrics."""
    data = frame.copy()

    for column in EXPECTED_COLUMNS:
        if column not in data.columns:
            data[column] = np.nan

    for column in DATE_COLUMNS:
        data[column] = pd.to_datetime(data[column], errors="coerce", dayfirst=True)

    for column in AMOUNT_COLUMNS:
        data[column] = parse_money(data[column])

    data["TAT"] = pd.to_numeric(data["TAT"], errors="coerce")
    calculated_tat = (data["F&F close Date"] - data["Exit Date"]).dt.days
    data["TAT"] = data["TAT"].fillna(calculated_tat)

    text_columns = [column for column in data.columns if data[column].dtype == "object"]
    for column in text_columns:
        data[column] = data[column].astype(str).str.strip().replace({"": "Unknown", "nan": "Unknown"})

    data["Exit Month"] = data["Exit Date"].dt.to_period("M").astype(str).replace("NaT", "Unknown")
    data["Exit Quarter"] = data["Exit Date"].dt.to_period("Q").astype(str).replace("NaT", "Unknown")
    data["Exit Year"] = data["Exit Date"].dt.year
    data["Tenure Days"] = (data["Exit Date"] - data["DOJ"]).dt.days
    data["Tenure Years"] = (data["Tenure Days"] / 365.25).round(2)
    data["Tenure Bucket"] = pd.cut(
        data["Tenure Years"],
        bins=[-np.inf, 0.5, 1, 2, 3, 5, np.inf],
        labels=["<6 months", "6-12 months", "1-2 years", "2-3 years", "3-5 years", "5+ years"],
    ).astype(str).replace("nan", "Unknown")
    data["Total Recovery"] = data[DEPARTMENT_DEBIT_COLUMNS].sum(axis=1)
    data["Closure Status"] = np.where(data["F&F close Date"].notna(), "Closed", "Open")
    data["Booked Recovery"] = np.where(data["Closure Status"].eq("Closed"), data["Total Recovery"], 0)
    data["Pending Debit Not Booked"] = np.where(data["Closure Status"].eq("Open"), data["Total Recovery"], 0)
    data["Net Payable After Booked Recovery"] = data["F&F Amount"] - data["Booked Recovery"]
    data["Potential Net Payable If Agreed"] = data["F&F Amount"] - data["Total Recovery"]
    data["Recovery % of F&F"] = np.where(data["F&F Amount"].ne(0), data["Total Recovery"] / data["F&F Amount"], 0)
    data["Has Department Debit"] = np.where(data["Total Recovery"].gt(0), "Yes", "No")
    data["Pending Due To Disputed Debit"] = np.where(data["Pending Debit Not Booked"].gt(0), "Yes", "No")
    data["TAT Bucket"] = pd.cut(
        data["TAT"],
        bins=[-np.inf, 7, 15, 30, 45, 60, np.inf],
        labels=["0-7 days", "8-15 days", "16-30 days", "31-45 days", "46-60 days", "60+ days"],
    ).astype(str).replace("nan", "Open/Unknown")
    data["Delayed >30 Days"] = np.where(data["TAT"].gt(30), "Yes", "No")
    data["Open Ageing Days"] = np.where(data["Closure Status"].eq("Open"), data["TAT"], np.nan)
    data["Open Ageing Bucket"] = pd.cut(
        data["Open Ageing Days"],
        bins=[-np.inf, 15, 30, 45, 60, 90, np.inf],
        labels=["0-15 days", "16-30 days", "31-45 days", "46-60 days", "61-90 days", "90+ days"],
    ).astype(str).replace("nan", "Closed")
    data["Primary Pending Debit Type"] = data[DEPARTMENT_DEBIT_COLUMNS].idxmax(axis=1)
    data.loc[data["Pending Debit Not Booked"].le(0), "Primary Pending Debit Type"] = "No pending debit"
    return data


def safe_rate(numerator: float, denominator: float) -> float:
    return 0.0 if denominator == 0 else float(numerator) / float(denominator)


def summarise_by(data: pd.DataFrame, column: str) -> pd.DataFrame:
    """Create a repeatable executive summary by dimension."""
    summary = (
        data.groupby(column, dropna=False)
        .agg(
            Employees=("E-Code", "count"),
            Closed=("Closure Status", lambda x: (x == "Closed").sum()),
            Open=("Closure Status", lambda x: (x == "Open").sum()),
            Avg_TAT=("TAT", "mean"),
            Median_TAT=("TAT", "median"),
            Delayed_30_Days=("Delayed >30 Days", lambda x: (x == "Yes").sum()),
            Total_FNF_Amount=("F&F Amount", "sum"),
            Total_Recovery=("Total Recovery", "sum"),
            Booked_Recovery=("Booked Recovery", "sum"),
            Pending_Debit_Not_Booked=("Pending Debit Not Booked", "sum"),
            Potential_Net_Payable=("Potential Net Payable If Agreed", "sum"),
        )
        .reset_index()
        .sort_values(["Employees", "Total_Recovery"], ascending=False)
    )
    summary["Closure_Rate"] = summary.apply(lambda row: safe_rate(row["Closed"], row["Employees"]), axis=1)
    summary["Delay_Rate_30_Days"] = summary.apply(lambda row: safe_rate(row["Delayed_30_Days"], row["Employees"]), axis=1)
    return summary


def build_kpis(data: pd.DataFrame) -> pd.DataFrame:
    """Create headline metrics for the CHRO's first slide."""
    total = len(data)
    return pd.DataFrame(
        [
            ("Total F&F cases", total),
            ("Closed cases", int((data["Closure Status"] == "Closed").sum())),
            ("Open cases", int((data["Closure Status"] == "Open").sum())),
            ("Closure rate", safe_rate((data["Closure Status"] == "Closed").sum(), total)),
            ("Average TAT", data["TAT"].mean()),
            ("Median TAT", data["TAT"].median()),
            ("Cases delayed >30 days", int((data["Delayed >30 Days"] == "Yes").sum())),
            ("Delay rate >30 days", safe_rate((data["Delayed >30 Days"] == "Yes").sum(), total)),
            ("Total F&F amount", data["F&F Amount"].sum()),
            ("Total recovery", data["Total Recovery"].sum()),
            ("Net payable after booked recovery", data["Net Payable After Booked Recovery"].sum()),
            ("Potential net payable if debits agreed", data["Potential Net Payable If Agreed"].sum()),
            ("Employees with department debit", int((data["Has Department Debit"] == "Yes").sum())),
            ("Department debit incidence", safe_rate((data["Has Department Debit"] == "Yes").sum(), total)),
            ("Pending debit not booked", data["Pending Debit Not Booked"].sum()),
            ("Pending cases due to disputed debit", int((data["Pending Due To Disputed Debit"] == "Yes").sum())),
        ],
        columns=["Metric", "Value"],
    )


def build_recovery_mix(data: pd.DataFrame) -> pd.DataFrame:
    mix = data[DEPARTMENT_DEBIT_COLUMNS].sum().reset_index()
    mix.columns = ["Recovery Type", "Amount"]
    total = mix["Amount"].sum()
    mix["Share"] = np.where(total == 0, 0, mix["Amount"] / total)
    return mix.sort_values("Amount", ascending=False)


def build_pending_debit_mix(data: pd.DataFrame) -> pd.DataFrame:
    """Show department debits in pending cases that are not booked yet."""
    pending = data[data["Closure Status"].eq("Open")]
    mix = pending[DEPARTMENT_DEBIT_COLUMNS].sum().reset_index()
    mix.columns = ["Department Debit Type", "Pending Debit Not Booked"]
    total = mix["Pending Debit Not Booked"].sum()
    mix["Share"] = np.where(total == 0, 0, mix["Pending Debit Not Booked"] / total)
    mix["Pending Cases With Debit"] = [int((pending[column] > 0).sum()) for column in DEPARTMENT_DEBIT_COLUMNS]
    return mix.sort_values("Pending Debit Not Booked", ascending=False)


def build_pending_case_register(data: pd.DataFrame) -> pd.DataFrame:
    """Create a focused pending F&F register for follow-up and governance."""
    columns = [
        "E-Code",
        "Full Name",
        "Exit Date",
        "Designation",
        "Grade",
        "Reasons",
        "F&F Amount",
        *DEPARTMENT_DEBIT_COLUMNS,
        "Pending Debit Not Booked",
        "Potential Net Payable If Agreed",
        "Open Ageing Days",
        "Open Ageing Bucket",
        "Primary Pending Debit Type",
        "Reporting Manager Clearance",
        "remarks on recovery",
        "Level 1",
        "Level 2",
        "Level 3",
        "Level 4",
    ]
    return data[data["Closure Status"].eq("Open")][columns].sort_values(
        ["Pending Debit Not Booked", "Open Ageing Days"], ascending=False
    )


def build_insights(data: pd.DataFrame) -> pd.DataFrame:
    """Generate plain-English observations for leadership review."""
    insights: list[str] = []
    if data.empty:
        return pd.DataFrame({"Insight": ["No records found in the input file."]})

    top_reason = summarise_by(data, "Reasons").head(1)
    if not top_reason.empty:
        insights.append(f"Top exit/F&F reason is '{top_reason.iloc[0]['Reasons']}' with {int(top_reason.iloc[0]['Employees'])} cases.")

    top_delay = summarise_by(data, "Grade").sort_values("Avg_TAT", ascending=False).head(1)
    if not top_delay.empty:
        insights.append(f"Grade '{top_delay.iloc[0]['Grade']}' has the highest average TAT at {top_delay.iloc[0]['Avg_TAT']:.1f} days.")

    recovery_mix = build_recovery_mix(data).head(1)
    if not recovery_mix.empty and recovery_mix.iloc[0]["Amount"] > 0:
        insights.append(f"Largest recovery category is {recovery_mix.iloc[0]['Recovery Type']} contributing {recovery_mix.iloc[0]['Share']:.1%} of total recovery.")

    delayed_rate = safe_rate((data["Delayed >30 Days"] == "Yes").sum(), len(data))
    insights.append(f"{delayed_rate:.1%} of cases have TAT above 30 days; these should be reviewed for process bottlenecks.")

    open_cases = int((data["Closure Status"] == "Open").sum())
    pending_debit = data["Pending Debit Not Booked"].sum()
    disputed_cases = int((data["Pending Due To Disputed Debit"] == "Yes").sum())
    insights.append(f"There are {open_cases} open F&F cases requiring follow-up and owner-wise ageing review.")
    insights.append(f"Pending department debits of {pending_debit:,.0f} are not booked because employee agreement is pending across {disputed_cases} open cases.")
    return pd.DataFrame({"Insight": insights})


def save_chart(path: Path, title: str, xlabel: str, ylabel: str, data: pd.DataFrame, x: str, y: str, kind: str = "bar") -> None:
    plt.figure(figsize=(11, 6))
    if kind == "line":
        sns.lineplot(data=data, x=x, y=y, marker="o")
    else:
        sns.barplot(data=data, x=x, y=y)
        plt.xticks(rotation=35, ha="right")
    plt.title(title)
    plt.xlabel(xlabel)
    plt.ylabel(ylabel)
    plt.tight_layout()
    plt.savefig(path, dpi=180)
    plt.close()


def create_charts(data: pd.DataFrame, output_dir: Path) -> list[Path]:
    """Create PNG charts that can be pasted into CHRO presentation slides."""
    chart_dir = output_dir / "charts"
    chart_dir.mkdir(parents=True, exist_ok=True)
    charts: list[Path] = []

    monthly = summarise_by(data[data["Exit Month"] != "Unknown"], "Exit Month").sort_values("Exit Month")
    if not monthly.empty:
        path = chart_dir / "monthly_fnf_cases.png"
        save_chart(path, "Monthly F&F Cases", "Exit Month", "Employees", monthly, "Exit Month", "Employees", "line")
        charts.append(path)

    tat_bucket = summarise_by(data, "TAT Bucket")
    if not tat_bucket.empty:
        path = chart_dir / "tat_bucket_distribution.png"
        save_chart(path, "TAT Bucket Distribution", "TAT Bucket", "Employees", tat_bucket, "TAT Bucket", "Employees")
        charts.append(path)

    recovery_mix = build_recovery_mix(data)
    if not recovery_mix.empty:
        path = chart_dir / "recovery_mix.png"
        save_chart(path, "Recovery Mix", "Recovery Type", "Amount", recovery_mix, "Recovery Type", "Amount")
        charts.append(path)

    grade = summarise_by(data, "Grade").head(15)
    if not grade.empty:
        path = chart_dir / "grade_wise_cases.png"
        save_chart(path, "Grade-wise F&F Cases", "Grade", "Employees", grade, "Grade", "Employees")
        charts.append(path)

    return charts


def autosize_columns(writer: pd.ExcelWriter, sheet_names: Iterable[str]) -> None:
    for sheet_name in sheet_names:
        worksheet = writer.sheets[sheet_name]
        for column_cells in worksheet.columns:
            max_length = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells)
            worksheet.column_dimensions[column_cells[0].column_letter].width = min(max(max_length + 2, 12), 45)


def write_excel_report(data: pd.DataFrame, output_path: Path) -> None:
    """Write all analysis tabs into a single Excel report."""
    sheets = {
        "Executive KPIs": build_kpis(data),
        "Leadership Insights": build_insights(data),
        "Monthly Trend": summarise_by(data, "Exit Month"),
        "Quarterly Trend": summarise_by(data, "Exit Quarter"),
        "Grade Analysis": summarise_by(data, "Grade"),
        "Designation Analysis": summarise_by(data, "Designation"),
        "Reason Analysis": summarise_by(data, "Reasons"),
        "Status Analysis": summarise_by(data, "Final Status"),
        "TAT Buckets": summarise_by(data, "TAT Bucket"),
        "Tenure Buckets": summarise_by(data, "Tenure Bucket"),
        "Recovery Mix": build_recovery_mix(data),
        "Pending Debit Mix": build_pending_debit_mix(data),
        "Pending Ageing": summarise_by(data[data["Closure Status"].eq("Open")], "Open Ageing Bucket"),
        "Pending By Debit Type": summarise_by(data[data["Closure Status"].eq("Open")], "Primary Pending Debit Type"),
        "Pending By Level 1": summarise_by(data[data["Closure Status"].eq("Open")], "Level 1"),
        "Pending By Level 2": summarise_by(data[data["Closure Status"].eq("Open")], "Level 2"),
        "Manager Clearance": summarise_by(data, "Reporting Manager Clearance"),
        "Pending Case Register": build_pending_case_register(data),
        "Cleaned Data": data,
    }

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, sheet_data in sheets.items():
            sheet_data.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        autosize_columns(writer, [name[:31] for name in sheets])

        for sheet_name in ["Executive KPIs", "Recovery Mix", "Pending Debit Mix"]:
            worksheet = writer.sheets[sheet_name]
            for row in worksheet.iter_rows(min_row=2):
                for cell in row:
                    if isinstance(cell.value, float) and "rate" in str(row[0].value).lower():
                        cell.number_format = PERCENT_FORMAT
                    elif isinstance(cell.value, (int, float)):
                        cell.number_format = NUMBER_FORMAT


def run_analysis(input_path: Path, output_dir: Path, sheet_name: str | int | None) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    raw = read_input(input_path, sheet_name)
    cleaned = clean_data(raw)
    cleaned.to_csv(output_dir / "cleaned_fnf_data.csv", index=False)
    write_excel_report(cleaned, output_dir / "fnf_deep_analysis_report.xlsx")
    charts = create_charts(cleaned, output_dir)

    print("F&F deep analysis completed.")
    print(f"Rows analysed: {len(cleaned):,}")
    print(f"Excel report: {output_dir / 'fnf_deep_analysis_report.xlsx'}")
    print(f"Cleaned data: {output_dir / 'cleaned_fnf_data.csv'}")
    for chart in charts:
        print(f"Chart: {chart}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Deep analysis of Full & Final settlement data.")
    parser.add_argument("--input", required=True, type=Path, help="Path to the F&F Excel or CSV file.")
    parser.add_argument("--output-dir", default=Path("fnf_analysis_output"), type=Path, help="Folder for reports and charts.")
    parser.add_argument("--sheet-name", default=None, help="Excel sheet name. Defaults to the first sheet.")
    return parser


def main() -> None:
    args = build_parser().parse_args()
    run_analysis(args.input, args.output_dir, args.sheet_name)


if __name__ == "__main__":
    main()
