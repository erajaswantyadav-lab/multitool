#!/usr/bin/env python3
"""Salary structure revision utility.

Reads employee salary records from CSV and applies configurable revision logic.
"""

from __future__ import annotations

import argparse
import csv
import json
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Tuple


@dataclass
class RevisionConfig:
    rating_hike_pct: Dict[str, float]
    floor_hike_pct: float
    max_hike_pct: float
    hra_pct: float
    special_allowance_pct: float
    pf_employee_pct: float
    pf_employer_pct: float
    professional_tax: float


DEFAULT_CONFIG = RevisionConfig(
    rating_hike_pct={
        "A+": 20.0,
        "A": 15.0,
        "B": 10.0,
        "C": 5.0,
        "D": 0.0,
    },
    floor_hike_pct=3.0,
    max_hike_pct=30.0,
    hra_pct=40.0,
    special_allowance_pct=20.0,
    pf_employee_pct=12.0,
    pf_employer_pct=12.0,
    professional_tax=200.0,
)


def load_config(path: str | None) -> RevisionConfig:
    if not path:
        return DEFAULT_CONFIG

    data = json.loads(Path(path).read_text())
    return RevisionConfig(
        rating_hike_pct=data.get("rating_hike_pct", DEFAULT_CONFIG.rating_hike_pct),
        floor_hike_pct=float(data.get("floor_hike_pct", DEFAULT_CONFIG.floor_hike_pct)),
        max_hike_pct=float(data.get("max_hike_pct", DEFAULT_CONFIG.max_hike_pct)),
        hra_pct=float(data.get("hra_pct", DEFAULT_CONFIG.hra_pct)),
        special_allowance_pct=float(
            data.get("special_allowance_pct", DEFAULT_CONFIG.special_allowance_pct)
        ),
        pf_employee_pct=float(
            data.get("pf_employee_pct", DEFAULT_CONFIG.pf_employee_pct)
        ),
        pf_employer_pct=float(
            data.get("pf_employer_pct", DEFAULT_CONFIG.pf_employer_pct)
        ),
        professional_tax=float(
            data.get("professional_tax", DEFAULT_CONFIG.professional_tax)
        ),
    )


def _clamp(value: float, low: float, high: float) -> float:
    return max(low, min(value, high))


def revise_salary_record(record: Dict[str, str], cfg: RevisionConfig) -> Dict[str, str]:
    """Apply revision logic to one employee record.

    Required input fields: employee_id, employee_name, ctc, rating, variable_pay_pct
    """
    old_ctc = float(record["ctc"])
    rating = record["rating"].strip().upper()
    variable_pay_pct = float(record.get("variable_pay_pct", "0"))

    hike_pct = cfg.rating_hike_pct.get(rating, cfg.floor_hike_pct)
    hike_pct = _clamp(hike_pct, cfg.floor_hike_pct, cfg.max_hike_pct)

    revised_ctc = old_ctc * (1 + hike_pct / 100.0)
    fixed_ctc = revised_ctc * (1 - variable_pay_pct / 100.0)

    basic = fixed_ctc * 0.50
    hra = basic * (cfg.hra_pct / 100.0)
    special_allowance = basic * (cfg.special_allowance_pct / 100.0)
    other_allowance = max(0.0, fixed_ctc - (basic + hra + special_allowance))

    pf_employee = basic * (cfg.pf_employee_pct / 100.0)
    pf_employer = basic * (cfg.pf_employer_pct / 100.0)

    gross_monthly = fixed_ctc / 12.0
    net_monthly_est = gross_monthly - pf_employee - cfg.professional_tax

    out = dict(record)
    out.update(
        {
            "hike_pct": f"{hike_pct:.2f}",
            "revised_ctc": f"{revised_ctc:.2f}",
            "fixed_ctc": f"{fixed_ctc:.2f}",
            "basic": f"{basic:.2f}",
            "hra": f"{hra:.2f}",
            "special_allowance": f"{special_allowance:.2f}",
            "other_allowance": f"{other_allowance:.2f}",
            "pf_employee": f"{pf_employee:.2f}",
            "pf_employer": f"{pf_employer:.2f}",
            "gross_monthly": f"{gross_monthly:.2f}",
            "net_monthly_est": f"{net_monthly_est:.2f}",
        }
    )
    return out


def process_records(rows: Iterable[Dict[str, str]], cfg: RevisionConfig) -> List[Dict[str, str]]:
    return [revise_salary_record(row, cfg) for row in rows]


def run(input_csv: str, output_csv: str, config_path: str | None) -> Tuple[int, Path]:
    cfg = load_config(config_path)

    with open(input_csv, newline="", encoding="utf-8") as inf:
        rows = list(csv.DictReader(inf))

    output_rows = process_records(rows, cfg)
    out_path = Path(output_csv)

    if not output_rows:
        out_path.write_text("", encoding="utf-8")
        return 0, out_path

    fieldnames = list(output_rows[0].keys())
    with open(out_path, "w", newline="", encoding="utf-8") as outf:
        writer = csv.DictWriter(outf, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(output_rows)

    return len(output_rows), out_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Salary structure revision script")
    parser.add_argument("--input", required=True, help="Input employee CSV path")
    parser.add_argument("--output", required=True, help="Output revised CSV path")
    parser.add_argument(
        "--config",
        required=False,
        help="Optional JSON config for revision rules",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    processed, output_path = run(args.input, args.output, args.config)
    print(f"Processed {processed} employees. Output: {output_path}")


if __name__ == "__main__":
    main()
