#!/usr/bin/env python3
"""Scan project Excel files and produce a financial-analysis-friendly report."""

from __future__ import annotations

import argparse
import json
import math
import numbers
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd


EXCEL_SUFFIXES = {".xlsx", ".xlsm", ".xls"}
DEFAULT_SKIP_DIRS = {
    ".git",
    ".hg",
    ".svn",
    ".venv",
    "venv",
    "env",
    "__pycache__",
    "node_modules",
    "dist",
    "build",
    ".next",
    ".turbo",
    ".idea",
    ".vscode",
}
FINANCE_KEYWORDS = {
    "revenue",
    "sales",
    "income",
    "turnover",
    "cost",
    "expense",
    "profit",
    "margin",
    "ebitda",
    "cash",
    "budget",
    "forecast",
    "actual",
    "realizado",
    "orcado",
    "receivable",
    "payable",
    "capex",
    "opex",
}
DATE_KEYWORDS = {
    "date",
    "month",
    "year",
    "period",
    "competencia",
    "mes",
    "ano",
    "data",
}
ACTUAL_TOKENS = {"actual", "real", "realizado", "resultado", "valor real"}
BUDGET_TOKENS = {"budget", "orcado", "orçado", "planned", "plan", "forecast", "previsto"}


@dataclass
class ColumnProfile:
    name: str
    dtype: str
    non_null: int
    missing: int
    sample_values: list[str]
    stats: dict[str, Any]
    notes: list[str]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Inspect Excel files in a project and summarize them for financial analysis."
    )
    parser.add_argument(
        "--project-root",
        default=".",
        help="Project directory to scan recursively. Defaults to current directory.",
    )
    parser.add_argument(
        "--output",
        help="Optional path to save the generated markdown report. Prints to stdout when omitted.",
    )
    parser.add_argument(
        "--max-files",
        type=int,
        default=10,
        help="Maximum number of Excel workbooks to profile.",
    )
    parser.add_argument(
        "--max-columns",
        type=int,
        default=12,
        help="Maximum number of columns to profile deeply per sheet.",
    )
    parser.add_argument(
        "--sample-rows",
        type=int,
        default=5,
        help="Number of sample values to show per column.",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        help="Emit JSON instead of markdown.",
    )
    return parser.parse_args()


def normalize(text: Any) -> str:
    text = "" if text is None else str(text)
    return re.sub(r"\s+", " ", text.strip().lower())


def looks_financial(name: str) -> bool:
    normalized = normalize(name)
    return any(keyword in normalized for keyword in FINANCE_KEYWORDS)


def looks_date_like(name: str) -> bool:
    normalized = normalize(name)
    return any(keyword in normalized for keyword in DATE_KEYWORDS)


def iter_excel_files(project_root: Path) -> list[Path]:
    files: list[Path] = []
    for path in project_root.rglob("*"):
        if not path.is_file():
            continue
        if path.suffix.lower() not in EXCEL_SUFFIXES:
            continue
        if any(part in DEFAULT_SKIP_DIRS for part in path.parts):
            continue
        files.append(path)
    return sorted(files)


def safe_float(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, numbers.Real):
        if math.isnan(float(value)) or math.isinf(float(value)):
            return None
        return float(value)
    return None


def pct_change(first: float, last: float) -> float | None:
    if first == 0:
        return None
    return ((last - first) / abs(first)) * 100.0


def numeric_series(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce").dropna()


def identify_variance_pair(columns: list[str]) -> tuple[str, str] | None:
    actual_candidates = []
    budget_candidates = []
    for col in columns:
        normalized = normalize(col)
        if any(token in normalized for token in ACTUAL_TOKENS):
            actual_candidates.append(col)
        if any(token in normalized for token in BUDGET_TOKENS):
            budget_candidates.append(col)
    if actual_candidates and budget_candidates:
        return actual_candidates[0], budget_candidates[0]
    return None


def profile_column(series: pd.Series, sample_rows: int) -> ColumnProfile:
    non_null = int(series.notna().sum())
    missing = int(series.isna().sum())
    samples = [
        str(value)
        for value in series.dropna().astype(str).head(sample_rows).tolist()
    ]
    notes: list[str] = []
    stats: dict[str, Any] = {}

    numeric = numeric_series(series)
    if not numeric.empty:
        stats = {
            "sum": round(float(numeric.sum()), 4),
            "mean": round(float(numeric.mean()), 4),
            "min": round(float(numeric.min()), 4),
            "max": round(float(numeric.max()), 4),
        }
        if looks_financial(series.name):
            notes.append("financial-signal")
    elif pd.api.types.is_datetime64_any_dtype(series):
        stats = {
            "min": str(series.min()),
            "max": str(series.max()),
        }
        notes.append("date-series")
    else:
        unique_values = int(series.nunique(dropna=True))
        stats = {"unique_values": unique_values}
        if looks_date_like(series.name):
            notes.append("possible-period-dimension")

    return ColumnProfile(
        name=str(series.name),
        dtype=str(series.dtype),
        non_null=non_null,
        missing=missing,
        sample_values=samples,
        stats=stats,
        notes=notes,
    )


def sheet_summary(df: pd.DataFrame, max_columns: int, sample_rows: int) -> dict[str, Any]:
    clean_df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
    summary: dict[str, Any] = {
        "rows": int(clean_df.shape[0]),
        "columns": int(clean_df.shape[1]),
        "column_names": [str(col) for col in clean_df.columns.tolist()],
        "column_profiles": [],
        "financial_signals": [],
    }
    if clean_df.empty:
        return summary

    profiled_columns = list(clean_df.columns[:max_columns])
    summary["column_profiles"] = [
        profile_column(clean_df[column], sample_rows).__dict__
        for column in profiled_columns
    ]

    numeric_cols = [
        col for col in clean_df.columns if not numeric_series(clean_df[col]).empty
    ]
    if numeric_cols:
        signal_parts = []
        for col in numeric_cols[:4]:
            values = numeric_series(clean_df[col])
            signal_parts.append(
                {
                    "column": str(col),
                    "sum": round(float(values.sum()), 4),
                    "mean": round(float(values.mean()), 4),
                }
            )
        summary["financial_signals"].append(
            {"type": "numeric-overview", "details": signal_parts}
        )

    pair = identify_variance_pair([str(col) for col in clean_df.columns])
    if pair:
        actual_col, budget_col = pair
        actual = numeric_series(clean_df[actual_col])
        budget = numeric_series(clean_df[budget_col])
        paired = pd.concat([actual.reset_index(drop=True), budget.reset_index(drop=True)], axis=1)
        paired.columns = [actual_col, budget_col]
        paired = paired.dropna()
        if not paired.empty:
            actual_total = float(paired[actual_col].sum())
            budget_total = float(paired[budget_col].sum())
            variance = actual_total - budget_total
            variance_pct = pct_change(budget_total, actual_total)
            summary["financial_signals"].append(
                {
                    "type": "actual-vs-budget",
                    "details": {
                        "actual_column": actual_col,
                        "budget_column": budget_col,
                        "actual_total": round(actual_total, 4),
                        "budget_total": round(budget_total, 4),
                        "variance": round(variance, 4),
                        "variance_pct": None if variance_pct is None else round(variance_pct, 4),
                    },
                }
            )

    date_cols = [col for col in clean_df.columns if looks_date_like(col)]
    if date_cols and numeric_cols:
        date_col = date_cols[0]
        value_col = numeric_cols[0]
        dated = clean_df[[date_col, value_col]].copy()
        dated[date_col] = pd.to_datetime(dated[date_col], errors="coerce")
        dated[value_col] = pd.to_numeric(dated[value_col], errors="coerce")
        dated = dated.dropna().sort_values(date_col)
        if len(dated) >= 2:
            first_value = safe_float(dated[value_col].iloc[0])
            last_value = safe_float(dated[value_col].iloc[-1])
            if first_value is not None and last_value is not None:
                growth = pct_change(first_value, last_value)
                summary["financial_signals"].append(
                    {
                        "type": "trend",
                        "details": {
                            "date_column": str(date_col),
                            "value_column": str(value_col),
                            "first_period": str(dated[date_col].iloc[0].date()),
                            "last_period": str(dated[date_col].iloc[-1].date()),
                            "first_value": round(first_value, 4),
                            "last_value": round(last_value, 4),
                            "growth_pct": None if growth is None else round(growth, 4),
                        },
                    }
                )

    return summary


def workbook_summary(path: Path, args: argparse.Namespace) -> dict[str, Any]:
    workbook: dict[str, Any] = {
        "file": str(path),
        "sheets": [],
        "errors": [],
    }
    try:
        excel_file = pd.ExcelFile(path)
    except Exception as exc:
        workbook["errors"].append(f"Could not open workbook: {exc}")
        return workbook

    for sheet_name in excel_file.sheet_names:
        try:
            df = excel_file.parse(sheet_name=sheet_name)
            workbook["sheets"].append(
                {
                    "name": sheet_name,
                    "summary": sheet_summary(df, args.max_columns, args.sample_rows),
                }
            )
        except Exception as exc:
            workbook["errors"].append(f"Sheet '{sheet_name}' failed to load: {exc}")
    return workbook


def to_markdown(report: dict[str, Any]) -> str:
    lines = [
        "# Excel Financial Context",
        "",
        f"Project root: `{report['project_root']}`",
        f"Excel files found: {report['file_count']}",
        "",
    ]
    if report["notes"]:
        lines.append("## Notes")
        lines.append("")
        for note in report["notes"]:
            lines.append(f"- {note}")
        lines.append("")

    for workbook in report["workbooks"]:
        lines.append(f"## Workbook: `{workbook['file']}`")
        lines.append("")
        if workbook["errors"]:
            for error in workbook["errors"]:
                lines.append(f"- Warning: {error}")
            lines.append("")
        for sheet in workbook["sheets"]:
            summary = sheet["summary"]
            lines.append(f"### Sheet: `{sheet['name']}`")
            lines.append("")
            lines.append(
                f"- Shape: {summary['rows']} rows x {summary['columns']} columns"
            )
            if summary["column_names"]:
                lines.append(
                    f"- Columns: {', '.join(summary['column_names'][:12])}"
                )
            for signal in summary["financial_signals"]:
                lines.append(f"- Signal `{signal['type']}`: {json.dumps(signal['details'], ensure_ascii=False)}")
            if summary["column_profiles"]:
                lines.append("- Column profiles:")
                for profile in summary["column_profiles"]:
                    stats = json.dumps(profile["stats"], ensure_ascii=False)
                    samples = ", ".join(profile["sample_values"]) or "n/a"
                    notes = ", ".join(profile["notes"]) or "none"
                    lines.append(
                        "  "
                        f"- `{profile['name']}` ({profile['dtype']}), non-null={profile['non_null']}, "
                        f"missing={profile['missing']}, stats={stats}, notes={notes}, samples={samples}"
                    )
            lines.append("")
    return "\n".join(lines).strip() + "\n"


def main() -> int:
    args = parse_args()
    project_root = Path(args.project_root).resolve()
    excel_files = iter_excel_files(project_root)
    notes: list[str] = []
    if not excel_files:
        notes.append("No Excel files were found under the selected project root.")
    if len(excel_files) > args.max_files:
        notes.append(
            f"Only the first {args.max_files} workbooks were profiled out of {len(excel_files)} found."
        )
    selected_files = excel_files[: args.max_files]
    report = {
        "project_root": str(project_root),
        "file_count": len(excel_files),
        "notes": notes,
        "workbooks": [workbook_summary(path, args) for path in selected_files],
    }

    content = json.dumps(report, indent=2, ensure_ascii=False) if args.json else to_markdown(report)
    if args.output:
        output_path = Path(args.output)
        output_path.write_text(content, encoding="utf-8")
    else:
        print(content)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
