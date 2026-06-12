"""Validation and data quality reporting helpers."""

from __future__ import annotations

from collections import Counter
from typing import Any

import pandas as pd

from .schema import NOT_PROVIDED, OUTPUT_COLUMNS, UNKNOWN


def validate_record(record: dict[str, Any]) -> dict[str, Any]:
    missing_fields = [field for field in OUTPUT_COLUMNS if record.get(field) == NOT_PROVIDED]
    unknown_fields = [field for field in OUTPUT_COLUMNS if record.get(field) == UNKNOWN]
    populated_fields = len(OUTPUT_COLUMNS) - len(missing_fields) - len(unknown_fields)
    completion_pct = round((populated_fields / len(OUTPUT_COLUMNS)) * 100, 2)

    return {
        "Missing Fields": ", ".join(missing_fields) if missing_fields else "None",
        "Unknown Fields": ", ".join(unknown_fields) if unknown_fields else "None",
        "Populated Fields": populated_fields,
        "Completion %": completion_pct,
    }


def build_quality_report(structured_df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for index, record in structured_df.iterrows():
        report = validate_record(record.to_dict())
        report["Record #"] = index + 1
        rows.append(report)

    quality_df = pd.DataFrame(rows)
    ordered_columns = ["Record #", "Populated Fields", "Completion %", "Missing Fields", "Unknown Fields"]
    if quality_df.empty:
        return pd.DataFrame(columns=ordered_columns)
    return quality_df[ordered_columns]


def summarize_quality(structured_df: pd.DataFrame) -> dict[str, Any]:
    if structured_df.empty:
        return {
            "total_records": 0,
            "average_completion": 0.0,
            "fully_structured_records": 0,
            "top_missing_fields": pd.DataFrame(columns=["Field", "Count"]),
            "top_unknown_fields": pd.DataFrame(columns=["Field", "Count"]),
        }

    quality_df = build_quality_report(structured_df)
    average_completion = float(quality_df["Completion %"].mean())
    fully_structured_records = int((quality_df["Completion %"] == 100).sum())

    missing_counter: Counter[str] = Counter()
    unknown_counter: Counter[str] = Counter()
    for _, row in quality_df.iterrows():
        if row["Missing Fields"] != "None":
            missing_counter.update(field.strip() for field in row["Missing Fields"].split(","))
        if row["Unknown Fields"] != "None":
            unknown_counter.update(field.strip() for field in row["Unknown Fields"].split(","))

    top_missing = pd.DataFrame(missing_counter.most_common(10), columns=["Field", "Count"])
    top_unknown = pd.DataFrame(unknown_counter.most_common(10), columns=["Field", "Count"])

    return {
        "total_records": int(len(structured_df)),
        "average_completion": round(average_completion, 2),
        "fully_structured_records": fully_structured_records,
        "top_missing_fields": top_missing,
        "top_unknown_fields": top_unknown,
    }
