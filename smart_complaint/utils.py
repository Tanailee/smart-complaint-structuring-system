"""Utility helpers for normalization, export, and batch input preparation."""

from __future__ import annotations

import re
from datetime import datetime
from io import BytesIO
from typing import Any

import pandas as pd

from .mappings import (
    ATM_LOCATION_ALIASES,
    BANK_ALIASES,
    BILLER_ALIASES,
    CARD_ISSUE_TYPE_ALIASES,
    CARD_TYPE_ALIASES,
    CURRENCY_ALIASES,
    LOCATION_ALIASES,
    PHONE_MODEL_ALIASES,
    PHONE_OS_ALIASES,
)
from .schema import (
    FIELD_ALIASES,
    NOT_PROVIDED,
    OUTPUT_COLUMNS,
    RAW_TEXT_ALIASES,
    RAW_TEXT_COLUMN,
    TEMPLATE_COLUMNS,
    TEXT_FALLBACK_HINTS,
    UNKNOWN,
)


def has_value(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, float) and pd.isna(value):
        return False
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return False
        return text.lower() not in {NOT_PROVIDED.lower(), UNKNOWN.lower(), "nan", "none", "null"}
    return not pd.isna(value)


def normalize_key(text: Any) -> str:
    cleaned = clean_text(text).lower()
    cleaned = re.sub(r"[_/\\-]+", " ", cleaned)
    cleaned = re.sub(r"[^a-z0-9 ]+", "", cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def clean_text(text: Any) -> str:
    if text is None:
        return ""
    if isinstance(text, float) and pd.isna(text):
        return ""
    return re.sub(r"\s+", " ", str(text)).strip()


def title_case_if_plain(value: str) -> str:
    if not value:
        return value
    if value.isupper():
        return value
    return value.title()


def build_alias_lookup(mapping: dict[str, list[str]]) -> dict[str, str]:
    lookup: dict[str, str] = {}
    for canonical, aliases in mapping.items():
        lookup[normalize_key(canonical)] = canonical
        for alias in aliases:
            lookup[normalize_key(alias)] = canonical
    return lookup


def match_canonical_value(value: Any, mapping: dict[str, list[str]]) -> str | None:
    if not has_value(value):
        return None
    text = normalize_key(value)
    lookup = build_alias_lookup(mapping)
    if text in lookup:
        return lookup[text]

    for alias_key, canonical in sorted(lookup.items(), key=lambda item: len(item[0]), reverse=True):
        if alias_key and re.search(rf"(?<!\w){re.escape(alias_key)}(?!\w)", text):
            return canonical
    return None


def find_alias_matches(text: str, mapping: dict[str, list[str]]) -> list[tuple[str, int, str]]:
    matches: list[tuple[str, int, str]] = []
    lowered = text.lower()
    for canonical, aliases in mapping.items():
        for alias in sorted({canonical, *aliases}, key=len, reverse=True):
            pattern = rf"(?<!\w){re.escape(alias.lower())}(?!\w)"
            match = re.search(pattern, lowered)
            if match:
                matches.append((canonical, match.start(), alias))
                break
    return sorted(matches, key=lambda item: item[1])


def normalize_currency(value: Any) -> str | None:
    if not has_value(value):
        return None
    canonical = match_canonical_value(str(value), CURRENCY_ALIASES)
    if canonical:
        return canonical
    text = clean_text(value).upper()
    if re.fullmatch(r"[A-Z]{3}", text):
        return text
    return None


def normalize_amount(value: Any) -> str | None:
    if not has_value(value):
        return None
    text = clean_text(value)
    match = re.search(r"([0-9]+(?:,[0-9]{3})*(?:\.[0-9]+)?)", text)
    if not match:
        return None
    number = match.group(1).replace(",", "")
    try:
        decimal = float(number)
    except ValueError:
        return None
    if decimal.is_integer():
        return str(int(decimal))
    return f"{decimal:.2f}".rstrip("0").rstrip(".")


def normalize_phone_number(value: Any) -> str | None:
    if not has_value(value):
        return None
    digits = re.sub(r"[^\d+]", "", clean_text(value))
    plain_digits = re.sub(r"\D", "", digits)
    if digits.startswith("855") and not digits.startswith("+855"):
        digits = f"+{digits}"
        plain_digits = re.sub(r"\D", "", digits)
    if digits.startswith("0") and 8 <= len(plain_digits) <= 11:
        return digits
    if digits.startswith("+") and 9 <= len(plain_digits) <= 15:
        return digits
    if plain_digits.startswith("855") and 9 <= len(plain_digits) <= 15:
        return f"+{plain_digits}"
    return None


def normalize_version(value: Any) -> str | None:
    if not has_value(value):
        return None
    text = clean_text(value)
    if re.fullmatch(r"(?i)mbv?\d+(?:\.\d+){0,4}", text):
        return text
    match = re.search(r"(v?\d+(?:\.\d+){0,4})", text, flags=re.IGNORECASE)
    if match:
        return match.group(1).lower().lstrip("v")
    return text


def normalize_date(value: Any) -> str | None:
    if not has_value(value):
        return None

    if isinstance(value, pd.Timestamp):
        return value.strftime("%Y-%m-%d")

    text = clean_text(value)
    candidates = re.findall(
        r"\b(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}[/-]\d{1,2}[/-]\d{1,2}|"
        r"\d{1,2}[- ][A-Za-z]{3,9}[- ]\d{2,4}|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{2,4}|"
        r"[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{2,4})\b",
        text,
    )
    if not candidates:
        candidates = [text]

    for candidate in candidates:
        for fmt in (
            "%d/%m/%Y",
            "%d-%m-%Y",
            "%d/%m/%y",
            "%d-%m-%y",
            "%Y/%m/%d",
            "%Y-%m-%d",
            "%m/%d/%Y",
            "%m-%d-%Y",
            "%d-%b-%Y",
            "%d-%b-%y",
            "%d-%B-%Y",
            "%d-%B-%y",
            "%d %b %Y",
            "%d %B %Y",
            "%b %d %Y",
            "%B %d %Y",
            "%b %d, %Y",
            "%B %d, %Y",
        ):
            try:
                parsed = datetime.strptime(candidate, fmt)
                return parsed.strftime("%Y-%m-%d")
            except ValueError:
                pass
        for dayfirst in (True, False):
            parsed = pd.to_datetime(candidate, errors="coerce", dayfirst=dayfirst)
            if not pd.isna(parsed):
                normalized = parsed.strftime("%Y-%m-%d")
                if normalized.startswith(("1899-", "1900-01")):
                    return None
                return normalized
    return None


def derive_month(value: Any) -> str | None:
    normalized = normalize_date(value)
    if normalized:
        return normalized[:7]
    if not has_value(value):
        return None
    text = clean_text(value)
    month_match = re.search(r"\b([A-Za-z]{3,9})\s+(\d{4})\b", text)
    if month_match:
        parsed = pd.to_datetime(
            f"01 {month_match.group(1)} {month_match.group(2)}",
            errors="coerce",
            dayfirst=True,
        )
        if not pd.isna(parsed):
            normalized_month = parsed.strftime("%Y-%m")
            if normalized_month.startswith(("1899-", "1900-01")):
                return None
            return normalized_month
    return None


def choose_placeholder(raw_text_present: bool) -> str:
    return UNKNOWN if raw_text_present else NOT_PROVIDED


def normalize_field_value(field: str, value: Any) -> str | None:
    if not has_value(value):
        return None

    mapping_fields = {
        "Sender Bank": BANK_ALIASES,
        "Receiver Bank": BANK_ALIASES,
        "Biller Name": BILLER_ALIASES,
        "Card Issue Type": CARD_ISSUE_TYPE_ALIASES,
        "Location": LOCATION_ALIASES,
        "ATM location": ATM_LOCATION_ALIASES,
        "Phone OS": PHONE_OS_ALIASES,
        "Phone Model": PHONE_MODEL_ALIASES,
        "Card Type": CARD_TYPE_ALIASES,
    }

    if field in mapping_fields:
        canonical = match_canonical_value(value, mapping_fields[field])
        return canonical or clean_text(value)

    if field == "Currency":
        return normalize_currency(value) or clean_text(value).upper()
    if field == "Transaction Amount":
        return normalize_amount(value) or clean_text(value)
    if field in {"MB version", "MB App version"}:
        return normalize_version(value)
    if field == "Phone Number":
        return normalize_phone_number(value) or clean_text(value)
    if field == "Trxn Date":
        return normalize_date(value) or clean_text(value)
    if field == "Month":
        derived = derive_month(value)
        if derived:
            return derived
        cleaned = clean_text(value)
        if cleaned.startswith(("1899-", "1900-01")):
            return None
        return cleaned
    if field == "Gender":
        lowered = normalize_key(value)
        if lowered in {"male", "m", "mr"}:
            return "Male"
        if lowered in {"female", "f", "mrs", "ms", "miss"}:
            return "Female"
        if lowered == "other":
            return "Other"
        return title_case_if_plain(clean_text(value))
    if field == "Complaint Level":
        lowered = normalize_key(value)
        if lowered in {"critical", "high", "medium", "low"}:
            return lowered.title()
        return title_case_if_plain(clean_text(value))
    if field == "Account number":
        return re.sub(r"\s+", "", clean_text(value))
    if field in {"Category", "Sub Category", "Root cause"}:
        return clean_text(value)
    return clean_text(value)


def build_input_alias_map() -> dict[str, str]:
    alias_map: dict[str, str] = {}
    for canonical, aliases in FIELD_ALIASES.items():
        alias_map[normalize_key(canonical)] = canonical
        for alias in aliases:
            alias_map[normalize_key(alias)] = canonical
    return alias_map


def canonicalize_input_dict(
    raw_row: dict[str, Any],
    complaint_column_override: str | None = None,
) -> tuple[str, dict[str, Any]]:
    alias_map = build_input_alias_map()
    raw_text_aliases = {normalize_key(alias) for alias in RAW_TEXT_ALIASES + [RAW_TEXT_COLUMN]}
    override_key = normalize_key(complaint_column_override) if complaint_column_override else ""

    complaint_parts: list[str] = []
    fallback_text_parts: list[str] = []
    structured: dict[str, Any] = {}

    for key, value in raw_row.items():
        if not has_value(value):
            continue

        normalized_key = normalize_key(key)

        if override_key and normalized_key == override_key:
            complaint_parts.append(clean_text(value))
            continue

        if normalized_key in raw_text_aliases:
            complaint_parts.append(clean_text(value))
            continue

        canonical_field = alias_map.get(normalized_key)
        if canonical_field and canonical_field not in structured:
            structured[canonical_field] = value
            continue

        if any(hint in normalized_key for hint in TEXT_FALLBACK_HINTS):
            fallback_text_parts.append(clean_text(value))

    if not complaint_parts and fallback_text_parts:
        complaint_parts = fallback_text_parts

    complaint_text = " ".join(part for part in complaint_parts if part)
    return complaint_text, structured


def initialize_record() -> dict[str, str]:
    return {field: NOT_PROVIDED for field in OUTPUT_COLUMNS}


def finalize_record(record: dict[str, Any], raw_text: str) -> dict[str, str]:
    finalized: dict[str, str] = {}
    raw_text_present = has_value(raw_text)
    placeholder = choose_placeholder(raw_text_present)

    for field in OUTPUT_COLUMNS:
        value = normalize_field_value(field, record.get(field))
        if value:
            finalized[field] = value
        else:
            finalized[field] = placeholder
    return finalized


def create_template_dataframe() -> pd.DataFrame:
    return pd.DataFrame(columns=TEMPLATE_COLUMNS)


def dataframe_to_csv_bytes(dataframe: pd.DataFrame) -> bytes:
    return dataframe.to_csv(index=False).encode("utf-8")


def dataframe_to_excel_bytes(structured_df: pd.DataFrame, quality_df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        structured_df.to_excel(writer, sheet_name="structured_data", index=False)
        quality_df.to_excel(writer, sheet_name="quality_report", index=False)
    output.seek(0)
    return output.getvalue()
