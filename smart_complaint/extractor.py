"""Core extraction engine for transforming raw complaints into structured output."""

from __future__ import annotations

import re
from typing import Any

import pandas as pd

from .history import HistoricalComplaintKnowledgeBase
from .mappings import (
    ATM_LOCATION_ALIASES,
    BANK_ALIASES,
    BILLER_ALIASES,
    CARD_ISSUE_TYPE_ALIASES,
    CARD_TYPE_ALIASES,
    CATEGORY_KEYWORDS,
    COMPLAINT_LEVEL_RULES,
    CURRENCY_ALIASES,
    LOCATION_ALIASES,
    PHONE_MODEL_ALIASES,
    PHONE_OS_ALIASES,
    ROOT_CAUSE_RULES,
    SUBCATEGORY_RULES,
)
from .schema import OUTPUT_COLUMNS
from .schema import SERIALIZED_DESCRIPTION_FIELDS
from .utils import (
    canonicalize_input_dict,
    clean_text,
    derive_month,
    finalize_record,
    find_alias_matches,
    has_value,
    initialize_record,
    match_canonical_value,
    normalize_amount,
    normalize_currency,
    normalize_date,
    normalize_field_value,
    normalize_key,
    normalize_phone_number,
    normalize_version,
)

TEXT_FRAGMENT_FIELD_ALIASES = {
    "Gender": ["gender", "sex"],
    "Category": ["category", "issue category"],
    "Sub Category": ["sub category", "subcategory", "sub cat"],
    "Sender Bank": ["sender", "sender bank", "from bank", "from"],
    "Receiver Bank": ["receiver", "receiver bank", "to bank", "beneficiary", "beneficiary bank", "to"],
    "Transaction Amount": ["amount", "transaction amount", "txn amount", "trxn amount", "amt"],
    "Currency": ["currency", "ccy"],
    "Trxn Ref": ["trxn ref", "txn ref", "transaction ref", "transaction id", "ref"],
    "Hash Ref": ["hash ref", "hash", "hash reference"],
    "Remark": ["remark", "remarks", "comment", "comments", "description", "details", "note", "notes", "issue"],
    "Biller Name": ["biller", "biller name", "merchant", "merchant name"],
    "Card Issue Type": ["card issue", "card issue type", "issue type"],
    "Location": ["location", "branch", "city", "province"],
    "Complaint Level": ["complaint level", "level", "priority", "severity"],
    "MB version": ["mb version", "mobile banking version", "mb"],
    "Phone OS": ["phone os", "os", "device os"],
    "Phone Model": ["phone model", "device model", "model"],
    "MB App version": ["mb app version", "app version", "application version"],
    "Account number": ["account", "account number", "account no", "acc number", "acct number"],
    "Trxn Date": ["trxn date", "txn date", "transaction date", "date"],
    "Phone Number": ["phone", "phone number", "mobile", "mobile number", "contact", "contact number"],
    "Card Type": ["card type"],
    "ATM location": ["atm location", "atm"],
    "Root cause": ["root cause", "cause"],
}


class ComplaintExtractor:
    """Hybrid extractor combining structured input, regex, mappings, and rule-based inference."""

    def __init__(self, knowledge_base: HistoricalComplaintKnowledgeBase | None = None) -> None:
        self.knowledge_base = knowledge_base

    def extract_record(
        self,
        complaint_text: str = "",
        structured_input: dict[str, Any] | None = None,
    ) -> dict[str, str]:
        text = clean_text(complaint_text)
        structured_input = structured_input or {}

        record = initialize_record()

        for field, value in structured_input.items():
            if field in OUTPUT_COLUMNS and has_value(value):
                normalized = normalize_field_value(field, value)
                if normalized:
                    record[field] = normalized

        extracted = self._extract_serialized_description(text) or self._extract_from_text(text)
        for field, value in extracted.items():
            if record.get(field) in {"Not Provided", "Unknown"} and has_value(value):
                record[field] = value

        if self.knowledge_base:
            learned = self.knowledge_base.predict(text, record)
            for field, value in learned.items():
                if record.get(field) in {"Not Provided", "Unknown"} and has_value(value):
                    record[field] = value

        self._apply_inference(record, text)
        return finalize_record(record, text)

    def process_dataframe(
        self,
        dataframe: pd.DataFrame,
        complaint_column_override: str | None = None,
    ) -> pd.DataFrame:
        records = []
        for _, row in dataframe.iterrows():
            complaint_text, structured = canonicalize_input_dict(
                row.to_dict(),
                complaint_column_override=complaint_column_override,
            )
            if not self._should_keep_row(complaint_text, structured):
                continue
            records.append(self.extract_record(complaint_text=complaint_text, structured_input=structured))
        return pd.DataFrame(records, columns=OUTPUT_COLUMNS)

    def _should_keep_row(self, complaint_text: str, structured_input: dict[str, Any]) -> bool:
        if has_value(complaint_text):
            return True

        for field, value in structured_input.items():
            if field == "Month":
                continue
            normalized = normalize_field_value(field, value)
            if normalized and normalized not in {"Not Provided", "Unknown"}:
                return True
        return False

    def _extract_serialized_description(self, text: str) -> dict[str, str]:
        if not has_value(text) or "|" not in text:
            return {}

        raw_parts = [clean_text(part) for part in text.split("|")]
        if len(raw_parts) < 20:
            return {}

        if not self._looks_like_serialized_description(raw_parts):
            return {}

        extracted: dict[str, str] = {}
        for index, field in enumerate(SERIALIZED_DESCRIPTION_FIELDS):
            if index >= len(raw_parts):
                break
            value = raw_parts[index]
            if not self._has_serialized_value(value):
                continue
            extracted[field] = value

        if extracted.get("Trxn Date") and not extracted.get("Month"):
            month = derive_month(extracted["Trxn Date"])
            if month:
                extracted["Month"] = month

        return extracted

    def _looks_like_serialized_description(self, raw_parts: list[str]) -> bool:
        first_token = raw_parts[0].upper()
        if first_token not in {"M", "F", "MALE", "FEMALE", "OTHER"}:
            return False

        confidence_checks = 0

        if len(raw_parts) >= 3 and any(clean_text(raw_parts[index]) for index in (1, 2)):
            confidence_checks += 1

        if len(raw_parts) >= 7 and (
            not self._has_serialized_value(raw_parts[5]) or normalize_amount(raw_parts[5])
        ):
            confidence_checks += 1

        if len(raw_parts) >= 8 and (
            not self._has_serialized_value(raw_parts[6]) or normalize_currency(raw_parts[6])
        ):
            confidence_checks += 1

        if len(raw_parts) >= 14 and (
            not self._has_serialized_value(raw_parts[13])
            or normalize_field_value("Complaint Level", raw_parts[13]) in {"Low", "Medium", "High", "Critical"}
        ):
            confidence_checks += 1

        if len(raw_parts) >= 20 and (
            not self._has_serialized_value(raw_parts[19]) or normalize_date(raw_parts[19])
        ):
            confidence_checks += 1

        return confidence_checks >= 4

    def _has_serialized_value(self, value: str) -> bool:
        if not has_value(value):
            return False
        return clean_text(value).lower() not in {"n/a", "na", "null", "none", "-"}

    def _extract_from_text(self, text: str) -> dict[str, str]:
        if not has_value(text):
            return {}

        extracted: dict[str, str] = {}

        for parser in (self._extract_labeled_fragments, self._extract_from_fragments):
            parser_result = parser(text)
            for field, value in parser_result.items():
                if value and field not in extracted:
                    extracted[field] = value

        sender_bank, receiver_bank = self._extract_banks(text)
        if sender_bank and "Sender Bank" not in extracted:
            extracted["Sender Bank"] = sender_bank
        if receiver_bank and "Receiver Bank" not in extracted:
            extracted["Receiver Bank"] = receiver_bank

        amount, currency = self._extract_amount_and_currency(text)
        if amount and "Transaction Amount" not in extracted:
            extracted["Transaction Amount"] = amount
        if currency and "Currency" not in extracted:
            extracted["Currency"] = currency

        field_extractors = {
            "Gender": self._extract_gender,
            "Category": self._extract_explicit_category,
            "Sub Category": self._extract_explicit_sub_category,
            "Complaint Level": self._extract_complaint_level_from_text,
            "Trxn Ref": self._extract_transaction_ref,
            "Hash Ref": self._extract_hash_ref,
            "Biller Name": self._extract_biller_name,
            "Card Issue Type": self._extract_card_issue_type,
            "Location": self._extract_location,
            "MB version": self._extract_mb_version,
            "Phone OS": self._extract_phone_os,
            "Phone Model": self._extract_phone_model,
            "MB App version": self._extract_app_version,
            "Account number": self._extract_account_number,
            "Trxn Date": self._extract_transaction_date,
            "Phone Number": self._extract_phone_number,
            "Card Type": self._extract_card_type,
            "ATM location": self._extract_atm_location,
            "Remark": self._build_remark,
        }

        for field, extractor in field_extractors.items():
            value = extractor(text)
            if value and field not in extracted:
                extracted[field] = value

        if extracted.get("Trxn Date") and not extracted.get("Month"):
            month = derive_month(extracted["Trxn Date"])
            if month:
                extracted["Month"] = month

        return extracted

    def _extract_labeled_fragments(self, text: str) -> dict[str, str]:
        fragments = [clean_text(part) for part in re.split(r"[|\n;]+", text) if clean_text(part)]
        if not fragments:
            return {}

        extracted: dict[str, str] = {}
        for fragment in fragments:
            label, value = self._split_labeled_fragment(fragment)
            if not label or not self._has_serialized_value(value):
                continue

            field = self._canonicalize_fragment_label(label)
            if not field:
                continue

            normalized_value = normalize_field_value(field, value) or clean_text(value)
            if not normalized_value:
                continue

            extracted[field] = normalized_value

            if field == "Transaction Amount" and "Currency" not in extracted:
                currency = normalize_currency(value)
                if currency:
                    extracted["Currency"] = currency
            if field == "Currency" and "Transaction Amount" not in extracted:
                amount = normalize_amount(value)
                if amount:
                    extracted["Transaction Amount"] = amount

        return extracted

    def _split_labeled_fragment(self, fragment: str) -> tuple[str | None, str]:
        patterns = [
            r"^\s*([A-Za-z][A-Za-z0-9 /._()-]{1,30})\s*[:=]\s*(.+?)\s*$",
            r"^\s*([A-Za-z][A-Za-z0-9 /._()-]{1,30})\s+-\s+(.+?)\s*$",
        ]
        for pattern in patterns:
            match = re.match(pattern, fragment, flags=re.IGNORECASE)
            if match:
                return clean_text(match.group(1)), clean_text(match.group(2))

        for aliases in TEXT_FRAGMENT_FIELD_ALIASES.values():
            for alias in sorted(aliases, key=len, reverse=True):
                alias_pattern = re.escape(alias).replace(r"\ ", r"\s+")
                match = re.match(rf"^\s*({alias_pattern})\s+(.+?)\s*$", fragment, flags=re.IGNORECASE)
                if match:
                    return clean_text(match.group(1)), clean_text(match.group(2))

        return None, fragment

    def _canonicalize_fragment_label(self, label: str) -> str | None:
        normalized_label = normalize_key(label)
        for field, aliases in TEXT_FRAGMENT_FIELD_ALIASES.items():
            candidates = [field, *aliases]
            for candidate in candidates:
                if normalize_key(candidate) == normalized_label:
                    return field
        return None

    def _extract_from_fragments(self, text: str) -> dict[str, str]:
        fragments = [clean_text(part) for part in re.split(r"[|\n]+", text) if clean_text(part)]
        if len(fragments) < 2:
            return {}

        extracted: dict[str, str] = {}
        banks: list[str] = []

        first_fragment = fragments[0].upper()
        if first_fragment in {"M", "F"}:
            extracted["Gender"] = normalize_field_value("Gender", first_fragment)

        lowered_fragments = [fragment.lower() for fragment in fragments]
        if any(token in {"khqr", "bakong", "qr"} for token in lowered_fragments):
            extracted["Category"] = "QR / Merchant Payment"
            extracted["Sub Category"] = "Bakong / KHQR"
        elif any("atm" in token for token in lowered_fragments):
            extracted["Category"] = "ATM"

        for index, fragment in enumerate(fragments):
            bank = match_canonical_value(fragment, BANK_ALIASES)
            if bank and bank not in banks:
                banks.append(bank)

            if "Complaint Level" not in extracted:
                complaint_level = normalize_field_value("Complaint Level", fragment)
                if complaint_level in {"Low", "Medium", "High", "Critical"}:
                    extracted["Complaint Level"] = complaint_level

            if "Currency" not in extracted:
                currency = normalize_currency(fragment)
                if currency:
                    extracted["Currency"] = currency

            if "Transaction Amount" not in extracted and re.fullmatch(r"[0-9][0-9,]*(?:\.[0-9]+)?", fragment):
                previous_fragment = fragments[index - 1] if index > 0 else ""
                next_fragment = fragments[index + 1] if index + 1 < len(fragments) else ""
                if (
                    normalize_currency(previous_fragment)
                    or normalize_currency(next_fragment)
                    or "Currency" in extracted
                ):
                    amount = normalize_amount(fragment)
                    if amount:
                        extracted["Transaction Amount"] = amount

            if "Trxn Date" not in extracted:
                parsed_date = normalize_date(fragment)
                if parsed_date:
                    extracted["Trxn Date"] = parsed_date

            if "MB version" not in extracted and re.fullmatch(r"(?i)mbv?\d+(?:\.\d+){0,4}", fragment):
                extracted["MB version"] = fragment

            if "Phone Number" not in extracted:
                phone_number = normalize_phone_number(fragment)
                if phone_number:
                    extracted["Phone Number"] = phone_number

            if "Trxn Ref" not in extracted and re.fullmatch(r"[A-Za-z0-9-]{8,30}", fragment):
                if (
                    re.search(r"[A-Za-z]", fragment)
                    and re.search(r"\d", fragment)
                    and not normalize_date(fragment)
                    and not normalize_currency(fragment)
                ):
                    extracted["Trxn Ref"] = fragment.upper()

            if "Hash Ref" not in extracted and re.fullmatch(r"[A-Fa-f0-9-]{10,64}", fragment):
                if any(char.isalpha() for char in fragment):
                    extracted["Hash Ref"] = fragment.upper()

            if "ATM location" not in extracted:
                atm_location = match_canonical_value(fragment, ATM_LOCATION_ALIASES)
                if atm_location:
                    extracted["ATM location"] = atm_location

            if "Location" not in extracted:
                location = match_canonical_value(fragment, LOCATION_ALIASES)
                if location:
                    extracted["Location"] = location

        if len(banks) >= 2:
            extracted.setdefault("Sender Bank", banks[0])
            extracted.setdefault("Receiver Bank", banks[1])
        elif len(banks) == 1:
            extracted.setdefault("Receiver Bank", banks[0])

        if extracted.get("Trxn Date") and "Month" not in extracted:
            month = derive_month(extracted["Trxn Date"])
            if month:
                extracted["Month"] = month

        return extracted

    def _apply_inference(self, record: dict[str, str], text: str) -> None:
        if record["Category"] in {"Not Provided", "Unknown"}:
            inferred_category = self._infer_category(text, record)
            if inferred_category:
                record["Category"] = inferred_category

        if record["Sub Category"] in {"Not Provided", "Unknown"}:
            inferred_sub_category = self._infer_sub_category(text, record.get("Category", ""))
            if inferred_sub_category:
                record["Sub Category"] = inferred_sub_category

        if record["Root cause"] in {"Not Provided", "Unknown"}:
            inferred_root_cause = self._infer_root_cause(text, record)
            if inferred_root_cause:
                record["Root cause"] = inferred_root_cause

        if record["Complaint Level"] in {"Not Provided", "Unknown"}:
            inferred_level = self._infer_complaint_level(text, record)
            if inferred_level:
                record["Complaint Level"] = inferred_level

        if record["Month"] in {"Not Provided", "Unknown"}:
            month = derive_month(record.get("Trxn Date", "")) or derive_month(text)
            if month:
                record["Month"] = month

        if record["Location"] in {"Not Provided", "Unknown"} and record.get("ATM location") not in {
            "Not Provided",
            "Unknown",
        }:
            record["Location"] = record["ATM location"]

    def _extract_gender(self, text: str) -> str | None:
        patterns = [
            r"^\s*(m|f)\b",
            r"\bgender\s*[:#-]?\s*(male|female|other)\b",
            r"\b(male|female)\s+customer\b",
            r"\b(mr|mrs|ms|miss)\b",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                return normalize_field_value("Gender", match.group(1))
        return None

    def _extract_explicit_category(self, text: str) -> str | None:
        lowered = text.lower()
        if "bakong" in lowered:
            return "Bakong"
        if "card issue" in lowered:
            return "Card"
        if "customer services" in lowered or "customer service" in lowered:
            return "Customer Service"
        if re.search(r"\bcategory\s*[:#-]?\s*card\b", lowered):
            return "Card"
        if "ib/cib" in lowered or "internet banking" in lowered:
            return "IB/CIB"
        return None

    def _extract_explicit_sub_category(self, text: str) -> str | None:
        lowered = text.lower()
        if "khqr" in lowered:
            return "KHQR"
        if "atm" in lowered:
            return "ATM"
        if "turn around time" in lowered:
            return "Turn Around Time"
        return None

    def _extract_complaint_level_from_text(self, text: str) -> str | None:
        patterns = [
            r"\b(?:complaint level|priority|severity|level)\s*[:#-]?\s*(critical|high|medium|low)\b",
            r"\b(critical|high|medium|low)\s+priority\b",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                return normalize_field_value("Complaint Level", match.group(1))
        return None

    def _extract_banks(self, text: str) -> tuple[str | None, str | None]:
        sender = None
        receiver = None
        lowered = text.lower()
        bank_matches = find_alias_matches(lowered, BANK_ALIASES)

        sender_patterns = [
            r"\b(?:sender|sending bank|source bank|from bank)\b[^.\n:]{0,40}",
            r"\bfrom\b[^.\n:]{0,40}",
        ]
        receiver_patterns = [
            r"\b(?:receiver|receiving bank|beneficiary bank|destination bank|to bank)\b[^.\n:]{0,40}",
            r"\bto\b[^.\n:]{0,40}",
        ]

        for canonical, _, alias in bank_matches:
            alias_pattern = re.escape(alias.lower())
            if not sender and any(
                re.search(pattern + alias_pattern, lowered, flags=re.IGNORECASE)
                for pattern in sender_patterns
            ):
                sender = canonical
            if not receiver and any(
                re.search(pattern + alias_pattern, lowered, flags=re.IGNORECASE)
                for pattern in receiver_patterns
            ):
                receiver = canonical

        if not sender or not receiver:
            ordered_banks = []
            for canonical, _, _ in bank_matches:
                if canonical not in ordered_banks:
                    ordered_banks.append(canonical)
            transfer_pattern = re.search(r"\bfrom\b.+?\bto\b", lowered, flags=re.IGNORECASE)
            if transfer_pattern and len(ordered_banks) >= 2:
                sender = sender or ordered_banks[0]
                receiver = receiver or ordered_banks[1]

        if len(bank_matches) == 1 and not receiver and re.search(r"\b(?:beneficiary|receiver|to)\b", lowered):
            receiver = bank_matches[0][0]
        if len(bank_matches) == 1 and not sender and re.search(r"\b(?:sender|from)\b", lowered):
            sender = bank_matches[0][0]

        return sender, receiver

    def _extract_amount_and_currency(self, text: str) -> tuple[str | None, str | None]:
        patterns = [
            r"\b(?:transaction\s+amount|amount|amt)\s*[:#-]?\s*(USD|KHR|THB|EUR|GBP|\$)?\s*([0-9][0-9,]*(?:\.[0-9]+)?)",
            r"(?:\b(?:USD|KHR|THB|EUR|GBP)\b|\$)\s*([0-9][0-9,]*(?:\.[0-9]+)?)",
            r"\b([0-9][0-9,]*(?:\.[0-9]+)?)\s*(USD|KHR|THB|EUR|GBP)\b",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                groups = [group for group in match.groups() if group]
                amount_candidate = None
                currency_candidate = None
                for group in groups:
                    if re.search(r"\d", group):
                        amount_candidate = group
                    else:
                        currency_candidate = group
                amount = normalize_amount(amount_candidate)
                currency = normalize_currency(currency_candidate) if currency_candidate else self._extract_currency(text)
                return amount, currency
        return None, self._extract_currency(text)

    def _extract_currency(self, text: str) -> str | None:
        match = re.search(r"\b(currency|ccy)\s*[:#-]?\s*([A-Za-z$]{3,})\b", text, flags=re.IGNORECASE)
        if match:
            return normalize_currency(match.group(2))
        if "$" in text:
            return "USD"
        for canonical, aliases in CURRENCY_ALIASES.items():
            for alias in aliases:
                if re.search(rf"(?<!\w){re.escape(alias)}(?!\w)", text, flags=re.IGNORECASE):
                    return canonical
        return None

    def _extract_transaction_ref(self, text: str) -> str | None:
        patterns = [
            r"\b(?:trxn|txn|transaction)\s*(?:ref(?:erence)?|id|no\.?)\s*[:#-]?\s*([A-Z0-9-]{5,})",
            r"(?<!hash )\bref\s*[:#-]?\s*([A-Z0-9-]{6,})\b",
            r"(?<!hash[\s:#-])\b([A-Za-z]{2,}[A-Za-z0-9-]{2,}\d[A-Za-z0-9-]*)\b",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                candidate = match.group(1).upper()
                if normalize_date(candidate) or re.fullmatch(r"(?i)MBV?\d+(?:\.\d+){0,4}", candidate):
                    continue
                return candidate
        return None

    def _extract_hash_ref(self, text: str) -> str | None:
        patterns = [
            r"\bhash(?:\s*ref(?:erence)?)?\s*[:#-]?\s*([A-F0-9-]{6,64})",
            r"\bhash\s*[:#-]?\s*([A-Z0-9-]{6,64})",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                return match.group(1).upper()
        return None

    def _extract_biller_name(self, text: str) -> str | None:
        biller = match_canonical_value(text, BILLER_ALIASES)
        if biller:
            return biller
        match = re.search(r"\b(?:biller|merchant)\s*[:#-]?\s*([A-Za-z0-9 &-]{3,50})", text, flags=re.IGNORECASE)
        if match:
            return clean_text(match.group(1))
        return None

    def _extract_card_issue_type(self, text: str) -> str | None:
        issue_type = match_canonical_value(text, CARD_ISSUE_TYPE_ALIASES)
        if issue_type:
            return issue_type
        return None

    def _extract_location(self, text: str) -> str | None:
        location = match_canonical_value(text, LOCATION_ALIASES)
        if location:
            return location
        match = re.search(
            r"\b(?:location|branch|province|city)\s*[:#-]?\s*([A-Za-z0-9 &-]{3,40})",
            text,
            flags=re.IGNORECASE,
        )
        if match:
            return clean_text(match.group(1))
        return None

    def _extract_mb_version(self, text: str) -> str | None:
        patterns = [
            r"\bmb\s*version\s*[:#-]?\s*(v?\d+(?:\.\d+){0,4})",
            r"\bmobile banking version\s*[:#-]?\s*(v?\d+(?:\.\d+){0,4})",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                return normalize_version(match.group(1))
        return None

    def _extract_phone_os(self, text: str) -> str | None:
        return match_canonical_value(text, PHONE_OS_ALIASES)

    def _extract_phone_model(self, text: str) -> str | None:
        model = match_canonical_value(text, PHONE_MODEL_ALIASES)
        if model:
            return model
        match = re.search(
            r"\b(?:phone model|device model|model)\s*[:#-]?\s*([A-Za-z0-9 +_-]{3,40})",
            text,
            flags=re.IGNORECASE,
        )
        if match:
            return clean_text(match.group(1))
        return None

    def _extract_app_version(self, text: str) -> str | None:
        patterns = [
            r"\bmb app version\s*[:#-]?\s*(v?\d+(?:\.\d+){0,4})",
            r"\bapp version\s*[:#-]?\s*(v?\d+(?:\.\d+){0,4})",
            r"\bapplication version\s*[:#-]?\s*(v?\d+(?:\.\d+){0,4})",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                return normalize_version(match.group(1))
        return None

    def _extract_account_number(self, text: str) -> str | None:
        match = re.search(
            r"\b(?:account|acc(?:ount)?)(?:\s*(?:number|no\.?))?\s*[:#-]?\s*([0-9Xx* -]{6,24})",
            text,
            flags=re.IGNORECASE,
        )
        if match:
            return re.sub(r"\s+", "", match.group(1))

        for match in re.finditer(r"(?<!\d)(\d[\d\s-]{11,20}\d)(?!\d)", text):
            candidate = clean_text(match.group(1))
            digits_only = re.sub(r"\D", "", candidate)
            if len(digits_only) == 13:
                return digits_only
        return None

    def _extract_transaction_date(self, text: str) -> str | None:
        label_match = re.search(
            r"\b(?:transaction|trxn|txn)\s*date\s*[:#-]?\s*([A-Za-z0-9, /-]{6,30})",
            text,
            flags=re.IGNORECASE,
        )
        if label_match:
            parsed = normalize_date(label_match.group(1))
            if parsed:
                return parsed
        return normalize_date(text)

    def _extract_phone_number(self, text: str) -> str | None:
        label_match = re.search(
            r"\b(?:phone|mobile|contact)(?:\s*number)?\s*[:#-]?\s*(\+?\d[\d\s-]{7,16})",
            text,
            flags=re.IGNORECASE,
        )
        if label_match:
            return normalize_phone_number(label_match.group(1))

        generic_match = re.search(r"(\+?\d[\d\s-]{7,16}\d)", text)
        if generic_match:
            digits_only = re.sub(r"\D", "", generic_match.group(1))
            if len(digits_only) == 13:
                return None
            number = normalize_phone_number(generic_match.group(1))
            if number:
                return number
        return None

    def _extract_card_type(self, text: str) -> str | None:
        return match_canonical_value(text, CARD_TYPE_ALIASES)

    def _extract_atm_location(self, text: str) -> str | None:
        atm_location = match_canonical_value(text, ATM_LOCATION_ALIASES)
        if atm_location:
            return atm_location

        match = re.search(
            r"\batm(?:\s*location)?\s*[:#-]?\s*([A-Za-z0-9 &-]{3,50})",
            text,
            flags=re.IGNORECASE,
        )
        if match:
            return clean_text(match.group(1))

        for canonical, _, alias in find_alias_matches(text.lower(), LOCATION_ALIASES):
            if re.search(rf"\batm\b[^.\n]{{0,40}}{re.escape(alias.lower())}", text.lower()):
                return canonical
        return None

    def _build_remark(self, text: str) -> str | None:
        if not has_value(text):
            return None
        fragments = [clean_text(part) for part in re.split(r"[|\n;]+", text) if clean_text(part)]

        for fragment in fragments:
            label, value = self._split_labeled_fragment(fragment)
            if label and self._canonicalize_fragment_label(label) == "Remark":
                remark = clean_text(value)
                if remark:
                    return remark[:397] + "..." if len(remark) > 400 else remark

        narrative_candidates = []
        for fragment in fragments:
            label, value = self._split_labeled_fragment(fragment)
            candidate = clean_text(value) if label else clean_text(fragment)
            if self._looks_like_narrative_fragment(candidate):
                narrative_candidates.append(candidate)

        if narrative_candidates:
            remark = max(narrative_candidates, key=len)
        else:
            match = re.search(r"\bremark\s*[:#-]?\s*(.+)$", text, flags=re.IGNORECASE)
            remark = clean_text(match.group(1)) if match else clean_text(text)

        if len(remark) > 400:
            return f"{remark[:397]}..."
        return remark

    def _looks_like_narrative_fragment(self, fragment: str) -> bool:
        if not fragment:
            return False
        words = re.findall(r"\b\w+\b", fragment)
        if len(words) < 4:
            return False
        if re.fullmatch(r"[A-Za-z0-9-]{1,30}", fragment):
            return False
        if normalize_date(fragment) and len(words) <= 4:
            return False
        if normalize_amount(fragment) and len(words) <= 3:
            return False
        if normalize_currency(fragment) and len(words) <= 2:
            return False
        if match_canonical_value(fragment, BANK_ALIASES) and len(words) <= 4:
            return False
        return True

    def _infer_category(self, text: str, record: dict[str, str]) -> str | None:
        scores: dict[str, int] = {}
        lowered = text.lower()

        for category, keywords in CATEGORY_KEYWORDS.items():
            scores[category] = sum(1 for keyword in keywords if keyword.lower() in lowered)

        if record.get("ATM location") not in {"Not Provided", "Unknown"}:
            scores["ATM"] = scores.get("ATM", 0) + 2
        if record.get("Card Type") not in {"Not Provided", "Unknown"} or record.get("Card Issue Type") not in {
            "Not Provided",
            "Unknown",
        }:
            scores["Card Services"] = scores.get("Card Services", 0) + 2
        if record.get("Biller Name") not in {"Not Provided", "Unknown"}:
            scores["Bill Payment"] = scores.get("Bill Payment", 0) + 2
        if record.get("Phone OS") not in {"Not Provided", "Unknown"} or record.get("MB App version") not in {
            "Not Provided",
            "Unknown",
        }:
            scores["Mobile Banking"] = scores.get("Mobile Banking", 0) + 1

        best_category = max(scores, key=scores.get)
        return best_category if scores[best_category] > 0 else None

    def _infer_sub_category(self, text: str, category: str) -> str | None:
        lowered = text.lower()
        filtered_rules = SUBCATEGORY_RULES.items()
        if category not in {"Not Provided", "Unknown", ""}:
            filtered_rules = [
                (name, rule)
                for name, rule in SUBCATEGORY_RULES.items()
                if rule["category"] == category
            ]

        scores = {
            name: sum(1 for keyword in rule["keywords"] if keyword.lower() in lowered)
            for name, rule in filtered_rules
        }
        if not scores:
            return None

        best_sub_category = max(scores, key=scores.get)
        return best_sub_category if scores[best_sub_category] > 0 else None

    def _infer_root_cause(self, text: str, record: dict[str, str]) -> str | None:
        lowered = text.lower()
        scores = {
            cause: sum(1 for keyword in keywords if keyword.lower() in lowered)
            for cause, keywords in ROOT_CAUSE_RULES.items()
        }

        category_text = " ".join(
            clean_text(record.get(field, ""))
            for field in ("Category", "Sub Category", "Card Issue Type", "Card Type")
        ).lower()

        if record.get("ATM location") not in {"Not Provided", "Unknown"} or "atm" in category_text:
            scores["ATM Device / Cash Handling"] = scores.get("ATM Device / Cash Handling", 0) + 1
        if any(keyword in category_text for keyword in ["card", "visa", "mastercard", "blocked", "expired", "retained"]):
            scores["Card Lifecycle / Card Status"] = scores.get("Card Lifecycle / Card Status", 0) + 1
        if record.get("Biller Name") not in {"Not Provided", "Unknown"} or record.get("Category") in {
            "Bill Payment",
            "QR / Merchant Payment",
        }:
            scores["Merchant / Biller Integration"] = scores.get("Merchant / Biller Integration", 0) + 1
        if record.get("Category") == "Fraud / Security":
            scores["Fraud / Security"] = scores.get("Fraud / Security", 0) + 2

        best_root_cause = max(scores, key=scores.get)
        return best_root_cause if scores[best_root_cause] > 0 else None

    def _infer_complaint_level(self, text: str, record: dict[str, str]) -> str | None:
        lowered = text.lower()
        scores = {
            level: sum(1 for keyword in keywords if keyword.lower() in lowered)
            for level, keywords in COMPLAINT_LEVEL_RULES.items()
        }

        amount = record.get("Transaction Amount", "")
        try:
            numeric_amount = float(str(amount).replace(",", ""))
        except ValueError:
            numeric_amount = 0.0

        if numeric_amount >= 5000:
            scores["High"] = scores.get("High", 0) + 1
        if record.get("Category") == "Fraud / Security":
            scores["Critical"] = scores.get("Critical", 0) + 2
        if record.get("Sub Category") in {"Cash Not Dispensed", "Card Retained", "Duplicate Debit"}:
            scores["High"] = scores.get("High", 0) + 1

        best_level = max(scores, key=scores.get)
        return best_level if scores[best_level] > 0 else None
