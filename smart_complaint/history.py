"""Dataset-aware historical complaint learning and fallback classification."""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
import re
from typing import Any

import pandas as pd

from .utils import clean_text, has_value, normalize_field_value, normalize_key

LEARNABLE_FIELDS = ["Category", "Sub Category", "Complaint Level"]

STOPWORDS = {
    "a",
    "about",
    "after",
    "again",
    "all",
    "am",
    "an",
    "and",
    "as",
    "at",
    "back",
    "bank",
    "but",
    "by",
    "can",
    "check",
    "concerned",
    "customer",
    "did",
    "didnt",
    "do",
    "due",
    "for",
    "from",
    "fund",
    "funds",
    "get",
    "has",
    "have",
    "he",
    "her",
    "his",
    "i",
    "if",
    "in",
    "into",
    "is",
    "it",
    "just",
    "kindly",
    "like",
    "my",
    "not",
    "of",
    "on",
    "or",
    "our",
    "out",
    "please",
    "receive",
    "received",
    "receiver",
    "said",
    "scan",
    "she",
    "side",
    "that",
    "the",
    "their",
    "them",
    "there",
    "to",
    "transaction",
    "transfer",
    "trxn",
    "txn",
    "up",
    "us",
    "want",
    "was",
    "we",
    "were",
    "with",
    "would",
    "yet",
    "you",
}


@dataclass
class HistoricalExample:
    tokens: set[str]
    labels: dict[str, str]


class HistoricalComplaintKnowledgeBase:
    """Learns simple dataset-driven fallback patterns from historical complaints."""

    def __init__(
        self,
        examples: list[HistoricalExample],
        priors: dict[str, Counter[str]],
        category_to_subcategory: dict[str, str],
        category_to_level: dict[str, str],
        category_subcategory_to_level: dict[tuple[str, str], str],
        card_issue_to_level: dict[str, str],
    ) -> None:
        self.examples = examples
        self.priors = priors
        self.category_to_subcategory = category_to_subcategory
        self.category_to_level = category_to_level
        self.category_subcategory_to_level = category_subcategory_to_level
        self.card_issue_to_level = card_issue_to_level

    @classmethod
    def from_file(cls, file_path: str | Path, sheet_name: str = "Complaints") -> "HistoricalComplaintKnowledgeBase":
        path = Path(file_path)
        if path.suffix.lower() == ".csv":
            dataframe = pd.read_csv(path)
        else:
            excel_file = pd.ExcelFile(path)
            selected_sheet = sheet_name if sheet_name in excel_file.sheet_names else excel_file.sheet_names[0]
            dataframe = pd.read_excel(excel_file, sheet_name=selected_sheet)
        return cls.from_dataframe(dataframe)

    @classmethod
    def from_dataframe(cls, dataframe: pd.DataFrame) -> "HistoricalComplaintKnowledgeBase":
        examples: list[HistoricalExample] = []
        priors = {field: Counter() for field in LEARNABLE_FIELDS}
        category_to_sub_counter: defaultdict[str, Counter[str]] = defaultdict(Counter)
        category_to_level_counter: defaultdict[str, Counter[str]] = defaultdict(Counter)
        category_sub_to_level_counter: defaultdict[tuple[str, str], Counter[str]] = defaultdict(Counter)
        card_issue_to_level_counter: defaultdict[str, Counter[str]] = defaultdict(Counter)

        for _, row in dataframe.iterrows():
            labels = cls._normalize_labels(row)
            if not labels:
                continue

            for field, value in labels.items():
                if field in priors:
                    priors[field][value] += 1

            category = labels.get("Category")
            sub_category = labels.get("Sub Category")
            complaint_level = labels.get("Complaint Level")
            card_issue_type = labels.get("Card Issue Type")

            if category and sub_category:
                category_to_sub_counter[category][sub_category] += 1
            if category and complaint_level:
                category_to_level_counter[category][complaint_level] += 1
            if category and sub_category and complaint_level:
                category_sub_to_level_counter[(category, sub_category)][complaint_level] += 1
            if card_issue_type and complaint_level:
                card_issue_to_level_counter[card_issue_type][complaint_level] += 1

            training_text = cls._build_training_text(row)
            tokens = cls.tokenize(training_text)
            if tokens:
                examples.append(HistoricalExample(tokens=tokens, labels=labels))

        return cls(
            examples=examples,
            priors=priors,
            category_to_subcategory={
                category: counter.most_common(1)[0][0]
                for category, counter in category_to_sub_counter.items()
                if counter
            },
            category_to_level={
                category: counter.most_common(1)[0][0]
                for category, counter in category_to_level_counter.items()
                if counter
            },
            category_subcategory_to_level={
                key: counter.most_common(1)[0][0]
                for key, counter in category_sub_to_level_counter.items()
                if counter
            },
            card_issue_to_level={
                card_issue: counter.most_common(1)[0][0]
                for card_issue, counter in card_issue_to_level_counter.items()
                if counter
            },
        )

    @staticmethod
    def _build_training_text(row: pd.Series) -> str:
        parts = [
            clean_text(row.get("Remark")),
            clean_text(row.get("Description")),
            clean_text(row.get("Card Issue Type")),
            clean_text(row.get("Issue")),
            clean_text(row.get("Breakdown")),
        ]
        return " ".join(part for part in parts if part)

    @staticmethod
    def _normalize_labels(row: pd.Series) -> dict[str, str]:
        labels: dict[str, str] = {}
        for field in ["Category", "Sub Category", "Complaint Level", "Card Issue Type"]:
            normalized = normalize_field_value(field, row.get(field))
            if normalized and normalized not in {"Unknown", "Not Provided"}:
                labels[field] = normalized
        return labels

    @staticmethod
    def tokenize(text: str) -> set[str]:
        normalized = normalize_key(text)
        words = [word for word in normalized.split() if word and word not in STOPWORDS and len(word) > 1]
        bigrams = [f"{words[index]}_{words[index + 1]}" for index in range(len(words) - 1)]
        return set(words + bigrams)

    def predict(self, complaint_text: str, record: dict[str, str]) -> dict[str, str]:
        predictions: dict[str, str] = {}
        tokens = self.tokenize(complaint_text)

        category = self._meaningful(record.get("Category"))
        sub_category = self._meaningful(record.get("Sub Category"))
        complaint_level = self._meaningful(record.get("Complaint Level"))
        card_issue_type = self._meaningful(record.get("Card Issue Type"))

        if not category:
            predicted_category = self._vote_from_examples("Category", tokens, record)
            if predicted_category:
                predictions["Category"] = predicted_category
                category = predicted_category

        if not sub_category and category and category in self.category_to_subcategory:
            predictions["Sub Category"] = self.category_to_subcategory[category]
            sub_category = predictions["Sub Category"]
        elif not sub_category:
            predicted_sub_category = self._vote_from_examples("Sub Category", tokens, record)
            if predicted_sub_category:
                predictions["Sub Category"] = predicted_sub_category
                sub_category = predicted_sub_category

        if not complaint_level:
            predicted_level = None
            if card_issue_type and card_issue_type in self.card_issue_to_level:
                predicted_level = self.card_issue_to_level[card_issue_type]
            elif category and sub_category and (category, sub_category) in self.category_subcategory_to_level:
                predicted_level = self.category_subcategory_to_level[(category, sub_category)]
            elif category and category in self.category_to_level:
                predicted_level = self.category_to_level[category]
            else:
                predicted_level = self._vote_from_examples("Complaint Level", tokens, record)

            if predicted_level:
                predictions["Complaint Level"] = predicted_level

        return predictions

    def _vote_from_examples(self, field: str, tokens: set[str], record: dict[str, str]) -> str | None:
        if not tokens:
            return None

        label_scores: Counter[str] = Counter()
        category = self._meaningful(record.get("Category"))
        sub_category = self._meaningful(record.get("Sub Category"))
        card_issue_type = self._meaningful(record.get("Card Issue Type"))

        for example in self.examples:
            label = example.labels.get(field)
            if not label:
                continue

            overlap = tokens & example.tokens
            if not overlap:
                continue

            score = float(len(overlap))
            score += sum(0.5 for token in overlap if "_" in token)

            if category and example.labels.get("Category") == category:
                score += 3.0
            if sub_category and example.labels.get("Sub Category") == sub_category:
                score += 2.0
            if card_issue_type and example.labels.get("Card Issue Type") == card_issue_type:
                score += 2.0

            if score >= 2.0:
                label_scores[label] += score

        if not label_scores:
            return None

        most_common = label_scores.most_common(2)
        best_label, best_score = most_common[0]
        second_score = most_common[1][1] if len(most_common) > 1 else 0.0

        if best_score < 3.0:
            return None
        if second_score and best_score < second_score * 1.1:
            return None
        return best_label

    @staticmethod
    def _meaningful(value: Any) -> str | None:
        if not has_value(value):
            return None
        cleaned = clean_text(value)
        if cleaned in {"Unknown", "Not Provided"}:
            return None
        return cleaned
