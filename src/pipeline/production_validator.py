from __future__ import annotations

from dataclasses import dataclass, field
import re
from typing import Any


@dataclass
class TableValidationResult:
    sheet_name: str
    table_index: int
    is_valid: bool
    score: int
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


@dataclass
class ValidationReport:
    document_type: str
    source_type: str
    file_type: str
    tables: list[TableValidationResult] = field(default_factory=list)
    fallback_triggered: bool = False
    fallback_reason: str = ""
    manual_review_required: bool = False
    metadata: dict[str, Any] = field(default_factory=dict)

    def final_score(self) -> int:
        if not self.tables:
            return 0
        return max(0, min(100, round(sum(t.score for t in self.tables) / len(self.tables))))


def _looks_numeric(value: Any) -> bool:
    if value in (None, ""):
        return False
    if isinstance(value, (int, float)):
        return True
    if isinstance(value, str):
        text = value.strip().replace(",", "")
        if text.startswith("(") and text.endswith(")"):
            text = text[1:-1]
        return bool(re.fullmatch(r"[-+]?\d+(?:\.\d+)?", text))
    return False


def _looks_date(value: Any) -> bool:
    if value in (None, ""):
        return False
    if hasattr(value, "year") and hasattr(value, "month"):
        return True
    if not isinstance(value, str):
        return False
    text = value.strip()
    patterns = [
        r"\d{1,2}/\d{1,2}/\d{2,4}",
        r"\d{1,2}\.\d{1,2}\.\d{2,4}",
        r"\d{4}-\d{2}-\d{2}",
        r"\d{1,2}-[A-Za-z]{3}-\d{2,4}",
    ]
    return any(re.fullmatch(p, text) for p in patterns)


def _validate_headers(headers: list[str]) -> tuple[int, list[str], list[str]]:
    score = 100
    errors: list[str] = []
    warnings: list[str] = []

    if not headers:
        return 35, ["no headers"], warnings

    generic = sum(1 for h in headers if str(h).strip() == "" or str(h).lower().startswith("col_"))
    if generic >= max(2, len(headers) // 2):
        score -= 25
        warnings.append("many generic headers")
    if len(headers) > 40:
        score -= 20
        warnings.append("very wide table")
    elif len(headers) > 25:
        score -= 10
        warnings.append("wide table")

    return score, errors, warnings


def _validate_rows(headers: list[str], rows: list[dict[str, Any]]) -> tuple[int, list[str], list[str]]:
    score = 100
    errors: list[str] = []
    warnings: list[str] = []

    if not rows:
        return 45, ["no rows"], warnings

    total_cells = len(rows[:50]) * max(1, len(headers))
    filled_cells = sum(1 for row in rows[:50] for value in row.values() if value not in (None, ""))
    if total_cells and filled_cells / total_cells < 0.18:
        score -= 20
        warnings.append("sparse rows")

    if headers:
        sparse_cols = 0
        for header in headers:
            non_empty = sum(1 for row in rows if row.get(header) not in (None, ""))
            if non_empty <= max(1, len(rows) // 100):
                sparse_cols += 1
        if sparse_cols >= max(3, len(headers) // 3):
            score -= 15
            warnings.append("many sparse columns")

    sample = rows[:500]
    if headers and sample:
        keys = [tuple(str(r.get(h, "")) for h in headers) for r in sample]
        duplicate_ratio = 1 - (len(set(keys)) / len(keys))
        if duplicate_ratio > 0.10:
            score -= 10
            warnings.append("duplicate rows detected")

    return score, errors, warnings


def validate_single_table(
    sheet_name: str,
    table_index: int,
    headers: list[str],
    rows: list[dict[str, Any]],
    document_type: str = "unknown",
    source_type: str = "unknown",
    raw_text: str = "",
) -> TableValidationResult:
    score = 100
    errors: list[str] = []
    warnings: list[str] = []

    h_score, h_errors, h_warnings = _validate_headers(headers)
    r_score, r_errors, r_warnings = _validate_rows(headers, rows)
    score = min(h_score, r_score, score)
    errors.extend(h_errors)
    errors.extend(r_errors)
    warnings.extend(h_warnings)
    warnings.extend(r_warnings)

    header_text = " ".join(h.lower() for h in headers)

    if "mt940" in document_type:
        if not rows and ":61:" not in raw_text and ":86:" not in raw_text:
            errors.append("mt940 tags not found")
            score -= 25
        if rows and not any("amount" in h.lower() or "debit" in h.lower() or "credit" in h.lower() for h in headers):
            warnings.append("expected amount/debit/credit columns missing")
            score -= 10

    if "account_activity" in document_type and rows:
        expected = ["date", "amount"]
        missing = [key for key in expected if key not in header_text]
        if missing:
            warnings.append(f"missing expected columns: {', '.join(missing)}")
            score -= 10

    if "ewa_bill" in document_type and rows:
        if "invoice" not in header_text and "account" not in header_text:
            warnings.append("bill identifiers not clearly present")
            score -= 10

    if rows:
        first_row = rows[0]
        numeric_count = sum(1 for value in first_row.values() if _looks_numeric(value))
        date_count = sum(1 for value in first_row.values() if _looks_date(value))
        if numeric_count == 0 and date_count == 0 and len(headers) >= 3:
            warnings.append("first row looks weakly structured")
            score -= 10

    score = max(0, min(100, score))
    is_valid = score >= 80 and not errors
    return TableValidationResult(
        sheet_name=sheet_name,
        table_index=table_index,
        is_valid=is_valid,
        score=score,
        errors=errors,
        warnings=warnings,
    )


def validate_parsed_output(
    parsed_output: dict[str, Any],
    source_type: str = "unknown",
    document_type: str = "unknown",
    file_type: str = "unknown",
    raw_text: str = "",
) -> ValidationReport:
    tables = parsed_output.get("tables", []) or []
    report = ValidationReport(
        document_type=document_type,
        source_type=source_type,
        file_type=file_type,
        metadata={"table_count": len(tables)},
    )

    for idx, table in enumerate(tables, start=1):
        rows = table.get("rows") or []
        headers = table.get("headers") or (list(rows[0].keys()) if rows else [])
        report.tables.append(
            validate_single_table(
                sheet_name=table.get("sheet_name", "Sheet1"),
                table_index=table.get("table_index", idx),
                headers=[str(h) for h in headers],
                rows=rows,
                document_type=document_type,
                source_type=table.get("source_type", source_type),
                raw_text=raw_text,
            )
        )

    final = report.final_score()
    report.fallback_triggered = final < 80 or any(not t.is_valid for t in report.tables) or not report.tables
    if not report.tables:
        report.fallback_reason = "no tables extracted"
    elif any(not t.is_valid for t in report.tables):
        report.fallback_reason = "one or more tables failed validation"
    elif final < 80:
        report.fallback_reason = f"score below threshold: {final}"
    else:
        report.fallback_reason = ""
    report.manual_review_required = report.fallback_triggered
    return report


def should_accept_output(report: ValidationReport, threshold: int = 85) -> bool:
    return bool(report.tables) and report.final_score() >= threshold and not report.manual_review_required
