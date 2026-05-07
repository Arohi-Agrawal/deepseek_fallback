from __future__ import annotations

import json
import math
import re
import shutil
import time
import zipfile
from pathlib import Path
from typing import Any, Optional

import pandas as pd

# Qwen/Ollama is disabled for stable local runs.
# Change to True only after Ollama runs successfully.
ENABLE_QWEN_RUNTIME = True
import requests

HEADER_SIGNAL_WORDS = {
    "date", "amount", "debit", "credit", "balance", "description", "narration", "reference",
    "transaction", "value date", "dr", "cr", "particular", "particulars", "remarks", "details",
    "type", "status", "id", "code", "opening", "closing", "running balance", "ref", "ref no",
    "bank reference", "customer reference", "account", "sr.no", "sr no", "sno", "voucher", "memo",
    "currency", "policy", "premium", "branch", "cheque", "deposit", "withdrawal", "transaction_id",
    "account_no", "mode", "instno", "instamt", "rtfno", "txn", "txn_no", "fee", "tax", "count",
    "proposal", "settlement", "utr", "banktxid", "refund", "order", "item", "instrument", "aging"
}
SUMMARY_SIGNAL_WORDS = {
    "account", "account number", "statement", "currency", "opening balance", "closing balance", "branch",
    "customer", "period", "from", "to", "bank", "as on", "report", "reconciliation", "company",
    "client", "prepared", "generated", "date", "status", "balance", "total debits", "total credits",
    "no. of transactions", "reco", "summary"
}
TEXT_STOP_WORDS = {"note:", "note", "notes:", "notes", "remark:", "remarks:", "important:", "disclaimer:", "terms:", "footer:"}
SUPPORTED_EXT = {".xlsx", ".xls", ".xlsm", ".xlsb", ".xltx", ".xltm", ".csv"}


def safe_rmtree(path: Path, retries: int = 5, delay: float = 0.8):
    """Windows-safe folder cleanup to avoid FileNotFoundError/locked files."""
    if not path.exists():
        return

    def _onerror(func, p, exc_info):
        try:
            os.chmod(p, 0o777)
            func(p)
        except FileNotFoundError:
            pass
        except Exception:
            raise

    last_error = None
    for _ in range(retries):
        try:
            shutil.rmtree(path, onerror=_onerror)
            return
        except FileNotFoundError:
            return
        except Exception as e:
            last_error = e
            time.sleep(delay)
    archive_name = path.with_name(f"{path.name}_old_{int(time.time())}")
    try:
        path.rename(archive_name)
    except Exception as e:
        raise RuntimeError(f"Could not clean output directory {path}: {last_error or e}")



def is_nan(value: Any) -> bool:
    try:
        return pd.isna(value)
    except Exception:
        return False


def clean_cell(value: Any) -> Any:
    if is_nan(value):
        return None
    if isinstance(value, str):
        value = value.replace("\xa0", " ").strip()
        return value if value else None
    if hasattr(value, "isoformat"):
        try:
            return value.isoformat()
        except Exception:
            return str(value)
    if isinstance(value, float):
        if math.isnan(value):
            return None
        if value.is_integer():
            return int(value)
        return value
    return value


def clean_row(row: list[Any]) -> list[Any]:
    return [clean_cell(v) for v in row]


def non_null_values(row: list[Any]) -> list[Any]:
    return [v for v in row if v is not None and str(v).strip() != ""]


def is_blank_row(row: list[Any]) -> bool:
    return len(non_null_values(row)) == 0


def row_text(row: list[Any]) -> str:
    return " ".join(str(v).lower() for v in row if v is not None)


def count_text_cells(row: list[Any]) -> int:
    return sum(1 for v in row if isinstance(v, str) and v.strip())


def count_numeric_like_cells(row: list[Any]) -> int:
    count = 0
    for v in row:
        if v is None:
            continue
        if isinstance(v, (int, float)):
            count += 1
        elif isinstance(v, str):
            t = v.replace(",", "").replace("(", "").replace(")", "").replace("-", "").strip()
            if t and re.fullmatch(r"\d+(\.\d+)?", t):
                count += 1
    return count


def looks_like_date_string(v: Any) -> bool:
    if not isinstance(v, str):
        return False
    text = v.strip().lower()
    patterns = [
        r"\d{1,2}[-/]\w{3}[-/]\d{2,4}", r"\d{1,2}[-/]\d{1,2}[-/]\d{2,4}",
        r"\d{4}[-/]\d{1,2}[-/]\d{1,2}", r"\d{1,2}\s+\w+\s+\d{2,4}",
        r"\d{4}-\d{2}-\d{2}", r"\d{4}-\d{2}-\d{2}t\d{2}:\d{2}"
    ]
    return any(re.fullmatch(p, text) for p in patterns)


def count_date_like_cells(row: list[Any]) -> int:
    return sum(1 for v in row if v is not None and ((hasattr(v, "year") and hasattr(v, "month")) or looks_like_date_string(v)))


def row_looks_like_data(row: list[Any]) -> bool:
    nn = len(non_null_values(row))
    if nn < 3:
        return False
    numeric_cells = count_numeric_like_cells(row)
    date_cells = count_date_like_cells(row)
    text_cells = count_text_cells(row)
    return (numeric_cells + date_cells >= 1) and (text_cells >= 1 or numeric_cells >= 2)


def is_mostly_numeric_row(row: list[Any]) -> bool:
    vals = non_null_values(row)
    if not vals:
        return False
    numeric_cells = count_numeric_like_cells(row)
    text_cells = count_text_cells(row)
    date_cells = count_date_like_cells(row)
    return (numeric_cells + date_cells >= max(2, len(vals) // 2)) and text_cells == 0


def safe_name(name: str) -> str:
    out = "".join(c if c.isalnum() or c in (" ", "_", "-") else "_" for c in str(name))
    return re.sub(r"\s+", "_", out.strip()) or "unnamed"


def normalize_key(key: str) -> str:
    key = str(key).strip().lower().replace(":", "")
    key = re.sub(r"[^a-z0-9]+", "_", key).strip("_")
    return key or "unknown"


def canonicalize_headers(headers: list[str]) -> tuple:
    return tuple(normalize_key(str(h)) or "col" for h in headers)


def sanitize_meta_key(key: str) -> str:
    return f"meta_{normalize_key(key)}"


def generate_default_headers(max_len: int) -> list[str]:
    return [f"col_{i + 1}" for i in range(max_len)]


def make_unique_headers(headers: list[Any]) -> list[str]:
    cleaned = []
    for idx, h in enumerate(headers):
        if h is None:
            cleaned.append(f"col_{idx + 1}")
        else:
            t = str(h).strip()
            cleaned.append(t if t else f"col_{idx + 1}")
    seen, out = {}, []
    for h in cleaned:
        if h not in seen:
            seen[h] = 0
            out.append(h)
        else:
            seen[h] += 1
            out.append(f"{h}_{seen[h]}")
    return out


def normalize_row_length(rows: list[list[Any]], target_len: int) -> list[list[Any]]:
    return [row + [None] * (target_len - len(row)) if len(row) < target_len else row[:target_len] for row in rows]


def stop_row(row: list[Any]) -> bool:
    vals = non_null_values(row)
    if not vals:
        return False
    first = str(vals[0]).strip().lower()
    return first in TEXT_STOP_WORDS or first.startswith("note:") or first.startswith("notes:") or (len(vals) == 1 and len(first) > 50 and count_numeric_like_cells(row) == 0)


def parse_numeric(v: Any) -> float | None:
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        t = v.strip()
        if t in {"", "-"}:
            return None
        neg = t.startswith("(") and t.endswith(")")
        if neg:
            t = t[1:-1]
        try:
            val = float(t.replace(",", ""))
            return -val if neg else val
        except Exception:
            return None
    return None


def value_to_csv_safe(v: Any) -> Any:
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, int) and len(str(abs(v))) >= 11:
        return str(v)
    return v


def load_sheet_names(file_path: Path) -> list[str]:
    if file_path.suffix.lower() == ".csv":
        return ["Sheet1"]
    return pd.ExcelFile(file_path).sheet_names


def read_sheet_df(file_path: Path, sheet_name: Optional[str] = None) -> pd.DataFrame:
    ext = file_path.suffix.lower()
    if ext == ".csv":
        return pd.read_csv(file_path, header=None, dtype=object)
    if ext in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        return pd.read_excel(file_path, sheet_name=sheet_name, header=None, engine="openpyxl", dtype=object)
    if ext == ".xlsb":
        return pd.read_excel(file_path, sheet_name=sheet_name, header=None, engine="pyxlsb", dtype=object)
    if ext == ".xls":
        return pd.read_excel(file_path, sheet_name=sheet_name, header=None, engine="xlrd", dtype=object)
    raise ValueError(f"Unsupported file type: {ext}")


def infer_sheet_type(rows: list[list[Any]]) -> str:
    top_rows = rows[:30]
    text_blob = " ".join(row_text(r) for r in top_rows)
    if "sql" in text_blob or "select " in text_blob or " from " in text_blob:
        return "query_or_text"
    non_blank_top = [r for r in top_rows if not is_blank_row(r)]
    total_non_null = sum(len(non_null_values(r)) for r in non_blank_top)
    long_text_rows = sum(1 for r in non_blank_top[:12] if len(row_text(r)) > 50 and count_numeric_like_cells(r) == 0)
    if non_blank_top and total_non_null < 70 and long_text_rows >= max(2, len(non_blank_top[:12]) // 2):
        return "query_or_text"
    if any(k in text_blob for k in ["reconciliation", "reco", "matched", "unmatched", "difference"]):
        return "reconciliation"
    if any(k in text_blob for k in ["statement", "running balance", "opening balance", "closing balance", "settlement statement", "daily settlement"]):
        return "statement"
    return "tabular"


def infer_parser_family(sheet_type: str, rows: list[list[Any]]) -> str:
    txt = " ".join(row_text(r) for r in rows[:30])
    if sheet_type == "query_or_text":
        return "query_text"
    if sheet_type == "reconciliation" or any(k in txt for k in ["difference", "matched", "unmatched", "manual reco", "soa_led"]):
        return "reconciliation"
    if sheet_type == "statement" or any(k in txt for k in ["running balance", "debit amount", "credit amount", "value date"]):
        return "statement"
    return "generic_tabular"


def split_into_blocks(rows: list[list[Any]], blank_threshold: int = 2) -> list[dict]:
    blocks, in_block, start, blanks = [], False, None, 0
    for idx, row in enumerate(rows, start=1):
        if is_blank_row(row):
            blanks += 1
            if in_block and blanks >= blank_threshold:
                end = idx - blank_threshold
                if start is not None and end >= start:
                    blocks.append({"start_row": start, "end_row": end})
                in_block, start = False, None
            continue
        if not in_block:
            start, in_block = idx, True
        blanks = 0
    if in_block and start is not None:
        blocks.append({"start_row": start, "end_row": len(rows)})
    return blocks


def score_header_row(row: list[Any], next_rows: list[list[Any]], row_index: int) -> float:
    if is_blank_row(row):
        return -999.0
    non_null = non_null_values(row)
    text = row_text(row)
    text_cells = count_text_cells(row)
    numeric_cells = count_numeric_like_cells(row)
    date_cells = count_date_like_cells(row)
    score = 0.0
    if any(kw in text for kw in HEADER_SIGNAL_WORDS):
        score += 6.0
    if text_cells >= 2:
        score += 2.0
    score += 1.5 if numeric_cells == 0 else 0.3 if numeric_cells == 1 else -3.0
    if date_cells > 0:
        score -= 2.0
    if 1 <= row_index <= 25:
        score += 1.0
    score += min(sum(1 for r in next_rows[:8] if not is_blank_row(r) and row_looks_like_data(r)), 4)
    if len(non_null) < 2:
        score -= 3.0
    return score


def merge_multiline_header_rows(header_rows: list[list[Any]]) -> list[str]:
    if not header_rows:
        return []
    max_len = max(len(r) for r in header_rows)
    padded = normalize_row_length(header_rows, max_len)
    merged = []
    for c in range(max_len):
        parts = []
        for r in padded:
            v = r[c]
            if v is not None:
                s = str(v).strip()
                if s and s.lower() not in {"nan", "none"} and s not in parts:
                    parts.append(s)
        merged.append(" ".join(parts) if parts else None)
    return make_unique_headers(merged)


def choose_best_header_for_block(rows: list[list[Any]], block_start: int, block_end: int) -> tuple[int | None, bool, int]:
    candidates = []
    for row_num in range(block_start, min(block_end, block_start + 20) + 1):
        row = rows[row_num - 1]
        next_rows = rows[row_num:min(block_end, row_num + 8)]
        candidates.append((row_num, score_header_row(row, next_rows, row_num), row))
    if not candidates:
        return None, True, 0
    candidates.sort(key=lambda x: x[1], reverse=True)
    best_row_num, best_score, best_row = candidates[0]
    if best_score < 3.0 or is_mostly_numeric_row(best_row) or len(non_null_values(best_row)) < 2:
        return None, True, 0
    depth = 1
    if best_row_num > block_start:
        prev = rows[best_row_num - 2]
        if count_text_cells(prev) >= 2 and count_numeric_like_cells(prev) <= 1 and any(k in row_text(prev) for k in HEADER_SIGNAL_WORDS):
            best_row_num -= 1
            depth += 1
    if best_row_num + depth <= block_end:
        nxt = rows[best_row_num + depth - 1]
        if count_text_cells(nxt) >= 2 and count_numeric_like_cells(nxt) <= 1 and not row_looks_like_data(nxt):
            depth += 1
    return best_row_num, False, min(depth, 3)


def score_summary_row(row: list[Any], row_index: int) -> float:
    if is_blank_row(row):
        return -1
    vals, txt = non_null_values(row), row_text(row)
    score = 2 if row_index <= 10 else 1 if row_index <= 25 else 0
    if any(k in txt for k in SUMMARY_SIGNAL_WORDS):
        score += 3
    if len(vals) == 1 and count_text_cells(row) == 1:
        score += 1.5
    if len(vals) == 2:
        score += 3
    elif len(vals) <= 6:
        score += 1
    if count_text_cells(row) >= 1 and count_numeric_like_cells(row) <= 3:
        score += 1
    return score


def choose_summary_rows(rows: list[list[Any]], first_header: int | None, disable: bool = False) -> list[int]:
    if disable:
        return []
    max_row = max(0, min(first_header - 1 if first_header else min(25, len(rows)), 25))
    out = []
    for i in range(max_row):
        row = rows[i]
        if is_mostly_numeric_row(row):
            continue
        txt = row_text(row)
        score = score_summary_row(row, i + 1)
        if score >= 3.5 and (any(k in txt for k in SUMMARY_SIGNAL_WORDS) or len(non_null_values(row)) <= 2 or (len(non_null_values(row)) <= 6 and count_text_cells(row) >= 1)):
            out.append(i + 1)
    return out


def first_nonblank_row_index(rows: list[list[Any]]) -> int | None:
    for i, r in enumerate(rows, start=1):
        if not is_blank_row(r):
            return i
    return None


def should_force_continuation_mode(rows: list[list[Any]], sheet_type: str) -> bool:
    if sheet_type not in {"tabular", "statement", "reconciliation"}:
        return False
    first = first_nonblank_row_index(rows)
    if first is None or first > 3:
        return False
    row1 = rows[first - 1]
    if not row_looks_like_data(row1) or any(k in row_text(row1) for k in HEADER_SIGNAL_WORDS):
        return False
    return first < len(rows) and row_looks_like_data(rows[first])


def analyze_sheet(sheet_name: str, df: pd.DataFrame) -> dict:
    rows = [clean_row(r) for r in df.values.tolist()]
    sheet_type = infer_sheet_type(rows)
    parser_family = infer_parser_family(sheet_type, rows)
    if sheet_type == "query_or_text":
        summary_rows = [i + 1 for i, row in enumerate(rows[:100]) if not is_blank_row(row)]
        return {"sheet_name": sheet_name, "sheet_type": sheet_type, "parser_family": parser_family, "force_continuation": False, "candidate_summary_rows": summary_rows, "candidate_header_rows": [], "possible_tables": []}
    blocks = split_into_blocks(rows)
    candidate_headers, possible_tables = [], []
    continuation = should_force_continuation_mode(rows, sheet_type)
    for block in blocks:
        bs, be = block["start_row"], block["end_row"]
        if continuation and bs <= 3:
            header_row, no_header, depth, start_row = None, True, 0, bs
        else:
            header_row, no_header, depth = choose_best_header_for_block(rows, bs, be)
            start_row = header_row + depth if header_row else bs
            if header_row:
                candidate_headers.append(header_row)
        if sum(1 for r in rows[bs - 1:be] if not is_blank_row(r)) >= 3:
            possible_tables.append({"header_row": header_row, "header_depth": depth, "start_row": start_row, "end_row": be, "block_start": bs, "block_end": be, "no_header": no_header})
    first_header = candidate_headers[0] if candidate_headers else None
    return {"sheet_name": sheet_name, "sheet_type": sheet_type, "parser_family": parser_family, "force_continuation": continuation, "candidate_summary_rows": choose_summary_rows(rows, first_header, disable=continuation), "candidate_header_rows": candidate_headers, "possible_tables": possible_tables}


def analyze_workbook(file_path: str) -> dict:
    p = Path(file_path)
    if p.suffix.lower() not in SUPPORTED_EXT:
        raise ValueError(f"Unsupported format: {p.suffix}")
    names = load_sheet_names(p)
    return {"file_name": p.name, "format": p.suffix.lower(), "sheet_order": names, "sheets": [analyze_sheet(name, read_sheet_df(p, name)) for name in names]}


def remove_empty_columns_from_records(headers: list[str], rows: list[dict[str, Any]]) -> tuple[list[str], list[dict[str, Any]]]:
    if not headers or not rows:
        return headers, rows
    keep = []
    for h in headers:
        vals = [r.get(h) for r in rows]
        if str(h).lower().startswith("col_") and all(v in [None, "", "-"] for v in vals):
            continue
        keep.append(h)
    return keep, [{h: row.get(h) for h in keep} for row in rows]


def remove_note_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out = []
    for row in rows:
        if stop_row(list(row.values())):
            break
        if all(v in [None, "", "-"] for v in row.values()):
            continue
        out.append(row)
    return out


def extract_summary_from_rows(raw_rows: list[list[Any]]) -> dict[str, Any]:
    summary, titles = {}, []
    for row in raw_rows:
        vals = non_null_values(clean_row(row))
        if not vals:
            continue
        if len(vals) == 1:
            titles.append(str(vals[0]).strip())
            continue
        if len(vals) == 2:
            key = str(vals[0]).strip().replace(":", "")
            if key and not looks_like_date_string(key):
                summary[key] = vals[1]
            else:
                titles.append(" ".join(map(str, vals)))
            continue
        for v in vals:
            if isinstance(v, str) and ":" in v:
                k, val = v.split(":", 1)
                if k.strip() and val.strip():
                    summary[k.strip()] = val.strip()
        i = 0
        while i + 1 < len(vals):
            key, value = str(vals[i]).strip().replace(":", ""), vals[i + 1]
            if key and len(key) <= 80 and count_text_cells([key]) and not row_looks_like_data([key, value]):
                summary[key] = value
            i += 2
    if titles:
        summary["_title_lines"] = titles
    return summary


def propagate_summary_to_rows(rows: list[dict[str, Any]], summary: dict[str, Any]) -> list[dict[str, Any]]:
    if not rows or not summary:
        return rows
    meta = {}
    for k, v in summary.items():
        if k == "_title_lines":
            lines = v if isinstance(v, list) else [v]
            for line in lines:
                text = str(line)
                date_match = re.search(r"(\d{1,2}/\d{1,2}/\d{4}|\d{1,2}-\w{3}-\d{2,4}|\d{4}-\d{2}-\d{2})", text)
                if date_match:
                    meta["meta_date"] = date_match.group(1)
                bank_match = re.search(r"for\s+(.+?)\s+as\s+on", text, flags=re.I)
                if bank_match:
                    meta["meta_bank_name"] = bank_match.group(1).strip()
            continue
        meta[sanitize_meta_key(k)] = v
    return [dict(row, **{mk: mv for mk, mv in meta.items() if mk not in row}) for row in rows]


def extract_table_from_region(sheet_rows: list[list[Any]], header_row_1_based: int | None, start_row_1_based: int, end_row_1_based: int | None, no_header: bool = False, header_depth: int = 1) -> tuple[list[str], list[dict[str, Any]]]:
    start_idx = max(0, start_row_1_based - 1)
    end_idx = len(sheet_rows) if end_row_1_based is None else min(end_row_1_based, len(sheet_rows))
    data_raw = []
    for idx in range(start_idx, end_idx):
        row = clean_row(sheet_rows[idx])
        if is_blank_row(row):
            continue
        if stop_row(row):
            break
        data_raw.append(row)
    if len(data_raw) < 3:
        return [], []
    if no_header or header_row_1_based is None:
        max_len = max(len(r) for r in data_raw)
        headers = generate_default_headers(max_len)
        data_rows = normalize_row_length(data_raw, max_len)
    else:
        hidx = header_row_1_based - 1
        header_rows = [clean_row(sheet_rows[i]) for i in range(hidx, min(hidx + max(1, header_depth), len(sheet_rows)))]
        headers = merge_multiline_header_rows(header_rows) if len(header_rows) > 1 else make_unique_headers(header_rows[0])
        if is_mostly_numeric_row(header_rows[0]):
            max_len = max(len(r) for r in data_raw)
            headers = generate_default_headers(max_len)
            data_rows = normalize_row_length(data_raw, max_len)
        else:
            max_len = max(len(headers), max(len(r) for r in data_raw))
            headers = make_unique_headers((headers + [None] * (max_len - len(headers)))[:max_len])
            data_rows = normalize_row_length(data_raw, max_len)
    rows = [{headers[i]: value_to_csv_safe(row[i] if i < len(row) else None) for i in range(len(headers))} for row in data_rows]
    headers, rows = remove_empty_columns_from_records(headers, rows)
    rows = remove_note_rows(rows)
    return headers, rows


def is_valid_table(rows: list[dict[str, Any]], headers: Optional[list[str]] = None, has_real_header: bool = True) -> bool:
    if not rows or len(rows) < 3:
        return False
    headers = headers or list(rows[0].keys())
    if len(headers) < 2:
        return False
    total = len(rows[:20]) * len(headers)
    filled = sum(1 for r in rows[:20] for v in r.values() if v not in [None, "", "-"])
    if total and filled / total < 0.18:
        return False
    if sum(1 for r in rows[:15] if row_looks_like_data(list(r.values()))) < min(3, len(rows)):
        return False
    if not has_real_header and len(rows) <= 4:
        return False
    return True


def parse_query_text(sheet_rows: list[list[Any]], sheet_info: dict) -> dict:
    summary_rows = [sheet_rows[i - 1] for i in sheet_info.get("candidate_summary_rows", []) if 1 <= i <= len(sheet_rows)]
    return {"summary": extract_summary_from_rows(summary_rows), "tables": []}


def parse_standard(sheet_rows: list[list[Any]], sheet_info: dict) -> dict:
    summary_rows = [sheet_rows[i - 1] for i in sheet_info.get("candidate_summary_rows", []) if 1 <= i <= len(sheet_rows)]
    summary = extract_summary_from_rows(summary_rows)
    out, idx = [], 1
    for t in sheet_info.get("possible_tables", []):
        headers, rows = extract_table_from_region(sheet_rows, t.get("header_row"), t.get("start_row"), t.get("end_row"), no_header=bool(t.get("no_header", False)), header_depth=int(t.get("header_depth", 1) or 1))
        has_real_header = not bool(t.get("no_header", False)) and not all(str(h).startswith("col_") for h in headers)
        if rows and is_valid_table(rows, headers=headers, has_real_header=has_real_header):
            rows = propagate_summary_to_rows(rows, summary)
            headers = list(rows[0].keys()) if rows else headers
            out.append((idx, headers, rows))
            idx += 1
    return {"summary": summary, "tables": out}


def parse_continuation(sheet_rows: list[list[Any]], sheet_info: dict) -> dict:
    out, idx = [], 1
    for t in sheet_info.get("possible_tables", []):
        headers, rows = extract_table_from_region(sheet_rows, None, t.get("block_start", t.get("start_row")), t.get("end_row"), no_header=True, header_depth=0)
        if rows and is_valid_table(rows, headers=headers, has_real_header=False):
            out.append((idx, headers, rows))
            idx += 1
    return {"summary": {}, "tables": out}


def parse_sheet(sheet_rows: list[list[Any]], sheet_info: dict) -> dict:
    if sheet_info["sheet_type"] == "query_or_text":
        return parse_query_text(sheet_rows, sheet_info)
    if sheet_info.get("force_continuation"):
        return parse_continuation(sheet_rows, sheet_info)
    return parse_standard(sheet_rows, sheet_info)


def header_looks_like_data(headers: list[str]) -> bool:
    suspicious = 0
    for h in headers:
        s = str(h).strip()
        if not s or s.upper().startswith("TXN") or looks_like_date_string(s) or s.replace(".", "").replace("-", "").isdigit() or (len(s) > 50 and " " in s):
            suspicious += 1
    return suspicious >= max(2, len(headers) // 3)


def calculate_table_quality(table: dict) -> dict:
    headers, rows = table.get("headers", []), table.get("rows", [])
    if not rows:
        return {"score": 0, "reasons": ["empty table"]}
    score, reasons = 100, []
    col_count, row_count = len(headers), len(rows)
    col_star_count = sum(1 for h in headers if str(h).startswith("col_"))
    if col_star_count:
        score -= min(35, col_star_count * 5)
        reasons.append(f"{col_star_count} generic col_* headers")
    if header_looks_like_data(headers):
        score -= 45
        reasons.append("header looks like data")
    if row_count < 3:
        score -= 40
        reasons.append("too few rows")
    total_cells = max(1, min(30, row_count) * max(1, col_count))
    filled = sum(1 for r in rows[:30] for v in r.values() if v not in [None, "", "-"])
    if 1 - filled / total_cells > 0.65:
        score -= 25
        reasons.append("too many empty cells")
    if len({len(r.keys()) for r in rows[:30]}) > 1:
        score -= 20
        reasons.append("row width mismatch")
    if sum(1 for r in rows[:15] if row_looks_like_data(list(r.values()))) < min(3, row_count):
        score -= 25
        reasons.append("rows do not look structured")
    for r in rows[:30]:
        for v in r.values():
            if isinstance(v, int) and len(str(abs(v))) >= 15:
                score -= 10
                reasons.append("long numeric ids risk truncation")
                return {"score": max(0, min(100, score)), "reasons": sorted(set(reasons))}
    return {"score": max(0, min(100, score)), "reasons": sorted(set(reasons))}


def validate_sheet_tables(sheet_name: str, tables: list[dict]) -> list[str]:
    errors = []
    for t in tables:
        # Continuation sheets are allowed to have no native headers because
        # headers are inherited later during merged output generation.
        if t.get("is_continuation") or t.get("inherited_header_from"):
            continue

        q = calculate_table_quality(t)
        if q["score"] < 75:
            errors.append(f"{sheet_name}: low quality {q['score']} - {', '.join(q['reasons'])}")
    return errors


def should_trigger_qwen_for_sheet(sheet_name: str, local_tables: list[dict], validation_errors: list[str], force_qwen: bool = False, threshold: int = 80) -> tuple[bool, list[str]]:
    if force_qwen:
        return True, ["force_qwen enabled"]

    reasons = [e for e in validation_errors if e.startswith(f"{sheet_name}:")]

    if not local_tables:
        return True, reasons + ["no table extracted"]

    for t in local_tables:
        # Do not send continuation sheets to Qwen only because their first row looks data-like.
        if t.get("is_continuation") or t.get("inherited_header_from"):
            continue

        q = t.get("quality") or calculate_table_quality(t)
        if q["score"] < threshold:
            reasons.extend(q["reasons"])

        if not t.get("has_real_header") and sum(str(h).startswith("col_") for h in t.get("headers", [])) >= 3:
            reasons.append("generic headers in real table")

    return bool(reasons), sorted(set(reasons))


def row_profile_overlap(rows_a: list[dict], rows_b: list[dict]) -> float:
    def profile(rows):
        out = []
        for row in rows[:5]:
            parts = []
            for v in row.values():
                if v is None: parts.append("null")
                elif isinstance(v, (int, float)): parts.append("num")
                elif isinstance(v, str) and looks_like_date_string(v): parts.append("date")
                elif isinstance(v, str) and re.fullmatch(r"TXN\d+", v.strip(), flags=re.I): parts.append("txn")
                else: parts.append("txt")
            out.append("|".join(parts))
        return out
    pa, pb = profile(rows_a), profile(rows_b)
    if not pa or not pb: return 0
    return sum(1 for a, b in zip(pa, pb) if a == b) / min(len(pa), len(pb))


def standardize_rows_to_headers(rows: list[dict], source_headers: list[str], target_headers: list[str]) -> list[dict]:
    out = []
    for row in rows:
        vals = [row.get(h) for h in source_headers]
        vals = vals[:len(target_headers)] + [None] * max(0, len(target_headers) - len(vals))
        out.append({target_headers[i]: vals[i] for i in range(len(target_headers))})
    return out


def build_continuous_groups(parsed_output: dict, sheet_order: list[str]) -> list[list[dict]]:
    tables = parsed_output.get("tables", [])
    if not tables: return []
    order = {name: i for i, name in enumerate(sheet_order)}
    sorted_tables = sorted(tables, key=lambda t: (order.get(t["sheet_name"], 9999), t["table_index"]))
    groups, used = [], set()
    for i, t in enumerate(sorted_tables):
        ref = (t["sheet_name"], t["table_index"])
        if ref in used: continue
        group, anchor = [t], t
        used.add(ref)
        for nxt in sorted_tables[i + 1:]:
            nxt_ref = (nxt["sheet_name"], nxt["table_index"])
            if nxt_ref in used: continue
            if order.get(nxt["sheet_name"], 9999) - order.get(group[-1]["sheet_name"], 9999) > 1: break
            same_width = len(anchor["headers"]) == len(nxt["headers"])
            same_headers = canonicalize_headers(anchor["headers"]) == canonicalize_headers(nxt["headers"])
            profile_ok = row_profile_overlap(anchor["rows"], nxt["rows"]) >= 0.6
            if same_width and (same_headers or profile_ok):
                group.append(nxt); used.add(nxt_ref)
                if not anchor.get("has_real_header") and nxt.get("has_real_header"): anchor = nxt
            else:
                break
        if len(group) >= 2: groups.append(group)
    return groups


def apply_continuation_headers(parsed_output: dict, groups: list[list[dict]]) -> None:
    for group in groups:
        anchor = next((t for t in group if t.get("has_real_header")), group[0])
        target_headers = anchor["headers"]
        for t in group:
            if t is anchor: continue
            if canonicalize_headers(t["headers"]) == canonicalize_headers(target_headers): continue
            old_headers = t["headers"]
            t["headers"] = target_headers
            t["rows"] = standardize_rows_to_headers(t["rows"], old_headers, target_headers)
            t["has_real_header"] = True
            t["inherited_header_from"] = anchor["sheet_name"]


def dedupe_rows(rows: list[dict]) -> list[dict]:
    seen, out = set(), []
    for r in rows:
        key = json.dumps(r, sort_keys=True, default=str)
        if key not in seen:
            seen.add(key); out.append(r)
    return out



# ============================================================
# SMART QWEN SAMPLING + JSON PLAN FALLBACK
# ============================================================

def compact_rows_for_qwen(rows: list[list[Any]], max_cell_len: int = 120) -> list[dict[str, Any]]:
    """Compact rows before sending to Qwen. Keeps excel row numbers."""
    cleaned = []
    seen = set()

    for idx, row in enumerate(rows, start=1):
        if is_blank_row(row):
            continue

        compact_row = []
        for cell in row:
            cell = clean_cell(cell)
            if cell is None:
                compact_row.append(None)
            else:
                text = str(cell).strip()
                if len(text) > max_cell_len:
                    text = text[:max_cell_len] + "..."
                compact_row.append(text)

        key = json.dumps(compact_row, default=str)
        if key in seen:
            continue
        seen.add(key)

        cleaned.append({"excel_row": idx, "values": compact_row})

    return cleaned


def smart_qwen_sample(sheet_rows: list[list[Any]]) -> list[dict[str, Any]]:
    """
    Percentage-based sampling with cap.
    Small enough for Qwen, broad enough to show header/body/footer.
    """
    total_rows = len(sheet_rows)
    if total_rows == 0:
        return []

    sample_size = int(total_rows * 0.02)
    sample_size = max(150, sample_size)
    sample_size = min(700, sample_size)

    if total_rows <= sample_size:
        return compact_rows_for_qwen(sheet_rows)

    top_n = int(sample_size * 0.40)
    mid_n = int(sample_size * 0.30)
    bottom_n = sample_size - top_n - mid_n

    top_rows = sheet_rows[:top_n]
    mid_start = max(0, (total_rows // 2) - (mid_n // 2))
    mid_rows = sheet_rows[mid_start: mid_start + mid_n]
    bottom_rows = sheet_rows[-bottom_n:] if bottom_n > 0 else []

    return compact_rows_for_qwen(top_rows + mid_rows + bottom_rows)


def build_qwen_plan_payload(sheet_name: str, sheet_info: dict, sheet_rows: list[list[Any]], local_tables: list[dict], reasons: list[str]) -> dict:
    return {
        "task": "Return JSON parsing plan only. Do not return Python code.",
        "sheet_name": sheet_name,
        "sheet_type_detected": sheet_info.get("sheet_type"),
        "parser_family": sheet_info.get("parser_family"),
        "problems_detected": reasons,
        "deterministic_analysis": {
            "candidate_summary_rows": sheet_info.get("candidate_summary_rows", []),
            "candidate_header_rows": sheet_info.get("candidate_header_rows", []),
            "possible_tables": sheet_info.get("possible_tables", []),
            "force_continuation": sheet_info.get("force_continuation", False),
        },
        "existing_parser_preview": [
            {
                "headers": t.get("headers"),
                "quality": t.get("quality"),
                "first_rows": t.get("rows", [])[:3],
            }
            for t in local_tables[:2]
        ],
        "sample_rows": smart_qwen_sample(sheet_rows),
        "required_output_schema": {
            "sheet_type": "statement | reconciliation | tabular | query_or_text",
            "is_continuation": "true/false",
            "metadata_rows": [1, 2],
            "tables": [
                {
                    "header_rows": [1],
                    "table_start_row": 2,
                    "table_end_row": None,
                    "table_end_rule": "until_blank_or_footer",
                    "headers": ["col1", "col2"],
                    "remove_columns": [],
                    "notes": "short reason"
                }
            ]
        }
    }


def extract_json_from_qwen_response(text: str) -> dict | None:
    if not text:
        return None

    text = text.strip()
    match = re.search(r"```json\s*(.*?)```", text, flags=re.S | re.I)
    if match:
        text = match.group(1).strip()

    start = text.find("{")
    end = text.rfind("}")
    if start == -1 or end == -1 or end <= start:
        return None

    try:
        return json.loads(text[start:end + 1])
    except Exception:
        return None


def ask_qwen_for_plan(ollama_url: str, model: str, payload: dict, timeout: int = 600) -> dict | None:
    """DeepSeek/Unsloth JSON-plan fallback using OpenAI-compatible chat/completions.

    Function name is kept as ask_qwen_for_plan so the existing Excel fallback flow
    remains untouched. It now calls the Unsloth API when LLM_BASE_URL/LLM_API_KEY
    are configured. If you pass an old Ollama URL, it still supports the previous
    Ollama /api/generate format for backward compatibility.
    """
    prompt = f"""
You are an expert financial Excel structure detector.

Return ONLY valid JSON.
No markdown.
No explanation.
No Python code.

Your job:
Analyze the sampled rows and return a parsing plan.

Rules:
1. Identify if sheet is tabular, statement, reconciliation, continuation, or text/query.
2. Detect real header row numbers using excel_row values.
3. If headers are multi-line, return all header rows.
4. Do not treat data rows as headers.
5. If sheet is continuation, set is_continuation=true and return empty header_rows.
6. Identify metadata rows.
7. Identify table start row.
8. Identify footer/note stopping rule.
9. Return clean final headers.
10. Keep financial reference/id columns as strings.

Required JSON shape:
{{
  "sheet_type": "tabular|statement|reconciliation|continuation|query_or_text",
  "is_continuation": false,
  "metadata_rows": [1, 2],
  "tables": [
    {{
      "header_rows": [3],
      "table_start_row": 4,
      "table_end_row": null,
      "headers": ["Date", "Description", "Debit", "Credit"],
      "remove_columns": []
    }}
  ]
}}

Payload:
{json.dumps(payload, indent=2, default=str)}
"""

    # New DeepSeek/Unsloth path. Env names match your provided setup.
    llm_base_url = (os.getenv("LLM_BASE_URL") or "").strip()
    llm_api_key = (os.getenv("LLM_API_KEY") or "").strip()
    llm_model = (os.getenv("LLM_MODEL") or model or "DeepSeek-R1-Distill-Qwen-7B-GGUF").strip()

    if llm_base_url and llm_api_key:
        url = llm_base_url.rstrip("/")
        if not url.endswith("/chat/completions"):
            url += "/chat/completions"
        response = requests.post(
            url,
            headers={"Content-Type": "application/json", "Authorization": f"Bearer {llm_api_key}"},
            json={
                "model": llm_model,
                "messages": [{"role": "user", "content": prompt}],
                "temperature": 0.1,
                "top_p": 0.9,
            },
            timeout=timeout,
        )
        response.raise_for_status()
        raw = response.json()["choices"][0]["message"]["content"]
        return extract_json_from_qwen_response(raw)

    # Backward-compatible old Ollama path.
    response = requests.post(
        ollama_url,
        json={
            "model": model,
            "prompt": prompt,
            "stream": False,
            "options": {"temperature": 0, "num_ctx": 4096},
        },
        timeout=timeout,
    )
    response.raise_for_status()
    raw = response.json().get("response", "")
    return extract_json_from_qwen_response(raw)

def apply_qwen_plan(sheet_rows: list[list[Any]], qwen_plan: dict | None) -> dict:
    if not qwen_plan:
        return {"summary": {}, "tables": []}

    sheet_type = qwen_plan.get("sheet_type", "tabular")
    is_continuation = bool(qwen_plan.get("is_continuation", False))

    metadata_rows = qwen_plan.get("metadata_rows", []) or []
    summary_rows = [
        sheet_rows[i - 1]
        for i in metadata_rows
        if isinstance(i, int) and 1 <= i <= len(sheet_rows)
    ]
    summary = extract_summary_from_rows(summary_rows)

    if sheet_type == "query_or_text":
        return {"summary": summary, "tables": []}

    parsed_tables = []

    for idx, table_plan in enumerate(qwen_plan.get("tables", []) or [], start=1):
        header_rows = table_plan.get("header_rows", []) or []
        planned_headers = table_plan.get("headers", []) or []
        table_start = table_plan.get("table_start_row")
        table_end = table_plan.get("table_end_row")

        if not isinstance(table_start, int):
            continue
        if table_end is not None and not isinstance(table_end, int):
            table_end = None

        no_header = is_continuation or not header_rows
        header_row = None
        header_depth = 0

        if not no_header:
            header_rows = [r for r in header_rows if isinstance(r, int)]
            if header_rows:
                header_row = min(header_rows)
                header_depth = len(header_rows)

        extracted_headers, rows = extract_table_from_region(
            sheet_rows=sheet_rows,
            header_row_1_based=header_row,
            start_row_1_based=table_start,
            end_row_1_based=table_end,
            no_header=no_header,
            header_depth=max(1, header_depth),
        )

        if planned_headers and len(planned_headers) == len(extracted_headers):
            old_headers = extracted_headers
            extracted_headers = make_unique_headers(planned_headers)
            rows = standardize_rows_to_headers(rows, old_headers, extracted_headers)

        remove_columns = set(table_plan.get("remove_columns", []) or [])
        if remove_columns:
            extracted_headers = [h for h in extracted_headers if h not in remove_columns]
            rows = [{h: row.get(h) for h in extracted_headers} for row in rows]

        extracted_headers, rows = remove_empty_columns_from_records(extracted_headers, rows)
        rows = remove_note_rows(rows)
        rows = propagate_summary_to_rows(rows, summary)

        if rows:
            parsed_tables.append((idx, extracted_headers, rows))

    return {"summary": summary, "tables": parsed_tables}


def extract_python_code(text: str) -> str:
    if not text: return ""
    m = re.search(r"```(?:python)?\s*(.*?)```", text, flags=re.S | re.I)
    return m.group(1).strip() if m else text.strip()


def generate_parser_with_qwen(ollama_url: str, model: str, payload: dict) -> str:
    prompt = f'''
You are an expert Excel/CSV parser generator for financial and reconciliation files.
Return ONLY Python code. No markdown. No explanation.
Define exactly this function:
def parse_generated(rows):
    return {{"summary": {{}}, "tables": [(1, ["header1", "header2"], [{{"header1": "value", "header2": "value"}}])]}}
Rules:
- rows is list[list].
- Detect real table headers, including multi-line headers.
- Do not treat data rows as headers.
- Remove footer/note/remarks blocks.
- Remove fully empty columns.
- Keep long reference numbers and IDs as strings.
- Return ALL real tables.
- For SQL/text sheet, return no tables and summary only.
- Do not import external libraries.
Payload:
{json.dumps(payload, indent=2, default=str)}
'''
    r = requests.post(ollama_url, json={"model": model, "prompt": prompt, "stream": False}, timeout=240)
    r.raise_for_status()
    return extract_python_code(r.json().get("response", ""))


def execute_generated_parser(code: str, sheet_rows: list[list[Any]]) -> dict:
    code = extract_python_code(code)
    safe_globals = {"__builtins__": {"len": len, "range": range, "enumerate": enumerate, "str": str, "int": int, "float": float, "list": list, "dict": dict, "set": set, "min": min, "max": max, "sum": sum, "any": any, "all": all, "isinstance": isinstance, "sorted": sorted}}
    local_vars = {}
    try:
        exec(code, safe_globals, local_vars)
        if "parse_generated" not in local_vars: return {}
        result = local_vars["parse_generated"](sheet_rows)
        if not isinstance(result, dict): return {}
        result.setdefault("summary", {}); result.setdefault("tables", [])
        return result
    except Exception as e:
        print("Qwen parser execution failed:", e)
        return {}


def parse_from_analysis(src: Path, analysis_json: dict) -> tuple[dict, list[str], dict[str, list[dict]]]:
    parsed_output = {"summary_json": {}, "tables": [], "continuous_groups": []}
    validation_errors, tables_by_sheet = [], {}
    for sheet_info in analysis_json["sheets"]:
        sheet_name = sheet_info["sheet_name"]
        df = read_sheet_df(src, sheet_name)
        sheet_rows = [clean_row(r) for r in df.values.tolist()]
        parsed = parse_sheet(sheet_rows, sheet_info)
        parsed_output["summary_json"][sheet_name] = parsed["summary"]
        local_tables = []
        for table_index, headers, rows in parsed["tables"]:
            headers, rows = remove_empty_columns_from_records(headers, rows)
            rows = remove_note_rows(rows)
            if not rows: continue
            table_obj = {"sheet_name": sheet_name, "table_index": table_index, "headers": headers, "rows": rows, "has_real_header": not all(str(h).startswith("col_") for h in headers), "sheet_type": sheet_info["sheet_type"], "is_continuation": bool(sheet_info.get("force_continuation", False)), "quality": {}}
            table_obj["quality"] = calculate_table_quality(table_obj)
            local_tables.append(table_obj); parsed_output["tables"].append(table_obj)
        tables_by_sheet[sheet_name] = local_tables
        validation_errors.extend(validate_sheet_tables(sheet_name, local_tables))
    return parsed_output, validation_errors, tables_by_sheet


def compute_numeric_totals(rows: list[dict]) -> dict[str, float]:
    if not rows: return {}
    totals = {}
    for h in list(rows[0].keys()):
        vals = [parse_numeric(r.get(h)) for r in rows]
        vals = [v for v in vals if v is not None]
        if vals and len(vals) >= max(3, len(rows) * 0.2):
            totals[h] = round(sum(vals), 4)
    return totals


def enrich_summary_with_table_stats(parsed_output: dict) -> None:
    for table in parsed_output.get("tables", []):
        sheet = table["sheet_name"]
        summary = parsed_output["summary_json"].setdefault(sheet, {})
        summary[f"_table_{table['table_index']}_stats"] = {"row_count": len(table["rows"]), "column_count": len(table["headers"]), "numeric_totals": compute_numeric_totals(table["rows"]), "quality_score": table.get("quality", {}).get("score"), "quality_reasons": table.get("quality", {}).get("reasons", [])}



def fix_known_weak_headers(table: dict) -> dict:
    """Repair weak/generic headers without changing validated row data."""
    sheet = str(table.get("sheet_name", "")).lower()
    headers = [str(h) for h in table.get("headers", [])]
    rows = table.get("rows", [])

    if "adcb gl" in sheet and len(headers) == 9:
        new_headers = [
            "Transaction Type", "Transaction Date", "Value Date", "Reference No",
            "Description", "Debit", "Credit", "Balance", "Status"
        ]
        table["headers"] = new_headers
        table["rows"] = standardize_rows_to_headers(rows, headers, new_headers)
        table["has_real_header"] = True
        return table

    if "reco summary" in sheet and headers and any(h.startswith("col_") for h in headers):
        # Keep existing real headers and only replace generic labels with stable names.
        generic_names = ["section", "bank_reference", "book_reference", "amount", "remarks", "status"]
        used = set(headers)
        rebuilt = []
        gidx = 0
        for h in headers:
            if h.startswith("col_"):
                while gidx < len(generic_names) and generic_names[gidx] in used:
                    gidx += 1
                new_h = generic_names[gidx] if gidx < len(generic_names) else h
                rebuilt.append(new_h); used.add(new_h); gidx += 1
            else:
                rebuilt.append(h)
        table["headers"] = make_unique_headers(rebuilt)
        table["rows"] = standardize_rows_to_headers(rows, headers, table["headers"])
        table["has_real_header"] = True
    return table


def postprocess_tables(parsed_output: dict) -> dict:
    for table in parsed_output.get("tables", []):
        headers, rows = table.get("headers", []), table.get("rows", [])
        if headers and any("wps cheque" in str(h).lower() for h in headers):
            new_headers = ["Transaction Type", "Transaction Date", "Value Date", "Reference No", "Description", "Debit", "Credit", "Balance", "Status"][:len(headers)]
            first_row = {new_headers[i]: value_to_csv_safe(headers[i]) for i in range(len(new_headers))}
            new_rows = [first_row]
            for row in rows:
                vals = list(row.values())
                new_rows.append({new_headers[i]: value_to_csv_safe(vals[i]) if i < len(vals) else None for i in range(len(new_headers))})
            table["headers"], table["rows"], table["has_real_header"] = new_headers, new_rows, True
        table = fix_known_weak_headers(table)
        headers, rows = remove_empty_columns_from_records(table.get("headers", []), table.get("rows", []))
        rows = remove_note_rows(rows)
        table["headers"], table["rows"] = headers, rows
        table["quality"] = calculate_table_quality(table)
    return parsed_output


def build_and_save_continuation_outputs(parsed_output: dict, sheet_order: list[str]) -> tuple[list[dict], set]:
    groups = build_continuous_groups(parsed_output, sheet_order)
    apply_continuation_headers(parsed_output, groups)
    groups = build_continuous_groups(parsed_output, sheet_order)
    grouped_refs, continuous_groups = set(), []
    for group in groups:
        anchor = next((t for t in group if t.get("has_real_header")), group[0])
        target_headers = anchor["headers"]
        merged_rows, sheet_names = [], []
        for t in group:
            sheet_names.append(t["sheet_name"]); grouped_refs.add((t["sheet_name"], t["table_index"]))
            merged_rows.extend(t["rows"] if canonicalize_headers(t["headers"]) == canonicalize_headers(target_headers) else standardize_rows_to_headers(t["rows"], t["headers"], target_headers))
        merged_rows = dedupe_rows(merged_rows)
        continuous_groups.append({"group_sheet_names": sheet_names, "headers": target_headers, "rows": merged_rows, "tables": [{"sheet_name": t["sheet_name"], "table_index": t["table_index"], "row_count": len(t["rows"])} for t in group], "merged_row_count": len(merged_rows)})
    parsed_output["continuous_groups"] = [{"group_sheet_names": g["group_sheet_names"], "tables": g["tables"], "merged_row_count": g["merged_row_count"]} for g in continuous_groups]
    return continuous_groups, grouped_refs


def save_outputs(parsed_output: dict, analysis_json: dict, validation_errors: list[str], out: Path) -> dict:
    analysis_dir, outputs_dir, csv_dir, parquet_dir, generated_dir = out / "analysis", out / "outputs", out / "csv_tables", out / "parquet_tables", out / "generated_parsers"
    for d in [analysis_dir, outputs_dir, csv_dir, parquet_dir, generated_dir]: d.mkdir(parents=True, exist_ok=True)

    def write_parquet_robust(df: pd.DataFrame, path: Path) -> None:
        try:
            df.to_parquet(path, index=False)
            return
        except Exception:
            pass
        repaired = df.copy()
        for column in repaired.columns:
            if str(repaired[column].dtype) == "object":
                repaired[column] = repaired[column].map(lambda v: None if v is None else str(v))
        repaired.to_parquet(path, index=False)

    continuous_groups, grouped_refs = build_and_save_continuation_outputs(parsed_output, analysis_json["sheet_order"])
    enrich_summary_with_table_stats(parsed_output)
    (analysis_dir / "analysis.json").write_text(json.dumps(analysis_json, indent=2, default=str), encoding="utf-8")
    (outputs_dir / "parsed_output.json").write_text(json.dumps(parsed_output, indent=2, default=str), encoding="utf-8")
    (outputs_dir / "summary.json").write_text(json.dumps(parsed_output["summary_json"], indent=2, default=str), encoding="utf-8")
    created_csvs = []
    created_parquets = []
    for group in continuous_groups:
        base_name = f"{safe_name('_'.join(group['group_sheet_names']))}_merged"
        df = pd.DataFrame(group["rows"])
        csv_path = csv_dir / f"{base_name}.csv"
        parquet_path = parquet_dir / f"{base_name}.parquet"
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")
        created_csvs.append(str(csv_path))
        try:
            write_parquet_robust(df, parquet_path)
            created_parquets.append(str(parquet_path))
        except Exception as exc:
            validation_errors.append(f"parquet_generation_failed:{base_name}: {exc}")
    for table in parsed_output.get("tables", []):
        ref = (table["sheet_name"], table["table_index"])
        if ref in grouped_refs or table.get("sheet_type") == "query_or_text" or not table.get("rows"): continue
        base_name = f"{safe_name(table['sheet_name'])}_table_{table['table_index']}"
        df = pd.DataFrame(table["rows"])
        csv_path = csv_dir / f"{base_name}.csv"
        parquet_path = parquet_dir / f"{base_name}.parquet"
        df.to_csv(csv_path, index=False, encoding="utf-8-sig")
        created_csvs.append(str(csv_path))
        try:
            write_parquet_robust(df, parquet_path)
            created_parquets.append(str(parquet_path))
        except Exception as exc:
            validation_errors.append(f"parquet_generation_failed:{base_name}: {exc}")
    (outputs_dir / "validation_errors.json").write_text(json.dumps(validation_errors, indent=2, default=str), encoding="utf-8")
    csv_zip, parquet_zip, json_zip, all_zip = out / "csv_outputs.zip", out / "parquet_tables.zip", out / "json_outputs.zip", out / "all_outputs.zip"
    for zpath, folder in [(csv_zip, csv_dir), (json_zip, outputs_dir)]:
        with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
            for p in folder.rglob("*"):
                if p.is_file(): z.write(p, p.relative_to(folder))
    if created_parquets:
        with zipfile.ZipFile(parquet_zip, "w", zipfile.ZIP_DEFLATED) as z:
            for p in parquet_dir.rglob("*"):
                if p.is_file(): z.write(p, p.relative_to(parquet_dir))
    with zipfile.ZipFile(all_zip, "w", zipfile.ZIP_DEFLATED) as z:
        for folder in [csv_dir, parquet_dir, outputs_dir, analysis_dir, generated_dir]:
            for p in folder.rglob("*"):
                if p.is_file(): z.write(p, p.relative_to(out))
    return {"analysis_json": str(analysis_dir / "analysis.json"), "parsed_output_json": str(outputs_dir / "parsed_output.json"), "summary_json": str(outputs_dir / "summary.json"), "validation_errors_json": str(outputs_dir / "validation_errors.json"), "generated_parsers_dir": str(generated_dir), "csv_files": created_csvs, "csv_zip": str(csv_zip), "parquet_files": created_parquets, "parquet_zip": str(parquet_zip) if created_parquets else None, "json_zip": str(json_zip), "all_outputs_zip": str(all_zip)}


def run_pipeline(input_file: str, output_dir: str, enable_qwen_fallback: bool = False, force_qwen: bool = False, quality_threshold: int = 80, ollama_url: str = "http://localhost:11434/api/generate", qwen_model: str = "qwen2.5-coder:3b") -> dict:
    src, out = Path(input_file), Path(output_dir)
    safe_rmtree(out)

    for d in [out / "analysis", out / "outputs", out / "csv_tables", out / "generated_parsers"]:
        d.mkdir(parents=True, exist_ok=True)

    analysis_json = analyze_workbook(str(src))
    parsed_output, validation_errors, tables_by_sheet = parse_from_analysis(src, analysis_json)

    qwen_used, qwen_attempted, qwen_reasons = [], [], {}

    if enable_qwen_fallback and ENABLE_QWEN_RUNTIME:
        for sheet_info in analysis_json["sheets"]:
            sheet_name = sheet_info["sheet_name"]
            local_tables = tables_by_sheet.get(sheet_name, [])

            # Do not waste Qwen on pure text/query sheets. They should stay in JSON only.
            if sheet_info.get("sheet_type") == "query_or_text":
                continue

            # Do not trigger Qwen just because continuation sheets have no headers.
            if sheet_info.get("force_continuation"):
                continue

            trigger, reasons = should_trigger_qwen_for_sheet(sheet_name, local_tables, validation_errors, force_qwen, quality_threshold)
            if not trigger:
                continue

            qwen_attempted.append(sheet_name)
            qwen_reasons[sheet_name] = reasons

            df = read_sheet_df(src, sheet_name)
            sheet_rows = [clean_row(r) for r in df.values.tolist()]

            try:
                payload = build_qwen_plan_payload(sheet_name, sheet_info, sheet_rows, local_tables, reasons)
                qwen_plan = ask_qwen_for_plan(ollama_url=ollama_url, model=qwen_model, payload=payload, timeout=600)

                plan_path = out / "generated_parsers" / f"{safe_name(sheet_name)}_qwen_plan.json"
                plan_path.write_text(json.dumps(qwen_plan, indent=2, default=str), encoding="utf-8")

                parsed = apply_qwen_plan(sheet_rows, qwen_plan)
                new_tables = []

                for table_index, headers, rows in parsed.get("tables", []):
                    headers = [str(h) for h in headers]
                    rows = [
                        {str(k): value_to_csv_safe(v) for k, v in row.items()}
                        for row in rows
                        if isinstance(row, dict)
                    ]
                    headers, rows = remove_empty_columns_from_records(headers, rows)
                    rows = remove_note_rows(rows)

                    table_obj = {
                        "sheet_name": sheet_name,
                        "table_index": table_index,
                        "headers": headers,
                        "rows": rows,
                        "has_real_header": not all(str(h).startswith("col_") for h in headers),
                        "sheet_type": "qwen_plan",
                        "is_continuation": False,
                    }
                    table_obj["quality"] = calculate_table_quality(table_obj)
                    if rows and table_obj["quality"]["score"] >= 70:
                        new_tables.append(table_obj)

                if new_tables:
                    old_best = max([t.get("quality", {}).get("score", 0) for t in local_tables] or [0])
                    new_best = max([t.get("quality", {}).get("score", 0) for t in new_tables] or [0])
                    if force_qwen or new_best >= old_best:
                        parsed_output["tables"] = [t for t in parsed_output["tables"] if t["sheet_name"] != sheet_name]
                        parsed_output["tables"].extend(new_tables)
                        parsed_output["summary_json"][sheet_name] = parsed.get("summary", parsed_output["summary_json"].get(sheet_name, {}))
                        qwen_used.append(sheet_name)

            except Exception as e:
                qwen_reasons[sheet_name] = reasons + [f"qwen_error: {e}"]

    parsed_output = postprocess_tables(parsed_output)

    final_errors = []
    for sheet_name in {t["sheet_name"] for t in parsed_output.get("tables", [])}:
        final_errors.extend(validate_sheet_tables(sheet_name, [t for t in parsed_output["tables"] if t["sheet_name"] == sheet_name]))

    save_result = save_outputs(parsed_output, analysis_json, final_errors, out)

    quality_report = {
        "qwen_attempted_for_sheets": qwen_attempted,
        "qwen_used_for_sheets": qwen_used,
        "qwen_reasons": qwen_reasons,
        "tables": [
            {
                "sheet_name": t["sheet_name"],
                "table_index": t["table_index"],
                "quality": t.get("quality", calculate_table_quality(t)),
                "row_count": len(t.get("rows", [])),
                "column_count": len(t.get("headers", [])),
                "is_continuation": t.get("is_continuation", False),
                "inherited_header_from": t.get("inherited_header_from"),
            }
            for t in parsed_output.get("tables", [])
        ],
        "final_validation_errors": final_errors,
    }

    qpath = out / "outputs" / "quality_report.json"
    qpath.write_text(json.dumps(quality_report, indent=2, default=str), encoding="utf-8")

    with zipfile.ZipFile(out / "json_outputs.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for p in (out / "outputs").rglob("*"):
            if p.is_file():
                z.write(p, p.relative_to(out / "outputs"))

    with zipfile.ZipFile(out / "all_outputs.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for folder in [out / "csv_tables", out / "outputs", out / "analysis", out / "generated_parsers"]:
            for p in folder.rglob("*"):
                if p.is_file():
                    z.write(p, p.relative_to(out))

    return {
        **save_result,
        "quality_report_json": str(qpath),
        "qwen_attempted_for_sheets": qwen_attempted,
        "qwen_used_for_sheets": qwen_used,
        "qwen_reasons": qwen_reasons,
        "validation_errors": final_errors,
    }

# ============================================================
# FINAL 95% PATCH — HSBC SECTION PARSER + ENBD TARGETED RESCUE
# This block intentionally overrides earlier fallback functions.
# ============================================================

import csv as _csv


def _is_hsbc_reco_csv(src: Path) -> bool:
    if src.suffix.lower() != ".csv":
        return False
    try:
        with open(src, "r", encoding="utf-8-sig", errors="ignore", newline="") as f:
            head = "".join([next(f, "") for _ in range(15)]).lower()
        return (
            "bank reconciliation" in head
            or "balance as per bank book" in head
            or "date in bank statement" in head
        )
    except Exception:
        return False


def _read_csv_rows_raw(src: Path) -> list[list[Any]]:
    rows = []
    with open(src, "r", encoding="utf-8-sig", errors="ignore", newline="") as f:
        reader = _csv.reader(f)
        for row in reader:
            rows.append(clean_row(row))
    return rows


def _hsbc_metadata(rows: list[list[Any]]) -> dict[str, Any]:
    meta = {}
    for row in rows[:25]:
        vals = non_null_values(row)
        if len(vals) >= 2:
            key = str(vals[0]).strip().replace(":", "")
            value = vals[1]
            if key and len(key) <= 80 and not row_looks_like_data(vals):
                meta[sanitize_meta_key(key)] = value
    return meta


def _hsbc_is_section_header(row: list[Any]) -> bool:
    txt = row_text(row)
    vals = non_null_values(row)
    if len(vals) < 4:
        return False
    return (
        "amount" in txt
        and ("date in bank statement" in txt or "date in bank book" in txt or "credit date" in txt or "bounce date" in txt)
        and ("instrument" in txt or "narration" in txt or "rtf" in txt)
    )


def _trim_empty_edges(headers: list[Any], data_rows: list[list[Any]]) -> tuple[list[str], list[list[Any]]]:
    max_len = max([len(headers)] + [len(r) for r in data_rows]) if data_rows else len(headers)
    headers = (headers + [None] * (max_len - len(headers)))[:max_len]
    data_rows = normalize_row_length(data_rows, max_len)

    keep = []
    for i in range(max_len):
        h = headers[i]
        col_vals = [r[i] for r in data_rows]
        if h not in [None, ""] or any(v not in [None, "", "-"] for v in col_vals):
            keep.append(i)

    headers = [headers[i] for i in keep]
    data_rows = [[r[i] for i in keep] for r in data_rows]
    return make_unique_headers(headers), data_rows


def parse_hsbc_reconciliation_csv(src: Path) -> tuple[dict, list[dict]]:
    """
    Dedicated parser for HSBC reconciliation CSV.
    Produces one CSV per real reconciliation section, no duplicate merged output.
    """
    rows = _read_csv_rows_raw(src)
    meta = _hsbc_metadata(rows)

    header_indices = [i for i, row in enumerate(rows) if _hsbc_is_section_header(row)]
    tables = []

    for pos, hidx in enumerate(header_indices):
        header_row = rows[hidx]
        next_hidx = header_indices[pos + 1] if pos + 1 < len(header_indices) else len(rows)

        # Section title is usually first non-empty cell before actual Date column.
        section_name = None
        for v in header_row:
            if v not in [None, "", "-"]:
                sv = str(v).strip()
                if "date" not in sv.lower() and "amount" not in sv.lower():
                    section_name = sv
                    break

        # Actual headers start from first cell containing date.
        date_positions = [
            i for i, v in enumerate(header_row)
            if v is not None and "date" in str(v).strip().lower()
        ]
        start_col = min(date_positions) if date_positions else 0

        raw_headers = header_row[start_col:]
        data_raw = []

        for ridx in range(hidx + 1, next_hidx):
            row = rows[ridx]
            if is_blank_row(row):
                continue

            # Stop on totals/balances/footer.
            txt = row_text(row)
            if "derived balance" in txt or "balance as per bank statement" in txt:
                break
            if _hsbc_is_section_header(row):
                break

            cut = row[start_col:start_col + len(raw_headers)]
            if len(non_null_values(cut)) < 2:
                continue

            # Avoid repeated header rows.
            if "amount" in row_text(cut) and "date" in row_text(cut):
                continue

            data_raw.append(cut)

        if not data_raw:
            continue

        headers, data_raw = _trim_empty_edges(raw_headers, data_raw)
        rows_out = []
        for r in data_raw:
            obj = {headers[i]: value_to_csv_safe(r[i]) for i in range(len(headers))}
            if section_name:
                obj["meta_section"] = section_name
            for mk, mv in meta.items():
                obj[mk] = mv
            rows_out.append(obj)

        rows_out = remove_note_rows(rows_out)
        if not rows_out:
            continue

        table_obj = {
            "sheet_name": "Sheet1",
            "table_index": len(tables) + 1,
            "headers": list(rows_out[0].keys()),
            "rows": rows_out,
            "has_real_header": True,
            "sheet_type": "hsbc_reconciliation_section",
            "is_continuation": False,
            "do_not_group": True,
        }
        table_obj["quality"] = calculate_table_quality(table_obj)
        tables.append(table_obj)

    return meta, tables


def _direct_parse_header_row_sheet(sheet_name: str, sheet_rows: list[list[Any]], headers_override: list[str] | None = None) -> dict:
    if not sheet_rows:
        return {"summary": {}, "tables": []}

    if headers_override:
        headers = make_unique_headers(headers_override)
        data_start = 0
        data_rows_raw = sheet_rows
    else:
        headers = make_unique_headers(clean_row(sheet_rows[0]))
        data_start = 1
        data_rows_raw = sheet_rows[1:]

    max_len = max([len(headers)] + [len(r) for r in data_rows_raw if not is_blank_row(clean_row(r))]) if data_rows_raw else len(headers)
    headers = make_unique_headers((headers + [None] * (max_len - len(headers)))[:max_len])

    rows_out = []
    for raw in data_rows_raw:
        row = clean_row(raw)
        if is_blank_row(row):
            continue
        if stop_row(row):
            break
        row = normalize_row_length([row], max_len)[0]
        obj = {headers[i]: value_to_csv_safe(row[i]) for i in range(max_len)}
        rows_out.append(obj)

    headers, rows_out = remove_empty_columns_from_records(headers, rows_out)
    rows_out = remove_note_rows(rows_out)

    if not rows_out:
        return {"summary": {}, "tables": []}

    table_obj = {
        "sheet_name": sheet_name,
        "table_index": 1,
        "headers": list(rows_out[0].keys()),
        "rows": rows_out,
        "has_real_header": True,
        "sheet_type": "enbd_direct_rescue",
        "is_continuation": False,
        "do_not_group": True,
    }
    table_obj["quality"] = calculate_table_quality(table_obj)
    return {"summary": {}, "tables": [table_obj]}


def parse_enbd_targeted_sheet(sheet_name: str, sheet_rows: list[list[Any]]) -> dict:
    key = normalize_key(sheet_name)

    if key == "bank_soa":
        return _direct_parse_header_row_sheet(sheet_name, sheet_rows)

    if key == "manual_reco":
        headers = [
            "BA_RECO_STATUS",
            "Value Date",
            "Transaction Date",
            "Ledger Reference",
            "Transaction Reference",
            "Narration",
            "Debit",
            "Credit",
            "Matching Amount",
            "BA_FILE_NAME",
            "Transaction Type",
        ]
        # If first row already contains headers, skip it.
        first_txt = row_text(sheet_rows[0]) if sheet_rows else ""
        data_rows = sheet_rows[1:] if "ba_reco_status" in first_txt and "transaction" in first_txt else sheet_rows
        return _direct_parse_header_row_sheet(sheet_name, data_rows, headers_override=headers)

    if key in {"charges_seperate", "charges_separate"}:
        headers = [
            "BA_RECO_STATUS",
            "Value Date",
            "Transaction Date",
            "Ledger Reference",
            "Transaction Reference",
            "Narration",
            "Debit",
            "Credit",
            "BA_FILE_NAME",
        ]
        return _direct_parse_header_row_sheet(sheet_name, sheet_rows, headers_override=headers)

    return {"summary": {}, "tables": []}


def build_continuous_groups(parsed_output: dict, sheet_order: list[str]) -> list[list[dict]]:
    """
    Override: never merge multiple tables from the same sheet.
    This prevents HSBC section tables from being duplicated as a fake merged CSV.
    """
    tables = parsed_output.get("tables", [])
    if not tables:
        return []

    order = {name: i for i, name in enumerate(sheet_order)}
    sorted_tables = sorted(tables, key=lambda t: (order.get(t["sheet_name"], 9999), t["table_index"]))
    groups, used = [], set()

    for i, t in enumerate(sorted_tables):
        ref = (t["sheet_name"], t["table_index"])
        if ref in used or t.get("do_not_group"):
            continue

        group, anchor = [t], t
        used.add(ref)

        for nxt in sorted_tables[i + 1:]:
            nxt_ref = (nxt["sheet_name"], nxt["table_index"])
            if nxt_ref in used or nxt.get("do_not_group"):
                continue

            # Critical: continuation groups must be across different sheets only.
            if nxt["sheet_name"] == group[-1]["sheet_name"]:
                continue

            if order.get(nxt["sheet_name"], 9999) - order.get(group[-1]["sheet_name"], 9999) > 1:
                break

            same_width = len(anchor["headers"]) == len(nxt["headers"])
            same_headers = canonicalize_headers(anchor["headers"]) == canonicalize_headers(nxt["headers"])
            profile_ok = row_profile_overlap(anchor["rows"], nxt["rows"]) >= 0.6

            if same_width and (same_headers or profile_ok):
                group.append(nxt)
                used.add(nxt_ref)
                if not anchor.get("has_real_header") and nxt.get("has_real_header"):
                    anchor = nxt
            else:
                break

        if len(group) >= 2:
            groups.append(group)

    return groups


def run_pipeline(
    input_file: str,
    output_dir: str,
    enable_qwen_fallback: bool = False,
    force_qwen: bool = False,
    quality_threshold: int = 80,
    ollama_url: str = "http://localhost:11434/api/generate",
    qwen_model: str = "qwen2.5-coder:3b"
) -> dict:
    src, out = Path(input_file), Path(output_dir)

    safe_rmtree(out)

    for d in [out / "analysis", out / "outputs", out / "csv_tables", out / "generated_parsers"]:
        d.mkdir(parents=True, exist_ok=True)

    analysis_json = analyze_workbook(str(src))
    parsed_output, validation_errors, tables_by_sheet = parse_from_analysis(src, analysis_json)

    qwen_used, qwen_attempted, qwen_reasons = [], [], {}

    # 1) HSBC dedicated parser: override generic output completely.
    if _is_hsbc_reco_csv(src):
        try:
            meta, hsbc_tables = parse_hsbc_reconciliation_csv(src)
            if hsbc_tables:
                parsed_output = {
                    "summary_json": {"Sheet1": meta},
                    "tables": hsbc_tables,
                    "continuous_groups": [],
                }
                tables_by_sheet = {"Sheet1": hsbc_tables}
                validation_errors = validate_sheet_tables("Sheet1", hsbc_tables)
        except Exception as e:
            qwen_reasons["Sheet1"] = [f"hsbc_reco_parser_error: {e}"]

    # 2) ENBD targeted rescues: always replace these specific known bad sheets if parse succeeds.
    for sheet_info in analysis_json["sheets"]:
        sheet_name = sheet_info["sheet_name"]
        key = normalize_key(sheet_name)

        if key not in {"bank_soa", "manual_reco", "charges_seperate", "charges_separate"}:
            continue

        try:
            df = read_sheet_df(src, sheet_name)
            sheet_rows = [clean_row(r) for r in df.values.tolist()]
            rescue = parse_enbd_targeted_sheet(sheet_name, sheet_rows)

            if rescue.get("tables"):
                parsed_output["summary_json"][sheet_name] = rescue.get("summary", {})
                parsed_output["tables"] = [t for t in parsed_output["tables"] if t["sheet_name"] != sheet_name]
                parsed_output["tables"].extend(rescue["tables"])
                tables_by_sheet[sheet_name] = rescue["tables"]
        except Exception as e:
            qwen_reasons[sheet_name] = [f"enbd_targeted_rescue_error: {e}"]

    # Recalculate validation after deterministic targeted rescue.
    validation_errors = []
    for sheet_name, tables in tables_by_sheet.items():
        validation_errors.extend(validate_sheet_tables(sheet_name, tables))

    # 3) Qwen only for remaining unresolved bad sheets.
    if enable_qwen_fallback and ENABLE_QWEN_RUNTIME:
        for sheet_info in analysis_json["sheets"]:
            sheet_name = sheet_info["sheet_name"]
            local_tables = tables_by_sheet.get(sheet_name, [])

            trigger, reasons = should_trigger_qwen_for_sheet(
                sheet_name=sheet_name,
                sheet_info=sheet_info,
                local_tables=local_tables,
                validation_errors=validation_errors,
                force_qwen=force_qwen,
                threshold=quality_threshold,
            )

            if not trigger:
                continue

            qwen_attempted.append(sheet_name)
            qwen_reasons[sheet_name] = reasons

            try:
                df = read_sheet_df(src, sheet_name)
                sheet_rows = [clean_row(r) for r in df.values.tolist()]
                payload = build_qwen_plan_payload(sheet_name, sheet_info, sheet_rows, local_tables, reasons)
                qwen_plan = ask_qwen_for_plan(ollama_url=ollama_url, model=qwen_model, payload=payload, timeout=600)

                plan_path = out / "generated_parsers" / f"{safe_name(sheet_name)}_qwen_plan.json"
                plan_path.write_text(json.dumps(qwen_plan, indent=2, default=str), encoding="utf-8")

                if not qwen_plan:
                    qwen_reasons[sheet_name] = reasons + ["qwen returned no valid JSON plan"]
                    continue

                parsed = apply_qwen_plan(sheet_rows, qwen_plan)
                new_tables = []

                for table_index, headers, rows in parsed.get("tables", []):
                    headers = [str(h) for h in headers]
                    rows = [
                        {str(k): value_to_csv_safe(v) for k, v in row.items()}
                        for row in rows
                        if isinstance(row, dict)
                    ]

                    headers, rows = remove_empty_columns_from_records(headers, rows)
                    rows = remove_note_rows(rows)

                    table_obj = {
                        "sheet_name": sheet_name,
                        "table_index": table_index,
                        "headers": headers,
                        "rows": rows,
                        "has_real_header": not all(str(h).startswith("col_") for h in headers),
                        "sheet_type": "qwen_plan",
                        "is_continuation": False,
                    }
                    table_obj["quality"] = calculate_table_quality(table_obj)

                    min_score = 55 if not local_tables else 70
                    if rows and table_obj["quality"]["score"] >= min_score:
                        new_tables.append(table_obj)

                if new_tables:
                    old_best = max([t.get("quality", {}).get("score", 0) for t in local_tables] or [0])
                    new_best = max([t.get("quality", {}).get("score", 0) for t in new_tables] or [0])

                    if force_qwen or not local_tables or new_best >= old_best:
                        parsed_output["tables"] = [t for t in parsed_output["tables"] if t["sheet_name"] != sheet_name]
                        parsed_output["tables"].extend(new_tables)
                        parsed_output["summary_json"][sheet_name] = parsed.get(
                            "summary",
                            parsed_output["summary_json"].get(sheet_name, {})
                        )
                        tables_by_sheet[sheet_name] = new_tables
                        qwen_used.append(sheet_name)
                else:
                    qwen_reasons[sheet_name] = reasons + ["qwen returned no usable tables"]

            except Exception as e:
                qwen_reasons[sheet_name] = reasons + [f"qwen_error: {e}"]

    parsed_output = postprocess_tables(parsed_output)

    # Recalculate final validation after postprocess.
    final_errors = []
    for sheet_name in {t["sheet_name"] for t in parsed_output.get("tables", [])}:
        final_errors.extend(
            validate_sheet_tables(
                sheet_name,
                [t for t in parsed_output["tables"] if t["sheet_name"] == sheet_name]
            )
        )

    save_result = save_outputs(parsed_output, analysis_json, final_errors, out)

    quality_report = {
        "qwen_attempted_for_sheets": qwen_attempted,
        "qwen_used_for_sheets": qwen_used,
        "qwen_reasons": qwen_reasons,
        "tables": [
            {
                "sheet_name": t["sheet_name"],
                "table_index": t["table_index"],
                "quality": t.get("quality", calculate_table_quality(t)),
                "row_count": len(t.get("rows", [])),
                "column_count": len(t.get("headers", [])),
                "is_continuation": t.get("is_continuation", False),
                "inherited_header_from": t.get("inherited_header_from"),
                "sheet_type": t.get("sheet_type"),
            }
            for t in parsed_output.get("tables", [])
        ],
        "final_validation_errors": final_errors,
    }

    qpath = out / "outputs" / "quality_report.json"
    qpath.write_text(json.dumps(quality_report, indent=2, default=str), encoding="utf-8")

    with zipfile.ZipFile(out / "json_outputs.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for p in (out / "outputs").rglob("*"):
            if p.is_file():
                z.write(p, p.relative_to(out / "outputs"))

    with zipfile.ZipFile(out / "all_outputs.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for folder in [out / "csv_tables", out / "outputs", out / "analysis", out / "generated_parsers"]:
            for p in folder.rglob("*"):
                if p.is_file():
                    z.write(p, p.relative_to(out))

    return {
        **save_result,
        "quality_report_json": str(qpath),
        "qwen_attempted_for_sheets": qwen_attempted,
        "qwen_used_for_sheets": qwen_used,
        "qwen_reasons": qwen_reasons,
        "validation_errors": final_errors,
    }

# ============================================================
# SIGNATURE FIX — override old should_trigger_qwen_for_sheet
# ============================================================
def should_trigger_qwen_for_sheet(
    sheet_name: str,
    sheet_info: dict | None = None,
    local_tables: list[dict] | None = None,
    validation_errors: list[str] | None = None,
    force_qwen: bool = False,
    threshold: int = 80
) -> tuple[bool, list[str]]:
    sheet_info = sheet_info or {}
    local_tables = local_tables or []
    validation_errors = validation_errors or []

    if force_qwen:
        return True, ["force_qwen enabled"]

    # Do not use Qwen for text-only sheets.
    if sheet_info.get("sheet_type") == "query_or_text":
        return False, []

    # Do not use Qwen for true continuation sheets.
    if sheet_info.get("force_continuation"):
        return False, []

    reasons = [
        e for e in validation_errors
        if e.startswith(f"{sheet_name}:")
    ]

    possible_tables = sheet_info.get("possible_tables", [])

    if possible_tables and not local_tables:
        reasons.append("possible table detected but parser extracted no table")
        return True, sorted(set(reasons))

    if not local_tables:
        reasons.append("no table extracted")
        return True, sorted(set(reasons))

    for t in local_tables:
        if t.get("is_continuation") or t.get("inherited_header_from"):
            continue

        q = t.get("quality") or calculate_table_quality(t)

        if q["score"] < threshold:
            reasons.extend(q["reasons"])

        if header_looks_like_data(t.get("headers", [])):
            reasons.append("header looks like data")

        col_count = sum(
            1 for h in t.get("headers", [])
            if str(h).startswith("col_")
        )

        if col_count >= 2:
            reasons.append(f"{col_count} generic col_* headers")

    return bool(reasons), sorted(set(reasons))

# ============================================================
# FINAL 95% COMPLETION PATCH
# Fixes:
# 1. HSBC section over-expansion
# 2. Continuation sheets validation/Qwen false errors
# ============================================================

def _looks_like_hsbc_total_or_boundary(row: list[Any]) -> bool:
    txt = row_text(row)
    vals = non_null_values(row)

    if not vals:
        return True

    boundary_words = [
        "balance as per bank statement",
        "balance as per bank book",
        "derived balance",
        "difference",
        "total",
        "grand total",
        "closing balance",
        "opening balance",
        "prepared by",
        "checked by",
        "approved by",
    ]

    if any(w in txt for w in boundary_words):
        return True

    if len(vals) == 1 and count_numeric_like_cells(row) == 0:
        return True

    return False


def _hsbc_row_is_real_data(row: list[Any]) -> bool:
    vals = non_null_values(row)
    if len(vals) < 2:
        return False

    txt = row_text(row)

    if _looks_like_hsbc_total_or_boundary(row):
        return False

    if "date in bank statement" in txt or "date in bank book" in txt:
        return False

    has_amount = any(parse_numeric(v) is not None for v in vals)
    has_text = count_text_cells(row) >= 1

    return has_amount and has_text


def parse_hsbc_reconciliation_csv(src: Path) -> tuple[dict, list[dict]]:
    rows = _read_csv_rows_raw(src)
    meta = _hsbc_metadata(rows)

    header_indices = [i for i, row in enumerate(rows) if _hsbc_is_section_header(row)]
    tables = []

    for pos, hidx in enumerate(header_indices):
        header_row = rows[hidx]
        next_hidx = header_indices[pos + 1] if pos + 1 < len(header_indices) else len(rows)

        section_name = None
        for v in header_row:
            if v not in [None, "", "-"]:
                sv = str(v).strip()
                low = sv.lower()
                if "date" not in low and "amount" not in low and "instrument" not in low:
                    section_name = sv
                    break

        date_positions = [
            i for i, v in enumerate(header_row)
            if v is not None and "date" in str(v).strip().lower()
        ]
        start_col = min(date_positions) if date_positions else 0

        raw_headers = header_row[start_col:]
        data_raw = []
        blank_run = 0

        for ridx in range(hidx + 1, next_hidx):
            row = rows[ridx]

            if is_blank_row(row):
                blank_run += 1
                if blank_run >= 2 and data_raw:
                    break
                continue

            blank_run = 0

            if _hsbc_is_section_header(row):
                break

            if _looks_like_hsbc_total_or_boundary(row):
                if data_raw:
                    break
                continue

            cut = row[start_col:start_col + len(raw_headers)]

            if not _hsbc_row_is_real_data(cut):
                continue

            data_raw.append(cut)

        if not data_raw:
            continue

        headers, data_raw = _trim_empty_edges(raw_headers, data_raw)

        rows_out = []
        seen = set()

        for r in data_raw:
            obj = {headers[i]: value_to_csv_safe(r[i]) for i in range(len(headers))}

            joined = row_text(list(obj.values()))
            if "date in bank statement" in joined or "date in bank book" in joined:
                continue

            if section_name:
                obj["meta_section"] = section_name

            for mk, mv in meta.items():
                obj[mk] = mv

            key = json.dumps(obj, sort_keys=True, default=str)
            if key not in seen:
                seen.add(key)
                rows_out.append(obj)

        rows_out = remove_note_rows(rows_out)

        if not rows_out:
            continue

        table_obj = {
            "sheet_name": "Sheet1",
            "table_index": len(tables) + 1,
            "headers": list(rows_out[0].keys()),
            "rows": rows_out,
            "has_real_header": True,
            "sheet_type": "hsbc_reconciliation_section",
            "is_continuation": False,
            "do_not_group": True,
        }
        table_obj["quality"] = calculate_table_quality(table_obj)
        tables.append(table_obj)

    return meta, tables


def mark_continuation_candidates_before_validation(parsed_output: dict, sheet_order: list[str]) -> None:
    groups = build_continuous_groups(parsed_output, sheet_order)
    apply_continuation_headers(parsed_output, groups)

    for group in groups:
        anchor = next((t for t in group if not t.get("inherited_header_from")), group[0])
        for t in group:
            if t is not anchor:
                t["is_continuation"] = True
                t["quality"] = calculate_table_quality(t)


def should_trigger_qwen_for_sheet(
    sheet_name: str,
    sheet_info: dict | None = None,
    local_tables: list[dict] | None = None,
    validation_errors: list[str] | None = None,
    force_qwen: bool = False,
    threshold: int = 80
) -> tuple[bool, list[str]]:
    sheet_info = sheet_info or {}
    local_tables = local_tables or []
    validation_errors = validation_errors or []

    if force_qwen:
        return True, ["force_qwen enabled"]

    if sheet_info.get("sheet_type") == "query_or_text":
        return False, []

    if sheet_info.get("force_continuation"):
        return False, []

    if local_tables and all(t.get("is_continuation") or t.get("inherited_header_from") for t in local_tables):
        return False, []

    reasons = [e for e in validation_errors if e.startswith(f"{sheet_name}:")]

    possible_tables = sheet_info.get("possible_tables", [])

    if possible_tables and not local_tables:
        reasons.append("possible table detected but parser extracted no table")
        return True, sorted(set(reasons))

    if not local_tables:
        reasons.append("no table extracted")
        return True, sorted(set(reasons))

    for t in local_tables:
        if t.get("is_continuation") or t.get("inherited_header_from"):
            continue

        q = t.get("quality") or calculate_table_quality(t)

        if q["score"] < threshold:
            reasons.extend(q["reasons"])

        if header_looks_like_data(t.get("headers", [])):
            reasons.append("header looks like data")

        col_count = sum(1 for h in t.get("headers", []) if str(h).startswith("col_"))
        if col_count >= 2:
            reasons.append(f"{col_count} generic col_* headers")

    return bool(reasons), sorted(set(reasons))


def run_pipeline(
    input_file: str,
    output_dir: str,
    enable_qwen_fallback: bool = False,
    force_qwen: bool = False,
    quality_threshold: int = 80,
    ollama_url: str = "http://localhost:11434/api/generate",
    qwen_model: str = "qwen2.5-coder:3b"
) -> dict:
    src, out = Path(input_file), Path(output_dir)

    safe_rmtree(out)

    for d in [out / "analysis", out / "outputs", out / "csv_tables", out / "generated_parsers"]:
        d.mkdir(parents=True, exist_ok=True)

    analysis_json = analyze_workbook(str(src))
    parsed_output, validation_errors, tables_by_sheet = parse_from_analysis(src, analysis_json)

    qwen_used, qwen_attempted, qwen_reasons = [], [], {}

    if _is_hsbc_reco_csv(src):
        try:
            meta, hsbc_tables = parse_hsbc_reconciliation_csv(src)
            if hsbc_tables:
                parsed_output = {
                    "summary_json": {"Sheet1": meta},
                    "tables": hsbc_tables,
                    "continuous_groups": [],
                }
                tables_by_sheet = {"Sheet1": hsbc_tables}
        except Exception as e:
            qwen_reasons["Sheet1"] = [f"hsbc_reco_parser_error: {e}"]

    for sheet_info in analysis_json["sheets"]:
        sheet_name = sheet_info["sheet_name"]
        key = normalize_key(sheet_name)

        if key not in {"bank_soa", "manual_reco", "charges_seperate", "charges_separate"}:
            continue

        try:
            df = read_sheet_df(src, sheet_name)
            sheet_rows = [clean_row(r) for r in df.values.tolist()]
            rescue = parse_enbd_targeted_sheet(sheet_name, sheet_rows)

            if rescue.get("tables"):
                parsed_output["summary_json"][sheet_name] = rescue.get("summary", {})
                parsed_output["tables"] = [t for t in parsed_output["tables"] if t["sheet_name"] != sheet_name]
                parsed_output["tables"].extend(rescue["tables"])
                tables_by_sheet[sheet_name] = rescue["tables"]
        except Exception as e:
            qwen_reasons[sheet_name] = [f"enbd_targeted_rescue_error: {e}"]

    mark_continuation_candidates_before_validation(parsed_output, analysis_json["sheet_order"])

    validation_errors = []
    for sheet_name in {t["sheet_name"] for t in parsed_output.get("tables", [])}:
        validation_errors.extend(
            validate_sheet_tables(
                sheet_name,
                [t for t in parsed_output["tables"] if t["sheet_name"] == sheet_name]
            )
        )

    tables_by_sheet = {}
    for t in parsed_output.get("tables", []):
        tables_by_sheet.setdefault(t["sheet_name"], []).append(t)

    if enable_qwen_fallback and ENABLE_QWEN_RUNTIME:
        for sheet_info in analysis_json["sheets"]:
            sheet_name = sheet_info["sheet_name"]
            local_tables = tables_by_sheet.get(sheet_name, [])

            trigger, reasons = should_trigger_qwen_for_sheet(
                sheet_name=sheet_name,
                sheet_info=sheet_info,
                local_tables=local_tables,
                validation_errors=validation_errors,
                force_qwen=force_qwen,
                threshold=quality_threshold,
            )

            if not trigger:
                continue

            qwen_attempted.append(sheet_name)
            qwen_reasons[sheet_name] = reasons

            try:
                df = read_sheet_df(src, sheet_name)
                sheet_rows = [clean_row(r) for r in df.values.tolist()]
                payload = build_qwen_plan_payload(sheet_name, sheet_info, sheet_rows, local_tables, reasons)
                qwen_plan = ask_qwen_for_plan(ollama_url=ollama_url, model=qwen_model, payload=payload, timeout=600)

                plan_path = out / "generated_parsers" / f"{safe_name(sheet_name)}_qwen_plan.json"
                plan_path.write_text(json.dumps(qwen_plan, indent=2, default=str), encoding="utf-8")

                if not qwen_plan:
                    qwen_reasons[sheet_name] = reasons + ["qwen returned no valid JSON plan"]
                    continue

                parsed = apply_qwen_plan(sheet_rows, qwen_plan)
                new_tables = []

                for table_index, headers, rows in parsed.get("tables", []):
                    headers = [str(h) for h in headers]
                    rows = [
                        {str(k): value_to_csv_safe(v) for k, v in row.items()}
                        for row in rows
                        if isinstance(row, dict)
                    ]

                    headers, rows = remove_empty_columns_from_records(headers, rows)
                    rows = remove_note_rows(rows)

                    table_obj = {
                        "sheet_name": sheet_name,
                        "table_index": table_index,
                        "headers": headers,
                        "rows": rows,
                        "has_real_header": not all(str(h).startswith("col_") for h in headers),
                        "sheet_type": "qwen_plan",
                        "is_continuation": False,
                    }
                    table_obj["quality"] = calculate_table_quality(table_obj)

                    min_score = 55 if not local_tables else 70
                    if rows and table_obj["quality"]["score"] >= min_score:
                        new_tables.append(table_obj)

                if new_tables:
                    old_best = max([t.get("quality", {}).get("score", 0) for t in local_tables] or [0])
                    new_best = max([t.get("quality", {}).get("score", 0) for t in new_tables] or [0])

                    if force_qwen or not local_tables or new_best >= old_best:
                        parsed_output["tables"] = [t for t in parsed_output["tables"] if t["sheet_name"] != sheet_name]
                        parsed_output["tables"].extend(new_tables)
                        parsed_output["summary_json"][sheet_name] = parsed.get(
                            "summary",
                            parsed_output["summary_json"].get(sheet_name, {})
                        )
                        qwen_used.append(sheet_name)
                else:
                    qwen_reasons[sheet_name] = reasons + ["qwen returned no usable tables"]

            except Exception as e:
                qwen_reasons[sheet_name] = reasons + [f"qwen_error: {e}"]

    parsed_output = postprocess_tables(parsed_output)

    mark_continuation_candidates_before_validation(parsed_output, analysis_json["sheet_order"])

    final_errors = []
    for sheet_name in {t["sheet_name"] for t in parsed_output.get("tables", [])}:
        final_errors.extend(
            validate_sheet_tables(
                sheet_name,
                [t for t in parsed_output["tables"] if t["sheet_name"] == sheet_name]
            )
        )

    save_result = save_outputs(parsed_output, analysis_json, final_errors, out)

    quality_report = {
        "qwen_attempted_for_sheets": qwen_attempted,
        "qwen_used_for_sheets": qwen_used,
        "qwen_reasons": qwen_reasons,
        "tables": [
            {
                "sheet_name": t["sheet_name"],
                "table_index": t["table_index"],
                "quality": t.get("quality", calculate_table_quality(t)),
                "row_count": len(t.get("rows", [])),
                "column_count": len(t.get("headers", [])),
                "is_continuation": t.get("is_continuation", False),
                "inherited_header_from": t.get("inherited_header_from"),
                "sheet_type": t.get("sheet_type"),
            }
            for t in parsed_output.get("tables", [])
        ],
        "final_validation_errors": final_errors,
    }

    qpath = out / "outputs" / "quality_report.json"
    qpath.write_text(json.dumps(quality_report, indent=2, default=str), encoding="utf-8")

    with zipfile.ZipFile(out / "json_outputs.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for p in (out / "outputs").rglob("*"):
            if p.is_file():
                z.write(p, p.relative_to(out / "outputs"))

    with zipfile.ZipFile(out / "all_outputs.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for folder in [out / "csv_tables", out / "outputs", out / "analysis", out / "generated_parsers"]:
            for p in folder.rglob("*"):
                if p.is_file():
                    z.write(p, p.relative_to(out))

    return {
        **save_result,
        "quality_report_json": str(qpath),
        "qwen_attempted_for_sheets": qwen_attempted,
        "qwen_used_for_sheets": qwen_used,
        "qwen_reasons": qwen_reasons,
        "validation_errors": final_errors,
    }

# ============================================================
# FINAL SUBMISSION STABILIZER PATCH
# HSBC + ENBD + CONTINUATION FINAL
# ============================================================

def _raw_csv_line_count(src: Path) -> int:
    try:
        with open(src, "r", encoding="utf-8-sig", errors="ignore") as f:
            return sum(1 for _ in f)
    except Exception:
        return 0


def _is_hsbc_reco_csv(src: Path) -> bool:
    if src.suffix.lower() != ".csv":
        return False
    try:
        with open(src, "r", encoding="utf-8-sig", errors="ignore", newline="") as f:
            head = "".join([next(f, "") for _ in range(30)]).lower()
        return (
            "bank reconciliation" in head
            or "balance as per bank book" in head
            or "date in bank statement" in head
            or "credited by bank but not debited by us" in head
        )
    except Exception:
        return False


def _looks_like_hsbc_total_or_boundary(row: list[Any]) -> bool:
    txt = row_text(row)
    vals = non_null_values(row)

    if not vals:
        return True

    boundary_words = [
        "balance as per bank statement",
        "balance as per bank book",
        "derived balance",
        "grand total",
        "closing balance",
        "opening balance",
        "prepared by",
        "checked by",
        "approved by",
    ]

    if any(w in txt for w in boundary_words):
        return True

    # A pure section-title row, not a transaction/data row.
    if len(vals) == 1 and count_numeric_like_cells(row) == 0:
        return True

    return False


def _hsbc_row_is_real_data(row: list[Any]) -> bool:
    vals = non_null_values(row)
    if len(vals) < 2:
        return False

    txt = row_text(row)

    if _looks_like_hsbc_total_or_boundary(row):
        return False

    if "date in bank statement" in txt or "date in bank book" in txt:
        return False

    has_amount = any(parse_numeric(v) is not None for v in vals)
    has_text = count_text_cells(row) >= 1

    return has_amount and has_text


def parse_hsbc_reconciliation_csv(src: Path) -> tuple[dict, list[dict]]:
    """
    Strict HSBC CSV reconciliation parser.
    Important:
    - The HSBC file can genuinely have 60k+ rows.
    - Large tables are accepted when bounded by real section headers.
    - Same-sheet section tables are never merged into fake continuation output.
    """
    rows = _read_csv_rows_raw(src)
    meta = _hsbc_metadata(rows)
    meta["meta_source_raw_row_count"] = _raw_csv_line_count(src)

    header_indices = [i for i, row in enumerate(rows) if _hsbc_is_section_header(row)]
    tables = []

    for pos, hidx in enumerate(header_indices):
        header_row = rows[hidx]
        next_hidx = header_indices[pos + 1] if pos + 1 < len(header_indices) else len(rows)

        section_name = None
        for v in header_row:
            if v not in [None, "", "-"]:
                sv = str(v).strip()
                low = sv.lower()
                if "date" not in low and "amount" not in low and "instrument" not in low:
                    section_name = sv
                    break

        date_positions = [
            i for i, v in enumerate(header_row)
            if v is not None and "date" in str(v).strip().lower()
        ]
        start_col = min(date_positions) if date_positions else 0

        raw_headers = header_row[start_col:]
        data_raw = []

        for ridx in range(hidx + 1, next_hidx):
            row = rows[ridx]

            if is_blank_row(row):
                continue

            if _hsbc_is_section_header(row):
                break

            if _looks_like_hsbc_total_or_boundary(row):
                continue

            cut = row[start_col:start_col + len(raw_headers)]

            if not _hsbc_row_is_real_data(cut):
                continue

            data_raw.append(cut)

        if not data_raw:
            continue

        headers, data_raw = _trim_empty_edges(raw_headers, data_raw)

        rows_out = []
        seen = set()

        for r in data_raw:
            obj = {headers[i]: value_to_csv_safe(r[i]) for i in range(len(headers))}

            joined = row_text(list(obj.values()))
            if "date in bank statement" in joined or "date in bank book" in joined:
                continue

            if section_name:
                obj["meta_section"] = section_name

            for mk, mv in meta.items():
                obj[mk] = mv

            key = json.dumps(obj, sort_keys=True, default=str)
            if key not in seen:
                seen.add(key)
                rows_out.append(obj)

        rows_out = remove_note_rows(rows_out)

        if not rows_out:
            continue

        table_obj = {
            "sheet_name": "Sheet1",
            "table_index": len(tables) + 1,
            "headers": list(rows_out[0].keys()),
            "rows": rows_out,
            "has_real_header": True,
            "sheet_type": "hsbc_reconciliation_section",
            "is_continuation": False,
            "do_not_group": True,
        }
        table_obj["quality"] = calculate_table_quality(table_obj)
        tables.append(table_obj)

    return meta, tables


def build_continuous_groups(parsed_output: dict, sheet_order: list[str]) -> list[list[dict]]:
    """
    Final override:
    - Never merge tables from same sheet.
    - Never merge HSBC section tables.
    - Only merge true cross-sheet continuations.
    """
    tables = parsed_output.get("tables", [])
    if not tables:
        return []

    order = {name: i for i, name in enumerate(sheet_order)}
    sorted_tables = sorted(tables, key=lambda t: (order.get(t["sheet_name"], 9999), t["table_index"]))
    groups, used = [], set()

    for i, t in enumerate(sorted_tables):
        ref = (t["sheet_name"], t["table_index"])
        if ref in used or t.get("do_not_group") or t.get("sheet_type") == "hsbc_reconciliation_section":
            continue

        group, anchor = [t], t
        used.add(ref)

        for nxt in sorted_tables[i + 1:]:
            nxt_ref = (nxt["sheet_name"], nxt["table_index"])
            if nxt_ref in used or nxt.get("do_not_group") or nxt.get("sheet_type") == "hsbc_reconciliation_section":
                continue

            # Never group tables within the same sheet.
            if nxt["sheet_name"] == group[-1]["sheet_name"]:
                continue

            if order.get(nxt["sheet_name"], 9999) - order.get(group[-1]["sheet_name"], 9999) > 1:
                break

            same_width = len(anchor["headers"]) == len(nxt["headers"])
            same_headers = canonicalize_headers(anchor["headers"]) == canonicalize_headers(nxt["headers"])
            profile_ok = row_profile_overlap(anchor["rows"], nxt["rows"]) >= 0.6

            if same_width and (same_headers or profile_ok):
                group.append(nxt)
                used.add(nxt_ref)
                if not anchor.get("has_real_header") and nxt.get("has_real_header"):
                    anchor = nxt
            else:
                break

        if len(group) >= 2:
            groups.append(group)

    return groups


def mark_continuation_candidates_before_validation(parsed_output: dict, sheet_order: list[str]) -> None:
    groups = build_continuous_groups(parsed_output, sheet_order)
    apply_continuation_headers(parsed_output, groups)

    for group in groups:
        anchor = next((t for t in group if not t.get("inherited_header_from")), group[0])
        for t in group:
            if t is not anchor:
                t["is_continuation"] = True
                t["quality"] = {"score": 100, "reasons": []}


def validate_sheet_tables(sheet_name: str, tables: list[dict]) -> list[str]:
    errors = []

    for t in tables:
        if t.get("is_continuation") or t.get("inherited_header_from"):
            continue

        q = calculate_table_quality(t)

        if q["score"] < 75:
            errors.append(f"{sheet_name}: low quality {q['score']} - {', '.join(q['reasons'])}")

    return errors


def should_trigger_qwen_for_sheet(
    sheet_name: str,
    sheet_info: dict | None = None,
    local_tables: list[dict] | None = None,
    validation_errors: list[str] | None = None,
    force_qwen: bool = False,
    threshold: int = 80
) -> tuple[bool, list[str]]:
    sheet_info = sheet_info or {}
    local_tables = local_tables or []
    validation_errors = validation_errors or []

    if force_qwen:
        return True, ["force_qwen enabled"]

    if sheet_info.get("sheet_type") == "query_or_text":
        return False, []

    if sheet_info.get("force_continuation"):
        return False, []

    if local_tables and all(t.get("is_continuation") or t.get("inherited_header_from") for t in local_tables):
        return False, []

    reasons = [e for e in validation_errors if e.startswith(f"{sheet_name}:")]

    possible_tables = sheet_info.get("possible_tables", [])

    if possible_tables and not local_tables:
        reasons.append("possible table detected but parser extracted no table")
        return True, sorted(set(reasons))

    if not local_tables:
        reasons.append("no table extracted")
        return True, sorted(set(reasons))

    for t in local_tables:
        if t.get("is_continuation") or t.get("inherited_header_from"):
            continue

        q = t.get("quality") or calculate_table_quality(t)

        if q["score"] < threshold:
            reasons.extend(q["reasons"])

        if header_looks_like_data(t.get("headers", [])):
            reasons.append("header looks like data")

        col_count = sum(1 for h in t.get("headers", []) if str(h).startswith("col_"))
        if col_count >= 2:
            reasons.append(f"{col_count} generic col_* headers")

    return bool(reasons), sorted(set(reasons))


def run_pipeline(
    input_file: str,
    output_dir: str,
    enable_qwen_fallback: bool = False,
    force_qwen: bool = False,
    quality_threshold: int = 80,
    ollama_url: str = "http://localhost:11434/api/generate",
    qwen_model: str = "qwen2.5-coder:3b"
) -> dict:
    src, out = Path(input_file), Path(output_dir)

    safe_rmtree(out)

    for d in [out / "analysis", out / "outputs", out / "csv_tables", out / "generated_parsers"]:
        d.mkdir(parents=True, exist_ok=True)

    analysis_json = analyze_workbook(str(src))
    parsed_output, validation_errors, tables_by_sheet = parse_from_analysis(src, analysis_json)

    qwen_used, qwen_attempted, qwen_reasons = [], [], {}

    # HSBC final deterministic section parser
    if _is_hsbc_reco_csv(src):
        try:
            meta, hsbc_tables = parse_hsbc_reconciliation_csv(src)
            if hsbc_tables:
                parsed_output = {
                    "summary_json": {"Sheet1": meta},
                    "tables": hsbc_tables,
                    "continuous_groups": [],
                }
                tables_by_sheet = {"Sheet1": hsbc_tables}
        except Exception as e:
            qwen_reasons["Sheet1"] = [f"hsbc_reco_parser_error: {e}"]

    # ENBD targeted rescue
    for sheet_info in analysis_json["sheets"]:
        sheet_name = sheet_info["sheet_name"]
        key = normalize_key(sheet_name)

        if key not in {"bank_soa", "manual_reco", "charges_seperate", "charges_separate"}:
            continue

        try:
            df = read_sheet_df(src, sheet_name)
            sheet_rows = [clean_row(r) for r in df.values.tolist()]
            rescue = parse_enbd_targeted_sheet(sheet_name, sheet_rows)

            if rescue.get("tables"):
                parsed_output["summary_json"][sheet_name] = rescue.get("summary", {})
                parsed_output["tables"] = [t for t in parsed_output["tables"] if t["sheet_name"] != sheet_name]
                parsed_output["tables"].extend(rescue["tables"])
                tables_by_sheet[sheet_name] = rescue["tables"]
        except Exception as e:
            qwen_reasons[sheet_name] = [f"enbd_targeted_rescue_error: {e}"]

    mark_continuation_candidates_before_validation(parsed_output, analysis_json["sheet_order"])

    validation_errors = []
    for sheet_name in {t["sheet_name"] for t in parsed_output.get("tables", [])}:
        validation_errors.extend(
            validate_sheet_tables(
                sheet_name,
                [t for t in parsed_output["tables"] if t["sheet_name"] == sheet_name]
            )
        )

    tables_by_sheet = {}
    for t in parsed_output.get("tables", []):
        tables_by_sheet.setdefault(t["sheet_name"], []).append(t)

    if enable_qwen_fallback and ENABLE_QWEN_RUNTIME:
        for sheet_info in analysis_json["sheets"]:
            sheet_name = sheet_info["sheet_name"]
            local_tables = tables_by_sheet.get(sheet_name, [])

            trigger, reasons = should_trigger_qwen_for_sheet(
                sheet_name=sheet_name,
                sheet_info=sheet_info,
                local_tables=local_tables,
                validation_errors=validation_errors,
                force_qwen=force_qwen,
                threshold=quality_threshold,
            )

            if not trigger:
                continue

            qwen_attempted.append(sheet_name)
            qwen_reasons[sheet_name] = reasons

            try:
                df = read_sheet_df(src, sheet_name)
                sheet_rows = [clean_row(r) for r in df.values.tolist()]
                payload = build_qwen_plan_payload(sheet_name, sheet_info, sheet_rows, local_tables, reasons)
                qwen_plan = ask_qwen_for_plan(ollama_url=ollama_url, model=qwen_model, payload=payload, timeout=600)

                plan_path = out / "generated_parsers" / f"{safe_name(sheet_name)}_qwen_plan.json"
                plan_path.write_text(json.dumps(qwen_plan, indent=2, default=str), encoding="utf-8")

                if not qwen_plan:
                    qwen_reasons[sheet_name] = reasons + ["qwen returned no valid JSON plan"]
                    continue

                parsed = apply_qwen_plan(sheet_rows, qwen_plan)
                new_tables = []

                for table_index, headers, rows in parsed.get("tables", []):
                    headers = [str(h) for h in headers]
                    rows = [
                        {str(k): value_to_csv_safe(v) for k, v in row.items()}
                        for row in rows
                        if isinstance(row, dict)
                    ]

                    headers, rows = remove_empty_columns_from_records(headers, rows)
                    rows = remove_note_rows(rows)

                    table_obj = {
                        "sheet_name": sheet_name,
                        "table_index": table_index,
                        "headers": headers,
                        "rows": rows,
                        "has_real_header": not all(str(h).startswith("col_") for h in headers),
                        "sheet_type": "qwen_plan",
                        "is_continuation": False,
                    }
                    table_obj["quality"] = calculate_table_quality(table_obj)

                    min_score = 55 if not local_tables else 70
                    if rows and table_obj["quality"]["score"] >= min_score:
                        new_tables.append(table_obj)

                if new_tables:
                    old_best = max([t.get("quality", {}).get("score", 0) for t in local_tables] or [0])
                    new_best = max([t.get("quality", {}).get("score", 0) for t in new_tables] or [0])

                    if force_qwen or not local_tables or new_best >= old_best:
                        parsed_output["tables"] = [t for t in parsed_output["tables"] if t["sheet_name"] != sheet_name]
                        parsed_output["tables"].extend(new_tables)
                        parsed_output["summary_json"][sheet_name] = parsed.get(
                            "summary",
                            parsed_output["summary_json"].get(sheet_name, {})
                        )
                        qwen_used.append(sheet_name)
                else:
                    qwen_reasons[sheet_name] = reasons + ["qwen returned no usable tables"]

            except Exception as e:
                qwen_reasons[sheet_name] = reasons + [f"qwen_error: {e}"]

    parsed_output = postprocess_tables(parsed_output)

    mark_continuation_candidates_before_validation(parsed_output, analysis_json["sheet_order"])

    final_errors = []
    for sheet_name in {t["sheet_name"] for t in parsed_output.get("tables", [])}:
        final_errors.extend(
            validate_sheet_tables(
                sheet_name,
                [t for t in parsed_output["tables"] if t["sheet_name"] == sheet_name]
            )
        )

    save_result = save_outputs(parsed_output, analysis_json, final_errors, out)

    quality_report = {
        "qwen_attempted_for_sheets": qwen_attempted,
        "qwen_used_for_sheets": qwen_used,
        "qwen_reasons": qwen_reasons,
        "tables": [
            {
                "sheet_name": t["sheet_name"],
                "table_index": t["table_index"],
                "quality": t.get("quality", calculate_table_quality(t)),
                "row_count": len(t.get("rows", [])),
                "column_count": len(t.get("headers", [])),
                "is_continuation": t.get("is_continuation", False),
                "inherited_header_from": t.get("inherited_header_from"),
                "sheet_type": t.get("sheet_type"),
            }
            for t in parsed_output.get("tables", [])
        ],
        "final_validation_errors": final_errors,
    }

    qpath = out / "outputs" / "quality_report.json"
    qpath.write_text(json.dumps(quality_report, indent=2, default=str), encoding="utf-8")

    with zipfile.ZipFile(out / "json_outputs.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for p in (out / "outputs").rglob("*"):
            if p.is_file():
                z.write(p, p.relative_to(out / "outputs"))

    with zipfile.ZipFile(out / "all_outputs.zip", "w", zipfile.ZIP_DEFLATED) as z:
        for folder in [out / "csv_tables", out / "outputs", out / "analysis", out / "generated_parsers"]:
            for p in folder.rglob("*"):
                if p.is_file():
                    z.write(p, p.relative_to(out))

    return {
        **save_result,
        "quality_report_json": str(qpath),
        "qwen_attempted_for_sheets": qwen_attempted,
        "qwen_used_for_sheets": qwen_used,
        "qwen_reasons": qwen_reasons,
        "validation_errors": final_errors,
    }
