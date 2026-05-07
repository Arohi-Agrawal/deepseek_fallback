from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import Any

import requests


def _env_base_url(explicit_url: str | None = None) -> str:
    return (explicit_url or os.getenv("LLM_BASE_URL") or "").rstrip("/")


def _env_model(explicit_model: str | None = None) -> str:
    return explicit_model or os.getenv("LLM_MODEL") or "DeepSeek-R1-Distill-Qwen-7B-GGUF"


def call_deepseek_chat(
    messages: list[dict[str, str]],
    base_url: str | None = None,
    api_key: str | None = None,
    model: str | None = None,
) -> str:
    base_url = _env_base_url(base_url)
    api_key = api_key or os.getenv("LLM_API_KEY")
    model = _env_model(model)
    if not base_url:
        raise RuntimeError("LLM_BASE_URL is not set")
    if not api_key:
        raise RuntimeError("LLM_API_KEY is not set")

    resp = requests.post(
        f"{base_url}/chat/completions",
        headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {api_key}",
        },
        json={
            "model": model,
            "messages": messages,
            "temperature": 0.1,
            "top_p": 0.9,
        },
        timeout=240,
    )
    resp.raise_for_status()
    data = resp.json()
    return data["choices"][0]["message"]["content"]


def extract_json(text: str) -> dict | None:
    text = (text or "").strip()
    text = re.sub(r"^```(?:json)?\s*", "", text)
    text = re.sub(r"\s*```$", "", text)
    try:
        data = json.loads(text)
        return data if isinstance(data, dict) else {"tables": data}
    except Exception:
        pass
    match = re.search(r"(\{.*\}|\[.*\])", text, re.S)
    if not match:
        return None
    data = json.loads(match.group(1))
    return data if isinstance(data, dict) else {"tables": data}


def extract_python_code(text: str) -> str:
    match = re.search(r"```python\s*(.*?)```", text or "", re.S)
    return match.group(1).strip() if match else (text or "").strip()


def read_raw_content_for_fallback(path: Path, parsed_output: dict | None = None, max_chars: int = 120_000) -> dict[str, Any]:
    suffix = path.suffix.lower()

    def _safe_read_text() -> str:
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1", "utf-16"):
            try:
                return path.read_text(encoding=enc)
            except Exception:
                continue
        try:
            return path.read_text(encoding="utf-8", errors="ignore")
        except Exception:
            return ""

    raw_text = ""
    if suffix in {".txt", ".csv", ".940", ".mt940", ".json"}:
        raw_text = _safe_read_text()
    elif suffix == ".pdf":
        try:
            from pypdf import PdfReader

            raw_text = "\n".join(page.extract_text() or "" for page in PdfReader(str(path)).pages)
        except Exception:
            raw_text = ""
    elif suffix in {".xlsx", ".xls", ".xlsm", ".xlsb"}:
        try:
            import pandas as pd

            sheet_map = pd.read_excel(path, sheet_name=None, dtype=str, header=None)
            chunks = []
            for sheet_name, df in sheet_map.items():
                chunks.append(f"--- SHEET: {sheet_name} ---")
                chunks.append(df.head(500).to_csv(index=False, header=False))
            raw_text = "\n".join(chunks)
        except Exception:
            raw_text = ""
    elif suffix == ".docx":
        try:
            from docx import Document

            doc = Document(str(path))
            paras = [p.text for p in doc.paragraphs if p.text and p.text.strip()]
            raw_text = "\n".join(paras)
        except Exception:
            raw_text = ""

    if not raw_text and parsed_output:
        raw_text = json.dumps(parsed_output, ensure_ascii=False, indent=2, default=str)

    if not raw_text:
        try:
            raw_text = path.read_bytes().decode("utf-8", errors="ignore")
        except Exception:
            raw_text = ""

    return {
        "input_file": str(path),
        "file_name": path.name,
        "suffix": suffix,
        "raw_text": raw_text[:max_chars],
    }


def _quality_is_low(quality_report: dict, threshold: int) -> bool:
    scores = [t.get("quality", {}).get("score", 0) for t in quality_report.get("tables", [])]
    return not scores or min(scores) < threshold


def should_trigger_deepseek(result: dict, quality_report: dict, threshold: int, force: bool = False) -> tuple[bool, list[str]]:
    reasons: list[str] = []
    if force:
        reasons.append("force enabled")
    if not result.get("csv_files"):
        reasons.append("no csv generated")
    if result.get("validation_errors"):
        reasons.append("validation errors present")
    if _quality_is_low(quality_report, threshold):
        reasons.append(f"quality below threshold {threshold}")
    return bool(reasons), reasons


def generate_parser_code(
    raw_payload: dict[str, Any],
    reasons: list[str],
    base_url: str | None = None,
    api_key: str | None = None,
    model: str | None = None,
) -> dict:
    prompt = f"""
You are a production financial document parser.
Convert the document into structured tables and return ONLY valid JSON.

Expected shape:
{{
  "tables": [
    {{
      "sheet_name": "Descriptive_Name",
      "source_type": "deepseek_fallback",
      "headers": ["col1", "col2"],
      "rows": [{{"col1": "value1", "col2": "value2"}}]
    }}
  ],
  "summary": {{"metadata": {{}}}}
}}

Rules:
- Do not invent values.
- Keep identifiers/reference numbers as strings.
- Remove duplicate header/footer rows.
- Prefer normalized table rows over raw text blobs.
- If there are multiple logical tables, return multiple table entries.

Fallback reasons:
{json.dumps(reasons, ensure_ascii=False)}

File metadata:
{json.dumps({k: v for k, v in raw_payload.items() if k != "raw_text"}, ensure_ascii=False, indent=2)}

Input:
{raw_payload.get("raw_text", "")[:60000]}
"""
    content = call_deepseek_chat([{"role": "user", "content": prompt}], base_url=base_url, api_key=api_key, model=model)
    data = extract_json(content)
    if not data:
        raise RuntimeError("DeepSeek did not return valid JSON")
    return data


def execute_generated_parser(code: str, raw_payload: dict[str, Any]) -> tuple[dict | None, str | None]:
    # Current fallback uses structured JSON output directly rather than executing model code.
    return None, "Runtime code execution is disabled; JSON table extraction is used instead."


def normalize_deepseek_tables(parsed: dict) -> dict:
    tables = parsed.get("tables") or []
    out_tables = []
    for i, table in enumerate(tables, start=1):
        rows = table.get("rows") or []
        clean_rows = []
        for row in rows:
            if isinstance(row, dict):
                clean_rows.append({str(k): (None if v is None else str(v)) for k, v in row.items()})
        if not clean_rows:
            continue
        headers = table.get("headers") or list(clean_rows[0].keys())
        out_tables.append(
            {
                "sheet_name": table.get("sheet_name") or f"DeepSeek_Table_{i}",
                "table_index": i,
                "headers": [str(h) for h in headers],
                "rows": clean_rows,
                "source_type": table.get("source_type") or "deepseek_fallback",
            }
        )
    return {"tables": out_tables, "summary": parsed.get("summary", {})}


def run_deepseek_fallback_on_saved_result(
    input_file: str,
    output_dir: str,
    result: dict,
    save_common_outputs,
    build_quality_report,
    threshold: int = 80,
    force: bool = False,
    base_url: str | None = None,
    api_key: str | None = None,
    model: str | None = None,
    max_retries: int = 2,
) -> dict:
    out = Path(output_dir)
    parsed_path = Path(result.get("parsed_output_json") or out / "outputs" / "parsed_output.json")
    validation_path = Path(result.get("validation_errors_json") or out / "outputs" / "validation_errors.json")
    analysis_path = Path(result.get("analysis_json") or out / "analysis" / "analysis.json")

    parsed_output = {"tables": [], "summary_json": {}}
    if parsed_path.exists():
        try:
            parsed_output = json.loads(parsed_path.read_text(encoding="utf-8"))
        except Exception:
            parsed_output = {"tables": [], "summary_json": {}}

    validation_errors: list[str] = []
    if validation_path.exists():
        try:
            validation_errors = json.loads(validation_path.read_text(encoding="utf-8"))
        except Exception:
            validation_errors = []

    analysis_json = {"file_type": Path(input_file).suffix.lower().lstrip(".") or "unknown", "sheets": []}
    if analysis_path.exists():
        try:
            analysis_json = json.loads(analysis_path.read_text(encoding="utf-8"))
        except Exception:
            pass

    quality_report = build_quality_report(parsed_output, validation_errors)
    should_run, reasons = should_trigger_deepseek(result, quality_report, threshold, force=force)
    if not should_run:
        result["deepseek_attempted"] = False
        result["deepseek_used"] = False
        return result

    raw_payload = read_raw_content_for_fallback(Path(input_file), parsed_output=parsed_output)
    last_error: str | None = None

    for attempt in range(1, max_retries + 2):
        try:
            generated = generate_parser_code(raw_payload, reasons, base_url=base_url, api_key=api_key, model=model)
            normalized = normalize_deepseek_tables(generated)
            if not normalized.get("tables"):
                raise RuntimeError("DeepSeek produced no non-empty tables")

            new_parsed_output = {
                **parsed_output,
                "tables": normalized["tables"],
                "summary_json": {
                    **(parsed_output.get("summary_json") or {}),
                    "fallback": {
                        "deepseek_used": True,
                        "deepseek_attempt": attempt,
                        "reasons": reasons,
                    },
                },
            }
            new_errors: list[str] = []
            saved = save_common_outputs(new_parsed_output, analysis_json, new_errors, out)
            result.update(saved)
            result["deepseek_attempted"] = True
            result["deepseek_used"] = True
            result["deepseek_attempt"] = attempt
            result["deepseek_error"] = None
            return result
        except Exception as exc:
            last_error = str(exc)
            reasons.append(f"attempt {attempt} failed: {last_error}")

    result["deepseek_attempted"] = True
    result["deepseek_used"] = False
    result["deepseek_attempt"] = max_retries + 1
    result["deepseek_error"] = last_error
    quality_report["deepseek_fallback"] = {
        "attempted": True,
        "used": False,
        "error": last_error,
        "reasons": reasons,
    }
    quality_path = Path(result.get("quality_report_json") or out / "outputs" / "quality_report.json")
    quality_path.parent.mkdir(parents=True, exist_ok=True)
    quality_path.write_text(json.dumps(quality_report, indent=2, default=str), encoding="utf-8")
    return result
