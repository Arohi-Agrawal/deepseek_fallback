from __future__ import annotations

import json
import traceback
from pathlib import Path

from src.pipeline.parser_pipeline import run_pipeline


FILES_TO_TEST = [
    r"d:\Bancapp Internship\unstructured data\Account Activities - 2025-10-31T091910.657.pdf",
    r"d:\Bancapp Internship\unstructured data\Account Activities - 2025-10-31T091932.952.pdf",
    r"d:\Bancapp Internship\unstructured data\accountTransactionHistory - 2025-10-31T092708.751.pdf",
    r"d:\Bancapp Internship\unstructured data\accountTransactionHistory - 2025-10-31T092720.821.pdf",
    r"d:\Bancapp Internship\unstructured data\ADCB 1.xlsx",
    r"d:\Bancapp Internship\unstructured data\BNI-SICO-AED - Bank Statement.pdf",
    r"d:\Bancapp Internship\unstructured data\BNI-SICO-BHD - Bank Statement.pdf",
    r"d:\Bancapp Internship\unstructured data\BNI-SICO-QAR - Bank Statement.pdf",
    r"d:\Bancapp Internship\unstructured data\BNI-SICO-SAR - Bank Statement.pdf",
    r"d:\Bancapp Internship\unstructured data\BR-P-HSBC-23DEC2023-rsmax1335-011202 1.csv",
    r"d:\Bancapp Internship\unstructured data\CBS jan 2032.txt",
    r"d:\Bancapp Internship\unstructured data\CBS jan 2032_edited (1).csv",
    r"d:\Bancapp Internship\unstructured data\CBS jan 2032_edited.csv",
    r"d:\Bancapp Internship\unstructured data\CMS jan 2026 v2 6.txt",
    r"d:\Bancapp Internship\unstructured data\CMS_jan_2026_sample_100_rows.txt",
    r"d:\Bancapp Internship\unstructured data\ENBD BANCAPP RECO AUG-1 1.xlsx",
    r"d:\Bancapp Internship\unstructured data\EP705.txt",
    r"d:\Bancapp Internship\unstructured data\EP706.txt",
    r"d:\Bancapp Internship\unstructured data\EP707.txt",
    r"d:\Bancapp Internship\unstructured data\EP747.txt",
    r"d:\Bancapp Internship\unstructured data\EWA_Summary_Bancapp 1.docx",
    r"d:\Bancapp Internship\unstructured data\EWA_Summary_Bancapp 1.pdf",
    r"d:\Bancapp Internship\unstructured data\FD&PENDING CREDIT REPORT 23-DEC-2023 1.xlsx",
    r"d:\Bancapp Internship\unstructured data\HDFC STATEMENT.pdf",
    r"d:\Bancapp Internship\unstructured data\HSBC_MT940_CustomerStatementMessage_Core_20180311_0638.pdf",
    r"d:\Bancapp Internship\unstructured data\insurerReport_20240103_030043 1.xls",
    r"d:\Bancapp Internship\unstructured data\Maxlife_output_Policybazzar_2024_01_04-04_59_03_PM 1.xlsx",
    r"d:\Bancapp Internship\unstructured data\MT940EOD-A-MT940_EOD-Acc001-2012-09-27.940",
    r"d:\Bancapp Internship\unstructured data\NTSLPYT140825_1C.xlsx",
    r"d:\Bancapp Internship\unstructured data\NTSLPYT140825_2C.xlsx",
    r"d:\Bancapp Internship\unstructured data\NTSLPYT140825_3C.xlsx",
    r"d:\Bancapp Internship\unstructured data\NTSLPYT140825_4C.xlsx",
    r"d:\Bancapp Internship\unstructured data\STMNT_20231227_000017934199_0099556464_vibin.balakrishnan@almoayyed.com 1.PDF",
    r"d:\Bancapp Internship\unstructured data\STMNT_20231228_000013530199_0099556464_vibin.balakrishnan@almoayyed.com 1.PDF",
    r"d:\Bancapp Internship\unstructured data\STMNT_20231231_000017934199_0099556464_vibin.balakrishnan@almoayyed.com 1.PDF",
    r"d:\Bancapp Internship\unstructured data\STMNT_20240102_000013530199_0099556464_vibin.balakrishnan@almoayyed.com 1.PDF",
    r"d:\Bancapp Internship\unstructured data\STMNT_20240106_000017934199_0099556464_vibin.balakrishnan@almoayyed.com 1.PDF",
    r"d:\Bancapp Internship\unstructured data\TIPLET0018_108900927624010001 1.pdf",
    r"d:\Bancapp Internship\unstructured data\transaction_multi_sheet 1.xlsx",
]


def safe_name(name: str) -> str:
    cleaned = "".join(c if c.isalnum() or c in (" ", "_", "-", ".") else "_" for c in name)
    return "_".join(cleaned.split()) or "unnamed"


def summarize_result(result: dict) -> dict:
    validation_meta = result.get("validation_report") or {}
    return {
        "csv_count": len(result.get("csv_files", []) or []),
        "parquet_count": len(result.get("parquet_files", []) or []),
        "has_json": bool(result.get("parsed_output_json") and Path(result["parsed_output_json"]).exists()),
        "has_csv_zip": bool(result.get("csv_zip") and Path(result["csv_zip"]).exists()),
        "has_json_zip": bool(result.get("json_zip") and Path(result["json_zip"]).exists()),
        "has_parquet_zip": bool(result.get("parquet_zip") and Path(result["parquet_zip"]).exists()),
        "has_all_outputs_zip": bool(result.get("all_outputs_zip") and Path(result["all_outputs_zip"]).exists()),
        "validation_errors": result.get("validation_errors", []),
        "validation_report": validation_meta,
    }


def main() -> None:
    root_out = Path("outputs") / "bulk_validation"
    root_out.mkdir(parents=True, exist_ok=True)
    report: list[dict] = []

    for raw_path in FILES_TO_TEST:
        input_path = Path(raw_path)
        item = {
            "input_file": str(input_path),
            "exists": input_path.exists(),
        }
        if not input_path.exists():
            item["status"] = "missing"
            report.append(item)
            continue

        output_dir = root_out / safe_name(input_path.stem)
        try:
            result = run_pipeline(
                input_file=str(input_path),
                output_dir=str(output_dir),
                enable_qwen_fallback=False,
                force_qwen=False,
                quality_threshold=80,
                pdf_mode="auto",
            )
            item["status"] = "ok"
            item["output_dir"] = str(output_dir)
            item.update(summarize_result(result))
        except Exception as exc:
            item["status"] = "error"
            item["output_dir"] = str(output_dir)
            item["error"] = str(exc)
            item["traceback"] = traceback.format_exc()
        report.append(item)

        report_path = root_out / "bulk_validation_report.json"
        report_path.write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")

    report_path = root_out / "bulk_validation_report.json"
    summary = {
        "total_files": len(report),
        "ok": sum(1 for r in report if r["status"] == "ok"),
        "error": sum(1 for r in report if r["status"] == "error"),
        "missing": sum(1 for r in report if r["status"] == "missing"),
        "csv_ok": sum(1 for r in report if (r.get("csv_count") or 0) > 0),
        "json_ok": sum(1 for r in report if r.get("has_json")),
        "parquet_ok": sum(1 for r in report if (r.get("parquet_count") or 0) > 0),
    }
    payload = {"summary": summary, "files": report}
    report_path.write_text(json.dumps(payload, indent=2, default=str), encoding="utf-8")
    print(json.dumps(summary, indent=2))
    print(f"Detailed report: {report_path}")


if __name__ == "__main__":
    main()
