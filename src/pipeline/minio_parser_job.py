from __future__ import annotations

import shutil
from pathlib import Path
from typing import Any

from src.pipeline.parser_pipeline import run_pipeline
from src.storage.minio_client import download_from_minio, upload_many_outputs


PROJECT_ROOT = Path(__file__).resolve().parents[2]
RUNTIME_JOBS_DIR = PROJECT_ROOT / "runtime_jobs"


def _minio_uri(bucket: str, object_name: str) -> str:
    return f"minio://{bucket}/{object_name}"


def _normalize_result(value: Any) -> Any:
    if isinstance(value, dict):
        return {str(k): _normalize_result(v) for k, v in value.items()}
    if isinstance(value, list):
        return [_normalize_result(v) for v in value]
    if isinstance(value, Path):
        return str(value)
    return value


def _runtime_paths(job_id: str) -> tuple[Path, Path, Path]:
    job_root = RUNTIME_JOBS_DIR / job_id
    input_dir = job_root / "input"
    output_dir = job_root / "output"
    input_dir.mkdir(parents=True, exist_ok=True)
    output_dir.mkdir(parents=True, exist_ok=True)
    return job_root, input_dir, output_dir


def process_minio_file(job_id: str, input_bucket: str, input_object_name: str, output_bucket: str = "processed-files") -> dict[str, Any]:
    job_root, input_dir, output_dir = _runtime_paths(job_id)
    local_input_path = input_dir / Path(input_object_name)

    try:
        download_from_minio(input_bucket, input_object_name, local_input_path)

        local_result = run_pipeline(
            str(local_input_path),
            str(output_dir),
            enable_qwen_fallback=True,
            force_qwen=False,
        )

        uploaded_outputs = upload_many_outputs(output_bucket, job_id, local_result)

        response = {
            "job_id": job_id,
            "status": "completed",
            "input_file": _minio_uri(input_bucket, input_object_name),
            "uploaded_outputs": uploaded_outputs,
            "local_result": _normalize_result(local_result),
        }

        return response
    except Exception as exc:
        return {
            "job_id": job_id,
            "status": "failed",
            "input_file": _minio_uri(input_bucket, input_object_name),
            "error": str(exc),
        }
    finally:
        if job_root.exists() and (job_root / "output").exists():
            shutil.rmtree(job_root, ignore_errors=True)