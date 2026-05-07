from __future__ import annotations

import os
from pathlib import Path
from typing import Any

from dotenv import load_dotenv
from minio import Minio
from minio.error import S3Error

load_dotenv()


def _env_bool(name: str, default: bool = False) -> bool:
    value = os.getenv(name)
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "yes", "on"}


def get_minio_client() -> Minio:
    endpoint = os.getenv("MINIO_ENDPOINT", "localhost:9000").strip()
    access_key = os.getenv("MINIO_ACCESS_KEY", "minioadmin").strip()
    secret_key = os.getenv("MINIO_SECRET_KEY", "minioadmin").strip()
    secure = _env_bool("MINIO_SECURE", False)

    if not endpoint:
        raise RuntimeError("MINIO_ENDPOINT is not set")
    if not access_key:
        raise RuntimeError("MINIO_ACCESS_KEY is not set")
    if not secret_key:
        raise RuntimeError("MINIO_SECRET_KEY is not set")

    return Minio(endpoint, access_key=access_key, secret_key=secret_key, secure=secure)


def ensure_bucket_exists(bucket_name: str) -> None:
    client = get_minio_client()
    if not client.bucket_exists(bucket_name):
        client.make_bucket(bucket_name)


def download_from_minio(bucket_name: str, object_name: str, local_path: str | Path) -> str:
    client = get_minio_client()
    if not client.bucket_exists(bucket_name):
        raise FileNotFoundError(f"Bucket not found: {bucket_name}")

    local_path = Path(local_path)
    local_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        client.fget_object(bucket_name, object_name, str(local_path))
    except S3Error as exc:
        code = getattr(exc, "code", "") or getattr(exc, "error_code", "")
        if str(code) in {"NoSuchKey", "NoSuchObject", "NoSuchBucket"}:
            raise FileNotFoundError(f"Object not found: minio://{bucket_name}/{object_name}") from exc
        raise ConnectionError(f"MinIO download failed for minio://{bucket_name}/{object_name}: {exc}") from exc

    return str(local_path)


def upload_to_minio(bucket_name: str, object_name: str, local_path: str | Path) -> str:
    client = get_minio_client()
    if not client.bucket_exists(bucket_name):
        client.make_bucket(bucket_name)

    local_path = Path(local_path)
    if not local_path.exists():
        raise FileNotFoundError(f"Local file not found: {local_path}")

    try:
        client.fput_object(bucket_name, object_name, str(local_path))
    except S3Error as exc:
        raise ConnectionError(f"MinIO upload failed for minio://{bucket_name}/{object_name}: {exc}") from exc

    return f"minio://{bucket_name}/{object_name}"


def _safe_name(value: str | Path) -> str:
    return Path(str(value)).name


def _result_path_items(result: dict[str, Any]) -> list[tuple[str, str]]:
    items: list[tuple[str, str]] = []

    for path in result.get("csv_files", []) or []:
        items.append(("csv", str(path)))
    for path in result.get("parquet_files", []) or []:
        items.append(("parquet", str(path)))

    for key in (
        "analysis_json",
        "parsed_output_json",
        "summary_json",
        "validation_errors_json",
        "quality_report_json",
    ):
        value = result.get(key)
        if value:
            items.append(("json", str(value)))

    for key in ("csv_zip", "json_zip", "all_outputs_zip", "parquet_zip"):
        value = result.get(key)
        if value:
            items.append(("zip", str(value)))

    return items


def upload_many_outputs(output_bucket: str, job_id: str, result: dict[str, Any]) -> dict[str, str]:
    uploaded: dict[str, str] = {}
    ensure_bucket_exists(output_bucket)

    for group, local_path in _result_path_items(result):
        path = Path(local_path)
        if not path.exists():
            continue
        object_name = f"{job_id}/{group}/{_safe_name(path)}"
        uploaded[path.name] = upload_to_minio(output_bucket, object_name, path)

    return uploaded