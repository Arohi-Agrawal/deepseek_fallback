from __future__ import annotations

import json

from src.pipeline.minio_parser_job import process_minio_file


def main() -> None:
    result = process_minio_file(
        job_id="job_001",
        input_bucket="raw-files",
        input_object_name="job_001/input.xlsx",
        output_bucket="processed-files",
    )
    print(json.dumps(result, indent=2, default=str))


if __name__ == "__main__":
    main()