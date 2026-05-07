from __future__ import annotations

import argparse

from src.storage.minio_client import upload_to_minio


def main() -> None:
    parser = argparse.ArgumentParser(description="Upload a local sample file to MinIO for testing.")
    parser.add_argument("--file", required=True, help="Local file path to upload")
    parser.add_argument("--bucket", default="raw-files", help="Destination bucket")
    parser.add_argument("--object-name", required=True, help="MinIO object name")
    args = parser.parse_args()

    uri = upload_to_minio(args.bucket, args.object_name, args.file)
    print(uri)


if __name__ == "__main__":
    main()