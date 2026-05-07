from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from pathlib import Path
import shutil
import uuid
import os
import zipfile
from src.pipeline.parser_pipeline import run_pipeline

app = FastAPI(title="Parser Microservice API")

ROOT_DIR = Path(__file__).parent.resolve()

# IMPORTANT:
# uploads and outputs must be separate
UPLOAD_DIR = ROOT_DIR / "runtime_uploads" / "api_uploads"
OUTPUT_DIR = ROOT_DIR / "outputs" / "api_jobs"

UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def safe_filename(name: str) -> str:
    name = os.path.basename(name or "uploaded_file")
    return name.replace(" ", "_")


def zip_folder(folder: Path, zip_path: Path):
    if zip_path.exists():
        zip_path.unlink()

    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for file in folder.rglob("*"):
            if file.is_file():
                z.write(file, file.relative_to(folder.parent))

    return zip_path


@app.post("/parse")
async def parse_file(file: UploadFile = File(...)):
    job_id = str(uuid.uuid4())

    upload_job_dir = UPLOAD_DIR / job_id
    output_job_dir = OUTPUT_DIR / job_id

    upload_job_dir.mkdir(parents=True, exist_ok=True)
    output_job_dir.mkdir(parents=True, exist_ok=True)

    filename = safe_filename(file.filename)
    input_path = upload_job_dir / filename

    try:
        with open(input_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"File save error: {e}")

    if not input_path.exists():
        raise HTTPException(status_code=500, detail=f"Uploaded file not saved: {input_path}")

    try:
        result = run_pipeline(
            str(input_path.resolve()),
            str(output_job_dir.resolve())
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Pipeline error: {e}")

    return {
        "job_id": job_id,
        "status": "completed",
        "input_file": str(input_path),
        "output_dir": str(output_job_dir),
        "parquet_url": f"/download/parquet/{job_id}",
        "csv_url": f"/download/csv/{job_id}",
        "json_url": f"/download/json/{job_id}",
        "all_outputs_url": f"/download/all/{job_id}",
        "status_url": f"/status/{job_id}",
        "result": result
    }


@app.get("/download/parquet/{job_id}")
def download_parquet(job_id: str):
    job_dir = OUTPUT_DIR / job_id

    if not job_dir.exists():
        raise HTTPException(status_code=404, detail="Job not found")

    parquet_zip = next(job_dir.rglob("parquet_tables.zip"), None)

    if parquet_zip and parquet_zip.exists():
        return FileResponse(
            str(parquet_zip),
            media_type="application/zip",
            filename="parquet_tables.zip"
        )

    parquet_folder = next((p for p in job_dir.rglob("parquet_tables") if p.is_dir()), None)

    if not parquet_folder:
        raise HTTPException(status_code=404, detail="Parquet folder not found")

    zip_path = job_dir / "parquet_tables.zip"
    zip_folder(parquet_folder, zip_path)

    return FileResponse(
        str(zip_path),
        media_type="application/zip",
        filename="parquet_tables.zip"
    )


@app.get("/download/csv/{job_id}")
def download_csv(job_id: str):
    job_dir = OUTPUT_DIR / job_id

    if not job_dir.exists():
        raise HTTPException(status_code=404, detail="Job not found")

    csv_zip = (
        next(job_dir.rglob("csv_tables.zip"), None)
        or next(job_dir.rglob("csv_outputs.zip"), None)
    )

    if not csv_zip:
        raise HTTPException(status_code=404, detail="CSV ZIP not found")

    return FileResponse(
        str(csv_zip),
        media_type="application/zip",
        filename="csv_tables.zip"
    )


@app.get("/download/json/{job_id}")
def download_json(job_id: str):
    job_dir = OUTPUT_DIR / job_id

    if not job_dir.exists():
        raise HTTPException(status_code=404, detail="Job not found")

    json_zip = next(job_dir.rglob("json_outputs.zip"), None)

    if not json_zip:
        raise HTTPException(status_code=404, detail="JSON ZIP not found")

    return FileResponse(
        str(json_zip),
        media_type="application/zip",
        filename="json_outputs.zip"
    )


@app.get("/download/all/{job_id}")
def download_all(job_id: str):
    job_dir = OUTPUT_DIR / job_id

    if not job_dir.exists():
        raise HTTPException(status_code=404, detail="Job not found")

    all_zip = next(job_dir.rglob("all_outputs.zip"), None)

    if not all_zip:
        raise HTTPException(status_code=404, detail="All outputs ZIP not found")

    return FileResponse(
        str(all_zip),
        media_type="application/zip",
        filename="all_outputs.zip"
    )


@app.get("/status/{job_id}")
def job_status(job_id: str):
    job_dir = OUTPUT_DIR / job_id

    if not job_dir.exists():
        return JSONResponse(
            status_code=404,
            content={"job_id": job_id, "status": "not_found"}
        )

    parquet_files = list(job_dir.rglob("*.parquet"))

    return {
        "job_id": job_id,
        "status": "completed" if parquet_files else "processing_or_failed",
        "parquet_count": len(parquet_files)
    }


@app.get("/")
def home():
    return {
        "message": "Parser API running",
        "docs": "/docs"
    }