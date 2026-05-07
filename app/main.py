from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import FileResponse, JSONResponse
from pathlib import Path
import shutil
import uuid
import os
import json
from app.pipeline.parser_pipeline import run_pipeline

app = FastAPI()

# Directory to store uploaded and processed files
BASE_DIR = Path(__file__).parent / "outputs" / "api_jobs"
BASE_DIR.mkdir(parents=True, exist_ok=True)


@app.post("/parse")
async def parse_file(file: UploadFile = File(...)):
    # 1. Generate unique job_id
    job_id = str(uuid.uuid4())

    # 2. Create output directory
    job_dir = BASE_DIR / job_id
    try:
        job_dir.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to create job directory: {e}")

    # 4. Sanitize filename
    filename = file.filename.replace(" ", "_")
    filename = os.path.basename(filename)
    input_path = job_dir / filename

    # 3. Save uploaded file
    try:
        with input_path.open("wb") as buffer:
            shutil.copyfileobj(file.file, buffer)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to save uploaded file: {e}")

    # 5. Call pipeline
    try:
        run_pipeline(str(input_path), str(job_dir))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Pipeline error: {e}")

    # 6. Build response URLs
    parquet_url = f"/download/parquet/{job_id}"
    csv_url = f"/download/csv/{job_id}"
    json_url = f"/download/json/{job_id}"

    # 7. Return response
    return {
        "job_id": job_id,
        "status": "completed",
        "parquet_url": parquet_url,
        "csv_url": csv_url,
        "json_url": json_url
    }

@app.get("/download/parquet/{job_id}")
def download_parquet(job_id: str):
    job_dir = BASE_DIR / job_id
    if not job_dir.exists():
        raise HTTPException(status_code=404, detail="Job not found")
    parquet_files = list(job_dir.rglob("*.parquet"))
    if not parquet_files:
        raise HTTPException(status_code=404, detail="Parquet file not found")
    return FileResponse(str(parquet_files[0]), media_type="application/octet-stream", filename=parquet_files[0].name)

@app.get("/status/{job_id}")
def job_status(job_id: str):
    job_dir = BASE_DIR / job_id
    if not job_dir.exists():
        return JSONResponse(status_code=404, content={"status": "not_found"})
    parquet_files = list(job_dir.rglob("*.parquet"))
    status = "done" if parquet_files else "processing"
    return {"job_id": job_id, "status": status}
