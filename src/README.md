# DeepSeek Unsloth Microservice Backend

## Folder Structure

```
deepseek_unsloth_complete_code_files/
│
├── app/
│   ├── __init__.py
│   ├── main.py                # FastAPI entrypoint
│   ├── outputs/               # All job outputs (parquet, json, etc.)
│   └── pipeline/              # Core parsing logic
│       ├── __init__.py
│       ├── parser_pipeline.py
│       ├── production_validator.py
│       ├── deepseek_fallback.py
│       ├── excel_pipeline.py
│       └── quality_report_builder.py
│
├── tests/
│   ├── test_production_pipeline.py
│   └── test_production_validation.py
│
├── frontend/
│   └── app_streamlit.py
│
├── requirements.txt
├── README.md
└── .env
```

## API Endpoints

- **POST /parse** — Upload a file, receive result metadata and Parquet download link.
- **GET /download/parquet/{job_id}** — Download the generated Parquet file for a job.
- **GET /status/{job_id}** — Check processing status for a job.
- **Swagger UI:** [http://localhost:8000/docs](http://localhost:8000/docs)

## How to Run

```sh
uvicorn app.main:app --host 0.0.0.0 --port 8000
```

## Integration
- Use the above endpoints for microservice-to-microservice communication.
- All parsing logic is in `app/pipeline/` and is not changed.
- All outputs are stored in `app/outputs/`.
# Financial Parser — Self-Healing Qwen Version

## Setup

```bash
pip install -r requirements.txt
ollama list
```

If Qwen is not installed:

```bash
ollama pull qwen2.5-coder:3b
```

Usually Ollama runs in the background. If not:

```bash
ollama serve
```

If `ollama serve` says the port is already in use, Ollama is already running.

## Run UI

```bash
streamlit run app_streamlit.py
```

Open browser:

```text
http://localhost:8501
```

Upload your Excel/CSV at runtime.

## Recommended settings

- Enable Qwen fallback: ON
- Force Qwen: OFF
- Quality threshold: 80

## How to know Qwen worked

Check `quality_report.json`:

```json
"qwen_attempted_for_sheets": [...],
"qwen_used_for_sheets": [...]
```

- `qwen_attempted_for_sheets`: Qwen was called.
- `qwen_used_for_sheets`: Qwen output replaced parser output because it was better.

## Outputs

Generated inside `outputs/<uploaded_file_name>/`:

- `csv_tables/`
- `outputs/parsed_output.json`
- `outputs/summary.json`
- `outputs/validation_errors.json`
- `outputs/quality_report.json`
- `csv_outputs.zip`
- `json_outputs.zip`
- `all_outputs.zip`

## 2026-04-29 Multi-format parser hotfix

This build adds deterministic fallbacks for the failing sample formats:

- HSBC/BRS reconciliation CSV: detects reconciliation metadata and section tables instead of reading the whole file as one flat table.
- EP705 VisaNet TXT: parses repeated Sales Draft blocks into one transaction row per block.
- PDF fallback: when OpenDataLoader extracts text but no table, tries text-to-table extraction for account-activity and merchant-advice PDFs.
- DOCX fallback: when no Word table objects exist, converts numbered bullet summaries and key-value lines into CSV tables while preserving full text in JSON.

Recommended PDF flow remains: local/default extraction first, then hybrid/OCR only when text/tables are missing.
