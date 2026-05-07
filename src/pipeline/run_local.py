import json
import os
from src.pipeline.parser_pipeline import run_pipeline

# Set these in terminal before running, or uncomment and fill here:
# os.environ["LLM_BASE_URL"] = "https://YOUR_UNSLOTH_HOST/v1"
# os.environ["LLM_API_KEY"] = "YOUR_KEY"
# os.environ["LLM_MODEL"] = "DeepSeek-R1-Distill-Qwen-7B-GGUF"

INPUT_FILE = r"test_files/sample.xlsx"
OUTPUT_DIR = r"outputs/local_run"

result = run_pipeline(
    input_file=INPUT_FILE,
    output_dir=OUTPUT_DIR,
    enable_qwen_fallback=True,   # kept name for compatibility; now means DeepSeek fallback
    force_qwen=False,            # set True only for fallback testing
    quality_threshold=80,
    ollama_url=os.getenv("LLM_BASE_URL", ""),
    qwen_model=os.getenv("LLM_MODEL", "DeepSeek-R1-Distill-Qwen-7B-GGUF"),
    pdf_mode="auto",
)

print(json.dumps(result, indent=2))
