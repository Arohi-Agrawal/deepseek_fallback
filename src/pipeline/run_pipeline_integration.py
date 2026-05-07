"""
Complete production pipeline integration with validation and fallback.

This script defines the enhanced run_pipeline function that:
1. Runs deterministic parsing
2. Detects document semantic type
3. Validates output with production rules
4. Triggers DeepSeek fallback if needed
5. Re-validates fallback output
6. Never accepts bad data

Add this to parser_pipeline.py imports and replace the run_pipeline function.
"""

import logging
from pathlib import Path

# Existing imports already in parser_pipeline.py:
# import json, re, csv, io, math, os, shutil, time, zipfile
# import pandas as pd
# from excel_pipeline import run_pipeline as run_excel_pipeline

# New imports to add:
# from production_validator import validate_parsed_output, should_accept_output
# from deepseek_fallback import run_deepseek_fallback_on_saved_result

logger = logging.getLogger(__name__)
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')


def run_pipeline_with_validation(
    input_file: str,
    output_dir: str,
    enable_qwen_fallback: bool = False,
    force_qwen: bool = False,
    quality_threshold: int = 85,
    ollama_url: str = 'http://localhost:11434/api/generate',
    qwen_model: str = 'qwen2.5-coder:3b',
    pdf_mode: str = 'auto',
    enable_deepseek_fallback: bool = True,
    deepseek_base_url: str = None,
    deepseek_api_key: str = None,
    deepseek_model: str = None,
) -> dict:
    """
    Production-grade pipeline with validation and fallback.
    
    Args:
        input_file: Path to input file
        output_dir: Output directory
        enable_qwen_fallback: Legacy (disabled)
        force_qwen: Legacy (disabled)
        quality_threshold: Minimum quality score (0-100)
        ollama_url: Legacy
        qwen_model: Legacy
        pdf_mode: 'auto', 'ocr', 'hybrid' for PDF parsing
        enable_deepseek_fallback: Enable DeepSeek fallback (True recommended)
        deepseek_base_url: Override LLM_BASE_URL env var
        deepseek_api_key: Override LLM_API_KEY env var
        deepseek_model: Override LLM_MODEL env var
    
    Returns:
        dict with all pipeline results, quality metrics, and fallback info
    """
    
    # Legacy Qwen/Ollama disabled for stability
    enable_qwen_fallback = False
    force_qwen = False
    
    src = Path(input_file)
    out = Path(output_dir)
    
    logger.info(f"Starting production pipeline: {src.name}")
    logger.info(f"Output directory: {out}")
    
    # STEP 0: Detect file type
    ftype = detect_file_type(src)
    logger.info(f"File type detected: {ftype}")
    
    # STEP 1: Run deterministic parsers
    if ftype == 'excel':
        logger.info("Using Excel pipeline")
        result = run_excel_pipeline(input_file, output_dir, enable_qwen_fallback, force_qwen, 
                                   quality_threshold, ollama_url, qwen_model)
        return result
    
    if ftype == 'archive':
        logger.info("Using Archive pipeline")
        return parse_archive_file(src, out, enable_qwen_fallback=enable_qwen_fallback, 
                                 force_qwen=force_qwen, quality_threshold=quality_threshold, 
                                 ollama_url=ollama_url, qwen_model=qwen_model, pdf_mode=pdf_mode)
    
    init_output_dirs(out)
    
    logger.info(f"Running {ftype} deterministic parser...")
    if ftype == 'csv':
        analysis, parsed_output, errors = parse_csv_file(src)
    elif ftype == 'txt':
        analysis, parsed_output, errors = parse_txt_file(src)
    elif ftype == 'mt940':
        analysis, parsed_output, errors = parse_mt940_file(src)
    elif ftype == 'docx':
        analysis, parsed_output, errors = parse_docx_file(src)
    elif ftype == 'pdf':
        analysis, parsed_output, errors = parse_pdf_file(src, out, pdf_mode=pdf_mode)
    else:
        raise ValueError(f'Unsupported or unknown file type: {src.suffix}')
    
    # STEP 2: Classify document semantic type
    raw_text = parsed_output.get('document_text', '')[:50000]
    doc_type, classification_conf = classify_document(raw_text, src.name, src.suffix)
    logger.info(f"Document classified as: {doc_type} (confidence: {classification_conf:.2f})")
    
    # STEP 3: Save initial deterministic output
    quality_report = build_quality_report(parsed_output, errors)
    result = save_common_outputs(parsed_output, analysis, errors, out, quality_report=quality_report)
    
    logger.info(f"Deterministic parse complete: {len(parsed_output.get('tables', []))} tables, "
               f"{quality_report.get('final_validation_errors', [])} validation errors")
    
    # STEP 4: Validate output with production rules
    logger.info("Running production validation...")
    validation_report = validate_parsed_output(
        parsed_output,
        source_type=parsed_output.get('tables', [{}])[0].get('source_type', 'unknown') if parsed_output.get('tables') else 'unknown',
        document_type=doc_type,
        file_type=ftype,
        raw_text=raw_text,
    )
    validation_report.document_type = doc_type
    validation_report.classification_confidence = classification_conf
    
    logger.info(f"Validation report: score={validation_report.final_score()}, "
               f"fallback_triggered={validation_report.fallback_triggered}, "
               f"manual_review_required={validation_report.manual_review_required}")
    
    # STEP 5: Check if output is acceptable
    if should_accept_output(validation_report, threshold=quality_threshold):
        logger.info(f"Output accepted! Score: {validation_report.final_score()}")
        
        # Enhance result with validation metadata
        result['validation_report'] = {
            'final_score': validation_report.final_score(),
            'accepted': True,
            'fallback_used': False,
            'document_type': doc_type,
            'classification_confidence': classification_conf,
            'tables_validated': [
                {
                    'sheet_name': t.sheet_name,
                    'table_index': t.table_index,
                    'is_valid': t.is_valid,
                    'score': t.score,
                    'errors': t.errors,
                    'warnings': t.warnings,
                }
                for t in validation_report.tables
            ],
        }
        return result
    
    # STEP 6: Fallback decision
    if not enable_deepseek_fallback:
        logger.warning("Output validation failed, but DeepSeek fallback disabled")
        result['validation_report'] = {
            'final_score': validation_report.final_score(),
            'accepted': False,
            'fallback_used': False,
            'fallback_attempted': False,
            'manual_review_required': True,
            'reason': 'Validation failed and fallback disabled',
            'document_type': doc_type,
            'classification_confidence': classification_conf,
        }
        return result
    
    logger.warning(f"Output validation failed: {validation_report.fallback_reason}. Attempting DeepSeek fallback...")
    
    # STEP 7: Run DeepSeek fallback
    try:
        fallback_result = run_deepseek_fallback_on_saved_result(
            input_file=str(src),
            output_dir=str(out),
            result=result,
            save_common_outputs=save_common_outputs,
            build_quality_report=build_quality_report,
            threshold=quality_threshold,
            force=False,
            base_url=deepseek_base_url,
            api_key=deepseek_api_key,
            model=deepseek_model,
            max_retries=2,
        )
        
        fallback_used = fallback_result.get('deepseek_used', False)
        fallback_attempted = fallback_result.get('deepseek_attempted', False)
        fallback_attempt_num = fallback_result.get('deepseek_attempt', 0)
        
        logger.info(f"DeepSeek fallback complete: attempted={fallback_attempted}, "
                   f"used={fallback_used}, attempt={fallback_attempt_num}")
        
        # STEP 8: Re-validate fallback output if used
        if fallback_used:
            fallback_parsed = json.loads(Path(fallback_result['parsed_output_json']).read_text(encoding='utf-8'))
            fallback_validation = validate_parsed_output(
                fallback_parsed,
                document_type=doc_type,
                file_type=ftype,
                raw_text=raw_text,
            )
            logger.info(f"Fallback validation: score={fallback_validation.final_score()}, "
                       f"accepted={should_accept_output(fallback_validation, quality_threshold)}")
            
            fallback_result['validation_report'] = {
                'final_score': fallback_validation.final_score(),
                'accepted': should_accept_output(fallback_result, quality_threshold),
                'fallback_used': True,
                'fallback_attempted': True,
                'fallback_attempt': fallback_attempt_num,
                'manual_review_required': fallback_result.get('manual_review_required', False),
                'document_type': doc_type,
                'classification_confidence': classification_conf,
                'tables_validated': [
                    {
                        'sheet_name': t.sheet_name,
                        'table_index': t.table_index,
                        'is_valid': t.is_valid,
                        'score': t.score,
                        'errors': t.errors,
                    }
                    for t in fallback_validation.tables
                ],
            }
        else:
            # Fallback attempted but failed
            fallback_result['validation_report'] = {
                'final_score': 0,
                'accepted': False,
                'fallback_used': False,
                'fallback_attempted': True,
                'manual_review_required': fallback_result.get('manual_review_required', True),
                'document_type': doc_type,
                'classification_confidence': classification_conf,
                'reason': fallback_result.get('reason_for_review', 'DeepSeek fallback exhausted'),
            }
        
        return fallback_result
    
    except Exception as e:
        logger.error(f"DeepSeek fallback failed with exception: {e}")
        result['validation_report'] = {
            'final_score': 0,
            'accepted': False,
            'fallback_used': False,
            'fallback_attempted': False,
            'fallback_error': str(e),
            'manual_review_required': True,
            'document_type': doc_type,
            'classification_confidence': classification_conf,
            'reason': f'Fallback exception: {str(e)[:100]}',
        }
        return result


# Update the run_pipeline function in parser_pipeline.py to call this version
# Or replace run_pipeline's implementation with run_pipeline_with_validation's logic above
