"""
Parquet generation utilities for production parser.
Adds Parquet output alongside CSV and JSON.
"""

import logging
from pathlib import Path
import pandas as pd

logger = logging.getLogger(__name__)

def generate_parquet_files(parsed_output: dict, csv_dir: Path, parquet_dir: Path, result: dict) -> list:
    """
    Generate Parquet files for all extracted tables.
    
    Args:
        parsed_output: Parsed output dict with tables
        csv_dir: Directory containing CSV files
        parquet_dir: Directory to save Parquet files
        result: Result dict to update
    
    Returns:
        List of generated Parquet file paths
    """
    parquet_files = []
    parquet_dir.mkdir(parents=True, exist_ok=True)
    
    tables = parsed_output.get("tables", [])
    
    for i, table in enumerate(tables, start=1):
        headers = table.get("headers", [])
        rows = table.get("rows", [])
        
        if not headers or not rows:
            logger.warning(f"Skipping Parquet generation for table {i}: no data")
            continue
        
        try:
            # Create DataFrame from rows
            df = pd.DataFrame(rows, columns=headers)
            
            # Generate filename from sheet_name
            sheet_name = table.get("sheet_name", f"Table_{i}")
            filename = f"{_safe_filename(sheet_name)}_table_{table.get('table_index', i)}.parquet"
            filepath = parquet_dir / filename
            
            # Write Parquet with snappy compression
            df.to_parquet(
                filepath,
                engine="pyarrow",
                compression="snappy",
                index=False,
            )
            
            logger.info(f"Generated Parquet: {filename} ({len(df)} rows, {len(df.columns)} columns)")
            parquet_files.append(str(filepath))
            
        except Exception as e:
            logger.error(f"Failed to generate Parquet for table {i}: {e}")
            continue
    
    return parquet_files


def _safe_filename(name: str) -> str:
    """Make a safe filename from arbitrary string."""
    import re
    safe = re.sub(r"[^a-zA-Z0-9_-]", "_", str(name))
    safe = re.sub(r"_+", "_", safe).strip("_")
    return safe or "table"


def create_parquet_zip(parquet_dir: Path, output_zip_path: Path):
    """Create ZIP archive of Parquet files."""
    import zipfile
    
    if not parquet_dir.exists():
        logger.warning(f"Parquet directory does not exist: {parquet_dir}")
        return None
    
    try:
        with zipfile.ZipFile(output_zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            for parquet_file in parquet_dir.glob('*.parquet'):
                zf.write(parquet_file, parquet_file.name)
        
        logger.info(f"Created Parquet ZIP: {output_zip_path.name}")
        return str(output_zip_path)
    
    except Exception as e:
        logger.error(f"Failed to create Parquet ZIP: {e}")
        return None
