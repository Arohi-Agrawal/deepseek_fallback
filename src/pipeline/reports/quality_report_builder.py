"""
Enhanced quality report builder with validation metadata.
"""

import logging
from datetime import datetime
from typing import Any, Dict, List, Optional

logger = logging.getLogger(__name__)


def build_enhanced_quality_report(
    parsed_output: Dict[str, Any],
    validation_errors: List[str],
    validation_report: Optional[Any] = None,
    document_type: str = "unknown",
    classification_confidence: float = 0.0,
    parser_used: str = "deterministic",
    fallback_attempted: bool = False,
    fallback_used: bool = False,
    fallback_error: Optional[str] = None,
    fallback_attempt: int = 0,
) -> Dict[str, Any]:
    """
    Build comprehensive quality report with validation and fallback metadata.
    
    Args:
        parsed_output: Parsed output dict with tables
        validation_errors: List of validation error strings
        validation_report: ValidationReport object from production_validator
        document_type: Detected document type
        classification_confidence: Classification confidence score
        parser_used: Which parser was used
        fallback_attempted: Whether fallback was attempted
        fallback_used: Whether fallback output was accepted
        fallback_error: Any fallback error message
        fallback_attempt: Fallback attempt number
    
    Returns:
        Quality report dict
    """
    
    tables = []
    for t in parsed_output.get('tables', []):
        rows = t.get('rows', []) or []
        headers = t.get('headers', []) or (list(rows[0].keys()) if rows else [])
        score = 100
        reasons = []
        
        if not rows:
            score -= 45
            reasons.append('no rows')
        
        if not headers:
            score -= 35
            reasons.append('no headers')
        
        if headers:
            generic = sum(1 for h in headers if str(h).lower().startswith('col_') or str(h).strip() == '')
            if generic >= max(2, len(headers)//2):
                score -= 25
                reasons.append('many generic headers')
            
            if len(headers) > 40:
                score -= 20
                reasons.append('very wide table; possible column explosion')
            elif len(headers) > 25:
                score -= 10
                reasons.append('wide table; check column normalization')
        
        if rows and headers:
            non_empty_counts = {h: 0 for h in headers}
            for r in rows:
                for h in headers:
                    if r.get(h) not in (None, ''):
                        non_empty_counts[h] += 1
            
            sparse = [h for h, c in non_empty_counts.items() if c <= max(1, len(rows)//100)]
            if len(sparse) >= max(3, len(headers)//3):
                score -= 15
                reasons.append('many sparse columns')
            
            sample = rows[:2000]
            keys = [tuple(str(r.get(h, '')) for h in headers) for r in sample]
            if keys:
                dup_ratio = 1 - (len(set(keys)) / len(keys))
                if dup_ratio > 0.10:
                    score -= 10
                    reasons.append('duplicate rows detected')
        
        if validation_errors:
            score -= min(25, 5 * len(validation_errors))
            reasons.append('validation warnings/errors present')
        
        # Get validation details for this table if available
        table_validation = None
        if validation_report and validation_report.tables:
            sheet_name = t.get('sheet_name')
            table_idx = t.get('table_index')
            for tv in validation_report.tables:
                if tv.sheet_name == sheet_name and tv.table_index == table_idx:
                    table_validation = tv
                    break
        
        tables.append({
            'sheet_name': t.get('sheet_name'),
            'table_index': t.get('table_index'),
            'row_count': len(rows),
            'column_count': len(headers),
            'quality': {
                'score': max(0, score),
                'reasons': reasons,
            },
            'source_type': t.get('source_type'),
            'validation_score': table_validation.score if table_validation else score,
            'validation_errors': (table_validation.errors if table_validation else [])[:3],
            'validation_warnings': (table_validation.warnings if table_validation else [])[:3],
        })
    
    # Calculate final score
    if validation_report:
        final_score = validation_report.final_score()
    elif tables:
        final_score = int(sum(t['validation_score'] for t in tables) / len(tables))
    else:
        final_score = 0
    
    report = {
        'timestamp': datetime.utcnow().isoformat() + 'Z',
        'final_score': final_score,
        'accepted': final_score >= 85,  # Configurable threshold would be better
        'manual_review_required': not (final_score >= 80) or any(e for e in validation_errors),
        'document_type': document_type,
        'classification_confidence': round(classification_confidence, 3),
        'parser_used': parser_used,
        'fallback_attempted': fallback_attempted,
        'fallback_used': fallback_used,
        'fallback_attempt_number': fallback_attempt if fallback_attempted else 0,
        'fallback_error': fallback_error,
        'tables': tables,
        'final_validation_errors': validation_errors,
        'validation_summary': {
            'total_errors': len(validation_errors),
            'total_tables': len(tables),
            'tables_with_errors': sum(1 for t in tables if t.get('validation_errors')),
        },
    }
    
    return report
