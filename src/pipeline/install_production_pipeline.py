from __future__ import annotations

from pathlib import Path
import textwrap

ROOT = Path.cwd()

PRODUCTION_VALIDATOR = r'''
from __future__ import annotations

import re
import math
from typing import Any


def _is_blank(v: Any) -> bool:
    if v is None:
        return True
    s = str(v).strip()
    return s == '' or s.lower() in {'nan', 'none', 'null'}


def _headers(table: dict) -> list[str]:
    rows = table.get('rows') or []
    h = table.get('headers') or []
    if not h and rows:
        h = list(rows[0].keys())
    return [str(x).strip() for x in h]


def _rows(table: dict) -> list[dict]:
    return table.get('rows') or []


def _blank_ratio(rows: list[dict], col: str) -> float:
    if not rows:
        return 1.0
    return sum(_is_blank(r.get(col)) for r in rows) / len(rows)


def _duplicate_ratio(rows: list[dict], headers: list[str], limit: int = 5000) -> float:
    if not rows or not headers:
        return 0.0
    sample = rows[:limit]
    keys = [tuple(str(r.get(h, '')).strip() for h in headers) for r in sample]
    if not keys:
        return 0.0
    return 1.0 - (len(set(keys)) / len(keys))


def _amount_like(v: Any) -> bool:
    s = str(v or '').strip()
    if not s or s == '-':
        return True
    return bool(re.fullmatch(r'[-+]?\(?\d{1,3}(?:,\d{2,3})*(?:\.\d+)?\)?|[-+]?\d+(?:\.\d+)?', s))


def _date_like(v: Any) -> bool:
    s = str(v or '').strip()
    return bool(re.search(r'\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b|\b\d{6}\b|\b\d{8}\b', s))


def score_table(table: dict) -> dict:
    rows = _rows(table)
    headers = _headers(table)
    stype = str(table.get('source_type') or '')
    sname = str(table.get('sheet_name') or '')
    score = 100
    reasons: list[str] = []

    if not rows:
        return {'score': 0, 'reasons': ['no rows'], 'needs_fallback': True}
    if not headers:
        return {'score': 0, 'reasons': ['no headers'], 'needs_fallback': True}

    lower_headers = [h.lower() for h in headers]
    generic_count = sum(h.startswith('col_') or h in {'', 'none', 'nan'} for h in lower_headers)
    if generic_count:
        penalty = 20 if generic_count < max(2, len(headers)//3) else 45
        score -= penalty
        reasons.append(f'{generic_count} generic headers')

    dup = _duplicate_ratio(rows, headers)
    if dup > 0.30:
        score -= 35
        reasons.append(f'high duplicate ratio {dup:.1%}')
    elif dup > 0.10:
        score -= 15
        reasons.append(f'duplicate rows detected {dup:.1%}')

    # Row explosion checks: only suspicious for text/csv generic extraction, not large real Excel ledgers.
    if len(rows) > 100000 and stype in {'txt', 'raw_text_backup'}:
        score -= 50
        reasons.append('row explosion detected')
    if len(rows) > 50000 and ('reconciliation' in stype or 'csv_hsbc' in stype):
        reasons.append('very large reconciliation table; totals/duplicates must be checked')
        score -= 10

    # Sparse columns.
    sparse_cols = [h for h in headers if _blank_ratio(rows, h) > 0.95]
    if len(sparse_cols) >= max(3, len(headers)//3):
        score -= 15
        reasons.append('many sparse columns')

    # Account Activities specific failure: description/category blank.
    if 'account_activit' in stype.lower() or 'account_activit' in sname.lower():
        desc_cols = [h for h in headers if 'description' in h.lower()]
        cat_cols = [h for h in headers if 'category' in h.lower()]
        amount_cols = [h for h in headers if 'amount' in h.lower()]
        if desc_cols and _blank_ratio(rows, desc_cols[0]) > 0.30:
            score -= 35
            reasons.append('description column mostly blank')
        if cat_cols and _blank_ratio(rows, cat_cols[0]) > 0.35:
            score -= 25
            reasons.append('category column mostly blank')
        if amount_cols:
            bad = sum(not _amount_like(r.get(amount_cols[0])) for r in rows[:1000])
            if bad > max(2, len(rows[:1000]) * 0.05):
                score -= 25
                reasons.append('amount column has non-amount values')

    # Merchant advice must be 11/12 columns, not HDFC 7 columns.
    if 'merchant' in stype.lower() or 'merchant' in sname.lower():
        expected = ['posting', 'txn', 'terminal', 'batch', 'seq', 'card', 'type', 'txn', 'com', 'vat', 'net']
        hits = sum(any(e in h.lower() for h in headers) for e in expected)
        if hits < 8:
            score -= 30
            reasons.append('merchant advice columns incomplete')

    # HDFC parser applied to merchant advice or non-HDFC.
    if 'hdfc' in stype.lower() or 'hdfc' in sname.lower():
        joined = ' '.join(' '.join(str(r.get(h, '')) for h in headers) for r in rows[:5]).lower()
        if 'merchant advice' in joined or 'national bank of bahrain' in joined or 'txn.amount' in joined:
            score -= 60
            reasons.append('wrong parser: merchant advice classified as HDFC')

    # MT940 should keep :61/:86 merged and enough columns.
    if stype == 'mt940' and len(headers) < 8:
        score -= 20
        reasons.append('mt940 columns incomplete')

    # EP706/EP705 block report sanity.
    if 'ep706' in sname.lower() or 'ep-706' in sname.lower() or stype == 'txt_ep706_business_block':
        if len(rows) > 100:
            score -= 45
            reasons.append('EP706 block report parsed as raw rows instead of transaction records')
    if 'ep705' in sname.lower() or 'ep-705' in sname.lower() or stype == 'txt_ep705_business_block':
        if len(headers) < 10:
            score -= 25
            reasons.append('EP705 block fields incomplete')

    # DOCX with images should not be accepted as 4 key-values.
    if stype == 'docx_text_key_value' and len(rows) <= 5:
        score -= 45
        reasons.append('docx likely contains screenshots/tables not extracted')

    score = max(0, min(100, score))
    return {'score': score, 'reasons': reasons, 'needs_fallback': score < 80}


def score_result(parsed_output: dict, validation_errors: list[str] | None = None) -> dict:
    validation_errors = validation_errors or []
    tables = parsed_output.get('tables') or []
    table_reports = []
    worst = 100
    needs_fallback = False
    for t in tables:
        r = score_table(t)
        worst = min(worst, r['score'])
        needs_fallback = needs_fallback or r['needs_fallback']
        table_reports.append({
            'sheet_name': t.get('sheet_name'),
            'table_index': t.get('table_index'),
            'row_count': len(t.get('rows') or []),
            'column_count': len(_headers(t)),
            'source_type': t.get('source_type'),
            'quality': {'score': r['score'], 'reasons': r['reasons']},
        })
    if not tables:
        worst = 0
        needs_fallback = True
    if validation_errors:
        worst = min(worst, 70)
        needs_fallback = True
    return {'tables': table_reports, 'final_validation_errors': validation_errors, 'overall_score': worst, 'needs_fallback': needs_fallback}
'''

DEEPSEEK_FALLBACK = r"""
from __future__ import annotations

import csv
import io
import json
import os
import re
import tempfile
import textwrap
from pathlib import Path
from typing import Any

import requests


def _env(name: str, default: str | None = None) -> str | None:
    return os.getenv(name) or default


def call_deepseek(messages: list[dict[str, str]], base_url: str | None = None, api_key: str | None = None, model: str | None = None) -> str:
    base_url = (base_url or _env('LLM_BASE_URL') or '').rstrip('/')
    api_key = api_key or _env('LLM_API_KEY')
    model = model or _env('LLM_MODEL', 'DeepSeek-R1-Distill-Qwen-7B-GGUF')
    if not base_url:
        raise RuntimeError('LLM_BASE_URL is not set. Example: https://your-unsloth-host/v1')
    if not api_key:
        raise RuntimeError('LLM_API_KEY is not set')
    url = f'{base_url}/chat/completions'
    resp = requests.post(
        url,
        headers={'Content-Type': 'application/json', 'Authorization': f'Bearer {api_key}'},
        json={'model': model, 'messages': messages, 'temperature': 0.1, 'top_p': 0.9},
        timeout=240,
    )
    resp.raise_for_status()
    data = resp.json()
    return data['choices'][0]['message']['content']


def _extract_json(text: str) -> Any:
    text = text.strip()
    text = re.sub(r'^```(?:json)?\s*', '', text)
    text = re.sub(r'\s*```$', '', text)
    try:
        return json.loads(text)
    except Exception:
        pass
    m = re.search(r'(\{.*\}|\[.*\])', text, re.S)
    if m:
        return json.loads(m.group(1))
    raise ValueError('Model did not return valid JSON')


def _read_raw_text(input_file: str, output_dir: str | None = None) -> str:
    p = Path(input_file)
    suf = p.suffix.lower()
    if suf in {'.txt', '.csv', '.940', '.mt940'}:
        return p.read_text(encoding='utf-8', errors='ignore')
    if suf in {'.pdf'}:
        try:
            from pypdf import PdfReader
            return '\n'.join(page.extract_text() or '' for page in PdfReader(str(p)).pages)
        except Exception:
            return ''
    if suf in {'.xlsx', '.xls', '.xlsm'}:
        try:
            import pandas as pd
            xs = pd.read_excel(p, sheet_name=None, dtype=str, header=None)
            blocks = []
            for name, df in xs.items():
                blocks.append(f'--- SHEET: {name} ---')
                blocks.append(df.head(500).to_csv(index=False, header=False))
            return '\n'.join(blocks)
        except Exception:
            return ''
    if output_dir:
        pj = Path(output_dir) / 'outputs' / 'parsed_output.json'
        if pj.exists():
            return pj.read_text(encoding='utf-8', errors='ignore')[:100000]
    return ''


def fallback_parse_to_tables(input_file: str, output_dir: str, reasons: list[str], base_url: str | None = None, api_key: str | None = None, model: str | None = None) -> list[dict[str, Any]]:
    raw = _read_raw_text(input_file, output_dir)
    if not raw.strip():
        raise RuntimeError('No raw text available for DeepSeek fallback')
    prompt = f'''
You are a production financial document parser. Convert the input into clean structured tables.
Return ONLY valid JSON in this exact shape:
{{
  "tables": [
    {{"sheet_name": "...", "source_type": "deepseek_fallback", "headers": ["..."], "rows": [{{"header": "value"}}]}}
  ],
  "summary": {{"metadata": {{}}}}
}}

Rules:
- Do not invent values.
- Preserve IDs/reference numbers as strings, never scientific notation.
- For statement/account tables: keep dates, descriptions, debit/credit/amount/balance correctly separated.
- For merchant advice: output transaction rows with PostingDate, Txn.Date, Terminal, Batch, Seq, Card No, Type, Txn.Amount, Com.Amount, Vat Amount, Net Amount, Cback Amount.
- For EP705/EP706 VisaNet: one row per transaction/voucher block, not one row per raw line.
- Remove duplicate rows and header/footer junk.
- Put non-tabular metadata in summary.metadata.

Parser failure reasons:
{json.dumps(reasons, ensure_ascii=False)}

INPUT:
{raw[:60000]}
'''
    content = call_deepseek([{'role': 'user', 'content': prompt}], base_url=base_url, api_key=api_key, model=model)
    data = _extract_json(content)
    tables = data.get('tables') if isinstance(data, dict) else data
    if not isinstance(tables, list):
        raise RuntimeError('DeepSeek JSON has no tables list')
    out_tables = []
    for i, t in enumerate(tables, start=1):
        rows = t.get('rows') or []
        headers = t.get('headers') or (list(rows[0].keys()) if rows else [])
        clean_rows = []
        for r in rows:
            if isinstance(r, dict):
                clean_rows.append({str(k): '' if v is None else str(v) for k, v in r.items()})
        if clean_rows:
            out_tables.append({
                'sheet_name': t.get('sheet_name') or f'DeepSeek_Table_{i}',
                'table_index': i,
                'headers': [str(h) for h in headers],
                'rows': clean_rows,
                'source_type': t.get('source_type') or 'deepseek_fallback',
            })
    if not out_tables:
        raise RuntimeError('DeepSeek produced no non-empty tables')
    return out_tables


def run_deepseek_fallback_on_saved_result(input_file: str, output_dir: str, result: dict, save_common_outputs, build_quality_report, threshold: int = 80, force: bool = False, base_url: str | None = None, api_key: str | None = None, model: str | None = None, max_retries: int = 2) -> dict:
    out = Path(output_dir)
    parsed_path = Path(result.get('parsed_output_json') or out / 'outputs' / 'parsed_output.json')
    validation_path = Path(result.get('validation_errors_json') or out / 'outputs' / 'validation_errors.json')
    if parsed_path.exists():
        parsed = json.loads(parsed_path.read_text(encoding='utf-8'))
    else:
        parsed = {'tables': [], 'summary_json': {}}
    validation_errors = []
    if validation_path.exists():
        try:
            validation_errors = json.loads(validation_path.read_text(encoding='utf-8'))
        except Exception:
            validation_errors = []
    q = build_quality_report(parsed, validation_errors)
    scores = [t.get('quality', {}).get('score', 0) for t in q.get('tables', [])]
    needs = force or not result.get('csv_files') or validation_errors or (scores and min(scores) < threshold) or not scores
    if not needs:
        result['deepseek_attempted'] = False
        result['deepseek_used'] = False
        return result
    reasons = []
    for t in q.get('tables', []):
        for r in t.get('quality', {}).get('reasons', []):
            reasons.append(f"{t.get('sheet_name')}: {r}")
    if validation_errors:
        reasons.extend(map(str, validation_errors))
    if not result.get('csv_files'):
        reasons.append('no csv generated')
    last_err = None
    for attempt in range(max_retries + 1):
        try:
            tables = fallback_parse_to_tables(input_file, output_dir, reasons, base_url=base_url, api_key=api_key, model=model)
            parsed['tables'] = tables
            parsed.setdefault('summary_json', {}).setdefault('fallback', {})['deepseek_used'] = True
            parsed['summary_json']['fallback']['reasons'] = reasons
            new_errors: list[str] = []
            # Save through existing writer to preserve your output contract.
            common = save_common_outputs(out, parsed, new_errors)
            result.update(common)
            result['deepseek_attempted'] = True
            result['deepseek_used'] = True
            result['deepseek_error'] = None
            return result
        except Exception as e:
            last_err = str(e)
            reasons.append(f'fallback attempt {attempt + 1} failed: {last_err}')
    # Do not silently claim success.
    result['deepseek_attempted'] = True
    result['deepseek_used'] = False
    result['deepseek_error'] = last_err
    q['deepseek_fallback'] = {'attempted': True, 'used': False, 'error': last_err, 'reasons': reasons}
    qp = Path(result.get('quality_report_json') or out / 'outputs' / 'quality_report.json')
    qp.parent.mkdir(parents=True, exist_ok=True)
    qp.write_text(json.dumps(q, indent=2, default=str), encoding='utf-8')
    return result
"""

PRODUCTION_OVERRIDES = r'''

# ============================================================================
# FINAL PRODUCTION OVERRIDES - installed by install_production_pipeline.py
# These overrides preserve existing good parsers and only rescue/validate weak cases.
# ============================================================================

try:
    import re as _prod_re
    import json as _prod_json
    import os as _prod_os
    from pathlib import Path as _ProdPath
except Exception:
    pass


def _prod_clean_amount(v):
    s = str(v or '').strip()
    s = s.replace('BD', '').replace('BHD', '').replace('₹', '').replace('$', '').replace('~', '').strip()
    s = _prod_re.sub(r'[^0-9,.-]', '', s)
    if s.startswith('.') and len(s) > 1 and s[1].isdigit():
        s = s[1:]
    return s


def parse_pdf_nbb_merchant_advice_text(doc_text: str):
    rows = []
    if not doc_text or 'Merchant Advice Transaction Details' not in doc_text or 'National Bank of Bahrain' not in doc_text:
        return rows
    line_re = _prod_re.compile(
        r'(?P<PostingDate>\d{1,2}/\d{1,2}/\d{4})\s+'
        r'(?P<TxnDate>\d{1,2}/\d{1,2}/\d{4})\s+'
        r'(?P<Terminal>\d+)\s+'
        r'(?P<Batch>\d+)\s+'
        r'(?P<Seq>\d+)\s+'
        r'(?P<CardNo>\S+x+\S+|\d{6,})\s+'
        r'(?P<Type>CR|DR)\s+'
        r'(?P<TxnAmount>[-+]?[\d,]+\.\d{3})\s+'
        r'(?P<ComAmount>[-+]?[\d,]+\.\d{3})\s+'
        r'(?P<VatAmount>[-+]?[\d,]+\.\d{3})\s+'
        r'(?P<NetAmount>[-+]?[\d,]+\.\d{3})\s+'
        r'(?P<CbackAmount>[-+]?[\d,]+\.\d{3})'
    )
    for line in doc_text.splitlines():
        m = line_re.search(line.strip())
        if not m:
            continue
        d = m.groupdict()
        rows.append({
            'PostingDate': d['PostingDate'],
            'Txn.Date': d['TxnDate'],
            'Terminal': d['Terminal'],
            'Batch': d['Batch'],
            'Seq#': d['Seq'],
            'Card No.': d['CardNo'],
            'Type': d['Type'],
            'Txn.Amount': _prod_clean_amount(d['TxnAmount']),
            'Com.Amount': _prod_clean_amount(d['ComAmount']),
            'Vat Amount': _prod_clean_amount(d['VatAmount']),
            'Net Amount': _prod_clean_amount(d['NetAmount']),
            'Cback Amount': _prod_clean_amount(d['CbackAmount']),
        })
    # de-dupe without losing true repeated transactions
    seen = set(); out = []
    for r in rows:
        key = tuple(r.items())
        if key not in seen:
            seen.add(key); out.append(r)
    return out


def parse_pdf_nbb_merchant_summary_text(doc_text: str):
    rows = []
    if 'Merchant Summary' not in doc_text:
        return rows
    for line in doc_text.splitlines():
        s = line.strip()
        m = _prod_re.match(r'^(Visa DCC|Master DCC|Visa|Master|Benefit|Maestro|Others|Sub-Total|Total)\s+(\d+)\s+([\d,]+\.\d{3})\s+([\d,]+\.\d{3})\s+([\d,]+\.\d{3})(?:\s+([\d,]+\.\d{3}))?', s)
        if m:
            rows.append({
                'Card Type': m.group(1), 'Count': m.group(2), 'Txn.Amount': m.group(3),
                'Com.Amount': m.group(4), 'Net Amount': m.group(5), 'Cback Amount': m.group(6) or '',
            })
    return rows


def parse_pdf_hdfc_statement_text(doc_text: str):  # final safe override
    rows = []
    if not doc_text or not isinstance(doc_text, str):
        return rows
    low = doc_text.lower()
    if any(x in low for x in ['merchant advice transaction details', 'national bank of bahrain', 'txn.amount', 'cback amount']):
        return []
    if not _prod_re.search(r'hdfc\s*bank|smart\s*statement|cheque/ref\s*no|transaction\s+details', doc_text, _prod_re.I):
        return []
    date_pat = r'(?:\d{1,2}/\d{1,2}/\d{4}|\d{1,2}-\d{1,2}-\d{4})'
    lines = [str(x).strip() for x in doc_text.splitlines() if str(x).strip()]
    current = None
    def flush():
        nonlocal current
        if current and current.get('Date') and current.get('Transaction Details'):
            rows.append(current)
        current = None
    for ln in lines:
        if _prod_re.search(r'VIEW\s+STATEMENT|STATEMENT\s+ANALYSIS|SmartBuy', ln, _prod_re.I):
            flush(); break
        if _prod_re.match(rf'^{date_pat}\b', ln):
            flush()
            m = _prod_re.match(rf'^({date_pat})\s+(.*)$', ln)
            if not m:
                continue
            tx_date = m.group(1); rest = m.group(2)
            dates = list(_prod_re.finditer(date_pat, rest))
            if not dates:
                continue
            vd = dates[-1].group(0)
            left = rest[:dates[-1].start()].strip()
            right = rest[dates[-1].end():].strip()
            amounts = _prod_re.findall(r'-|\d[\d,]*\.\d{2}|\d[\d,]*\.\d{1,3}', right)
            withdrawal = amounts[-3] if len(amounts) >= 3 else ''
            deposit = amounts[-2] if len(amounts) >= 2 else ''
            bal = amounts[-1] if amounts else ''
            toks = left.split()
            ref_idx = None
            for i in range(len(toks)-1, -1, -1):
                tok = _prod_re.sub(r'[^A-Za-z0-9_/-]', '', toks[i])
                if _prod_re.fullmatch(r'[A-Z0-9][A-Z0-9_/-]{5,}', tok) or _prod_re.fullmatch(r'\d{6,}', tok):
                    ref_idx = i; break
            if ref_idx is None:
                details, ref = left, ''
            else:
                details, ref = ' '.join(toks[:ref_idx]), toks[ref_idx]
            current = {'Date': tx_date, 'Transaction Details': details, 'Cheque/Ref No': ref, 'Value Date': vd, 'Withdrawal (₹)': withdrawal, 'Deposit (₹)': deposit, 'Closing Balance (₹)': bal}
        else:
            if current and not _prod_re.search(r'Date\s+Transaction|Cheque/Ref|Withdrawal|Deposit|Closing\s+Balance', ln, _prod_re.I):
                current['Transaction Details'] = (current.get('Transaction Details','') + ' ' + ln).strip()
    flush()
    return rows


def parse_txt_delimited_direct(text: str):
    if not text or '|' not in text:
        return []
    lines = [l.rstrip('\n') for l in text.splitlines() if l.strip()]
    if not lines or '|' not in lines[0]:
        return []
    headers = [h.strip() for h in lines[0].split('|')]
    if len(headers) < 3:
        return []
    rows = []
    for line in lines[1:]:
        parts = [p.strip() for p in line.split('|')]
        if len(parts) != len(headers):
            continue
        rows.append(dict(zip(headers, parts)))
    return rows


def parse_ep706_business_blocks(doc_text: str):
    if not doc_text or 'REPORT EP-706' not in doc_text:
        return []
    starts = [m.start() for m in _prod_re.finditer(r'(?:Original Credit|Credit Voucher) - Original\s+----\s+Required Data', doc_text)]
    rows = []
    fields = ['Acct Number & Extension','Acquirer Reference Nbr','Purchase Date','Destination Amount','Destination Currency Code','Authorization Code','Source Amount','Source Currency Code','Merchant Name','Merchant City','Merchant Country Code','Merchant Category Code','Card Acceptor ID','Terminal ID','Transaction Identifier','Authorized Amount','Auth Currency Cd','Interchange Fee Amount','Interchange Fee Sign','Product Id','PAN Token']
    for idx, start in enumerate(starts):
        end = starts[idx+1] if idx+1 < len(starts) else len(doc_text)
        block = doc_text[start:end]
        rec = {'record_type': 'EP706 Credit Voucher'}
        for f in fields:
            m = _prod_re.search(_prod_re.escape(f) + r'\s+([^\n]{1,60}?)(?=\s{2,}[A-Z][A-Za-z/& .#-]{2,}|\n|$)', block)
            rec[f] = m.group(1).strip() if m else ''
        if any(rec.get(k) for k in ['Acct Number & Extension','Acquirer Reference Nbr','Transaction Identifier']):
            rows.append(rec)
    return rows


def parse_pdf_text_fallback_tables(doc_text: str):  # final router override
    tables = []
    if not doc_text or len(str(doc_text).strip()) < 20:
        return tables
    low = doc_text.lower()

    # 1. EWA bill: keep existing stronger parser if present.
    if 'invoice no.' in low and ('ewa' in low or 'electricity' in low or 'water' in low):
        try:
            ewa_tables = _final_parse_ewa_bill_tables(doc_text)
            if ewa_tables:
                return ewa_tables
        except Exception:
            pass

    # 2. NBB Merchant Advice before any bank-statement parser.
    if 'merchant advice transaction details' in low and 'national bank of bahrain' in low:
        tx = parse_pdf_nbb_merchant_advice_text(doc_text)
        if tx:
            tables.append({'sheet_name': 'PDF_NBB_Merchant_Advice_Transactions', 'table_index': 1, 'headers': list(tx[0].keys()), 'rows': tx, 'source_type': 'pdf_merchant_advice_nbb_transactions'})
        sm = parse_pdf_nbb_merchant_summary_text(doc_text)
        if sm:
            tables.append({'sheet_name': 'PDF_NBB_Merchant_Advice_Summary', 'table_index': len(tables)+1, 'headers': list(sm[0].keys()), 'rows': sm, 'source_type': 'pdf_merchant_advice_nbb_summary'})
        if tables:
            return tables

    # 3. HDFC only if actual HDFC markers.
    hdfc_rows = parse_pdf_hdfc_statement_text(doc_text)
    if hdfc_rows:
        return [{'sheet_name': 'PDF_HDFC_Statement', 'table_index': 1, 'headers': list(hdfc_rows[0].keys()), 'rows': hdfc_rows, 'source_type': 'pdf_ocr_hdfc_statement'}]

    # 4. Keep existing deterministic parsers for formats that were good.
    try:
        if 'Date Counterparty Description Category Amount' in doc_text or ('Counterparty' in doc_text and 'Category' in doc_text and 'Amount' in doc_text):
            rows = parse_pdf_account_activity_text(doc_text)
            if rows:
                tables.append({'sheet_name': 'PDF_Account_Activities', 'table_index': len(tables)+1, 'headers': list(rows[0].keys()), 'rows': rows, 'source_type': 'pdf_text_account_activity'})
        if ('Transaction Details' in doc_text and 'Money Out' in doc_text and 'Ledger Balance' in doc_text) or 'Bank Reference Number' in doc_text:
            rows = parse_pdf_account_transaction_history_text(doc_text)
            if rows:
                tables.append({'sheet_name': 'PDF_Account_Transaction_History', 'table_index': len(tables)+1, 'headers': list(rows[0].keys()), 'rows': rows, 'source_type': 'pdf_text_account_transaction_history'})
        if ('Value date' in doc_text or 'Value Date' in doc_text or 'BNI' in doc_text or 'SICO' in doc_text) and ('Balance' in doc_text or 'Description' in doc_text):
            rows = parse_pdf_bni_sico_text(doc_text)
            if rows:
                tables.append({'sheet_name': 'PDF_BNI_SICO_Statement', 'table_index': len(tables)+1, 'headers': list(rows[0].keys()), 'rows': rows, 'source_type': 'pdf_ocr_bni_sico_statement'})
        if 'MT 940 Customer Statement Message' in doc_text and 'MT 940 Format Specifications' in doc_text:
            rows = parse_pdf_mt940_guideline_text(doc_text)
            if rows:
                tables.append({'sheet_name': 'PDF_MT940_Format_Specification', 'table_index': len(tables)+1, 'headers': list(rows[0].keys()), 'rows': rows, 'source_type': 'pdf_text_mt940_guideline'})
    except Exception:
        pass
    return tables


# Quality report override: real scoring; does not change good outputs.
def build_quality_report(parsed_output: dict, validation_errors: list[str]):
    try:
        from .production_validator import score_result
        return score_result(parsed_output, validation_errors)
    except Exception:
        # fallback to simple report if validator import fails
        tables = []
        for t in parsed_output.get('tables', []):
            rows = t.get('rows') or []
            headers = t.get('headers') or (list(rows[0].keys()) if rows else [])
            tables.append({'sheet_name': t.get('sheet_name'), 'table_index': t.get('table_index'), 'row_count': len(rows), 'column_count': len(headers), 'quality': {'score': 80 if rows else 0, 'reasons': [] if rows else ['no rows']}, 'source_type': t.get('source_type')})
        return {'tables': tables, 'final_validation_errors': validation_errors}


_PROD_PREVIOUS_RUN_PIPELINE = run_pipeline


def run_pipeline(input_file: str, output_dir: str, enable_qwen_fallback: bool = False, force_qwen: bool = False, quality_threshold: int = 80, ollama_url: str = '', qwen_model: str = 'DeepSeek-R1-Distill-Qwen-7B-GGUF', pdf_mode: str = 'auto'):
    result = _PROD_PREVIOUS_RUN_PIPELINE(input_file=input_file, output_dir=output_dir, enable_qwen_fallback=enable_qwen_fallback, force_qwen=force_qwen, quality_threshold=quality_threshold, ollama_url=ollama_url, qwen_model=qwen_model, pdf_mode=pdf_mode)
    try:
        parsed_path = _ProdPath(result.get('parsed_output_json', ''))
        validation_path = _ProdPath(result.get('validation_errors_json', ''))
        quality_path = _ProdPath(result.get('quality_report_json', ''))
        parsed = _prod_json.loads(parsed_path.read_text(encoding='utf-8')) if parsed_path.exists() else {'tables': []}
        validation_errors = _prod_json.loads(validation_path.read_text(encoding='utf-8')) if validation_path.exists() else []
        q = build_quality_report(parsed, validation_errors)
        quality_path.parent.mkdir(parents=True, exist_ok=True)
        quality_path.write_text(_prod_json.dumps(q, indent=2, default=str), encoding='utf-8')
        result['quality_report_json'] = str(quality_path)
        result['production_score'] = q.get('overall_score')
        result['production_needs_fallback'] = q.get('needs_fallback')
        needs_fallback = bool(force_qwen or q.get('needs_fallback') or not result.get('csv_files'))
        if enable_qwen_fallback and needs_fallback:
            try:
                from .deepseek_fallback import run_deepseek_fallback_on_saved_result
                result = run_deepseek_fallback_on_saved_result(input_file=input_file, output_dir=output_dir, result=result, save_common_outputs=save_common_outputs, build_quality_report=build_quality_report, threshold=quality_threshold, force=True, base_url=ollama_url or _prod_os.getenv('LLM_BASE_URL'), api_key=_prod_os.getenv('LLM_API_KEY'), model=qwen_model or _prod_os.getenv('LLM_MODEL'), max_retries=2)
            except Exception as e:
                result['deepseek_attempted'] = True
                result['deepseek_used'] = False
                result['deepseek_error'] = str(e)
                q['deepseek_fallback'] = {'attempted': True, 'used': False, 'error': str(e)}
                quality_path.write_text(_prod_json.dumps(q, indent=2, default=str), encoding='utf-8')
    except Exception as e:
        result['production_guardrail_error'] = str(e)
    return result
'''

APPEND_MARKER = '# FINAL PRODUCTION OVERRIDES - installed by install_production_pipeline.py'


def write_file(path: Path, content: str):
    path.write_text(textwrap.dedent(content).lstrip(), encoding='utf-8')
    print(f'Wrote {path}')


def patch_parser_pipeline(path: Path):
    if not path.exists():
        raise FileNotFoundError(f'{path} not found. Run this installer in your project folder.')
    text = path.read_text(encoding='utf-8', errors='ignore')
    if APPEND_MARKER in text:
        text = text[:text.index(APPEND_MARKER) - 3].rstrip() + '\n'
    path.write_text(text.rstrip() + '\n' + PRODUCTION_OVERRIDES, encoding='utf-8')
    print(f'Patched {path}')


def patch_requirements(path: Path):
    req = path.read_text(encoding='utf-8', errors='ignore').splitlines() if path.exists() else []
    needed = ['requests', 'pandas', 'openpyxl', 'pypdf', 'streamlit']
    lower = {x.strip().lower().split('==')[0] for x in req if x.strip()}
    for n in needed:
        if n not in lower:
            req.append(n)
    path.write_text('\n'.join(req).strip() + '\n', encoding='utf-8')
    print(f'Updated {path}')


def main():
    write_file(ROOT / 'production_validator.py', PRODUCTION_VALIDATOR)
    write_file(ROOT / 'deepseek_fallback.py', DEEPSEEK_FALLBACK)
    patch_parser_pipeline(ROOT / 'parser_pipeline.py')
    patch_requirements(ROOT / 'requirements.txt')
    print('\nDONE. Restart Streamlit after running this installer.')


if __name__ == '__main__':
    main()
