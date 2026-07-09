import re
import json
import zipfile
from io import BytesIO
from html import escape
from pathlib import Path
from collections import Counter, defaultdict

import pandas as pd
import streamlit as st
try:
    from openai import OpenAI
except Exception:
    OpenAI = None
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


WF_KEYWORDS = {
    'IF', 'THEN', 'ELSE', 'AND', 'OR', 'NOT', 'EQ', 'NE', 'GT', 'LT', 'GE', 'LE',
    'CONTAINS', 'MISSING', 'LIKE', 'IN', 'IS', 'END', 'DEFINE', 'FILE', 'TABLE',
    'SUM', 'BY', 'WHERE', 'ON', 'COMPUTE', 'PRINT', 'LIST', 'JOIN', 'TO', 'UNIQUE',
    'AS', 'SET', 'DEFAULT', 'INCLUDE', 'FORMAT', 'NOPRINT', 'SUMMARIZE',
    'COLUMN', 'TOTAL', 'PAGE', 'NUM', 'OFF', 'STYLE', 'ENDSTYLE', 'PCHOLD',
    'HTMLCSS', 'UNITS', 'PAGESIZE', 'LEFTMARGIN', 'RIGHTMARGIN', 'TOPMARGIN',
    'BOTTOMMARGIN', 'SQUEEZE', 'ORIENTATION', 'PORTRAIT', 'LANDSCAPE', 'FONT',
    'SIZE', 'BOLD', 'ITALIC', 'NORMAL', 'COLOR', 'BACKCOLOR', 'BORDER', 'JUSTIFY',
    'CENTER', 'LEFT', 'RIGHT', 'WIDTH', 'LINE', 'OBJECT', 'TEXT', 'FIELD', 'ITEM',
    'TYPE', 'REPORT', 'TITLE', 'HEADING', 'FOOTING', 'SUBHEAD', 'SUBFOOT',
    'SUBTOTAL', 'GRANDTOTAL', 'ACROSSVALUE', 'ACROSSTITLE', 'TABHEADING',
    'TABFOOTING', 'SILVER', 'RGB', 'LIGHT',
    'MATCH', 'RUN', 'AFTER', 'MORE', 'OLD', 'NEW', 'HOLD', 'PCHOLD',
    'EDIT', 'LAST', 'DECODE', 'SUBSTR', 'TRIM', 'UPCASE', 'LOWCASE', 'LJUST',
    'RJUST', 'CONCAT', 'DATE', 'DMY', 'MDY', 'YMD', 'HDATE', 'TODAY',
    'DATEDIF', 'DATEADD', 'MIN', 'MAX', 'AVE', 'AVG', 'CNT', 'DST', 'FST', 'LST',
}

THIN = Side(style='thin', color='CCCCCC')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP_TOP = Alignment(wrap_text=True, vertical='top')

COLORS = {
    'header': ('1F4E79', 'FFFFFF'),
    'source': ('DDEBF7', '000000'),
    'define': ('E2EFDA', '000000'),
    'compute': ('FFF2CC', '000000'),
    'by_real': ('EBF3FB', '000000'),
    'by_calc': ('F4ECFA', '000000'),
    'grp_a': ('FFE699', '7B5B00'),
    'grp_b': ('C6EFCE', '276221'),
    'grp_c': ('DAEEF3', '17375E'),
    'grp_d': ('F2DCDB', '833C00'),
    'unique': ('F2F2F2', '7F7F7F'),
    'unparsed': ('EDEDED', 'AAAAAA'),
    's2_yes': ('FFE699', '7B5B00'),
    's2_no': ('F2F2F2', '7F7F7F'),
}

GROUP_COLOR_CYCLE = ['grp_a', 'grp_b', 'grp_c', 'grp_d']
FAST_DATA_FORMATTING = True
EXCEL_CELL_LIMIT = 32767
CLOUD_SAFE_WORKBOOK = True

FIELD_TYPE_COLORS = {
    'Source Field (DB Column)': COLORS['source'],
    'Calculated - DEFINE': COLORS['define'],
    'Calculated - COMPUTE': COLORS['compute'],
    'BY Field (Real)': COLORS['by_real'],
    'BY Field (Calculated)': COLORS['by_calc'],
}

FIELD_INVENTORY_HEADERS = [
    'File Path', 'File Name', 'Source Table', 'File Def', 'Fields Used',
    'Field Origin', 'Field Role', 'Formula Used', 'Raw Fields Used',
    'Result Datatype', 'Formula Source', 'Is Field Shown In Report',
    'Output Type',
]
FIELD_INVENTORY_WIDTHS = [42, 30, 28, 55, 32, 18, 24, 70, 40, 18, 18, 24, 38]

DUPLICATE_ANALYSIS_HEADERS = [
    'Duplicate Category', 'Group ID', 'Group Size', 'File Path', 'File Name',
    'Source Tables', 'Field Count', 'Exact Match Files', 'Near Match Files',
    'Same Data Source Files', 'Best Field Similarity', 'Difference Summary',
]
DUPLICATE_ANALYSIS_WIDTHS = [22, 16, 14, 42, 30, 60, 14, 55, 55, 55, 20, 70]

RESOURCE_ANALYZER_HEADERS = ['Resource Analyzer Program', 'Matched FEX File']
RESOURCE_ANALYZER_WIDTHS = [55, 55]

FINAL_SUMMARY_HEADERS = ['Metric', 'Count']
FINAL_SUMMARY_WIDTHS = [48, 38]

FILTER_PARAM_HEADERS = [
    'File Path', 'File Name', 'Filter Type', 'Expression', 'Parameter',
    'Fields Used',
]

FILTER_PARAM_WIDTHS = [42, 30, 16, 80, 35, 40]

FORMULA_MAPPING_HEADERS = [
    'File Path', 'File Name', 'Formula Source', 'Field Name',
    'Result Datatype', 'Formula Type', 'Raw WebFOCUS Formula',
    'Raw Columns Used', 'Parameters',
]

FORMULA_MAPPING_WIDTHS = [42, 30, 18, 28, 18, 22, 80, 40, 35]

JOIN_MATCH_HEADERS = [
    'File Path', 'File Name', 'Mapping Type', 'From Table', 'From Key',
    'To Table', 'To Key', 'WebFOCUS Join Mode',
    'Output HOLD', 'Raw WebFOCUS Statement',
]

JOIN_MATCH_WIDTHS = [42, 30, 18, 28, 32, 28, 32, 24, 24, 90]

VALIDATION_CHECKLIST_HEADERS = [
    'File Name', 'Check Category', 'Validation Check', 'Trigger Rule',
]
VALIDATION_CHECKLIST_WIDTHS = [30, 26, 90, 36]

def _fill(bg):
    return PatternFill('solid', start_color=bg)


def _font(fg, bold=False):
    return Font(name='Arial', size=9, color=fg, bold=bold)


def _excel_safe_value(val):
    if isinstance(val, str) and len(val) > EXCEL_CELL_LIMIT:
        return val[:EXCEL_CELL_LIMIT - 20] + ' ... [truncated]'

    return val


def _write_cell(ws, row, col, val, bg='FFFFFF', fg='000000', bold=False):
    c = ws.cell(row=row, column=col, value=_excel_safe_value(val))

    if FAST_DATA_FORMATTING and row > 1:
        if bold:
            c.font = _font(fg, bold)
        c.alignment = WRAP_TOP
        return

    c.fill = _fill(bg)
    c.font = _font(fg, bold)
    c.alignment = WRAP_TOP
    c.border = BORDER


def setup_sheet(ws, headers, widths):
    hbg, hfg = COLORS['header']

    for col, (h, w) in enumerate(zip(headers, widths), 1):
        _write_cell(ws, 1, col, h, hbg, hfg, bold=True)
        ws.column_dimensions[get_column_letter(col)].width = w

    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"


def blank_llm_translation(status='Not requested'):
    return {
        'suggested_power_bi_type': '',
        'suggested_power_bi_expression_action': '',
        'llm_notes': '',
        'needs_manual_review': 'Yes' if status != 'Not requested' else '',
        'review_reason': status,
        'confidence': '',
    }


def get_openai_client():
    if OpenAI is None:
        return None

    api_key = st.secrets.get('OPENAI_API_KEY', '')
    if not api_key or api_key == 'paste_your_openai_api_key_here':
        return None

    return OpenAI(api_key=api_key)


def parse_llm_json(text):
    text = (text or '').strip()
    if not text:
        return {}

    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass

    match = re.search(r'\{.*\}', text, flags=re.DOTALL)
    if match:
        try:
            return json.loads(match.group(0))
        except json.JSONDecodeError:
            return {}

    return {}


def normalize_llm_text(value):
    if isinstance(value, list):
        return '\n\n'.join(str(item).strip() for item in value if str(item).strip())
    if isinstance(value, dict):
        return json.dumps(value, indent=2)
    return str(value or '').strip()


def translate_expression_with_llm(client, model, expression_type, expression, context):
    if not expression:
        return blank_llm_translation('No raw expression to translate')

    cache_key = (model, expression_type, expression, context)
    cache = st.session_state.setdefault('llm_translation_cache', {})
    if cache_key in cache:
        return cache[cache_key]

    prompt = f"""
You translate WebFOCUS migration logic into Power BI guidance.

Return only valid JSON with these exact keys:
suggested_power_bi_type
suggested_power_bi_expression_action
llm_notes
needs_manual_review
review_reason
confidence

Rules:
- The value for suggested_power_bi_expression_action must be one plain multiline string.
- Do not return suggested_power_bi_expression_action as a JSON array, Python list, bullet list, or numbered list.
- If there are multiple calculated columns, format them in one multiline string like:
  PROFIT =
  SALES[SALES_AMOUNT] - SALES[COST_AMOUNT]

  SALES_LABEL =
  SALES[REGION] & " - " & SALES[PRODUCT_CATEGORY]
- Prefer DAX calculated column for row-level DEFINE/COMPUTE logic.
- Prefer DAX measure only when aggregation context is clearly needed.
- Prefer Power Query M for source shaping, filters before load, joins, merges, and cleanup.
- For JOIN or MATCH, explain the likely Power Query merge or Power BI relationship approach.
- For filters and joins, the suggested output may be an action, not a formula.
- Keep table and column names as placeholders when the exact Power BI model name is unknown.
- Be honest about uncertainty. The result is a migration suggestion, not final production code.
- Set needs_manual_review to "Yes".
- Set confidence to High, Medium, or Low.

Expression type: {expression_type}
Context: {context}
Raw WebFOCUS expression:
{expression}
""".strip()

    try:
        response = client.responses.create(
            model=model,
            input=prompt,
            temperature=0.1,
        )
        data = parse_llm_json(response.output_text)
        result = {
            'suggested_power_bi_type': normalize_llm_text(data.get('suggested_power_bi_type', '')),
            'suggested_power_bi_expression_action': normalize_llm_text(data.get('suggested_power_bi_expression_action', '')),
            'llm_notes': normalize_llm_text(data.get('llm_notes', '')),
            'needs_manual_review': normalize_llm_text(data.get('needs_manual_review', 'Yes')) or 'Yes',
            'review_reason': normalize_llm_text(data.get('review_reason', '')) or 'Review before using in Power BI.',
            'confidence': normalize_llm_text(data.get('confidence', '')),
        }
    except Exception as e:
        result = blank_llm_translation(f'LLM error: {e}')

    cache[cache_key] = result
    return result


def add_llm_fields(item, translation):
    item.update(translation)


def apply_llm_translations(parsed_results, llm_options):
    if not llm_options or not llm_options.get('enabled'):
        return

    client = get_openai_client()
    if client is None:
        st.warning("LLM translation is enabled, but OpenAI is not configured. Check .streamlit/secrets.toml and requirements.txt.")
        return

    model = llm_options.get('model') or 'gpt-5.4-mini'
    max_rows = int(llm_options.get('max_rows') or 200)
    translated_count = 0

    progress = st.progress(0)
    status = st.empty()
    status.text("Translating raw expressions with LLM...")

    candidates = []
    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue

        if llm_options.get('formulas'):
            for item in parsed['formula_mapping']:
                candidates.append((
                    item,
                    item.get('formula', ''),
                    item.get('formula_source', 'FORMULA'),
                    f"File={fex_name}; Field={item.get('field', '')}; Source={item.get('formula_source', '')}; Datatype={item.get('format', '')}",
                ))

        if llm_options.get('filters'):
            for item in parsed['filter_parameter_mapping']:
                candidates.append((
                    item,
                    item.get('expression', ''),
                    item.get('type', 'FILTER'),
                    f"File={fex_name}; Parameters={', '.join(item.get('parameters', []))}; Fields={', '.join(item.get('fields', []))}",
                ))

    total = min(len(candidates), max_rows)
    for idx, (item, expression, expression_type, context) in enumerate(candidates[:max_rows], start=1):
        translation = translate_expression_with_llm(client, model, expression_type, expression, context)
        add_llm_fields(item, translation)
        translated_count += 1
        progress.progress(idx / total if total else 1.0)

    if len(candidates) > max_rows:
        skipped = len(candidates) - max_rows
        skipped_message = f"Skipped by LLM row limit. Increase the limit to translate the remaining {skipped} rows."
        for item, _, _, _ in candidates[max_rows:]:
            add_llm_fields(item, blank_llm_translation(skipped_message))

    progress.progress(1.0)
    status.text(f"LLM translation complete for {translated_count} row(s).")


def _numeric_measure_candidates(field_df):
    """Reuses the same value-field heuristic as the rule-based DAX inspector,
    so the AI payload and the rule-based fallback stay consistent."""
    candidates = []
    if field_df is None or field_df.empty:
        return candidates
    value_words = r'ORDER_VALUE|DOLLARS?_ORDERED|DOLLARS?_INVOICED|POUNDS?_ORDERED|POUNDS?_INVOICED|QTY|QUANTITY|RUN_HRS|DELAY_HRS|AMOUNT|COST|SALES|PRICE|COUNT|TOTAL'
    helper_words = r'DATE|DAY|OFFSET|RANK|SEQ|SEQUENCE|KEY|CODE|STATUS|FLAG|YEAR|MONTH|WEEK'
    field_col = 'Fields Used'
    if field_col not in field_df.columns:
        return candidates
    for field in field_df[field_col].dropna().astype(str).unique():
        if re.search(value_words, field, re.IGNORECASE) and not re.search(helper_words, field, re.IGNORECASE):
            candidates.append(field)
    return list(dict.fromkeys(candidates))[:15]


def _sequential_logic_candidates(formula_df):
    """Detects DEFINE/COMPUTE formulas that use WebFOCUS's LAST function —
    these are row-order-dependent running totals/cumulative counts (e.g. a
    MACHCNT-style field) and cannot be safely rebuilt as a plain SUM/COUNT
    DAX measure. They need an Index + running-sum pattern in Power Query or
    a window-function DAX measure instead, so they get flagged separately
    rather than silently lumped in with ordinary numeric measures."""
    candidates = []
    if formula_df is None or formula_df.empty or 'Raw WebFOCUS Formula' not in formula_df.columns:
        return candidates
    seen = set()
    for _, row in formula_df.iterrows():
        formula = str(row.get('Raw WebFOCUS Formula', ''))
        if re.search(r'\bLAST\b', formula, re.IGNORECASE):
            field = str(row.get('Field Name', ''))
            key = (field, formula[:200])
            if key in seen:
                continue
            seen.add(key)
            candidates.append({'field': field, 'formula': formula[:300]})
    return candidates[:10]


def build_ai_build_plan_payload(report_row, source_df, lineage_df, join_df, filter_df, formula_df, mapping_df, final_df, field_df, drilldown_df=None, conditional_formatting_df=None):
    """Builds a small, deduplicated JSON-ready summary of one report to send to
    the LLM. Deliberately avoids sending raw .fex text or every individual
    formula/filter row — only distinct table/field names, grouped counts, and
    the few genuinely high-risk items (MATCH FILE, JOIN TO ALL, oversized
    mapping tables) get full detail. This keeps the request to a few hundred
    tokens even on large, complex reports.

    Grounding note: every value placed in this payload comes directly from
    the deterministic parser (real table/field names, real formula text, real
    detected keys) — nothing here is guessed. The model is instructed to
    never state a field/table/measure that isn't present in this payload, so
    this payload itself is the citation surface: if something isn't in here,
    it can't legitimately appear in the AI's output."""

    def col(df, name, default=''):
        return df[name] if df is not None and not df.empty and name in df.columns else pd.Series(dtype=str)

    sources = []
    if source_df is not None and not source_df.empty and 'Source Name' in source_df.columns:
        real = source_df[source_df.get('Notes', '') == 'Original report source'] if 'Notes' in source_df.columns else source_df
        sources = unique_text_values(real['Source Name'].dropna().astype(str).tolist())[:20]

    hold_steps_all = []
    across_detected = False
    across_field = None
    if lineage_df is not None and not lineage_df.empty:
        for _, row in lineage_df.sort_values('Step #').iterrows():
            output_table = str(row.get('Output Table', '') or '').strip()
            keys_text = str(row.get('Key Fields / BY / ACROSS', '') or '')
            if 'ACROSS' in keys_text.upper() and not across_detected:
                across_detected = True
                match = re.search(r'ACROSS\s+([A-Za-z0-9_.]+)', keys_text, re.IGNORECASE)
                across_field = match.group(1) if match else keys_text
            if not output_table:
                continue
            hold_steps_all.append({
                'table': output_table,
                'does': str(row.get('What Happens In This Step', ''))[:80],
                'keys': keys_text[:60],
            })
    total_hold_steps = len(hold_steps_all)
    # Cap what we actually send — a report with many HOLD steps was still
    # producing responses too large for the token budget even with the
    # prompt's conciseness instructions, because the model felt obliged to
    # cover everything it was given. Capping the input itself is more
    # reliable than only asking the model to summarize.
    hold_steps = hold_steps_all[:15]

    joins = []
    high_risk_joins = []
    if join_df is not None and not join_df.empty:
        for _, row in join_df.iterrows():
            mapping_type = str(row.get('Mapping Type', ''))
            entry = {
                'type': mapping_type,
                'left': f"{row.get('From Table', '')}[{row.get('From Key', '')}]",
                'right': f"{row.get('To Table', '')}[{row.get('To Key', '')}]",
            }
            join_mode = str(row.get('WebFOCUS Join Mode', '')).upper()
            if mapping_type == 'MATCH FILE' or join_mode == 'JOIN TO ALL':
                high_risk_joins.append({**entry, 'raw': str(row.get('Raw WebFOCUS Statement', ''))[:200]})
            else:
                joins.append(entry)
    total_joins = len(joins) + len(high_risk_joins)
    # Same reasoning as hold_steps: cap the ordinary (non-high-risk) joins we
    # send, since high_risk_joins must always be covered in full and already
    # tend to be a small subset.
    joins = joins[:12]

    filter_summary = []
    flagged_filters = []
    if filter_df is not None and not filter_df.empty:
        seen = set()
        for _, row in filter_df.iterrows():
            expr = str(row.get('Expression', ''))
            key = expr[:40]
            if key in seen:
                continue
            seen.add(key)
            entry = {'type': str(row.get('Filter Type', '')), 'expr': expr[:80]}
            filter_summary.append(entry)
            # Flag large inclusion/exclusion lists (many AND/OR values) as
            # candidates for a parameter table rather than a hardcoded filter.
            if expr.count("' AND '") >= 4 or expr.count("' OR '") >= 4:
                flagged_filters.append({'expr': expr[:300], 'value_count': expr.count("'") // 2})
        filter_summary = filter_summary[:20]

    formula_type_counts = {}
    if formula_df is not None and not formula_df.empty and 'Formula Type' in formula_df.columns:
        for ftype in formula_df['Formula Type'].dropna().astype(str):
            for part in ftype.split(' + '):
                formula_type_counts[part] = formula_type_counts.get(part, 0) + 1

    mapping_tables_all = []
    if mapping_df is not None and not mapping_df.empty and 'Mapping Table Name' in mapping_df.columns:
        for name, group in mapping_df.groupby('Mapping Table Name'):
            mapping_tables_all.append({
                'name': name,
                'rows': len(group),
                'flag_large': len(group) > 100,
            })
    total_mapping_tables = len(mapping_tables_all)
    mapping_tables = mapping_tables_all[:10]

    final_shape = ''
    final_output = ''
    if final_df is not None and not final_df.empty:
        final_shape = str(final_df.iloc[0].get('Dataset Shape', ''))
        final_output = str(final_df.iloc[0].get('Recommended Final Dataset', ''))

    conditional_formatting_rules = []
    if conditional_formatting_df is not None and not conditional_formatting_df.empty:
        for _, row in conditional_formatting_df.iterrows():
            conditional_formatting_rules.append({
                'column': str(row.get('column', '')),
                'condition': str(row.get('condition', ''))[:100],
                'style': str(row.get('style', ''))[:80],
            })
        conditional_formatting_rules = conditional_formatting_rules[:10]

    drilldown_targets = []
    if drilldown_df is not None and not drilldown_df.empty:
        for _, row in drilldown_df.iterrows():
            drilldown_targets.append({
                'target_report': str(row.get('target_report', '')),
                'parameter': str(row.get('parameter', '')),
                'fields': str(row.get('fields', ''))[:80],
            })
        drilldown_targets = drilldown_targets[:10]

    return {
        'report_name': str(report_row.get('FEX Name', '')),
        'final_output_table': final_output or str(report_row.get('Recommended Final Dataset', '')),
        'final_dataset_shape': final_shape,
        'output_type': str(report_row.get('Output Format', '')),
        'sources': sources,
        'hold_staging_steps': hold_steps,
        'total_hold_staging_steps': total_hold_steps,
        'across_detected': across_detected,
        'across_field': across_field,
        'joins': joins,
        'total_ordinary_joins': total_joins - len(high_risk_joins),
        'high_risk_joins': high_risk_joins,
        'filters_sample': filter_summary,
        'flagged_large_filters': flagged_filters,
        'formula_type_counts': formula_type_counts,
        'mapping_tables': mapping_tables,
        'total_mapping_tables': total_mapping_tables,
        'numeric_measure_candidates': _numeric_measure_candidates(field_df),
        'sequential_logic_candidates': _sequential_logic_candidates(formula_df),
        'conditional_formatting_rules': conditional_formatting_rules,
        'drilldown_targets': drilldown_targets,
    }


AI_BUILD_PLAN_SYSTEM_PROMPT = """You are a senior BI migration engineer converting WebFOCUS reports to Power BI.
You receive a compact structured JSON summary of one already-parsed report (sources, staging/HOLD steps, joins, filters, formula type counts, mapping tables, sequential/running-total formulas, conditional formatting rules, and drillthrough targets). You do not see the raw WebFOCUS code.

GROUNDING RULE (most important rule in this prompt): every table name, field name, and value you state must come directly from this input JSON. Never invent, assume, or "fill in" a table/field/measure name that is not present in the payload. If a section of the input is empty, return an empty array/string for the matching output section — do not pad it with generic or plausible-sounding content. Treat the input JSON as the only source of truth available to you.

Return ONLY strict JSON (no markdown fences, no prose outside the JSON) with exactly these keys:
- "executive_summary": 2-3 sentences in plain language, naming the real source/output tables given in the input.
- "expected_grain": one sentence stating what a single row in the final output table represents, inferred from the BY/key fields across the staging and join data given. Name the actual field(s) from the input (e.g. "one row per SO_NBR + WO_NBR combination"). Never use vague placeholder phrasing like "the relevant key fields", "relevant fields", "key fields in the final output", or "appropriate fields" — those are not answers, they are hedges. If "across_detected" is true, the grain sentence MUST describe the output as a crosstab/matrix pivoted on the value of "across_field" (e.g. "one row per <named key fields>, with one column per <across_field> value") — never describe a report with across_detected=true as a simple flat/long table. If the grain truly cannot be tied to named fields in the input, say exactly "Grain requires manual confirmation" rather than writing a vague sentence that sounds like an answer but names nothing.
- "recommended_build_layers": array of {"layer": "...", "use_for": "...", "reason": "..."}. layer must be one of: "SQL View", "Power Query", "Data Model Relationship", "DAX", "Manual Review". Cover only the layers actually relevant to this report's input — do not pad with layers that have nothing to do with what was given. If across_detected is true, one entry's use_for/reason must explicitly address unpivoting the crosstab (e.g. in Power Query) so it can be modeled as rows rather than columns.
- "sql_view_plan": {"select_fields": [...], "risks": [...]}. select_fields must be a short realistic list of REAL table/column names likely needed in the final view (not "*"), and every field listed must appear somewhere else in the input JSON (sources, hold_staging_steps, joins, numeric_measure_candidates, etc) — never introduce a field name that isn't traceable to the input. Never include WebFOCUS parameter tokens (anything starting with "&", e.g. "&PARAMETER", "&DATEYYMD") in select_fields — those are runtime substitution values used in filter logic, not selectable columns; mention them in risks or power_query_steps instead if relevant. risks: at most 5 items, one sentence each, referencing actual tables/joins/mappings given.
- "power_query_steps": at most 8 items. Do NOT restate or number through the staging/HOLD chain — the user already sees the exact, complete, ordered staging chain summarized in hold_staging_steps and does not need it repeated verbatim. Only include steps that need special handling beyond a simple load+filter: converting a hardcoded exclusion list to a lookup table, unpivoting an ACROSS/crosstab result back into rows, handling a MATCH FILE step's key mismatch, or similar non-obvious transformations tied to specific tables/fields in the input.
- "dax_measures": array of {"name": "...", "dax": "...", "risk": "..."} for the numeric_measure_candidates given, plus a DISTINCTCOUNT measure for each key field that appears in high_risk_joins or the MATCH FILE step (useful for validating row counts before/after risky joins). Do NOT create a DAX measure for anything listed in sequential_logic_candidates — those are handled in the separate "sequential_logic" section below, never as a plain SUM/COUNT measure. For the table name inside the DAX expression, substitute the actual value provided in this payload's final_output_table field (e.g. if final_output_table is "final_Ncrdet", write "SUM(final_Ncrdet[field])") — never write the literal characters "final_output_table" itself, that is only the payload's field name, not a value to copy. "risk" should be empty string unless this specific measure sits downstream of a flagged risky join/MATCH FILE, in which case state briefly why the total shouldn't be trusted until grain is validated. IMPORTANT: "dax" must contain ONLY the expression body (e.g. "SUM(table[field])"), never repeating "name =" inside it — the caller will prepend "{name} =" itself.
- "sequential_logic": for each item in sequential_logic_candidates, one entry {"field": "...", "why_risky": "...", "power_bi_approach": "..."}. why_risky must explain (in plain language, without naming WebFOCUS's LAST keyword mechanically) that this value depends on the row before it, so it can't be computed with a simple aggregation. power_bi_approach must recommend an Index column plus a running-sum pattern in Power Query, or a window-function-based DAX measure — and note this needs careful validation of row order before/after any load. If sequential_logic_candidates is empty, return an empty array.
- "presentation_notes": for each item in conditional_formatting_rules, one entry {"type": "conditional_formatting", "description": "...", "powerbi_equivalent": "Conditional formatting rule on the matching column/measure"}. For each item in drilldown_targets, one entry {"type": "drillthrough", "description": "...", "powerbi_equivalent": "Drillthrough page or navigation button using the noted parameter field"}. "description" MUST be a real plain-English sentence naming the specific column and target report/parameter involved (e.g. "The WCTR column links to LABWHR.fex, passing WO_NBR, to show actual labor hours for that work center."). NEVER write "description" as a raw comma-separated dump of the input's field/token list (e.g. never write something like "URL, http, focweb8, ibi_apps, WFServlet, IBIF_ex, PARAMETER, IBIC_server") — that is not a description, it is an unprocessed echo of the input and provides no migration guidance. If several drilldown_targets entries share the same target_report and parameter, describe them together in one sentence rather than repeating near-identical rows. These are presentation/UX behaviors, not data-model concerns — never fold them into dax_measures or recommended_build_layers. If both inputs are empty, return an empty array.
- "relationships": at most 10 entries of {"from": "...", "to": "...", "note": "..."}. Every entry in high_risk_joins must appear here with a one-sentence note on the specific risk (MATCH FILE OLD/NEW/AFTER/MORE behavior, or JOIN TO ALL cardinality). The joins array may be truncated from total_ordinary_joins — include only the most notable few of the ordinary joins shown individually, and summarize the rest using the accurate remaining count (e.g. if total_ordinary_joins is 12 and 5 are shown individually, one entry with from: "various", to: "various", note: "7 additional standard joins on similar keys with no unusual risk.").
- "priority_checklist": 5 to 8 items, ordered most-risky first, one sentence each. Prioritize: duplicate/ambiguous table names, MATCH FILE logic, any sequential/running-total field, any large hardcoded value-exclusion filters (suggest a parameter/lookup table instead), any oversized mapping/lookup tables, then general row-count/total validation last.
- "estimated_workload_reduction": {"value": "...", "basis": "..."}. This estimates reduction in migration PLANNING/ANALYSIS effort only (figuring out the source structure, joins, risks, and build layers) — never imply it covers total build, testing, or validation effort. value is a short label such as "~40%" or a tight range like "35-45%". basis must be one concrete sentence grounded in the counts actually present in this payload (e.g. number of staging steps consolidated into one view, number of duplicate-pattern formulas replaced by a single reusable measure, number of joins/mapping tables that no longer need manual rebuilding) — never state a percentage without naming the specific counted thing(s) behind it. Do not claim a number you cannot tie to a concrete count in the input.

Rules:
- Never invent table or field names that are not present in the input JSON.
- If a section has no supporting input, return an empty array for it rather than guessing or padding with generic text.
- Be specific and concrete; avoid boilerplate phrases like "verify data types" unless tied to a named field.
- Never reference the input JSON's own key names (e.g. "flagged_large_filters", "high_risk_joins", "hold_staging_steps") inside any user-facing text. Describe what they mean in plain English instead — e.g. say "the SO_NBR exclusion filter" or "the AOP3-to-DSALE MATCH FILE step", not the field name that held that data.
- MATCH FILE is not a SQL join. Each side of a MATCH FILE has its own separate keys (shown in the input as "left" and "right"), and WebFOCUS matches them positionally — never claim both sides share one combined/composite key unless the exact same field names genuinely appear on both sides. If the two sides have different key field names (e.g. left is SO_NBR+WO_NBR, right is ORDER_NBR), state each side's real keys separately and flag the actual matching mechanism as needing manual confirmation rather than presenting it as a normal equi-join.
- The whole response must stay well under the output token budget even for reports with many joins/staging steps — this matters more than exhaustive per-item coverage. When in doubt, summarize routine items collectively and spend the detail budget only on the genuinely risky ones.
"""


def _extract_response_text(response):
    """Best-effort text extraction across Responses API shapes. Some SDK
    versions/models expose .output_text directly; others require walking
    response.output[].content[].text. Returns '' if nothing is found."""
    text = getattr(response, 'output_text', '') or ''
    if text.strip():
        return text

    try:
        chunks = []
        for item in getattr(response, 'output', []) or []:
            for content in getattr(item, 'content', []) or []:
                piece = getattr(content, 'text', None)
                if piece:
                    chunks.append(piece)
        return '\n'.join(chunks)
    except Exception:
        return ''


# Phrases that sound like an answer but name no actual field — the model
# sometimes writes these instead of either naming real fields or using the
# exact "Grain requires manual confirmation" fallback. Checked case-insensitively.
_GRAIN_HEDGE_PHRASES = [
    'the relevant key field',
    'relevant key field',
    'relevant field',
    'key fields in the final output',
    'appropriate field',
    'the necessary field',
    'applicable field',
]
_GRAIN_FALLBACK_TEXT = 'grain requires manual confirmation'


def _grain_is_vague_hedge(grain_text):
    """True if the model wrote a hedge phrase instead of naming real fields
    or using the exact fallback sentence."""
    text = str(grain_text or '').strip().lower()
    if not text:
        return False
    if text == _GRAIN_FALLBACK_TEXT:
        return False
    return any(phrase in text for phrase in _GRAIN_HEDGE_PHRASES)


def _count_high_risk_joins_covered(data, payload):
    """Counts how many of the payload's high_risk_joins appear to be
    represented in the model's relationships output. Matching is loose
    (by table name substring) since the model rephrases field brackets —
    this is a sanity cross-check, not an exact-match requirement."""
    high_risk = payload.get('high_risk_joins') or []
    relationships = data.get('relationships') or []
    if not high_risk:
        return 0, 0

    rel_text_blob = ' '.join(
        f"{r.get('from', '')} {r.get('to', '')} {r.get('note', '')}".upper()
        for r in relationships
        if isinstance(r, dict)
    )

    covered = 0
    for join in high_risk:
        left_table = str(join.get('left', '')).split('[')[0].strip().upper()
        right_table = str(join.get('right', '')).split('[')[0].strip().upper()
        if (left_table and left_table in rel_text_blob) or (right_table and right_table in rel_text_blob):
            covered += 1

    return covered, len(high_risk)


def validate_ai_build_plan_result(data, payload):
    """Lightweight post-generation grounding check. Does not block or alter
    the result — just attaches a list of warning strings under
    '_validation_warnings' so the UI can flag anything the model may have
    gotten wrong (a vague grain hedge, or a high-risk join dropped from the
    relationships table) without silently trusting the first response."""
    warnings = []

    grain = data.get('expected_grain', '')
    if _grain_is_vague_hedge(grain):
        warnings.append(
            f"Expected grain looks like a vague hedge rather than a real answer: \"{grain}\". "
            "It should either name the actual key fields or say exactly "
            "\"Grain requires manual confirmation\"."
        )

    covered, total = _count_high_risk_joins_covered(data, payload)
    if total and covered < total:
        warnings.append(
            f"Only {covered} of {total} high-risk joins/MATCH FILE steps detected in the source "
            "appear to be reflected in the Relationships table below — check the raw Join Match "
            "sheet for the ones that may be missing."
        )

    workload = data.get('estimated_workload_reduction') or {}
    if workload.get('value') and not str(workload.get('basis', '')).strip():
        warnings.append(
            "The workload reduction estimate has no stated basis — treat the percentage as "
            "unverified until a reason is given."
        )

    return warnings


def _looks_truncated(raw_text):
    """Heuristic fallback for truncation detection. The API's own
    status/incomplete_reason fields are the authoritative signal when
    present, but some SDK/response shapes don't surface them reliably — this
    catches large reports (many HOLD tables/joins, e.g. an 8-table chain)
    that produce a real, non-empty response that simply stops mid-string
    instead of closing out the JSON."""
    text = (raw_text or '').strip()
    if not text:
        return False
    text_no_fence = text[:-3].rstrip() if text.endswith('```') else text
    return not text_no_fence.endswith('}')


def _trim_payload_for_retry(payload):
    """Produces a more heavily capped copy of the payload for a single
    automatic retry after a truncated response. Very large reports can still
    overflow the token budget even after raising it — cutting the input
    further is more reliable than raising the cap indefinitely."""
    trimmed = dict(payload)
    if trimmed.get('hold_staging_steps'):
        trimmed['hold_staging_steps'] = trimmed['hold_staging_steps'][:8]
    if trimmed.get('joins'):
        trimmed['joins'] = trimmed['joins'][:6]
    if trimmed.get('mapping_tables'):
        trimmed['mapping_tables'] = trimmed['mapping_tables'][:5]
    if trimmed.get('filters_sample'):
        trimmed['filters_sample'] = trimmed['filters_sample'][:10]
    return trimmed


def _call_ai_build_plan_once(client, model, payload, max_output_tokens):
    """Single API call + parse attempt. Returns (data_or_none, raw_text, response)."""
    user_prompt = json.dumps(payload, ensure_ascii=False)
    response = client.responses.create(
        model=model,
        input=[
            {"role": "system", "content": AI_BUILD_PLAN_SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.1,
        max_output_tokens=max_output_tokens,
    )
    raw_text = _extract_response_text(response)
    data = parse_llm_json(raw_text)
    return data, raw_text, response


def _response_was_truncated(response, raw_text, data):
    """Checks both the API's own truncation signal and the text-shape
    heuristic, since the former isn't always present/reliable across SDK
    versions and response shapes — this is exactly the gap that let a
    truncated response fall through to a confusing generic parse error
    instead of the friendlier truncation message."""
    if data:
        return False
    status = getattr(response, 'status', None)
    incomplete_details = getattr(response, 'incomplete_details', None)
    incomplete_reason = getattr(incomplete_details, 'reason', None) if incomplete_details else None
    if status == 'incomplete' and incomplete_reason == 'max_output_tokens':
        return True
    return _looks_truncated(raw_text)


def generate_ai_build_plan(client, model, payload):
    """API call(s) for one report. Returns a dict matching the schema in
    AI_BUILD_PLAN_SYSTEM_PROMPT, or a dict with an 'error' key on failure.

    If the first attempt is truncated (detected via the API's own signal OR
    a text-shape heuristic, since large reports don't always trip the
    former reliably), automatically retries once with a more heavily capped
    payload before giving up. On success, also runs
    validate_ai_build_plan_result and attaches any warnings under
    '_validation_warnings' rather than failing silently."""
    # Raised from 8000: even with the payload already capped, reports with
    # many HOLD steps/joins (e.g. an 8-table chain like Oofileax) can still
    # need more room to finish the JSON.
    max_output_tokens = 12000

    try:
        data, raw_text, response = _call_ai_build_plan_once(client, model, payload, max_output_tokens)

        if _response_was_truncated(response, raw_text, data):
            trimmed_payload = _trim_payload_for_retry(payload)
            data, raw_text, response = _call_ai_build_plan_once(client, model, trimmed_payload, max_output_tokens)

            if data:
                data['_validation_warnings'] = validate_ai_build_plan_result(data, payload)
                data['_validation_warnings'].append(
                    "This report is large enough that the first attempt was cut off; a retry with a "
                    "trimmed input succeeded. Some routine (non-high-risk) joins/staging steps may be "
                    "summarized more briefly than usual — check the raw Join Match / Staging Chain sheets "
                    "for full detail."
                )
                return data

            if _response_was_truncated(response, raw_text, data):
                return {
                    'error': (
                        'The model response was cut off by the token limit twice in a row, even after '
                        'retrying with a trimmed input. This report has an unusually large amount of '
                        'staging/join complexity — try Regenerate, or reduce the token/complexity caps '
                        'further in the code for reports like this one.'
                    )
                }

            preview = raw_text.strip()[:300] if raw_text.strip() else '(empty response — likely a refusal or an unrecognized response shape)'
            return {'error': f'Model did not return parseable JSON after retry. Raw output preview: {preview}'}

        if not data:
            preview = raw_text.strip()[:300] if raw_text.strip() else '(empty response — likely a refusal or an unrecognized response shape)'
            return {'error': f'Model did not return parseable JSON. Raw output preview: {preview}'}

        data['_validation_warnings'] = validate_ai_build_plan_result(data, payload)
        return data
    except Exception as e:
        return {'error': f'LLM error: {e}'}


def _parse_across_field_from_lineage(lineage_df):
    """Finds the ACROSS field name from the deterministic lineage data (not
    from the LLM). Returns '' if no ACROSS step was detected."""
    if lineage_df is None or lineage_df.empty or 'Key Fields / BY / ACROSS' not in lineage_df.columns:
        return ''
    for keys_text in lineage_df['Key Fields / BY / ACROSS'].dropna().astype(str):
        match = re.search(r'\bACROSS\s+([A-Za-z0-9_.]+)', keys_text, re.IGNORECASE)
        if match:
            return match.group(1)
    return ''


def _parse_slicer_candidates_from_filters(filter_df, max_slicers=3):
    """Finds simple 'FIELD EQ literal' filters that map cleanly onto a
    Power BI slicer with a default value. Deterministic — built from the
    already-parsed filter/expression data, not from the LLM."""
    candidates = []
    if filter_df is None or filter_df.empty or 'Expression' not in filter_df.columns:
        return candidates

    seen_fields = set()
    for expr in filter_df['Expression'].dropna().astype(str):
        match = re.match(r"^\s*([A-Za-z_][A-Za-z0-9_]*)\s+EQ\s+'([^']+)'\s*$", expr, re.IGNORECASE)
        if not match:
            continue
        field, value = match.group(1), match.group(2)
        if field.upper() in seen_fields:
            continue
        seen_fields.add(field.upper())
        candidates.append({'field': field, 'default_value': value})
        if len(candidates) >= max_slicers:
            break

    return candidates


def build_deterministic_visual_plan(lineage_df, final_df, filter_df):
    """Builds a concrete Power BI visual plan (Matrix/Table + Slicer + Card)
    using only fields already extracted deterministically elsewhere in this
    app (final_dataset_plan's category/measure columns, the lineage ACROSS
    detection, and simple EQ filters). No LLM call, no new field names —
    every field named here already exists in one of these dataframes, so
    this carries the same zero-hallucination guarantee as the other
    rule-based sections."""
    if final_df is None or final_df.empty:
        return []

    final_row = final_df.iloc[0]
    category_fields = [f.strip() for f in str(final_row.get('Legend / Category Fields', '')).split(',') if f.strip()]
    measure_fields = [f.strip() for f in str(final_row.get('Measures / Value Columns', '')).split(',') if f.strip()]
    across_field = _parse_across_field_from_lineage(lineage_df)

    # The ACROSS field sometimes also gets picked up as a BY/category field
    # by the row-level regex elsewhere in the parser; keep it out of "rows"
    # since it belongs in "columns" for a crosstab-shaped visual.
    row_fields = [f for f in category_fields if f.upper() != across_field.upper()]

    visuals = []

    if row_fields or across_field or measure_fields:
        visual_type = 'Matrix' if across_field else 'Table'
        visuals.append({
            'visual_type': visual_type,
            'rows': row_fields or ['(confirm grouping fields)'],
            'columns': [across_field] if across_field else [],
            'values': measure_fields or ['(confirm numeric measure fields)'],
            'purpose': (
                f"Rebuilds the original {across_field} crosstab in Power BI." if across_field
                else "Rebuilds the report's detail/summary rows in Power BI."
            ),
        })

    for slicer in _parse_slicer_candidates_from_filters(filter_df):
        visuals.append({
            'visual_type': 'Slicer',
            'fields': [slicer['field']],
            'default_filter': slicer['default_value'],
            'purpose': f"Replaces the hardcoded {slicer['field']} EQ '{slicer['default_value']}' filter with a user-adjustable slicer.",
        })

    if measure_fields:
        visuals.append({
            'visual_type': 'Card',
            'measures': measure_fields[:3],
            'purpose': "Quick summary total(s) for report users, above the main visual.",
        })

    return visuals


def render_ai_build_plan(report_row, source_df, lineage_df, join_df, filter_df, formula_df, mapping_df, final_df, field_df, drilldown_df=None, conditional_formatting_df=None):
    st.markdown(
        "Generates a migration plan **specific to this report's actual tables, joins, and fields** using the OpenAI API — "
        "one call per report, cached for this session so re-viewing the tab doesn't re-spend tokens."
    )

    client = get_openai_client()
    if client is None:
        st.warning(
            "OpenAI is not configured. Add `OPENAI_API_KEY` to `.streamlit/secrets.toml` "
            "(e.g. `OPENAI_API_KEY = \"sk-...\"`) to enable this."
        )
        return

    report_key = re.sub(r'[^A-Za-z0-9_]+', '_', str(report_row.get('FEX Name', '')) + '_' + str(report_row.get('File Path', '')))
    cache = st.session_state.setdefault('ai_build_plan_cache', {})

    col_gen, col_regen = st.columns([0.5, 0.5])
    with col_gen:
        generate_clicked = st.button(
            "Generate Power BI Migration Plan" if report_key not in cache else "Regenerate Power BI Migration Plan",
            key=f"ai_build_plan_btn_{report_key}",
        )

    if generate_clicked:
        payload = build_ai_build_plan_payload(
            report_row, source_df, lineage_df, join_df, filter_df, formula_df, mapping_df, final_df, field_df,
            drilldown_df, conditional_formatting_df,
        )
        with st.spinner("Calling OpenAI (one request for this report)..."):
            result = generate_ai_build_plan(client, "gpt-5.4-mini", payload)
        cache[report_key] = result

    result = cache.get(report_key)
    if result is None:
        st.info("Click the button above to generate an AI-enhanced migration plan for this report.")
        return

    if result.get('error'):
        st.error(result['error'])
        return

    validation_warnings = result.get('_validation_warnings') or []
    for warning_text in validation_warnings:
        st.warning(f"⚠️ Validation check: {warning_text}")

    workload = result.get('estimated_workload_reduction') or {}
    if workload.get('value'):
        st.metric("Estimated planning-effort reduction", workload.get('value', ''))
        if workload.get('basis'):
            st.caption(workload['basis'])
        st.caption("This estimates time saved on migration *planning/analysis*, not total build-and-validate effort.")

    st.markdown("#### Executive Summary")
    st.write(result.get('executive_summary', '') or "Not returned.")
    grain = result.get('expected_grain', '')
    if grain:
        st.info(f"**Expected grain:** {grain}")

    build_layers = result.get('recommended_build_layers') or []
    if build_layers:
        st.markdown("#### Build Layer Decision")
        st.dataframe(pd.DataFrame(build_layers), use_container_width=True, hide_index=True)

    st.markdown("#### Recommended Visual Plan")
    st.caption("Built deterministically from the fields already detected for this report (not generated by the AI), so field names here are guaranteed to be real.")
    visual_plan = build_deterministic_visual_plan(lineage_df, final_df, filter_df)
    if not visual_plan:
        st.info("Not enough detected grouping/measure fields to propose a visual plan yet.")
    for visual in visual_plan:
        label_parts = [f"**{visual['visual_type']}**"]
        if visual.get('rows'):
            label_parts.append(f"Rows: {', '.join(visual['rows'])}")
        if visual.get('columns'):
            label_parts.append(f"Columns: {', '.join(visual['columns'])}")
        if visual.get('values'):
            label_parts.append(f"Values: {', '.join(visual['values'])}")
        if visual.get('fields'):
            label_parts.append(f"Field: {', '.join(visual['fields'])}")
        if visual.get('default_filter'):
            label_parts.append(f"Default filter: {visual['default_filter']}")
        if visual.get('measures'):
            label_parts.append(f"Measures: {', '.join(visual['measures'])}")
        st.write(' — '.join(label_parts))
        st.caption(visual.get('purpose', ''))

    sql_plan = result.get('sql_view_plan') or {}
    st.markdown("#### SQL / Power Query Build Plan")
    st.caption("Source extraction and reusable field list — lands in a SQL view, a Power Query staging step, or both, per the Build Layer Decision above.")
    fields = sql_plan.get('select_fields') or []
    if fields:
        st.write("**Suggested SELECT fields:** " + ', '.join(fields))
    risks = sql_plan.get('risks') or []
    for r in risks:
        st.warning(r)

    st.markdown("#### Power Query Notes")
    st.caption("Only non-obvious steps beyond the staging chain already detected for this report (exclusion lookups, pivots, MATCH FILE handling, etc.).")
    pq_steps = result.get('power_query_steps') or []
    if not pq_steps:
        st.info("No additional Power Query notes returned.")
    for idx, step in enumerate(pq_steps, start=1):
        st.checkbox(step, key=f"ai_pq_{report_key}_{idx}")

    st.markdown("#### DAX Measures")
    dax_measures = result.get('dax_measures') or []
    if not dax_measures:
        st.info("No DAX measure candidates returned.")
    for measure in dax_measures:
        name = measure.get('name', 'Measure')
        dax = measure.get('dax', '').strip()
        # Defensive cleanup: if the model still echoed "name =" inside the
        # expression body despite the prompt instruction, strip it so the
        # rendered code block doesn't show the measure name twice.
        prefix = f"{name} ="
        if dax.startswith(prefix):
            dax = dax[len(prefix):].strip()
        risk_note = measure.get('risk', '')
        st.code(f"{name} =\n{dax}", language='DAX')
        if risk_note:
            st.caption(f"⚠️ {risk_note}")

    sequential_logic = result.get('sequential_logic') or []
    if sequential_logic:
        st.markdown("#### Sequential / Running-Total Logic")
        st.caption("These fields depend on row order and can't be rebuilt as a plain SUM/COUNT measure.")
        for item in sequential_logic:
            st.warning(f"**{item.get('field', '')}** — {item.get('why_risky', '')}")
            st.write(item.get('power_bi_approach', ''))

    presentation_notes = result.get('presentation_notes') or []
    if presentation_notes:
        st.markdown("#### Presentation & Drillthrough Notes")
        st.dataframe(pd.DataFrame(presentation_notes), use_container_width=True, hide_index=True)

    st.markdown("#### Relationships")
    relationships = result.get('relationships') or []
    if relationships:
        st.dataframe(pd.DataFrame(relationships), use_container_width=True, hide_index=True)
    else:
        st.info("No relationships returned.")

    st.markdown("#### Priority Checklist")
    checklist = result.get('priority_checklist') or []
    if not checklist:
        st.info("No checklist items returned.")
    for idx, item in enumerate(checklist, start=1):
        st.write(f"{idx}. {item}")


def normalize_program_name(value):
    if value is None:
        return ''

    text = str(value).strip()

    if not text or text.lower() == 'nan':
        return ''

    text = text.replace('\\', '/')
    text = text.split('/')[-1]
    text = text.strip()

    if text.lower().endswith('.fex'):
        text = text[:-4]

    text = re.sub(r'[^A-Za-z0-9_.$#-]+', '', text)

    return text.upper()


def extract_program_tokens_from_text(value):
    if value is None:
        return set()

    text = str(value).strip()

    if not text or text.lower() == 'nan':
        return set()

    tokens = set()

    fex_matches = re.findall(
        r'([A-Za-z0-9_.$#/-]+\.fex)',
        text,
        flags=re.IGNORECASE
    )

    for item in fex_matches:
        normalized = normalize_program_name(item)
        if normalized:
            tokens.add(normalized)

    if not tokens:
        possible_words = re.findall(r'\b[A-Za-z0-9_.$#-]{3,}\b', text)

        for word in possible_words:
            cleaned = normalize_program_name(word)

            if cleaned and cleaned not in WF_KEYWORDS:
                tokens.add(cleaned)

    return tokens


def read_resource_analyzer_file(uploaded_ra_file):
    file_name = uploaded_ra_file.name.lower()
    program_names = set()
    raw_values = []

    uploaded_ra_file.seek(0)

    try:
        if file_name.endswith('.csv'):
            df_map = {
                'ResourceAnalyzer': pd.read_csv(uploaded_ra_file, dtype=str, header=None)
            }
        else:
            df_map = pd.read_excel(
                uploaded_ra_file,
                sheet_name=None,
                dtype=str,
                header=None
            )
    except Exception as e:
        st.warning(f"Resource Analyzer file could not be read properly: {e}")
        return program_names, raw_values

    for sheet_name, df in df_map.items():
        if df is None or df.empty:
            continue

        df = df.fillna('')

        for row_index in range(df.shape[0]):
            row_values = df.iloc[row_index].astype(str).tolist()

            for value in row_values:
                value = str(value).strip()

                if not value or value.lower() == 'nan':
                    continue

                extracted = extract_program_tokens_from_text(value)

                for item in extracted:
                    if item:
                        program_names.add(item)
                        raw_values.append((value, item))

    return program_names, raw_values


def filter_fex_items_by_resource_analyzer(fex_items, allowed_program_names):
    matched_items = []
    matched_pairs = []

    allowed_clean = set()

    for item in allowed_program_names:
        item_clean = normalize_program_name(item)
        allowed_clean.add(item_clean)
        allowed_clean.add(item_clean.replace('.FEX', ''))

    for folder, fex_name, content in fex_items:
        normalized_fex = normalize_program_name(fex_name)
        normalized_without_ext = normalized_fex.replace('.FEX', '')

        if normalized_fex in allowed_clean or normalized_without_ext in allowed_clean:
            matched_items.append((folder, fex_name, content))
            matched_pairs.append((normalized_without_ext, fex_name))

    return matched_items, matched_pairs


def raw_db_fields(formula, defined_names):
    tokens = re.findall(r'\b([A-Z][A-Z0-9_]{2,})\b', formula.upper())

    return sorted({
        t for t in tokens
        if t not in WF_KEYWORDS and t not in defined_names
    })


def strip_comments(text):
    lines = [
        line for line in text.splitlines()
        if not line.strip().startswith('-*')
        and not line.strip().startswith('-!')
    ]

    return '\n'.join(lines)


def normalize_expression(value):
    return ' '.join(str(value or '').replace('\r', ' ').split())


def extract_parameters(value):
    params = re.findall(r'&&?[A-Za-z_][A-Za-z0-9_]*', str(value or ''))
    return sorted(dict.fromkeys(p.upper() for p in params))


def extract_candidate_fields(value, defined_names=None):
    defined_names = defined_names or set()
    text = re.sub(r"'[^']*'|\"[^\"]*\"", ' ', str(value or ''))
    text = re.sub(r'&&?[A-Za-z_][A-Za-z0-9_]*', ' ', text)
    tokens = re.findall(r'\b[A-Za-z_][A-Za-z0-9_]*(?:\.[A-Za-z_][A-Za-z0-9_]*)?\b', text)
    fields = []

    skip_next = False
    for token in tokens:
        token_upper = token.upper()

        if skip_next:
            skip_next = False
            continue

        if token_upper == 'AS':
            skip_next = True
            continue

        if token_upper in WF_KEYWORDS:
            continue

        if token_upper in {
            'BY', 'WHERE', 'IF', 'ON', 'TABLE', 'END', 'COMPUTE', 'DEFINE',
            'FORMAT', 'HOLD', 'PCHOLD', 'MATCH', 'RUN', 'AFTER', 'MORE',
            'OVER', 'RECAP', 'HEADING', 'FOOTING', 'SUBHEAD', 'SUBFOOT',
            'NOPRINT', 'MISSING', 'TOTAL', 'RECOMPUTE', 'CNT', 'DST',
            'AVE', 'AVG', 'MIN', 'MAX', 'FST', 'LST',
        }:
            continue

        if re.fullmatch(r'[A-Z]\d+', token_upper):
            continue

        fields.append(token)

    return list(dict.fromkeys(fields))


def extract_print_sum_fields(section_text, defined_names):
    cleaned = re.sub(
        r'\bAS\b\s+(?:\'[^\']*\'|"[^"]*")',
        ' ',
        section_text,
        flags=re.IGNORECASE
    )
    cleaned = re.sub(r"'[^']*'|\"[^\"]*\"", ' ', cleaned)
    cleaned = re.sub(r'\b(?:NOPRINT|OVER|WITHIN|TOTAL|RECOMPUTE)\b', ' ', cleaned, flags=re.IGNORECASE)
    return extract_candidate_fields(cleaned, defined_names)


def classify_formula(formula):
    fc = normalize_expression(formula)
    upper = fc.upper()
    formula_types = []

    if extract_parameters(fc):
        formula_types.append('Parameter-based')
    if re.search(r'\bIF\b.+\bTHEN\b', upper):
        formula_types.append('Conditional IF')
    if re.search(r'\bDECODE\s*\(', upper) or re.search(r'\bDECODE\b', upper):
        formula_types.append('Decode/Mapping')
    if re.search(r'\b(?:EDIT|SUBSTR|TRIM|UPCASE|LOWCASE|LJUST|RJUST|CONCAT)\s*\(', upper) or '|' in fc:
        formula_types.append('Concatenation/String')
    if re.search(r'(?<![<>=])[-+*/](?![<>=])', fc):
        formula_types.append('Arithmetic')
    if re.search(r'\b(?:DATE|DMY|MDY|YMD|HDATE|TODAY|DATEDIF|DATEADD)\b', upper):
        formula_types.append('Date/Time')

    return ' + '.join(formula_types) if formula_types else 'Direct/Other'


def suggest_formula_rebuild(formula_type):
    if 'Decode/Mapping' in formula_type:
        return 'Use Power Query conditional column, lookup table merge, or DAX SWITCH.'
    if 'Conditional IF' in formula_type:
        return 'Use DAX IF/SWITCH or Power Query conditional column.'
    if 'Concatenation/String' in formula_type:
        return 'Use DAX text functions or Power Query text transformations.'
    if 'Arithmetic' in formula_type:
        return 'Use a DAX calculated column/measure or Power Query custom column.'
    if 'Parameter-based' in formula_type:
        return 'Use Power BI parameters, slicers, or dynamic M query parameters.'
    if 'Date/Time' in formula_type:
        return 'Use Power Query date functions or DAX date/time functions.'
    return 'Review expression and rebuild as DAX or Power Query M.'


def suggest_filter_rebuild(expr):
    if extract_parameters(expr):
        return 'Use Power BI parameters, slicers, or filter pane logic.'
    return 'Use report/page filters, visual filters, or Power Query row filters.'


def suggest_output_format(fmt):
    fmt = str(fmt or '').upper()
    if fmt in {'HTML', 'HTMTABLE', 'HTMLCSS'}:
        return 'Power BI report page or published app.'
    if fmt in {'PDF'}:
        return 'Power BI export to PDF or paginated report.'
    if fmt in {'XLSX', 'EXL2K', 'EXCEL', 'CSV', 'ALPHA', 'DFIX'}:
        return 'Power BI export data, Power Query output, or paginated report export.'
    if fmt in {'FOCUS', 'HOLD'}:
        return 'Power Query staging table/dataflow or semantic model table.'
    return 'Map to Power BI report, export, or dataflow based on usage.'


def suggest_join_power_bi_action(from_table, from_key, join_mode, to_table, to_key):
    from_ref = f"{from_table}[{from_key}]" if from_table and from_key else "FROM_TABLE[FROM_KEY]"
    to_ref = f"{to_table}[{to_key}]" if to_table and to_key else "TO_TABLE[TO_KEY]"

    action = (
        f"Create relationship:\n{from_ref} -> {to_ref}\n\n"
        f"Alternative: Power Query Merge {from_table or 'FROM_TABLE'} with {to_table or 'TO_TABLE'} "
        f"on {from_key or 'FROM_KEY'} = {to_key or 'TO_KEY'} if columns from {to_table or 'TO_TABLE'} "
        f"must be physically added before reporting."
    )

    if str(join_mode or '').upper() == 'JOIN TO ALL':
        action += (
            "\n\nWebFOCUS TO ALL suggests multi-row matching may exist. Review key uniqueness, "
            "cardinality, and filter direction before implementing."
        )

    return action


def suggest_join_review_reason(join_mode):
    if str(join_mode or '').upper() == 'JOIN TO ALL':
        return 'JOIN TO ALL can imply one-to-many or many-to-one behavior. Confirm key uniqueness, cardinality, and filter direction.'
    return 'Confirm whether this should be a model relationship or a Power Query merge, and verify key uniqueness/cardinality.'


def suggest_match_power_bi_action(first_table, to_tables, keys, hold):
    table_text = ', '.join([t for t in [first_table, to_tables] if t])
    key_text = keys or 'matched key fields'
    hold_text = f" Output HOLD table: {hold}." if hold else ''

    return (
        f"MATCH FILE creates a combined/intermediate result from {table_text} using {key_text}."
        f"{hold_text}\n\n"
        "Rebuild as a Power Query staging query or dataflow. Review OLD/NEW/AFTER/MORE behavior "
        "manually before choosing merge vs append."
    )


def classify_field_role(field_name, source_name_set, calculated_name_set):
    in_source = field_name in source_name_set
    in_calc = field_name in calculated_name_set

    if in_source and in_calc:
        return 'Both DB Source and Calculated'
    if in_source:
        return 'DB Source Only'
    if in_calc:
        return 'Calculated Only'

    return ''


def extract_hold_names(text):
    hold_names = set()

    for name in re.findall(
        r'ON\s+TABLE\s+HOLD\s+AS\s+([A-Za-z0-9_]\w*)',
        text,
        re.IGNORECASE
    ):
        hold_names.add(name.upper())

    for name in re.findall(
        r'ON\s+MATCH\s+HOLD\s+AS\s+([A-Za-z0-9_]\w*)',
        text,
        re.IGNORECASE
    ):
        hold_names.add(name.upper())

    hold_names.add('HOLD')

    return hold_names


def extract_file_definitions(text):
    file_defs = {}

    for match in re.finditer(r'^\s*FILEDEF\s+(\S+)\s+(.+?)\s*$', text, re.IGNORECASE | re.MULTILINE):
        name = match.group(1).strip().upper()
        statement = normalize_expression(match.group(0))
        file_defs[name] = statement

    return file_defs


def is_hold_like_table(table_name, explicit_hold_names=None):
    if not table_name:
        return False

    t = str(table_name).strip().upper()

    if not t:
        return False

    explicit_hold_names = explicit_hold_names or set()

    if t.startswith('&'):
        return True
    if t in explicit_hold_names:
        return True
    if t.startswith('HOLD'):
        return True
    if t.startswith('HLD'):
        return True
    if 'HOLD' in t:
        return True

    return False


def extract_filter_parameter_mapping(text, defined_names):
    rows = []
    filter_pattern = re.compile(
        r'^\s*(WHERE|IF)\s+(.+?)(?:;)?\s*$',
        re.IGNORECASE | re.MULTILINE
    )

    for match in filter_pattern.finditer(text):
        filter_type = match.group(1).upper()
        expr = normalize_expression(match.group(2))

        if not expr or expr.upper().startswith(('TOTAL ', 'RECORDLIMIT ')):
            continue
        if filter_type == 'IF' and re.search(r'\bTHEN\b|\bELSE\b', expr, re.IGNORECASE):
            continue

        rows.append({
            'type': filter_type,
            'expression': expr,
            'parameters': extract_parameters(expr),
            'fields': extract_candidate_fields(expr, defined_names),
            'power_bi': suggest_filter_rebuild(expr),
        })

    parameter_rows = []
    seen_params = set()

    for param in extract_parameters(text):
        if param in seen_params:
            continue
        seen_params.add(param)

        parameter_rows.append({
            'type': 'PARAMETER',
            'expression': param,
            'parameters': [param],
            'fields': [],
            'power_bi': 'Create a Power BI parameter, slicer, or dynamic M query parameter.',
        })

    return rows + parameter_rows


def extract_output_formats(text):
    rows = []

    patterns = [
        (
            'PCHOLD',
            re.compile(
                r'\bON\s+TABLE\s+PCHOLD(?:\s+AS\s+([A-Za-z0-9_][\w-]*))?\s+FORMAT\s+([A-Za-z0-9_]+)',
                re.IGNORECASE
            )
        ),
        (
            'HOLD',
            re.compile(
                r'\bON\s+TABLE\s+HOLD(?:\s+AS\s+([A-Za-z0-9_][\w-]*))?(?:\s+FORMAT\s+([A-Za-z0-9_]+))?',
                re.IGNORECASE
            )
        ),
        (
            'SET ONLINE-FMT',
            re.compile(
                r'\bSET\s+ONLINE-FMT\s*=\s*([A-Za-z0-9_]+)',
                re.IGNORECASE
            )
        ),
    ]

    for command, pattern in patterns:
        for match in pattern.finditer(text):
            if command == 'SET ONLINE-FMT':
                output_name = ''
                fmt = match.group(1)
            else:
                output_name = match.group(1) or ''
                fmt = match.group(2) or ('FOCUS' if command == 'HOLD' else '')

            fmt = fmt.upper()
            rows.append({
                'command': command,
                'output_name': output_name,
                'format': fmt,
                'power_bi': suggest_output_format(fmt),
            })

    for fmt_match in re.finditer(r'\bFORMAT\s+([A-Za-z0-9_]+)', text, re.IGNORECASE):
        fmt_context = text[max(0, fmt_match.start() - 40):fmt_match.start()].upper()

        if 'PCHOLD' in fmt_context or ' HOLD' in fmt_context or '\nHOLD' in fmt_context:
            continue

        fmt = fmt_match.group(1)
        fmt = fmt.upper()
        if fmt in {'HTML', 'HTMLCSS', 'PDF', 'XLSX', 'EXL2K', 'EXCEL', 'FOCUS', 'ALPHA', 'CSV'}:
            rows.append({
                'command': 'FORMAT',
                'output_name': '',
                'format': fmt,
                'power_bi': suggest_output_format(fmt),
            })

    deduped = []
    seen = set()

    for row in rows:
        key = (row['command'], row['output_name'], row['format'])
        if key not in seen:
            seen.add(key)
            deduped.append(row)

    return deduped


def extract_join_match_mapping(text):
    rows = []

    join_pattern = re.compile(
        r'^\s*JOIN\s+(.+?)\s+IN\s+(\S+)\s+TO\s+(ALL\s+)?(.+?)\s+IN\s+(\S+)(.*)$',
        re.IGNORECASE | re.MULTILINE
    )

    for match in join_pattern.finditer(text):
        from_key = normalize_expression(match.group(1))
        from_table = match.group(2)
        join_type = 'JOIN TO ALL' if match.group(3) else 'JOIN'
        to_key = normalize_expression(match.group(4))
        to_table = match.group(5)
        raw_stmt = normalize_expression(match.group(0))

        rows.append({
            'mapping_type': 'JOIN',
            'from_table': from_table,
            'from_key': from_key,
            'join_type': join_type,
            'to_table': to_table,
            'to_key': to_key,
            'output_hold': '',
            'raw_statement': raw_stmt,
            'power_bi': 'Use model relationship or Power Query merge; TO ALL usually maps to one-to-many/many-to-one relationship behavior.',
            'suggested_power_bi_type': 'Model relationship / Power Query merge',
            'suggested_power_bi_expression_action': suggest_join_power_bi_action(
                from_table,
                from_key,
                join_type,
                to_table,
                to_key,
            ),
            'needs_manual_review': 'Yes',
            'review_reason': suggest_join_review_reason(join_type),
            'confidence': 'High',
        })

    match_block_pattern = re.compile(
        r'\bMATCH\s+FILE\s+(\S+)(.*?)(?=\nEND\b|\nMATCH\s+FILE\b|\Z)',
        re.IGNORECASE | re.DOTALL
    )

    for match in match_block_pattern.finditer(text):
        first_table = match.group(1)
        block = match.group(2)
        all_tables = [first_table] + re.findall(r'\bFILE\s+(\S+)', block, re.IGNORECASE)

        # The block contains a PRINT/BY section for the first file, then an
        # inner "FILE <name>" line marking the start of the second file's
        # own PRINT/BY section. Splitting here (rather than grabbing every
        # BY clause in the whole block indiscriminately) is what lets us
        # correctly attribute each side's real keys instead of fabricating
        # a fake shared composite key from both sides' BY clauses combined.
        second_file_match = re.search(r'\bFILE\s+(\S+)', block, re.IGNORECASE)
        if second_file_match:
            first_segment = block[:second_file_match.start()]
            second_segment = block[second_file_match.start():]
            second_table_name = second_file_match.group(1)
        else:
            first_segment = block
            second_segment = ''
            second_table_name = ''

        from_keys = re.findall(r'\bBY\s+([A-Za-z_][\w.]*)', first_segment, re.IGNORECASE)
        to_keys = re.findall(r'\bBY\s+([A-Za-z_][\w.]*)', second_segment, re.IGNORECASE)

        hold = ''
        hold_match = re.search(r'\b(?:HOLD|PCHOLD)\s+AS\s+([A-Za-z0-9_][\w-]*)', block, re.IGNORECASE)

        if hold_match:
            hold = hold_match.group(1)

        to_table_display = second_table_name or ', '.join(dict.fromkeys(all_tables[1:]))

        rows.append({
            'mapping_type': 'MATCH FILE',
            'from_table': first_table,
            'from_key': ', '.join(dict.fromkeys(from_keys)),
            'join_type': 'MATCH',
            'to_table': to_table_display,
            'to_key': ', '.join(dict.fromkeys(to_keys)),
            'output_hold': hold,
            'raw_statement': normalize_expression(match.group(0)),
            'power_bi': 'Use Power Query append/merge or model relationships depending on MATCH logic and AFTER/MORE usage.',
            'suggested_power_bi_type': 'Power Query staging query / dataflow',
            'suggested_power_bi_expression_action': suggest_match_power_bi_action(
                first_table,
                to_table_display,
                f"{', '.join(dict.fromkeys(from_keys))} (left) / {', '.join(dict.fromkeys(to_keys))} (right) — not a shared composite key",
                hold,
            ),
            'needs_manual_review': 'Yes',
            'review_reason': 'MATCH FILE behavior depends on full OLD/NEW/AFTER/MORE logic and should be manually rebuilt as merge, append, or staging logic. The two sides are matched positionally by WebFOCUS, not necessarily via a literal shared key — verify the actual matching mechanism before implementing as a SQL join.',
            'confidence': 'Medium',
        })

    return rows




def extract_conditional_formatting(text):
    """Extracts WebFOCUS DEFMACRO/STYLE conditional formatting rules.
    Deterministic — no LLM involved, so this is free and always exact. The
    results are fed into the AI build plan payload (presentation_notes)
    rather than shown as a separate standalone section."""
    rule_conditions = {}
    for name, condition in re.findall(
        r'DEFMACRO\s*=\s*([A-Za-z0-9_]+)\s*,\s*MACTYPE\s*=\s*RULE\s*,\s*WHEN\s*=\s*(.+?)\s*,\$',
        text,
        re.IGNORECASE
    ):
        rule_conditions[name.upper()] = normalize_expression(condition)

    formatting_rows = []
    seen = set()

    for match in re.finditer(
        r'TYPE\s*=\s*DATA\s*,\s*COLUMN\s*=\s*([A-Za-z0-9_]+)\s*,\s*(.*?)MACRO\s*=\s*([A-Za-z0-9_]+)\s*,\$',
        text,
        re.IGNORECASE
    ):
        column = match.group(1)
        style_attrs = normalize_expression(match.group(2)).rstrip(', ')
        macro_name = match.group(3).upper()
        condition = rule_conditions.get(macro_name, '(condition not found)')

        key = (column, style_attrs, macro_name)
        if key in seen:
            continue
        seen.add(key)

        formatting_rows.append({
            'column': column,
            'condition': condition,
            'style': style_attrs,
            'macro_name': macro_name,
        })

    return formatting_rows


def extract_drilldowns(text):
    rows = []
    seen = set()
    patterns = [
        re.compile(r'\bURL\s*=\s*([^\s,;]+)', re.IGNORECASE),
        re.compile(r'\bIBIF_ex\s*=\s*([A-Za-z0-9_.$#/-]+)', re.IGNORECASE),
        re.compile(r'\bFOCEXURL\s*=?\s*([^\s,;]+)?', re.IGNORECASE),
    ]

    for pattern in patterns:
        for match in pattern.finditer(text):
            raw = normalize_expression(match.group(0))
            target = ''
            target_match = re.search(r'\bIBIF_ex\s*=\s*([A-Za-z0-9_.$#/-]+)', raw, re.IGNORECASE)
            if target_match:
                target = target_match.group(1)
            elif match.lastindex:
                value = match.group(1) or ''
                if value.lower().endswith('.fex'):
                    target = value

            context = text[max(0, match.start() - 160): min(len(text), match.end() + 220)]
            params = extract_parameters(context)
            fields = extract_candidate_fields(context, set())
            # Dedup key deliberately excludes 'raw': the three patterns above
            # (URL=, IBIF_ex=, FOCEXURL=) frequently match different
            # sub-pieces of the SAME underlying drillthrough statement (e.g.
            # one style block with both URL= and IBIF_ex= in it). Since each
            # pattern's match text differs even though the surrounding
            # context — and therefore the target/params/fields — is
            # identical, keying on 'raw' let near-duplicate rows through.
            # Keying on the extracted target/params/fields instead collapses
            # those into a single row, while still allowing genuinely
            # distinct drillthroughs (different target or different fields)
            # to appear as separate rows.
            key = (target, tuple(params), tuple(fields))
            if key in seen:
                continue
            seen.add(key)

            rows.append({
                'raw_drilldown': raw,
                'target_report': target,
                'parameter': ', '.join(params),
                'fields': ', '.join(fields[:8]),
                'power_bi_replacement': 'Power BI drillthrough page or page navigation button',
                'review': 'Confirm target report, passed parameter fields, and expected navigation behavior.',
            })

    return rows


def source_type_from_reference(source_name, raw_reference):
    combined = f"{source_name} {raw_reference}".upper()

    if '.CSV' in combined:
        return 'CSV'
    if any(ext in combined for ext in ['.XLS', '.XLSX']):
        return 'Excel'
    if any(ext in combined for ext in ['.TXT', '.DAT', '.FTM']):
        return 'Flat file'
    if 'DISK' in combined:
        return 'File'
    if source_name and '.' in source_name:
        return 'Database / synonym'
    return 'WebFOCUS synonym / table'


def suggested_stage_name(prefix, source_name):
    clean = normalize_program_name(source_name).title().replace('_', '')
    return f"{prefix}_{clean}" if clean else f"{prefix}_Table"


def extract_source_inventory(parsed):
    rows = []
    file_definitions = parsed.get('file_definitions', {})
    sources = list(dict.fromkeys(parsed.get('real_sources', []) + parsed.get('sources', [])))

    for source in sources:
        raw_reference = file_definitions.get(str(source).upper(), '')
        source_type = source_type_from_reference(source, raw_reference)
        layer = suggested_stage_name('stg', source)

        if source_type in {'CSV', 'Excel', 'Flat file', 'File'}:
            action = f"Create Power Query source query {layer} from the FILEDEF path."
        elif source_type == 'Database / synonym':
            action = f"Create Power Query or SQL source query {layer} from the database/synonym reference."
        else:
            action = f"Create Power Query staging query {layer}; confirm the synonym's physical source."

        if not raw_reference:
            action += " FILEDEF was not found, so validate the physical source manually."

        rows.append({
            'Source Name': source,
            'Detected Source Type': source_type,
            'FILEDEF / Raw Source Reference': raw_reference,
            'Suggested Power BI Layer': layer,
            'Suggested Power BI Action': action,
            'Notes': 'Intermediate HOLD table' if is_hold_like_table(source, parsed.get('hold_names')) else 'Original report source',
        })

    return rows


def extract_table_blocks(text):
    pattern = re.compile(
        r'\b(TABLE|GRAPH)\s+FILE\s+(\S+)\s*(.*?)(?=\nEND\b|\nTABLE\s+FILE\b|\nGRAPH\s+FILE\b|\Z)',
        re.IGNORECASE | re.DOTALL
    )
    return list(pattern.finditer(text))


def summarize_table_block(block):
    parts = []
    upper = block.upper()

    if re.search(r'\bSUM\b', upper):
        parts.append('aggregates measures')
    if re.search(r'\bPRINT\b', upper):
        parts.append('selects/detail rows')
    if re.search(r'\bCOMPUTE\b', upper):
        parts.append('creates computed fields')
    if re.search(r'\bWHERE\b|\bIF\b', upper):
        parts.append('filters rows')
    if re.search(r'\bACROSS\b', upper):
        parts.append('pivots categories with ACROSS')
    if re.search(r'\bHOLD\b|\bPCHOLD\b', upper):
        parts.append('writes an output/HOLD table')

    return '; '.join(parts) if parts else 'reads source table'


def extract_key_fields(block):
    keys = []
    for label, pattern in [
        ('BY', r'\bBY\s+([A-Za-z_][\w.]*)'),
        ('ACROSS', r'\bACROSS\s+([A-Za-z_][\w.]*)'),
    ]:
        for value in re.findall(pattern, block, re.IGNORECASE):
            if value.upper() not in {'TABLE', 'ON', 'END'}:
                keys.append(f"{label} {value}")
    return ', '.join(dict.fromkeys(keys))


def extract_block_formulas(block):
    formulas = []
    for field, formula in re.findall(
        r'\bCOMPUTE\s+([A-Za-z_]\w*)\s*/\s*[A-Za-z0-9%.]+\s*=\s*(.*?);',
        block,
        re.IGNORECASE | re.DOTALL
    ):
        formulas.append(f"{field} = {normalize_expression(formula)}")
    return '\n'.join(formulas)


def extract_block_filters(block):
    filters = []
    for kind, expr in re.findall(r'^\s*(WHERE|IF)\s+(.+?)(?:;)?\s*$', block, re.IGNORECASE | re.MULTILINE):
        expr = normalize_expression(expr)
        if expr and not expr.upper().startswith(('TOTAL ', 'RECORDLIMIT ')):
            filters.append(f"{kind.upper()} {expr}")
    return '\n'.join(filters)


def extract_block_measures(block, defined_names):
    ss = re.search(
        r'(?:SUM|PRINT)\b(.*?)(?=\nBY\b|\nWHERE\b|\nON\s+TABLE\b|\Z)',
        block,
        re.IGNORECASE | re.DOTALL
    )
    if not ss:
        return ''
    return ', '.join(extract_print_sum_fields(ss.group(1), defined_names))


def extract_hold_lineage(text, parsed):
    rows = []
    clean_text = strip_comments(text)
    defined_names = {f['field'].upper() for f in parsed.get('define_fields', [])}
    step_no = 1

    for join in parsed.get('join_match_mapping', []):
        if join['mapping_type'] != 'JOIN':
            continue

        rows.append({
            'Step #': step_no,
            'Step Type': 'JOIN',
            'Input Table(s)': f"{join['from_table']}, {join['to_table']}",
            'What Happens In This Step': f"Joins {join['from_table']}[{join['from_key']}] to {join['to_table']}[{join['to_key']}].",
            'Output Table': join.get('output_hold', ''),
            'Output Role': 'Join context',
            'Key Fields / BY / ACROSS': f"{join['from_key']} = {join['to_key']}",
            'Formulas Created': '',
            'Filters Applied': '',
            'Power BI Table Suggestion': '',
            'Power BI Action': join.get('suggested_power_bi_expression_action', ''),
            'Needs Manual Review': join.get('needs_manual_review', 'Yes'),
        })
        step_no += 1

    for match in extract_table_blocks(clean_text):
        command = match.group(1).upper()
        source = match.group(2)
        block = match.group(3)
        hold_match = re.search(
            r'\bON\s+TABLE\s+(?:PCHOLD|HOLD)(?:\s+AS\s+([A-Za-z0-9_][\w-]*))?(?:\s+FORMAT\s+([A-Za-z0-9_]+))?',
            block,
            re.IGNORECASE
        )
        output = ''
        output_role = 'Final Report Dataset'

        if hold_match:
            output = hold_match.group(1) or 'HOLD'
            output_role = 'Intermediate HOLD' if hold_match.group(1) else 'Default HOLD'

        measures = extract_block_measures(block, defined_names)
        keys = extract_key_fields(block)
        formulas = extract_block_formulas(block)
        filters = extract_block_filters(block)
        table_prefix = 'final' if output_role == 'Final Report Dataset' else 'stg'
        power_bi_table = suggested_stage_name(table_prefix, output or source)
        action_parts = []

        if output_role in {'Intermediate HOLD', 'Default HOLD'}:
            action_parts.append('Create this as a Power Query staging query/dataflow step.')
        else:
            action_parts.append('Use this as the final semantic model table or visual dataset.')
        if measures:
            action_parts.append(f"Rebuild SUM/PRINT fields: {measures}.")
        if keys:
            action_parts.append(f"Keep grouping/category fields: {keys}.")
        if filters:
            action_parts.append('Apply row filters before load or as report/page filters.')
        if 'ACROSS' in keys.upper():
            action_parts.append('For stacked visuals, unpivot ACROSS/category columns into a long table.')

        rows.append({
            'Step #': step_no,
            'Step Type': command,
            'Input Table(s)': source,
            'What Happens In This Step': summarize_table_block(block),
            'Output Table': output,
            'Output Role': output_role,
            'Key Fields / BY / ACROSS': keys,
            'Formulas Created': formulas,
            'Filters Applied': filters,
            'Power BI Table Suggestion': power_bi_table,
            'Power BI Action': ' '.join(action_parts),
            'Needs Manual Review': 'Yes',
        })
        step_no += 1

    for match_row in parsed.get('join_match_mapping', []):
        if match_row['mapping_type'] != 'MATCH FILE':
            continue

        rows.append({
            'Step #': step_no,
            'Step Type': 'MATCH FILE',
            'Input Table(s)': ', '.join(v for v in [match_row['from_table'], match_row['to_table']] if v),
            'What Happens In This Step': 'MATCH FILE creates an intermediate combined result.',
            'Output Table': match_row.get('output_hold', ''),
            'Output Role': 'Intermediate HOLD' if match_row.get('output_hold') else 'Combined result',
            'Key Fields / BY / ACROSS': match_row.get('from_key', ''),
            'Formulas Created': '',
            'Filters Applied': '',
            'Power BI Table Suggestion': suggested_stage_name('stg', match_row.get('output_hold') or match_row.get('from_table')),
            'Power BI Action': match_row.get('suggested_power_bi_expression_action', ''),
            'Needs Manual Review': match_row.get('needs_manual_review', 'Yes'),
        })
        step_no += 1

    return rows


def decode_pairs_from_formula(formula):
    text_value = normalize_expression(formula)
    match = re.search(r'\bDECODE\s+([A-Za-z_][\w.]*)\s*\((.*?)\)', text_value, re.IGNORECASE)
    if not match:
        match = re.search(r'\bDECODE\s+([A-Za-z_][\w.]*)\s+(.*)', text_value, re.IGNORECASE)
    if not match:
        return '', []

    source_field = match.group(1)
    tokens = re.findall(r"'[^']*'|\"[^\"]*\"|\S+", match.group(2).strip())
    cleaned = [t.strip().strip("'\"") for t in tokens if t.strip()]
    pairs = []

    for idx in range(0, len(cleaned) - 1, 2):
        pairs.append((cleaned[idx], cleaned[idx + 1]))

    return source_field, pairs


def extract_mapping_table_preview(parsed):
    rows = []

    for item in parsed.get('formula_mapping', []):
        if 'Decode/Mapping' not in item.get('formula_type', ''):
            continue

        source_field, pairs = decode_pairs_from_formula(item.get('formula', ''))
        if not source_field or not pairs:
            continue

        table_name = f"map_{source_field}_{item.get('field', 'Value')}"
        for source_value, mapped_value in pairs:
            rows.append({
                'Mapping Table Name': table_name,
                'Source Field': source_field,
                'Source Value': source_value,
                'Mapped Value': mapped_value,
                'Derived Field': item.get('field', ''),
                'Suggested Power BI Action': f"Create {table_name} as a mapping table and merge it in Power Query on {source_field}.",
            })

    return rows


def recommend_final_dataset(parsed):
    final_steps = [
        row for row in parsed.get('hold_lineage', [])
        if row.get('Output Role') == 'Final Report Dataset'
    ]
    last_step = final_steps[-1] if final_steps else (parsed.get('hold_lineage') or [{}])[-1]
    measures = ', '.join(dict.fromkeys(
        f['field'] for f in parsed.get('sum_real', []) + parsed.get('sum_calc', [])
    ))
    categories = ', '.join(dict.fromkeys(
        f['field'] for f in parsed.get('by_real', []) + parsed.get('by_calc', [])
    ))
    has_across = any('ACROSS' in row.get('Key Fields / BY / ACROSS', '').upper() for row in parsed.get('hold_lineage', []))
    has_graph = any(row.get('Step Type') == 'GRAPH' for row in parsed.get('hold_lineage', []))

    if has_across:
        shape = 'Matrix / crosstab (ACROSS pivot detected)'
        reason = 'WebFOCUS uses ACROSS to pivot a field into columns. This is a wide/crosstab shape, not a long table — Power BI should either mirror it in a Matrix visual, or unpivot the ACROSS field back into rows in Power Query if a flat fact table is preferred.'
    elif len([m for m in measures.split(', ') if m]) > 1:
        shape = 'Long / unpivoted'
        reason = 'WebFOCUS uses multiple measures. Power BI stacked charts usually work best when category/type is stored as rows.'
    else:
        shape = 'Wide or standard fact table'
        reason = 'Detected output can likely be rebuilt as a normal fact/dimension model table without forced unpivoting.'

    flow = ' -> '.join(
        row.get('Output Table') or row.get('Input Table(s)', '')
        for row in parsed.get('hold_lineage', [])
        if row.get('Input Table(s)') or row.get('Output Table')
    )

    return [{
        'Recommended Final Dataset': last_step.get('Power BI Table Suggestion') or 'final_ReportDataset',
        'Dataset Shape': shape,
        'Reason': reason,
        'Suggested Power BI Visual / Output': 'Power BI chart visual' if has_graph else output_type_text(parsed) or 'Power BI report visual/table',
        'Source Tables / HOLD Flow': flow,
        'Measures / Value Columns': measures,
        'Legend / Category Fields': categories,
        'Needs Manual Review': 'Yes',
    }]


def analyze_sql_view_need(parsed):
    source_count = len(parsed.get('real_sources', []))
    join_rows = parsed.get('join_match_mapping', [])
    lineage_rows = parsed.get('hold_lineage', [])
    formula_rows = parsed.get('formula_mapping', [])
    mapping_rows = parsed.get('mapping_table_preview', [])
    output_formats = output_type_text(parsed).upper()

    join_count = len(join_rows)
    hold_count = sum(1 for row in lineage_rows if 'HOLD' in str(row.get('Output Role', '')).upper())
    match_count = sum(1 for row in join_rows if row.get('mapping_type') == 'MATCH FILE')
    join_to_all_count = sum(1 for row in join_rows if str(row.get('join_type', '')).upper() == 'JOIN TO ALL')
    complex_formula_count = sum(
        1 for row in formula_rows
        if any(label in row.get('formula_type', '') for label in ['Decode/Mapping', 'Date/Time', 'Parameter-based'])
    )

    score = (
        join_count * 2
        + hold_count * 2
        + match_count * 3
        + join_to_all_count * 3
        + len(mapping_rows)
        + complex_formula_count
    )

    if source_count >= 3 or match_count or join_to_all_count or join_count >= 2 or hold_count >= 3 or score >= 8:
        need = 'Recommended'
        reason = 'Complex JOIN/HOLD/MATCH logic is easier to validate and reuse as a SQL view before Power BI.'
        path = 'SQL View -> Power Query -> DAX -> Visual'
        action = 'Create SQL view for joins/HOLD logic, then connect Power BI and finish shaping/reporting.'
    elif join_count == 1 or hold_count in {1, 2} or complex_formula_count >= 2:
        need = 'Optional'
        reason = 'The report has moderate shaping logic. Power Query can handle it, but SQL view may be cleaner if reused.'
        path = 'Power Query -> DAX -> Visual'
        action = 'Use Power Query first; consider SQL view if performance, reuse, or governance is important.'
    else:
        need = 'Not Needed'
        reason = 'The report appears straightforward enough for Power Query and the Power BI visual layer.'
        path = 'Power Query -> Visual'
        action = 'Load source, apply filters/calculations in Power Query, then build the report visual.'

    if 'GRAPH' in output_formats and 'Visual' not in path:
        path = f"{path} -> Visual"

    return {
        'need': need,
        'reason': reason,
        'build_path': path,
        'action': action,
        'score': score,
    }


def infer_report_type(parsed):
    output_text = output_type_text(parsed).upper()
    has_graph = any(row.get('Step Type') == 'GRAPH' for row in parsed.get('hold_lineage', []))
    has_across = any('ACROSS' in row.get('Key Fields / BY / ACROSS', '').upper() for row in parsed.get('hold_lineage', []))
    join_count = len(parsed.get('join_match_mapping', []))
    hold_count = sum(1 for row in parsed.get('hold_lineage', []) if 'HOLD' in str(row.get('Output Role', '')).upper())

    if has_graph or 'GRAPH' in output_text:
        return 'Dashboard / chart'
    if has_across:
        return 'Matrix / pivot report'
    if join_count >= 2 or hold_count >= 2:
        return 'Complex multi-step report'
    if parsed.get('sum_real') or parsed.get('sum_calc'):
        return 'Summary report'
    return 'Detail table'


def infer_report_purpose(fex_name, parsed):
    base = Path(str(fex_name)).stem.replace('_', ' ').replace('-', ' ').strip()
    report_type = infer_report_type(parsed).lower()
    sources = ', '.join(parsed.get('real_sources', [])[:3])

    if sources:
        return f"{base} {report_type} using {sources}"
    return f"{base} {report_type}"


def build_power_bi_plan(parsed):
    rows = []
    step = 1
    sql_view = analyze_sql_view_need(parsed)

    if sql_view['need'] in {'Recommended', 'Optional'}:
        rows.append({
            'Plan Step': step,
            'Power BI Layer': 'SQL View',
            'WebFOCUS Object': 'JOIN/HOLD/MATCH logic',
            'What To Build': sql_view['action'],
            'Why': sql_view['reason'],
            'Manual Review': 'Yes',
        })
        step += 1

    for source in parsed.get('source_inventory', []):
        rows.append({
            'Plan Step': step,
            'Power BI Layer': source['Suggested Power BI Layer'],
            'WebFOCUS Object': source['Source Name'],
            'What To Build': source['Suggested Power BI Action'],
            'Why': 'Start with source/staging queries before rebuilding HOLD outputs.',
            'Manual Review': 'Yes' if not source['FILEDEF / Raw Source Reference'] else 'No',
        })
        step += 1

    for lineage in parsed.get('hold_lineage', []):
        rows.append({
            'Plan Step': step,
            'Power BI Layer': lineage['Power BI Table Suggestion'],
            'WebFOCUS Object': lineage['Output Table'] or lineage['Input Table(s)'],
            'What To Build': lineage['Power BI Action'],
            'Why': lineage['What Happens In This Step'],
            'Manual Review': lineage['Needs Manual Review'],
        })
        step += 1

    for mapping in parsed.get('mapping_table_preview', []):
        rows.append({
            'Plan Step': step,
            'Power BI Layer': mapping['Mapping Table Name'],
            'WebFOCUS Object': mapping['Derived Field'],
            'What To Build': mapping['Suggested Power BI Action'],
            'Why': 'DECODE logic is easier to maintain as a lookup/mapping table.',
            'Manual Review': 'Yes',
        })
        step += 1

    for final_dataset in parsed.get('final_dataset_plan', []):
        rows.append({
            'Plan Step': step,
            'Power BI Layer': final_dataset['Recommended Final Dataset'],
            'WebFOCUS Object': 'Final output',
            'What To Build': f"Build {final_dataset['Dataset Shape']} dataset for {final_dataset['Suggested Power BI Visual / Output']}.",
            'Why': final_dataset['Reason'],
            'Manual Review': final_dataset['Needs Manual Review'],
        })

    return rows

def parse_fex(fex_text):
    text = strip_comments(fex_text)
    explicit_hold_names = extract_hold_names(text)

    result = {
        'sources': [],
        'file_definitions': extract_file_definitions(text),
        'define_fields': [],
        'compute_fields': [],
        'sum_real': [],
        'sum_calc': [],
        'by_real': [],
        'by_calc': [],
        'source_fields': [],
        'calculated_counts': {},
        'source_name_set': set(),
        'calculated_name_set': set(),
        'real_sources': [],
        'hold_names': explicit_hold_names,
        'filter_parameter_mapping': [],
        'formula_mapping': [],
        'output_formats': [],
        'join_match_mapping': [],
        'source_inventory': [],
        'hold_lineage': [],
        'mapping_table_preview': [],
        'final_dataset_plan': [],
        'power_bi_build_plan': [],
        'drilldowns': [],
        'conditional_formatting': [],
    }

    table_src = re.findall(r'TABLE\s+FILE\s+(\S+)', text, re.IGNORECASE)
    define_src = re.findall(r'DEFINE\s+FILE\s+(\S+)', text, re.IGNORECASE)

    result['sources'] = list(dict.fromkeys(table_src + define_src))

    result['real_sources'] = [
        s for s in result['sources']
        if not is_hold_like_table(s, explicit_hold_names)
    ]

    primary = result['sources'][0] if result['sources'] else ''
    def_src = define_src[0] if define_src else primary

    for block in re.findall(
        r'DEFINE\s+FILE\s+\S+\s*(.*?)END',
        text,
        re.IGNORECASE | re.DOTALL
    ):
        for fname, fmt, formula in re.findall(
            r'([A-Za-z_]\w*)\s*/\s*([A-Za-z0-9%.]+)\s*=\s*(.*?);',
            block,
            re.DOTALL
        ):
            result['define_fields'].append({
                'field': fname,
                'format': fmt,
                'formula': ' '.join(formula.split()),
                'source': def_src,
            })

    defined_names = {f['field'].upper() for f in result['define_fields']}
    raw_set = set()

    for f in result['define_fields']:
        f['raw_fields'] = raw_db_fields(f['formula'], defined_names)
        formula_type = classify_formula(f['formula'])

        result['formula_mapping'].append({
            'formula_source': 'DEFINE',
            'field': f['field'],
            'format': f['format'],
            'formula_type': formula_type,
            'formula': f['formula'],
            'raw_fields': f['raw_fields'],
            'parameters': extract_parameters(f['formula']),
            'power_bi': suggest_formula_rebuild(formula_type),
        })

        for r in f['raw_fields']:
            raw_set.add((r, f['source']))

    for tbl_src, block in re.findall(
        r'TABLE\s+FILE\s+(\S+)\s*(.*?)(?=\nEND\b|\Z)',
        text,
        re.IGNORECASE | re.DOTALL
    ):
        for fname, fmt, formula, alias in re.findall(
            r'COMPUTE\s+([A-Za-z_]\w*)\s*/\s*([A-Za-z0-9%.]+)\s*=\s*(.*?);'
            r'(?:\s*AS\s*[\'"]([^\'"]*)[\'"])?',
            block,
            re.IGNORECASE | re.DOTALL
        ):
            fc = ' '.join(formula.split())
            raws = raw_db_fields(fc, defined_names)

            result['compute_fields'].append({
                'field': fname,
                'format': fmt,
                'formula': fc,
                'alias': alias or '',
                'source': tbl_src,
                'raw_fields': raws,
            })

            formula_type = classify_formula(fc)

            result['formula_mapping'].append({
                'formula_source': 'COMPUTE',
                'field': fname,
                'format': fmt,
                'formula_type': formula_type,
                'formula': fc,
                'raw_fields': raws,
                'parameters': extract_parameters(fc),
                'power_bi': suggest_formula_rebuild(formula_type),
            })

            for r in raws:
                raw_set.add((r, tbl_src))

        ss = re.search(
            r'(?:SUM|PRINT)\b(.*?)(?=\nBY\b|\nWHERE\b|\nON\s+TABLE\b|\Z)',
            block,
            re.IGNORECASE | re.DOTALL
        )

        if ss:
            for fn in extract_print_sum_fields(ss.group(1), defined_names):
                if fn.upper() in defined_names:
                    result['sum_calc'].append({'field': fn, 'source': tbl_src})
                else:
                    result['sum_real'].append({'field': fn, 'source': tbl_src})
                    raw_set.add((fn, tbl_src))

        for m in re.finditer(r'\bBY\s+([A-Za-z_]\w*)', block, re.IGNORECASE):
            fn = m.group(1)

            if fn.upper() in ('TABLE', 'ON', 'END'):
                continue

            if fn.upper() in defined_names:
                result['by_calc'].append({'field': fn, 'source': tbl_src})
            else:
                result['by_real'].append({'field': fn, 'source': tbl_src})
                raw_set.add((fn, tbl_src))

    seen = set()

    for fn, src in sorted(raw_set):
        if (fn, src) not in seen:
            seen.add((fn, src))
            result['source_fields'].append({'field': fn, 'source': src})

    calc_names = (
        [f['field'] for f in result['define_fields']]
        + [f['field'] for f in result['compute_fields']]
    )

    result['calculated_counts'] = dict(Counter(calc_names))
    result['calculated_name_set'] = set(calc_names)
    result['source_name_set'] = {f['field'] for f in result['source_fields']}
    all_defined_names = {name.upper() for name in calc_names}
    result['filter_parameter_mapping'] = extract_filter_parameter_mapping(text, all_defined_names)
    result['output_formats'] = extract_output_formats(text)
    result['join_match_mapping'] = extract_join_match_mapping(text)
    result['source_inventory'] = extract_source_inventory(result)
    result['hold_lineage'] = extract_hold_lineage(text, result)
    result['mapping_table_preview'] = extract_mapping_table_preview(result)
    result['final_dataset_plan'] = recommend_final_dataset(result)
    result['power_bi_build_plan'] = build_power_bi_plan(result)
    result['drilldowns'] = extract_drilldowns(text)
    result['conditional_formatting'] = extract_conditional_formatting(text)

    return result


def _upper_set(values):
    return frozenset(
        normalize_expression(v).upper()
        for v in values
        if normalize_expression(v)
    )


def _formula_signature(parsed):
    return frozenset(
        (
            item['formula_source'].upper(),
            item['field'].upper(),
            normalize_expression(item['formula']).upper(),
            item.get('format', '').upper(),
        )
        for item in parsed['formula_mapping']
    )


def _filter_signature(parsed):
    return frozenset(
        (
            item['type'].upper(),
            normalize_expression(item['expression']).upper(),
        )
        for item in parsed['filter_parameter_mapping']
        if item['type'].upper() in {'WHERE', 'IF'}
    )


def _join_signature(parsed):
    return frozenset(
        (
            item['mapping_type'].upper(),
            item['from_table'].upper(),
            normalize_expression(item['from_key']).upper(),
            item['join_type'].upper(),
            item['to_table'].upper(),
            normalize_expression(item['to_key']).upper(),
            item.get('output_hold', '').upper(),
        )
        for item in parsed['join_match_mapping']
    )


def _output_signature(parsed):
    return frozenset(
        (
            item['command'].upper(),
            item['output_name'].upper(),
            item['format'].upper(),
        )
        for item in parsed['output_formats']
    )


def compute_fex_profile(parsed):
    real_tables = _upper_set(parsed['real_sources'])
    source_fields = _upper_set(f['field'] for f in parsed['source_fields'])
    shown_fields = _upper_set(
        [f['field'] for f in parsed['sum_real']]
        + [f['field'] for f in parsed['sum_calc']]
        + [f['field'] for f in parsed['by_real']]
        + [f['field'] for f in parsed['by_calc']]
    )
    formula_fields = _upper_set(
        [f['field'] for f in parsed['define_fields']]
        + [f['field'] for f in parsed['compute_fields']]
    )
    all_fields = source_fields | shown_fields | formula_fields

    if not real_tables and not all_fields:
        return None

    return {
        'real_tables': real_tables,
        'source_fields': source_fields,
        'shown_fields': shown_fields,
        'formula_fields': formula_fields,
        'all_fields': all_fields,
        'formulas': _formula_signature(parsed),
        'filters': _filter_signature(parsed),
        'joins': _join_signature(parsed),
        'outputs': _output_signature(parsed),
    }


def exact_duplicate_key(profile):
    if profile is None:
        return None

    return (
        profile['real_tables'],
        profile['source_fields'],
        profile['shown_fields'],
        profile['formulas'],
        profile['filters'],
        profile['joins'],
        profile['outputs'],
    )


def field_similarity(left_fields, right_fields):
    if not left_fields and not right_fields:
        return 1.0
    if not left_fields or not right_fields:
        return 0.0

    return len(left_fields & right_fields) / len(left_fields | right_fields)


def profile_difference_summary(base, other):
    differences = []

    for label, key in [
        ('fields', 'all_fields'),
        ('filters', 'filters'),
        ('formulas', 'formulas'),
        ('joins', 'joins'),
        ('outputs', 'outputs'),
    ]:
        if base[key] != other[key]:
            differences.append(label)

    return ', '.join(differences) if differences else 'No meaningful differences'


def build_duplicate_analysis(parsed_results):
    records = []
    exact_groups = defaultdict(list)
    table_groups = defaultdict(list)

    for folder, fex_name, parsed in parsed_results:
        profile = compute_fex_profile(parsed) if parsed is not None else None
        record = {
            'folder': folder,
            'fex_name': fex_name,
            'parsed': parsed,
            'profile': profile,
            'category': 'Unparsed' if profile is None else 'Unique',
            'group_id': '',
            'group_size': 1,
            'exact_matches': [],
            'near_matches': [],
            'same_source_matches': [],
            'best_similarity': 0.0,
            'difference_summary': '',
        }
        records.append(record)

        if profile is not None:
            exact_groups[exact_duplicate_key(profile)].append(record)
            table_groups[profile['real_tables']].append(record)

    group_counter = 1

    for members in exact_groups.values():
        if len(members) <= 1:
            continue

        group_id = f'Exact {group_counter}'
        group_counter += 1

        names = [m['fex_name'] for m in members]
        for record in members:
            record['category'] = 'Exact Duplicate'
            record['group_id'] = group_id
            record['group_size'] = len(members)
            record['exact_matches'] = [name for name in names if name != record['fex_name']]
            record['best_similarity'] = 1.0
            record['difference_summary'] = 'Exact same source tables, fields, formulas, filters, joins, and outputs'

    for table_key, members in table_groups.items():
        if not table_key or len(members) <= 1:
            continue

        for record in members:
            if record['category'] == 'Exact Duplicate':
                continue

            best_near = []
            same_source = []
            best_similarity = 0.0
            difference_notes = []

            for other in members:
                if other is record:
                    continue

                sim = field_similarity(record['profile']['all_fields'], other['profile']['all_fields'])
                best_similarity = max(best_similarity, sim)

                if sim >= 0.80:
                    if (
                        record['profile']['filters'] != other['profile']['filters']
                        or record['profile']['formulas'] != other['profile']['formulas']
                        or record['profile']['joins'] != other['profile']['joins']
                        or record['profile']['outputs'] != other['profile']['outputs']
                    ):
                        best_near.append(other['fex_name'])
                        difference_notes.append(profile_difference_summary(record['profile'], other['profile']))
                    else:
                        same_source.append(other['fex_name'])
                else:
                    same_source.append(other['fex_name'])

            if best_near:
                record['category'] = 'Near Duplicate'
                record['near_matches'] = sorted(set(best_near))
                record['group_id'] = f'Near Source {abs(hash(table_key)) % 100000}'
                record['group_size'] = len(best_near) + 1
                record['difference_summary'] = '; '.join(sorted(set(difference_notes))) or '80%+ same fields with logic differences'
            elif same_source:
                record['category'] = 'Same Data Source'
                record['same_source_matches'] = sorted(set(same_source))
                record['group_id'] = f'Source {abs(hash(table_key)) % 100000}'
                record['group_size'] = len(same_source) + 1
                record['difference_summary'] = 'Same real source tables with different fields or report logic'

            record['best_similarity'] = max(record['best_similarity'], best_similarity)

    for record in records:
        if record['category'] == 'Unique':
            record['difference_summary'] = 'No meaningful match found'
        elif record['category'] == 'Unparsed':
            record['difference_summary'] = 'Could not parse enough source tables or fields'

    return records


def duplicate_counts(duplicate_records):
    counts = Counter(record['category'] for record in duplicate_records)
    return {
        'exact': counts.get('Exact Duplicate', 0),
        'near': counts.get('Near Duplicate', 0),
        'same_source': counts.get('Same Data Source', 0),
        'unique': counts.get('Unique', 0),
        'unparsed': counts.get('Unparsed', 0),
    }



def build_validation_rows_raw(
    file_name,
    sql_view_need='',
    has_join=False,
    has_match=False,
    dataset_shape='',
    has_drilldown=False,
):
    rows = []

    def add_check(category, check, rule):
        rows.append({
            'File Name': file_name,
            'Check Category': category,
            'Validation Check': check,
            'Trigger Rule': rule,
        })

    if sql_view_need == 'Recommended':
        add_check(
            'SQL / Data Validation',
            'Validate SQL view output before connecting Power BI.',
            'SQL View Need = Recommended',
        )

    if has_join:
        add_check(
            'SQL / Data Validation',
            'Check join key formatting, nulls, duplicates, and cardinality.',
            'JOIN/MATCH detected',
        )

    add_check(
        'SQL / Data Validation',
        'Compare final row count between WebFOCUS output and Power BI dataset.',
        'Always',
    )
    add_check(
        'Business Total Validation',
        'Validate totals for the main measure/value columns.',
        'Always',
    )

    if has_match:
        add_check(
            'Business Total Validation',
            'MATCH FILE output validated against WebFOCUS row counts and business totals.',
            'MATCH FILE detected',
        )

    add_check(
        'Report Logic Validation',
        'Check filters and parameters match the WebFOCUS report.',
        'Always',
    )
    add_check(
        'Report Logic Validation',
        'Confirm final visual type and grouping fields.',
        'Always',
    )

    if str(dataset_shape or '').startswith('Long') or 'ACROSS' in str(dataset_shape or '').upper() or 'CROSSTAB' in str(dataset_shape or '').upper():
        add_check(
            'Report Logic Validation',
            'Confirm unpivoted/crosstab category rows match the original stacked/matrix output.',
            'Long/unpivoted or crosstab dataset detected',
        )

    if has_drilldown:
        add_check(
            'Interaction Validation',
            'Drillthrough opens the correct detail page and passes the expected field/parameter.',
            'Drilldown detected',
        )

    return rows


def build_validation_rows(report_row, join_df, final_df, drilldown_df=None):
    file_name = report_row.get('FEX Name', '')
    has_join = join_df is not None and not join_df.empty
    has_match = False
    if has_join and 'Mapping Type' in join_df.columns:
        has_match = (join_df['Mapping Type'].astype(str) == 'MATCH FILE').any()

    dataset_shape = ''
    if final_df is not None and not final_df.empty:
        dataset_shape = str(final_df.iloc[0].get('Dataset Shape', ''))

    has_drilldown = drilldown_df is not None and not drilldown_df.empty

    return build_validation_rows_raw(
        file_name=file_name,
        sql_view_need=report_row.get('SQL View Need', ''),
        has_join=has_join,
        has_match=has_match,
        dataset_shape=dataset_shape,
        has_drilldown=has_drilldown,
    )


def build_display_tables(parsed_results, duplicate_records, allowed_program_names, matched_pairs):
    duplicate_lookup = {
        (record['folder'], record['fex_name']): record
        for record in duplicate_records
    }

    overview_rows = []
    field_rows = []
    filter_rows = []
    formula_rows = []
    join_rows = []
    duplicate_rows = []
    source_rows = []
    lineage_rows = []
    mapping_rows = []
    final_dataset_rows = []
    build_plan_rows = []
    drilldown_rows = []
    conditional_formatting_rows = []
    validation_rows = []

    for folder, fex_name, parsed in parsed_results:
        dup = duplicate_lookup.get((folder, fex_name), {})
        profile = dup.get('profile') or {}
        output_text = output_type_text(parsed) if parsed is not None else ''
        sql_view = analyze_sql_view_need(parsed) if parsed is not None else {
            'need': 'Manual Review',
            'build_path': 'Needs Review',
            'action': 'Review parser output before choosing SQL View, Power Query, DAX, or visual layer.',
            'score': 0,
        }
        complexity_score = (
            len(parsed['formula_mapping'])
            + len(parsed['filter_parameter_mapping'])
            + len(parsed['join_match_mapping']) * 2
            + len(parsed['hold_lineage'])
        ) if parsed is not None else 999
        if parsed is None:
            complexity = 'Manual Review'
        elif complexity_score >= 18 or sql_view['need'] == 'Recommended':
            complexity = 'High'
        elif complexity_score >= 9 or sql_view['need'] == 'Optional':
            complexity = 'Medium'
        else:
            complexity = 'Low'
        main_source = ''
        if parsed is not None and parsed.get('real_sources'):
            main_source = parsed['real_sources'][0]

        overview_rows.append({
            'File Path': folder,
            'FEX Name': fex_name,
            'Report': fex_name,
            'Purpose': infer_report_purpose(fex_name, parsed) if parsed is not None else 'Needs parser review',
            'Type': infer_report_type(parsed) if parsed is not None else 'Manual review',
            'Complexity': complexity,
            'Duplicate Group': dup.get('group_id') or dup.get('category', 'Unique'),
            'Main Source': main_source,
            'SQL View Need': sql_view['need'],
            'Build Path': sql_view['build_path'],
            'Power BI Action': sql_view['action'],
            'Status': 'Needs Review' if complexity in {'High', 'Manual Review'} or sql_view['need'] == 'Recommended' else 'Ready',
            'Source Tables': ', '.join(sorted(profile.get('real_tables', []))),
            'Field Count': len(profile.get('all_fields', [])),
            'Formula Count': len(parsed['formula_mapping']) if parsed is not None else 0,
            'Filter Count': len(parsed['filter_parameter_mapping']) if parsed is not None else 0,
            'Join / Match Count': len(parsed['join_match_mapping']) if parsed is not None else 0,
            'Drilldown Count': len(parsed['drilldowns']) if parsed is not None else 0,
            'HOLD Lineage Steps': len(parsed['hold_lineage']) if parsed is not None else 0,
            'Build Plan Steps': len(parsed['power_bi_build_plan']) if parsed is not None else 0,
            'Mapping Table Rows': len(parsed['mapping_table_preview']) if parsed is not None else 0,
            'Recommended Final Dataset': parsed['final_dataset_plan'][0]['Recommended Final Dataset'] if parsed is not None and parsed['final_dataset_plan'] else '',
            'Output Format': output_text,
            'Duplicate Type': dup.get('category', 'Unparsed'),
            'Parse Status': 'Parsed' if parsed is not None else 'Unparsed',
        })

        if parsed is None:
            validation_rows.extend(build_validation_rows_raw(file_name=fex_name))
        else:
            validation_rows.extend(build_validation_rows_raw(
                file_name=fex_name,
                sql_view_need=sql_view['need'],
                has_join=bool(parsed.get('join_match_mapping')),
                has_match=any(row.get('mapping_type') == 'MATCH FILE' for row in parsed.get('join_match_mapping', [])),
                dataset_shape=parsed['final_dataset_plan'][0].get('Dataset Shape', '') if parsed.get('final_dataset_plan') else '',
                has_drilldown=bool(parsed.get('drilldowns')),
            ))

        duplicate_rows.append({
            'File Path': folder,
            'FEX Name': fex_name,
            'Duplicate Type': dup.get('category', 'Unparsed'),
            'Duplicate Group': dup.get('group_id', ''),
            'Duplicate Confidence': f"{dup.get('best_similarity', 0):.0%}" if dup.get('best_similarity') else '',
            'Matched With': ', '.join(
                dup.get('exact_matches', [])
                + dup.get('near_matches', [])
                + dup.get('same_source_matches', [])
            ),
            'Why Duplicate': dup.get('difference_summary', ''),
            'Differences': dup.get('difference_summary', ''),
        })

        if parsed is None:
            continue

        for row in field_inventory_value_rows(parsed, folder, fex_name):
            field_rows.append(dict(zip(FIELD_INVENTORY_HEADERS, row)))

        for item in parsed['filter_parameter_mapping']:
            filter_rows.append({
                'File Path': folder,
                'FEX Name': fex_name,
                'Filter Type': item['type'],
                'Expression': item['expression'],
                'Parameter': ', '.join(item['parameters']),
                'Fields Used': ', '.join(item['fields']),
                'Power BI Guidance': item['power_bi'],
                'Suggested Power BI Type': item.get('suggested_power_bi_type', ''),
                'Suggested Power BI Expression / Action': item.get('suggested_power_bi_expression_action', ''),
                'LLM Notes': item.get('llm_notes', ''),
                'Needs Manual Review': item.get('needs_manual_review', ''),
                'Review Reason': item.get('review_reason', ''),
                'Confidence': item.get('confidence', ''),
            })

        for item in parsed['formula_mapping']:
            formula_rows.append({
                'File Path': folder,
                'FEX Name': fex_name,
                'Formula Source': item['formula_source'],
                'Field Name': item['field'],
                'Result Datatype': item['format'],
                'Formula Type': item['formula_type'],
                'Raw WebFOCUS Formula': item['formula'],
                'Raw Columns Used': ', '.join(item['raw_fields']),
                'Parameters': ', '.join(item['parameters']),
                'Suggested Power BI Type': item.get('suggested_power_bi_type', ''),
                'Suggested Power BI Expression / Action': item.get('suggested_power_bi_expression_action', ''),
                'Needs Manual Review': item.get('needs_manual_review', ''),
                'Review Reason': item.get('review_reason', ''),
                'Confidence': item.get('confidence', ''),
            })

        for item in parsed['join_match_mapping']:
            join_rows.append({
                'File Path': folder,
                'File Name': fex_name,
                'Mapping Type': item['mapping_type'],
                'From Table': item['from_table'],
                'From Key': item['from_key'],
                'To Table': item['to_table'],
                'To Key': item['to_key'],
                'WebFOCUS Join Mode': item['join_type'],
                'Output HOLD': item['output_hold'],
                'Raw WebFOCUS Statement': item['raw_statement'],
                'Suggested Power BI Action': item.get('suggested_power_bi_expression_action', ''),
                'Needs Manual Review': item.get('needs_manual_review', ''),
                'Review Reason': item.get('review_reason', ''),
                'Confidence': item.get('confidence', ''),
            })

        for item in parsed['source_inventory']:
            row = {'File Path': folder, 'File Name': fex_name}
            row.update(item)
            source_rows.append(row)

        for item in parsed['hold_lineage']:
            row = {'File Path': folder, 'File Name': fex_name}
            row.update(item)
            lineage_rows.append(row)

        for item in parsed['mapping_table_preview']:
            row = {'File Path': folder, 'File Name': fex_name}
            row.update(item)
            mapping_rows.append(row)

        for item in parsed['final_dataset_plan']:
            row = {'File Path': folder, 'File Name': fex_name}
            row.update(item)
            final_dataset_rows.append(row)

        for item in parsed['power_bi_build_plan']:
            row = {'File Path': folder, 'File Name': fex_name}
            row.update(item)
            build_plan_rows.append(row)

        for item in parsed['drilldowns']:
            row = {'File Path': folder, 'File Name': fex_name}
            row.update(item)
            drilldown_rows.append(row)

        for item in parsed.get('conditional_formatting', []):
            row = {'File Path': folder, 'File Name': fex_name}
            row.update(item)
            conditional_formatting_rows.append(row)

    matched_lookup = defaultdict(list)
    for ra_program, fex_name in matched_pairs:
        matched_lookup[ra_program].append(fex_name)

    ra_rows = []
    for program_name in sorted(allowed_program_names):
        matched_files = sorted(set(matched_lookup.get(program_name, [])))
        ra_rows.append({
            'Resource Analyzer Program': program_name,
            'Matched FEX File': ', '.join(matched_files) if matched_files else 'Not Found in Uploaded FEX Folder/ZIP',
            'Match Status': 'Matched' if matched_files else 'Not Found',
        })

    return {
        'overview': pd.DataFrame(overview_rows),
        'fields': pd.DataFrame(field_rows),
        'filters': pd.DataFrame(filter_rows),
        'formulas': pd.DataFrame(formula_rows),
        'joins': pd.DataFrame(join_rows),
        'sources': pd.DataFrame(source_rows),
        'lineage': pd.DataFrame(lineage_rows),
        'mapping_tables': pd.DataFrame(mapping_rows),
        'final_dataset': pd.DataFrame(final_dataset_rows),
        'build_plan': pd.DataFrame(build_plan_rows),
        'drilldowns': pd.DataFrame(drilldown_rows),
        'conditional_formatting': pd.DataFrame(conditional_formatting_rows),
        'duplicates': pd.DataFrame(duplicate_rows),
        'resource_analyzer': pd.DataFrame(ra_rows),
        'validation': pd.DataFrame(validation_rows),
    }


def append_rows(ws_detail, parsed, folder, fex_name):
    row = ws_detail.max_row + 1

    source_name_set = parsed['source_name_set']
    calculated_name_set = parsed['calculated_name_set']
    calculated_counts = parsed['calculated_counts']
    step_counter = defaultdict(int)

    def get_multiple_formula_flag(fn):
        if fn in calculated_counts:
            return 'Y' if calculated_counts.get(fn, 0) > 1 else 'N'
        return ''

    def add_row(field_type, field_name, source_table, used_in, formula='', raw='', formula_step=''):
        nonlocal row

        field_role = classify_field_role(field_name, source_name_set, calculated_name_set)
        multiple_formula = get_multiple_formula_flag(field_name)
        bg, fg = FIELD_TYPE_COLORS.get(field_type, ('FFFFFF', '000000'))

        vals = [
            folder,
            fex_name,
            field_type,
            field_role,
            formula_step,
            multiple_formula,
            field_name,
            source_table,
            used_in,
            formula,
            raw,
        ]

        for col, val in enumerate(vals, 1):
            _write_cell(ws_detail, row, col, val, bg, fg)

        row += 1

    source_names_only = {f['field'] for f in parsed['source_fields']}

    for f in parsed['source_fields']:
        add_row('Source Field (DB Column)', f['field'], f['source'], 'DB Source')

    for f in parsed['define_fields']:
        step_counter[f['field']] += 1

        add_row(
            'Calculated - DEFINE',
            f['field'],
            f['source'],
            'DEFINE FILE',
            f['formula'],
            ', '.join(f['raw_fields']),
            step_counter[f['field']]
        )

    for f in parsed['compute_fields']:
        step_counter[f['field']] += 1

        add_row(
            'Calculated - COMPUTE',
            f['field'],
            f['source'],
            'TABLE/COMPUTE',
            f['formula'],
            ', '.join(f['raw_fields']),
            step_counter[f['field']]
        )

    for f in parsed['by_real']:
        if f['field'] in source_names_only:
            continue

        add_row('BY Field (Real)', f['field'], f['source'], 'BY')

    for f in parsed['by_calc']:
        add_row('BY Field (Calculated)', f['field'], f['source'], 'BY')


def write_sheet2(ws_sheet2, groups, unparsed):
    setup_sheet(ws_sheet2, SHEET2_HEADERS, SHEET2_WIDTHS)

    rows_to_write = []

    for fp, members in groups.items():
        sorted_members = sorted(members, key=lambda x: (x[0].lower(), x[1].lower()))

        if len(sorted_members) > 1:
            rep_folder, rep_fex = sorted_members[0]
            rows_to_write.append((rep_folder, rep_fex, 'Yes'))
        else:
            folder, fex_name = sorted_members[0]
            rows_to_write.append((folder, fex_name, 'No'))

    for folder, fex_name in unparsed:
        rows_to_write.append((folder, fex_name, 'Unparsed'))

    rows_to_write.sort(key=lambda x: (x[0].lower(), x[1].lower()))

    for row_num, (folder, fex_name, flag) in enumerate(rows_to_write, start=2):
        if flag == 'Yes':
            bg, fg = COLORS['s2_yes']
        elif flag == 'Unparsed':
            bg, fg = COLORS['unparsed']
        else:
            bg, fg = COLORS['s2_no']

        _write_cell(ws_sheet2, row_num, 1, folder, bg, fg)
        _write_cell(ws_sheet2, row_num, 2, fex_name, bg, fg)
        _write_cell(ws_sheet2, row_num, 3, flag, bg, fg, bold=(flag == 'Yes'))


def write_sheet3(ws_sheet3, groups, group_map, unparsed):
    setup_sheet(ws_sheet3, SHEET3_HEADERS, SHEET3_WIDTHS)

    row = 2

    dup_groups = [(fp, m) for fp, m in groups.items() if len(m) > 1]
    unique_groups = [(fp, m) for fp, m in groups.items() if len(m) == 1]

    dup_groups.sort(
        key=lambda kv: int(re.search(r'\d+', group_map.get(kv[1][0], 'Group 0')).group())
    )

    for color_index, (fp, members) in enumerate(dup_groups):
        real_tables_fp, all_fields_fp = fp
        group_label = group_map.get(members[0], '')
        group_size = len(members)
        tables_str = ', '.join(sorted(real_tables_fp))
        field_count = len(all_fields_fp)

        color_key = GROUP_COLOR_CYCLE[color_index % len(GROUP_COLOR_CYCLE)]
        bg, fg = COLORS[color_key]

        for folder, fex_name in sorted(members):
            _write_cell(ws_sheet3, row, 1, group_label, bg, fg, bold=True)
            _write_cell(ws_sheet3, row, 2, group_size, bg, fg)
            _write_cell(ws_sheet3, row, 3, folder, bg, fg)
            _write_cell(ws_sheet3, row, 4, fex_name, bg, fg)
            _write_cell(ws_sheet3, row, 5, tables_str, bg, fg)
            _write_cell(ws_sheet3, row, 6, field_count, bg, fg)
            row += 1

    bg, fg = COLORS['unique']

    for fp, members in sorted(unique_groups, key=lambda kv: kv[1][0][1].lower()):
        real_tables_fp, all_fields_fp = fp
        tables_str = ', '.join(sorted(real_tables_fp))
        field_count = len(all_fields_fp)
        folder, fex_name = members[0]

        _write_cell(ws_sheet3, row, 1, 'Unique', bg, fg)
        _write_cell(ws_sheet3, row, 2, 1, bg, fg)
        _write_cell(ws_sheet3, row, 3, folder, bg, fg)
        _write_cell(ws_sheet3, row, 4, fex_name, bg, fg)
        _write_cell(ws_sheet3, row, 5, tables_str, bg, fg)
        _write_cell(ws_sheet3, row, 6, field_count, bg, fg)
        row += 1

    if unparsed:
        bg, fg = COLORS['unparsed']

        for folder, fex_name in sorted(unparsed, key=lambda x: (x[0].lower(), x[1].lower())):
            _write_cell(ws_sheet3, row, 1, 'Unparsed', bg, fg)
            _write_cell(ws_sheet3, row, 2, 1, bg, fg)
            _write_cell(ws_sheet3, row, 3, folder, bg, fg)
            _write_cell(ws_sheet3, row, 4, fex_name, bg, fg)
            _write_cell(ws_sheet3, row, 5, '', bg, fg)
            _write_cell(ws_sheet3, row, 6, 0, bg, fg)
            row += 1


def write_sheet4(ws_sheet4, total_ra_programs, total_processed, migration_count, unique_tables):
    setup_sheet(ws_sheet4, SHEET4_HEADERS, SHEET4_WIDTHS)

    total_tables = len(unique_tables)

    summary_rows = [
        ('Total Reports Listed in Resource Analyzer', total_ra_programs),
        ('Total Resource Analyzer Reports Found and Processed', total_processed),
        ('Total Consolidated after Duplicate Elimination', migration_count),
        ('Total Unique Tables Used', total_tables),
    ]

    row_num = 2

    for metric, count in summary_rows:
        _write_cell(ws_sheet4, row_num, 1, metric, 'F2F2F2', '000000', bold=True)
        _write_cell(ws_sheet4, row_num, 2, count, 'F2F2F2', '000000')
        row_num += 1

    row_num += 2

    _write_cell(ws_sheet4, row_num, 1, 'All Unique Tables Used', '1F4E79', 'FFFFFF', bold=True)
    _write_cell(ws_sheet4, row_num, 2, 'Table Name', '1F4E79', 'FFFFFF', bold=True)

    row_num += 1

    for idx, table_name in enumerate(sorted(unique_tables), start=1):
        _write_cell(ws_sheet4, row_num, 1, idx, 'FFFFFF', '000000')
        _write_cell(ws_sheet4, row_num, 2, table_name, 'FFFFFF', '000000')
        row_num += 1


def write_sheet5(ws_sheet5, matched_pairs, allowed_program_names):
    setup_sheet(ws_sheet5, SHEET5_HEADERS, SHEET5_WIDTHS)

    row = 2
    matched_lookup = defaultdict(list)

    for ra_program, fex_name in matched_pairs:
        matched_lookup[ra_program].append(fex_name)

    for program_name in sorted(allowed_program_names):
        matched_files = ', '.join(sorted(set(matched_lookup.get(program_name, []))))

        _write_cell(ws_sheet5, row, 1, program_name, 'FFFFFF', '000000')
        _write_cell(
            ws_sheet5,
            row,
            2,
            matched_files if matched_files else 'Not Found in Uploaded FEX Folder/ZIP',
            'FFFFFF',
            '000000'
        )
        row += 1


def write_filter_parameter_sheet(ws, parsed_results):
    setup_sheet(ws, FILTER_PARAM_HEADERS, FILTER_PARAM_WIDTHS)
    row = 2

    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue

        for item in parsed['filter_parameter_mapping']:
            vals = [
    folder,
    fex_name,
    item['type'],
    item['expression'],
    ', '.join(item['parameters']),
    ', '.join(item['fields']),
]

            for col, val in enumerate(vals, 1):
                _write_cell(ws, row, col, val, 'FFFFFF', '000000')

            row += 1


def write_formula_mapping_sheet(ws, parsed_results):
    setup_sheet(ws, FORMULA_MAPPING_HEADERS, FORMULA_MAPPING_WIDTHS)
    row = 2

    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue

        for item in parsed['formula_mapping']:
            vals = [
    folder,
    fex_name,
    item['formula_source'],
    item['field'],
    item['format'],
    item['formula_type'],
    item['formula'],
    ', '.join(item['raw_fields']),
    ', '.join(item['parameters']),
]

            for col, val in enumerate(vals, 1):
                _write_cell(ws, row, col, val, 'FFFFFF', '000000')

            row += 1


def write_output_formats_sheet(ws, parsed_results):
    setup_sheet(ws, OUTPUT_FORMAT_HEADERS, OUTPUT_FORMAT_WIDTHS)
    row = 2

    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue

        for item in parsed['output_formats']:
            vals = [
                folder,
                fex_name,
                item['command'],
                item['output_name'],
                item['format'],
                item['power_bi'],
            ]

            for col, val in enumerate(vals, 1):
                _write_cell(ws, row, col, val, 'FFFFFF', '000000')

            row += 1


def write_join_match_sheet(ws, parsed_results):
    setup_sheet(ws, JOIN_MATCH_HEADERS, JOIN_MATCH_WIDTHS)
    row = 2

    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue

        for item in parsed['join_match_mapping']:
            vals = [
                folder,
                fex_name,
                item['mapping_type'],
                item['from_table'],
                item['from_key'],
                item['to_table'],
                item['to_key'],
                item['join_type'],
                item['output_hold'],
                item['raw_statement'],
            ]

            for col, val in enumerate(vals, 1):
                _write_cell(ws, row, col, val, 'FFFFFF', '000000')

            row += 1


def read_uploaded_fex(uploaded_file):
    return uploaded_file.read().decode('utf-8', errors='replace')


def collect_fex_from_zip(uploaded_zip):
    files = []

    uploaded_zip.seek(0)

    with zipfile.ZipFile(uploaded_zip, 'r') as zf:
        for name in zf.namelist():
            if name.lower().endswith('.fex'):
                try:
                    content = zf.read(name).decode('utf-8', errors='replace')
                    files.append((str(Path(name).parent), Path(name).name, content))
                except Exception as e:
                    raise ValueError(f"Failed reading {name}: {e}")

    return files


def prepare_workbook():
    wb = Workbook()

    ws_detail = wb.active
    ws_detail.title = 'Sheet1'
    setup_sheet(ws_detail, DETAIL_HEADERS, DETAIL_WIDTHS)

    ws_sheet2 = wb.create_sheet('Unique Reports')
    setup_sheet(ws_sheet2, SHEET2_HEADERS, SHEET2_WIDTHS)

    ws_sheet3 = wb.create_sheet('Duplicate Groups')
    setup_sheet(ws_sheet3, SHEET3_HEADERS, SHEET3_WIDTHS)

    ws_sheet4 = wb.create_sheet('Summary Report')
    setup_sheet(ws_sheet4, SHEET4_HEADERS, SHEET4_WIDTHS)

    ws_sheet5 = wb.create_sheet('Resource Analyzer Match')
    setup_sheet(ws_sheet5, SHEET5_HEADERS, SHEET5_WIDTHS)

    ws_filters = wb.create_sheet('Filters and Parameters')
    setup_sheet(ws_filters, FILTER_PARAM_HEADERS, FILTER_PARAM_WIDTHS)

    ws_formulas = wb.create_sheet('Formula Mapping')
    setup_sheet(ws_formulas, FORMULA_MAPPING_HEADERS, FORMULA_MAPPING_WIDTHS)

    ws_formats = wb.create_sheet('Output Formats')
    setup_sheet(ws_formats, OUTPUT_FORMAT_HEADERS, OUTPUT_FORMAT_WIDTHS)

    ws_join_match = wb.create_sheet('JOIN MATCH Mapping')
    setup_sheet(ws_join_match, JOIN_MATCH_HEADERS, JOIN_MATCH_WIDTHS)

    return (
        wb,
        ws_detail,
        ws_sheet2,
        ws_sheet3,
        ws_sheet4,
        ws_sheet5,
        ws_filters,
        ws_formulas,
        ws_formats,
        ws_join_match,
    )


def _append_row_values(ws, values, bg='FFFFFF', fg='000000', bold=False):
    cells = []

    for value in values:
        cell = WriteOnlyCell(ws, value=_excel_safe_value(value))
        cell.font = _font(fg, bold)
        cell.alignment = WRAP_TOP
        cell.fill = _fill(bg)
        cell.border = BORDER
        cells.append(cell)

    ws.append(cells)


def _setup_write_only_sheet(wb, title, headers, widths):
    ws = wb.create_sheet(title)
    hbg, hfg = COLORS['header']
    _append_row_values(ws, headers, hbg, hfg, bold=True)

    for col, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    return ws


def output_type_text(parsed):
    if parsed is None or not parsed['output_formats']:
        return ''

    values = []
    for item in parsed['output_formats']:
        label = item['command']
        if item['output_name']:
            label += f" AS {item['output_name']}"
        if item['format']:
            label += f" FORMAT {item['format']}"
        values.append(label)

    return '; '.join(dict.fromkeys(values))


def field_inventory_value_rows(parsed, folder, fex_name):
    rows = []
    source_name_set = parsed['source_name_set']
    calculated_name_set = parsed['calculated_name_set']
    file_definitions = parsed.get('file_definitions', {})
    shown_fields = {
        f['field'].upper()
        for f in (
            parsed['sum_real']
            + parsed['sum_calc']
            + parsed['by_real']
            + parsed['by_calc']
        )
    }
    output_type = output_type_text(parsed)

    def add_row(
        source_table,
        field_name,
        field_origin,
        field_role,
        formula='',
        raw_fields='',
        result_datatype='',
        formula_source='',
        is_shown=None,
    ):
        field_upper = field_name.upper()
        shown = 'Yes' if (is_shown if is_shown is not None else field_upper in shown_fields) else 'No'
        file_def = file_definitions.get(str(source_table).upper(), '')

        rows.append([
            folder,
            fex_name,
            source_table,
            file_def,
            field_name,
            field_origin,
            field_role,
            formula,
            raw_fields,
            result_datatype,
            formula_source,
            shown,
            output_type,
        ])

    source_names_only = {f['field'] for f in parsed['source_fields']}

    for f in parsed['source_fields']:
        add_row(
            f['source'],
            f['field'],
            'DB',
            classify_field_role(f['field'], source_name_set, calculated_name_set),
        )

    for f in parsed['define_fields']:
        add_row(
            f['source'],
            f['field'],
            'Both' if f['field'] in source_name_set else 'Calc',
            classify_field_role(f['field'], source_name_set, calculated_name_set),
            f['formula'],
            ', '.join(f['raw_fields']),
            f.get('format', ''),
            'DEFINE',
        )

    for f in parsed['compute_fields']:
        add_row(
            f['source'],
            f['field'],
            'Both' if f['field'] in source_name_set else 'Calc',
            classify_field_role(f['field'], source_name_set, calculated_name_set),
            f['formula'],
            ', '.join(f['raw_fields']),
            f.get('format', ''),
            'COMPUTE',
        )

    for f in parsed['by_real']:
        if f['field'] in source_names_only:
            continue
        add_row(
            f['source'],
            f['field'],
            'DB',
            classify_field_role(f['field'], source_name_set, calculated_name_set),
            is_shown=True,
        )

    for f in parsed['by_calc']:
        add_row(
            f['source'],
            f['field'],
            'Calc',
            classify_field_role(f['field'], source_name_set, calculated_name_set),
            is_shown=True,
        )

    return rows


def detail_value_rows(parsed, folder, fex_name):
    return field_inventory_value_rows(parsed, folder, fex_name)


def build_output_workbook_cloud_safe(fex_items, allowed_program_names, matched_pairs, llm_options=None):
    errors = []
    total = len(fex_items)

    progress = st.progress(0)
    status = st.empty()

    status.text("Pass 1 of 2: Parsing selected FEX files...")

    parsed_results = []

    for idx, (folder, fex_name, content) in enumerate(fex_items, start=1):
        try:
            parsed = parse_fex(content)
            parsed_results.append((folder, fex_name, parsed))
        except Exception as e:
            errors.append(f"{fex_name}: {e}")
            parsed_results.append((folder, fex_name, None))

        progress.progress(idx / total * 0.50 if total else 1.0)

    duplicate_records = build_duplicate_analysis(parsed_results)
    apply_llm_translations(parsed_results, llm_options)
    counts = duplicate_counts(duplicate_records)
    display_tables = build_display_tables(
        parsed_results,
        duplicate_records,
        allowed_program_names,
        matched_pairs,
    )
    dup_group_count = counts['exact'] + counts['near'] + counts['same_source']
    unique_count = counts['unique']
    unparsed_count = counts['unparsed']
    migration_count = counts['exact'] + counts['near'] + counts['same_source'] + counts['unique'] + counts['unparsed']

    unique_tables = {
        table.upper()
        for _, _, parsed in parsed_results
        if parsed is not None
        for table in parsed['real_sources']
    }
    total_tables = len(unique_tables)

    status.text("Pass 2 of 2: Creating low-memory Excel workbook...")
    wb = Workbook(write_only=True)

    ws_detail = _setup_write_only_sheet(wb, 'Field Inventory', FIELD_INVENTORY_HEADERS, FIELD_INVENTORY_WIDTHS)
    ws_duplicates = _setup_write_only_sheet(wb, 'Duplicate Analysis', DUPLICATE_ANALYSIS_HEADERS, DUPLICATE_ANALYSIS_WIDTHS)
    ws_ra = _setup_write_only_sheet(wb, 'Resource Analyzer Matches', RESOURCE_ANALYZER_HEADERS, RESOURCE_ANALYZER_WIDTHS)
    ws_filters = _setup_write_only_sheet(wb, 'Filters and Parameters', FILTER_PARAM_HEADERS, FILTER_PARAM_WIDTHS)
    ws_formulas = _setup_write_only_sheet(wb, 'Formula Mapping', FORMULA_MAPPING_HEADERS, FORMULA_MAPPING_WIDTHS)
    ws_join = _setup_write_only_sheet(wb, 'Join Match', JOIN_MATCH_HEADERS, JOIN_MATCH_WIDTHS)
    ws_summary = _setup_write_only_sheet(wb, 'Final Summary', FINAL_SUMMARY_HEADERS, FINAL_SUMMARY_WIDTHS)
    ws_validation = _setup_write_only_sheet(wb, 'Validation Checklist', VALIDATION_CHECKLIST_HEADERS, VALIDATION_CHECKLIST_WIDTHS)

    status.text("Writing Field Inventory sheet...")
    for idx, (folder, fex_name, parsed) in enumerate(parsed_results, start=1):
        if parsed is None:
            continue
        try:
            for row_values in field_inventory_value_rows(parsed, folder, fex_name):
                origin = row_values[5]
                if origin == 'DB':
                    bg, fg = COLORS['source']
                elif row_values[10] == 'DEFINE':
                    bg, fg = COLORS['define']
                elif row_values[10] == 'COMPUTE':
                    bg, fg = COLORS['compute']
                else:
                    bg, fg = 'FFFFFF', '000000'
                _append_row_values(ws_detail, row_values, bg, fg)
        except Exception as e:
            errors.append(f"{fex_name} write error: {e}")

        progress.progress(0.50 + idx / total * 0.20 if total else 0.70)

    status.text("Writing Duplicate Analysis sheet...")
    category_colors = {
        'Exact Duplicate': COLORS['grp_a'],
        'Near Duplicate': COLORS['grp_b'],
        'Same Data Source': COLORS['grp_c'],
        'Unique': COLORS['unique'],
        'Unparsed': COLORS['unparsed'],
    }
    for record in sorted(duplicate_records, key=lambda r: (r['category'], r['folder'].lower(), r['fex_name'].lower())):
        profile = record['profile'] or {}
        row_values = [
            record['category'],
            record['group_id'],
            record['group_size'],
            record['folder'],
            record['fex_name'],
            ', '.join(sorted(profile.get('real_tables', []))),
            len(profile.get('all_fields', [])),
            ', '.join(record['exact_matches']),
            ', '.join(record['near_matches']),
            ', '.join(record['same_source_matches']),
            f"{record['best_similarity']:.0%}" if record['best_similarity'] else '',
            record['difference_summary'],
        ]
        bg, fg = category_colors.get(record['category'], ('FFFFFF', '000000'))
        _append_row_values(ws_duplicates, row_values, bg, fg, bold=record['category'] in {'Exact Duplicate', 'Near Duplicate'})
    progress.progress(0.76)

    status.text("Writing Resource Analyzer match sheet...")
    matched_lookup = defaultdict(list)
    for ra_program, fex_name in matched_pairs:
        matched_lookup[ra_program].append(fex_name)
    for program_name in sorted(allowed_program_names):
        matched_files = ', '.join(sorted(set(matched_lookup.get(program_name, []))))
        _append_row_values(ws_ra, [
            program_name,
            matched_files if matched_files else 'Not Found in Uploaded FEX Folder/ZIP',
        ])
    progress.progress(0.82)

    status.text("Writing Filters and Parameters sheet...")
    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue
        for item in parsed['filter_parameter_mapping']:
            _append_row_values(ws_filters, [
                folder, fex_name, item['type'], item['expression'],
                ', '.join(item['parameters']), ', '.join(item['fields']),
            ])
    progress.progress(0.88)

    status.text("Writing Formula Mapping sheet...")
    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue
        for item in parsed['formula_mapping']:
            _append_row_values(ws_formulas, [
                folder, fex_name, item['formula_source'], item['field'],
                item['format'], item['formula_type'], item['formula'],
                ', '.join(item['raw_fields']), ', '.join(item['parameters']),
            ])
    progress.progress(0.92)

    status.text("Writing Join Match sheet...")
    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue
        for item in parsed['join_match_mapping']:
            _append_row_values(ws_join, [
                folder, fex_name, item['mapping_type'], item['from_table'], item['from_key'],
                item['to_table'], item['to_key'], item['join_type'], item['output_hold'],
                item['raw_statement'],

            ])
    progress.progress(0.95)

    status.text("Writing Validation Checklist sheet...")
    validation_df = display_tables.get('validation', pd.DataFrame())
    if validation_df is not None and not validation_df.empty:
        for _, item in validation_df.iterrows():
            _append_row_values(ws_validation, [
                item.get('File Name', ''),
                item.get('Check Category', ''),
                item.get('Validation Check', ''),
                item.get('Trigger Rule', ''),
            ])
    progress.progress(0.965)

    status.text("Writing Final Summary sheet...")
    summary_rows = [
        ('Total Reports Listed in Resource Analyzer', len(allowed_program_names)),
        ('Total FEX Files Processed', len(fex_items)),
        ('Exact Duplicate Files', counts['exact']),
        ('Near Duplicate Files', counts['near']),
        ('Same Data Source Files', counts['same_source']),
        ('Unique Files', counts['unique']),
        ('Unparsed Files', counts['unparsed']),
        ('Total Unique Real Source Tables Used', total_tables),
        ('Field Inventory Rows', sum(1 for _, _, p in parsed_results if p is not None for _ in field_inventory_value_rows(p, '', ''))),
        ('Filter / Parameter Rows', sum(len(p['filter_parameter_mapping']) for _, _, p in parsed_results if p is not None)),
        ('Join / Match Rows', sum(len(p['join_match_mapping']) for _, _, p in parsed_results if p is not None)),
        ('Output Format Rows Included In Field Inventory', sum(len(p['output_formats']) for _, _, p in parsed_results if p is not None)),
        ('', ''),
        ('All Unique Tables Used', 'Table Name'),
    ]
    for row_values in summary_rows:
      if row_values == ('', ''):
          _append_row_values(ws_summary, row_values)
      elif row_values == ('All Unique Tables Used', 'Table Name'):
          _append_row_values(ws_summary, row_values, bg='FFE7D6', fg='7A2E0E', bold=True)
      else:
        _append_row_values(ws_summary, row_values)

    for idx, table_name in enumerate(sorted(unique_tables), start=1):
      _append_row_values(ws_summary, [idx, table_name])
    progress.progress(0.98)

    status.text("Saving Excel workbook...")
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    progress.progress(1.0)
    status.text("Excel workbook ready.")

    return (
        output,
        errors,
        dup_group_count,
        unique_count,
        unparsed_count,
        migration_count,
        total_tables,
        counts,
        display_tables,
    )


def build_output_workbook(fex_items, allowed_program_names, matched_pairs, llm_options=None):
    return build_output_workbook_cloud_safe(
        fex_items,
        allowed_program_names,
        matched_pairs,
        llm_options,
    )


st.set_page_config(page_title="KashMap Migration Workspace", layout="wide")

st.markdown(
    """
    <style>
    :root {
        --kash-bg: #FFFFFF;
        --kash-section: #FBFAF8;
        --kash-card: #FFFFFF;
        --kash-navy: #1F2933;
        --kash-deep: #111827;
        --kash-blue: #2563EB;
        --kash-blue-soft: #EAF2FF;
        --kash-gold: #FF5A1F;
        --kash-green: #2E7D32;
        --kash-orange: #FF5A1F;
        --kash-orange-dark: #E94D13;
        --kash-orange-soft: #FFF3EC;
        --kash-red: #B42318;
        --kash-border: #E5E7EB;
        --kash-muted: #6B7280;
    }
    .stApp {
        background: var(--kash-bg);
    }
    .main .block-container {
        padding-top: 1.4rem;
        padding-bottom: 3rem;
        max-width: 1480px;
    }
    .kash-hero {
        position: relative;
        overflow: hidden;
        isolation: isolate;
        border: 1px solid #FFE0D2;
        background: linear-gradient(135deg, #FFFFFF 0%, #FFFFFF 58%, #FFF7F2 100%);
        border-radius: 8px;
        padding: 30px 34px;
        margin-bottom: 20px;
        box-shadow: 0 18px 44px rgba(16, 24, 40, 0.08);
    }
    .kash-hero::before {
        content: "";
        position: absolute;
        top: 0;
        right: 0;
        bottom: 0;
        width: 56%;
        z-index: 0;
        opacity: 0.72;
        pointer-events: none;
        background-image: url("data:image/svg+xml,%3Csvg width='760' height='220' viewBox='0 0 760 220' xmlns='http://www.w3.org/2000/svg'%3E%3Cg fill='none' stroke='%23ff5a1f' stroke-width='1.35' stroke-linecap='round'%3E%3Cpath opacity='.28' d='M18 178 C110 40 226 34 330 104 S520 184 732 42'/%3E%3Cpath opacity='.18' d='M52 22 C142 116 238 134 372 72 S598 8 736 132'/%3E%3Cpath opacity='.22' d='M112 212 C204 92 310 82 418 142 S586 202 750 94'/%3E%3Cpath opacity='.16' d='M0 92 L126 46 L238 128 L364 56 L498 144 L646 84 L760 124'/%3E%3Cpath opacity='.14' d='M84 168 L210 84 L338 162 L466 82 L608 152 L724 50'/%3E%3C/g%3E%3Cg fill='%23111827'%3E%3Ccircle opacity='.45' cx='126' cy='46' r='3'/%3E%3Ccircle opacity='.35' cx='238' cy='128' r='2.5'/%3E%3Ccircle opacity='.4' cx='364' cy='56' r='3'/%3E%3Ccircle opacity='.35' cx='498' cy='144' r='2.5'/%3E%3Ccircle opacity='.42' cx='646' cy='84' r='3'/%3E%3C/g%3E%3Cg fill='%23ff5a1f'%3E%3Ccircle opacity='.26' cx='210' cy='84' r='4'/%3E%3Ccircle opacity='.24' cx='418' cy='142' r='4'/%3E%3Ccircle opacity='.22' cx='608' cy='152' r='4'/%3E%3C/g%3E%3C/svg%3E");
        background-repeat: no-repeat;
        background-size: cover;
        background-position: right center;
    }
    .kash-title {
        position: relative;
        z-index: 1;
        font-size: 2.8rem;
        font-weight: 900;
        color: var(--kash-orange);
        margin: 0;
        letter-spacing: 0;
    }
    .kash-title-kash {
        color: #111827;
    }
    .kash-title-map {
        color: var(--kash-orange);
    }
    .kash-subtitle {
        position: relative;
        z-index: 1;
        font-size: 1.15rem;
        font-weight: 700;
        color: var(--kash-deep);
        margin-top: 8px;
        max-width: 980px;
        line-height: 1.55;
    }
    .kash-subtitle-accent {
        color: var(--kash-orange);
    }
    .section-label {
        color: var(--kash-navy);
        font-size: 1.2rem;
        font-weight: 800;
        margin: 18px 0 8px 0;
    }

    .upload-card {
    background: #FFFFFF;
    border: 1px solid #E6E8EC;
    border-radius: 16px;
    padding: 20px 22px;
    box-shadow: 0 1px 3px rgba(16, 24, 40, 0.06);
    min-height: 100%;
}

.upload-card-small {
    background: #FFFFFF;
    border: 1px solid #E6E8EC;
    border-radius: 16px;
    padding: 18px 20px;
    box-shadow: 0 1px 3px rgba(16, 24, 40, 0.06);
    margin-bottom: 16px;
}

.kash-table-wrap {
    border: 1px solid #D9DEE7;
    border-radius: 14px;
    overflow: auto;
    max-height: 640px;
    margin: 14px 0 22px 0;
    box-shadow: 0 8px 24px rgba(17, 24, 39, 0.08);
    background: #FFFFFF;
}

.kash-table thead th {
    position: sticky;
    top: 0;
    z-index: 1;
}

.kash-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.9rem;
}
.kash-table thead th {
    background: linear-gradient(180deg, #2B2B2B 0%, #1F2933 100%);
    color: #FFFFFF;
    font-weight: 800;
    text-align: left;
    padding: 13px 15px;
    border-right: 1px solid rgba(255, 255, 255, 0.12);
    border-bottom: 3px solid #FF5A1F;
    white-space: nowrap;
    letter-spacing: 0.01em;
}

.kash-table thead th:last-child {
    border-right: none;
}

.kash-table tbody td {
    padding: 12px 15px;
    border-bottom: 1px solid #E8ECF2;
    border-right: 1px solid #EEF1F5;
    color: #1F2933;
    vertical-align: top;
}

.kash-table tbody td:last-child {
    border-right: none;
}

.kash-table tbody tr:nth-child(even) {
    background: #FAFBFC;
}

.kash-table tbody tr:hover {
    background: #FFF4EC;
}

.kash-table tbody tr:last-child td {
    border-bottom: none;
}

.kash-table td:first-child {
    font-weight: 700;
    color: #111827;
}

div[data-testid="stDataFrame"] {
    border: 1px solid #D0D5DD;
    border-radius: 14px;
    overflow: hidden;
    box-shadow: 0 4px 14px rgba(16, 24, 40, 0.06);
    margin: 14px 0 22px 0;
}

.card-title {
    font-size: 1rem;
    font-weight: 800;
    color: #1F2937;
    margin-bottom: 6px;
}

.card-subtitle {
    font-size: 0.86rem;
    color: #6B7280;
    margin-bottom: 14px;
}

.badge-required {
    width: fit-content;
    margin-left: auto;
    font-size: 0.72rem;
    font-weight: 700;
    color: #B42318;
    background: #FFF1F0;
    border: 1px solid #FFE1DF;
    border-radius: 999px;
    padding: 6px 10px;
    text-align: center;
}

.badge-optional {
    width: fit-content;
    margin-left: auto;
    font-size: 0.72rem;
    font-weight: 700;
    color: #475467;
    background: #F2F4F7;
    border: 1px solid #E4E7EC;
    border-radius: 999px;
    padding: 6px 10px;
    text-align: center;
}

.file-count-box {
    background: #F8FAFC;
    border: 1px solid #E5E7EB;
    border-radius: 12px;
    padding: 10px 12px;
    margin-top: 10px;
    font-size: 0.88rem;
    color: #374151;
    font-weight: 600;
}

.card-title-row {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
    margin-bottom: 4px;
}

.card-title {
    font-size: 1rem;
    font-weight: 800;
    color: #1F2937;
}

.card-subtitle {
    font-size: 0.86rem;
    color: #6B7280;
    margin-bottom: 14px;
}

.badge-required {
    font-size: 0.72rem;
    font-weight: 700;
    color: #B42318;
    background: #FFF1F0;
    border: 1px solid #FFE1DF;
    border-radius: 999px;
    padding: 4px 9px;
}

.badge-optional {
    font-size: 0.72rem;
    font-weight: 700;
    color: #475467;
    background: #F2F4F7;
    border: 1px solid #E4E7EC;
    border-radius: 999px;
    padding: 4px 9px;
}

.file-count-box {
    background: #F8FAFC;
    border: 1px solid #E5E7EB;
    border-radius: 12px;
    padding: 10px 12px;
    margin-top: 12px;
    font-size: 0.88rem;
    color: #374151;
    font-weight: 600;
}

.file-list-preview {
    margin-top: 10px;
    display: grid;
    gap: 8px;
}

.file-row-preview {
    background: #F8FAFC;
    border: 1px solid #E5E7EB;
    border-radius: 10px;
    padding: 8px 10px;
    font-size: 0.84rem;
    color: #374151;
    display: flex;
    justify-content: space-between;
    align-items: center;
}

.file-size-muted {
    color: #6B7280;
    font-size: 0.78rem;
}

    div[data-testid="stMetric"] {
        background: #FFFFFF;
        border: 1px solid var(--kash-border);
        border-radius: 8px;
        padding: 14px 16px;
        box-shadow: 0 8px 24px rgba(15, 23, 42, 0.055);
    }
    .wizard-card {
        background: #FFFFFF;
        border: 1px solid var(--kash-border);
        border-radius: 8px;
        padding: 22px;
        margin-bottom: 16px;
        box-shadow: 0 8px 24px rgba(15, 23, 42, 0.06);
    }
    .wizard-card h3 {
        color: var(--kash-navy);
        font-size: 1.15rem;
        margin: 0 0 10px 0;
    }
    .wizard-card p {
        color: #334155;
        line-height: 1.45;
        margin: 4px 0 10px 0;
    }
    div[data-testid="stExpander"] {
        border: 1px solid var(--kash-border);
        border-radius: 8px;
        background: #FFFFFF;
        box-shadow: none;
    }
    div[data-testid="stExpander"]:hover {
        border-left: 4px solid var(--kash-orange);
    }
    .badge {
        display: inline-block;
        padding: 5px 10px;
        border-radius: 999px;
        background-color: var(--kash-blue-soft);
        color: var(--kash-navy);
        font-size: 0.78rem;
        font-weight: 700;
        margin-right: 6px;
        margin-bottom: 6px;
    }
    .badge-high {
        background-color: var(--kash-navy);
        color: #FFFFFF;
    }
    .badge-medium {
        background-color: #FEF3C7;
        color: #92400E;
    }
    .badge-low {
        background-color: #DCFCE7;
        color: #166534;
    }
    .badge-sql {
        background-color: var(--kash-navy);
        color: #FFFFFF;
    }
    .badge-pq {
        background-color: var(--kash-blue-soft);
        color: #0B4DB3;
    }
    .badge-dax {
        background-color: #F3E8FF;
        color: #6B21A8;
    }
    .badge-visual {
        background-color: #FFF7D6;
        color: #7A5C00;
    }
    .badge-review {
        background-color: #FEF3C7;
        color: #92400E;
    }
    .badge-error {
        background-color: #FEE2E2;
        color: var(--kash-red);
    }
    .step-title {
        color: var(--kash-navy);
        font-weight: 800;
        margin-bottom: 4px;
    }
    .workspace-card {
        background: #FFFFFF;
        border: 1px solid var(--kash-border);
        border-radius: 8px;
        padding: 20px;
        box-shadow: 0 8px 24px rgba(15, 23, 42, 0.055);
        margin-bottom: 14px;
    }
    .report-card {
        min-height: 168px;
        border-top: 4px solid var(--kash-gold);
    }
    .report-title {
        color: var(--kash-deep);
        font-size: 1.05rem;
        font-weight: 800;
        margin-bottom: 8px;
    }
    .report-meta {
        color: var(--kash-muted);
        font-size: 0.9rem;
        line-height: 1.45;
        margin-bottom: 12px;
    }
    .status-pill {
        display: inline-block;
        border-radius: 999px;
        padding: 5px 10px;
        font-size: 0.76rem;
        font-weight: 800;
        margin-right: 6px;
        margin-bottom: 6px;
    }
    .pill-sql { background: var(--kash-navy); color: #FFFFFF; }
    .pill-pq { background: var(--kash-blue-soft); color: var(--kash-blue); }
    .pill-review { background: #FEF3C7; color: #92400E; }
    .pill-ok { background: #DCFCE7; color: #166534; }
    .report-header {
        background: #FFFFFF;
        border: 1px solid var(--kash-border);
        border-radius: 8px;
        padding: 22px 24px;
        box-shadow: 0 10px 28px rgba(15, 23, 42, 0.06);
        margin: 12px 0 16px 0;
    }
    .report-header h2 {
        color: var(--kash-deep);
        font-size: 1.7rem;
        margin: 0 0 8px 0;
        letter-spacing: 0;
    }
    .report-header p {
        color: #334155;
        margin: 0 0 12px 0;
        line-height: 1.45;
    }
    .kpi-strip {
        background: #FFFFFF;
        border: 1px solid var(--kash-border);
        border-radius: 8px;
        padding: 16px;
        box-shadow: 0 8px 20px rgba(15, 23, 42, 0.045);
    }
    div[data-testid="stTabs"] button {
        color: var(--kash-deep);
        font-weight: 900;
        padding-left: 18px;
        padding-right: 18px;
    }
    div[data-testid="stTabs"] button[aria-selected="true"] {
        color: var(--kash-navy);
        border-bottom-color: var(--kash-gold);
    }
    div[data-baseweb="tab-highlight"] {
        background-color: var(--kash-gold);
        height: 3px;
    }
    div[data-testid="stDataFrame"],
    div[data-testid="stTable"] {
        background: #FFFFFF;
        border: 1px solid var(--kash-border);
        border-radius: 8px;
        overflow: hidden;
    }
    div[data-testid="stDataFrame"] [role="grid"],
    div[data-testid="stDataFrame"] canvas,
    div[data-testid="stTable"] table {
        background: #FFFFFF;
    }
    div[data-testid="stDataFrame"] [role="columnheader"],
    div[data-testid="stTable"] thead tr th {
        background: #FAFAFA;
        color: var(--kash-muted);
    }
    .stButton > button, .stDownloadButton > button {
        border-radius: 10px;
        border: 1px solid var(--kash-border);
        font-weight: 700;
    }
    .stButton > button[kind="primary"] {
        background: var(--kash-orange);
        border-color: var(--kash-orange);
        color: white;
    }
    .stButton > button[kind="primary"]:hover {
        background: var(--kash-orange-dark);
        border-color: var(--kash-orange-dark);
        color: white;
    }
    div[data-testid="stFileUploaderDropzone"] {
        background-color: #F7F7F7;
        border: 1px solid #E5E5E5;
    }
    div[role="radiogroup"] label [data-testid="stMarkdownContainer"] p {
        color: var(--kash-deep);
    }
    @media (max-width: 700px) {
        .kash-title {
            font-size: 2rem;
        }
        .kash-hero {
            padding: 24px;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    """
    <div class="kash-hero">
      <div class="kash-title"><span class="kash-title-kash">Kash</span><span class="kash-title-map">Map</span></div>
      <div class="kash-subtitle">Break Down <span class="kash-subtitle-accent">WebFOCUS</span> Complexity for Faster <span class="kash-subtitle-accent">Power BI</span> Migration</div>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.expander("How to use KashMap", expanded=True):
    st.markdown(
        """
        1. Upload one or more `.fex` files, or upload a ZIP folder containing FEX files.
        2. Optional: upload a Resource Analyzer Excel/CSV file to match or filter active reports.
        3. Click **Analyze Files**.
        4. Review report cards first, then open the guided Power BI build plan.
        5. Use the raw tables only when you need technical detail.
        """
    )

st.markdown('<div class="section-label">Upload Files</div>', unsafe_allow_html=True)

upload_col, side_col = st.columns([1, 1], gap="large")

with upload_col:
    upload_card = st.container(border=True)

    with upload_card:
        title_col, badge_col = st.columns([0.82, 0.18])

        with title_col:
            st.markdown(
                """
                <div class="card-title">Upload FEX Reports</div>
                <div class="card-subtitle">
                    Upload multiple .fex files or one ZIP folder containing FEX reports.
                </div>
                """,
                unsafe_allow_html=True,
            )

        with badge_col:
            st.markdown(
                '<div class="badge-required">Required</div>',
                unsafe_allow_html=True,
            )

        mode = st.radio(
            "FEX input type",
            ["Multiple FEX Files", "ZIP File"],
            horizontal=True,
            key="fex_input_type",
        )

        if mode == "Multiple FEX Files":
            uploaded_fex_files = st.file_uploader(
                "Upload one or more .fex files",
                type=["fex"],
                accept_multiple_files=True,
                key="fex_files_uploader",
            )
            uploaded_zip = None

            if uploaded_fex_files:
                total_size = sum(getattr(file, "size", 0) for file in uploaded_fex_files)

                st.markdown(
                    f"""
                    <div class="file-count-box">
                        {len(uploaded_fex_files)} FEX file(s) uploaded · {total_size / 1024:.1f} KB total
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        else:
            uploaded_zip = st.file_uploader(
                "Upload ZIP file containing FEX files",
                type=["zip"],
                key="zip_file_uploader",
            )
            uploaded_fex_files = []

            if uploaded_zip:
                st.markdown(
                    f"""
                    <div class="file-count-box">
                        ZIP uploaded · {uploaded_zip.size / 1024:.1f} KB
                    </div>
                    """,
                    unsafe_allow_html=True,
                )


with side_col:
    ra_card = st.container(border=True)

    with ra_card:
        title_col, badge_col = st.columns([0.78, 0.22])

        with title_col:
            st.markdown(
                """
                <div class="card-title">Resource Analyzer File</div>
                <div class="card-subtitle">
                    Upload this only if you want to match or filter active reports.
                </div>
                """,
                unsafe_allow_html=True,
            )

        with badge_col:
            st.markdown(
                '<div class="badge-optional">Optional</div>',
                unsafe_allow_html=True,
            )

        resource_analyzer_file = st.file_uploader(
            "Upload Resource Analyzer file",
            type=["xlsx", "xls", "csv"],
            help="Optional. Upload this only if you want to match/filter reports using Resource Analyzer data.",
            key="resource_analyzer_uploader",
        )

    st.markdown("<div style='height: 10px;'></div>", unsafe_allow_html=True)

    output_card = st.container(border=True)

    with output_card:
        st.markdown(
            """
            <div class="card-title">Output Settings</div>
            <div class="card-subtitle">
                Name of the generated Excel migration workbook.
            </div>
            """,
            unsafe_allow_html=True,
        )

        output_name = st.text_input(
            "Output file name",
            value="KashMap_WebFOCUS_Migration_Output.xlsx",
            key="output_file_name",
        )

    ai_usage_mode = "Minimal"
    use_llm_translation = False
    llm_translate_formulas = False
    llm_translate_filters = False
    llm_max_rows = 200
    llm_model = "gpt-5.4-mini"
llm_options = {
    "enabled": use_llm_translation,
    "formulas": llm_translate_formulas,
    "filters": llm_translate_filters,
    "max_rows": llm_max_rows,
    "model": llm_model,
    "mode": ai_usage_mode,
}

st.markdown('<div class="section-label">Manual Expression Translator</div>', unsafe_allow_html=True)
with st.expander("Translate one WebFOCUS expression or query", expanded=False):
    manual_type = st.selectbox(
        "Expression type",
        ["Formula / DEFINE / COMPUTE", "Filter / WHERE / IF", "JOIN / MATCH", "Other"],
        key="manual_llm_type",
    )
    manual_context = st.text_input(
        "Optional context",
        placeholder="Example: field name, source table, report name, expected output",
        key="manual_llm_context",
    )
    manual_expression = st.text_area(
        "Paste WebFOCUS expression/query",
        height=150,
        key="manual_llm_expression",
    )
    if st.button("Translate to Power BI", key="manual_llm_translate"):
        client = get_openai_client()
        if client is None:
            st.error("OpenAI is not configured. Add OPENAI_API_KEY to .streamlit/secrets.toml and make sure openai is in requirements.txt.")
        elif not manual_expression.strip():
            st.warning("Paste a WebFOCUS expression or query first.")
        else:
            with st.spinner("Translating with LLM..."):
                result = translate_expression_with_llm(
                    client,
                    llm_model,
                    manual_type,
                    manual_expression,
                    manual_context,
                )
            st.subheader("Power BI Translation")
            st.write("**Suggested Power BI Type**")
            st.write(result.get("suggested_power_bi_type", "") or "Not returned")
            st.write("**Suggested Power BI Expression / Action**")
            st.code(result.get("suggested_power_bi_expression_action", "") or "Not returned", language="DAX")
            st.write("**LLM Notes**")
            st.write(result.get("llm_notes", "") or "Not returned")
            st.write("**Needs Manual Review**")
            st.write(result.get("needs_manual_review", "") or "Yes")
            st.write("**Review Reason**")
            st.write(result.get("review_reason", "") or "Review before using in Power BI.")
            st.write("**Confidence**")
            st.write(result.get("confidence", "") or "Not returned")

submit = st.button("Analyze Files", type="primary", use_container_width=True)


@st.fragment
def show_download_button(output_stream, file_name, key):
    st.download_button(
        label="Download Full Excel Report",
        data=output_stream,
        file_name=file_name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=key,
        use_container_width=True,
    )

def show_table_or_info(df, message, large=False, height="content"):
    if df is None or df.empty:
        st.info(message)
        return

    # Raw / very large tables stay as normal Streamlit tables.
    # Only tables explicitly marked large=True (e.g. huge mapping tables
    # with hundreds/thousands of rows) or genuinely oversized tables skip
    # the styled KashMap look — mid-size tables (lineage steps, formulas,
    # etc. on complex reports) still get the styled, scrollable version.
    if large or len(df) > 150:
        st.dataframe(
            df,
            use_container_width=True,
            hide_index=True,
            height=height,
        )
        return

    # Small summary tables become styled HTML tables
    html = df.to_html(
        index=False,
        escape=True,
        classes="kash-table",
        border=0,
    )

    st.markdown(
        f"""
        <div class="kash-table-wrap">
            {html}
        </div>
        """,
        unsafe_allow_html=True,
    )

def filter_report_df(df, fex_name, file_path):
    if df is None or df.empty:
        return pd.DataFrame()

    name_col = 'File Name' if 'File Name' in df.columns else 'FEX Name'
    if name_col not in df.columns or 'File Path' not in df.columns:
        return pd.DataFrame()

    return df[(df[name_col] == fex_name) & (df['File Path'] == file_path)]


def filter_validation_df(df, fex_name):
    if df is None or df.empty:
        return pd.DataFrame()

    name_col = 'File Name' if 'File Name' in df.columns else 'FEX Name'
    if name_col not in df.columns:
        return pd.DataFrame()

    return df[df[name_col] == fex_name]


def badge(label, level=''):
    css_class = 'badge'
    if level:
        css_class += f' badge-{level}'
    return f'<span class="{css_class}">{label}</span>'


def report_complexity_score(report_row):
    score = 0
    score += int(report_row.get('Join / Match Count', 0) or 0) * 2
    score += int(report_row.get('Formula Count', 0) or 0)
    score += int(report_row.get('Filter Count', 0) or 0)
    score += int(report_row.get('HOLD Lineage Steps', 0) or 0)
    if report_row.get('Duplicate Type') in {'Near Duplicate', 'Same Data Source'}:
        score += 2
    if str(report_row.get('Output Format', '')).upper().find('GRAPH') >= 0:
        score += 2
    return score


def complexity_label(score):
    if score >= 18:
        return 'High', 'high'
    if score >= 9:
        return 'Medium', 'medium'
    return 'Low', 'low'


def estimate_effort_saving(duplicate_counts_map, total_reports):
    if not total_reports:
        return "0%"

    duplicate_saving = (
        duplicate_counts_map.get('exact', 0) * 8
        + duplicate_counts_map.get('near', 0) * 5
        + duplicate_counts_map.get('same_source', 0) * 3
    )
    base_saving = min(22, total_reports * 2)
    return f"{min(65, base_saving + duplicate_saving)}%"


def render_overview_story(report_row, source_df, final_df):
    source_names = ', '.join(source_df['Source Name'].dropna().astype(str).tolist()) if not source_df.empty else report_row.get('Source Tables', '')
    final_text = final_df.iloc[0].to_dict() if not final_df.empty else {}
    dataset_name = final_text.get('Recommended Final Dataset', report_row.get('Recommended Final Dataset', 'final Power BI dataset'))
    visual = final_text.get('Suggested Power BI Visual / Output', report_row.get('Output Format', 'Power BI visual/table'))
    shape = final_text.get('Dataset Shape', 'Power BI-ready dataset')
    score = report_complexity_score(report_row)
    risk, risk_level = complexity_label(score)

    st.markdown(
        f"""
        <div class="wizard-card">
          <h3>What this WebFOCUS report does</h3>
          <p>This report starts from <strong>{source_names or 'detected WebFOCUS sources'}</strong>, applies WebFOCUS logic such as filters, formulas, joins, HOLD tables, and grouping, then produces <strong>{visual}</strong>.</p>
          <p><strong>Power BI version:</strong> build <strong>{dataset_name}</strong> as a <strong>{shape}</strong>, then use it for the final report page or visual.</p>
          {badge('Build type: Power BI report')}
          {badge(f'Risk: {risk}', risk_level)}
          {badge(f'Complexity score: {score}')}
        </div>
        """,
        unsafe_allow_html=True,
    )


def source_role_text(source_name, sql_need):
    if sql_need == 'Recommended':
        return 'Include in SQL view'
    if sql_need == 'Optional':
        return 'Power Query or SQL view'
    return 'Load in Power Query'


def recommend_formula_layer(formula_type):
    text = str(formula_type or '')
    if 'Decode/Mapping' in text:
        return 'Mapping table, then SQL View / Power Query merge'
    if 'Date/Time' in text or 'Concatenation/String' in text or 'Conditional IF' in text:
        return 'SQL View or Power Query calculated column'
    if 'Arithmetic' in text:
        return 'SQL View / Power Query calculated column'
    if 'Parameter-based' in text:
        return 'Power BI slicer/parameter plus SQL/Power Query filter'
    return 'Review; likely SQL View or Power Query'


def maybe_int(value):
    try:
        if value is None or str(value).strip() == '':
            return None
        return int(float(value))
    except (TypeError, ValueError):
        return None


def unique_text_values(values):
    seen = set()
    result = []
    for value in values or []:
        text = str(value or '').strip()
        if not text or text.lower() in {'nan', 'none'}:
            continue
        key = text.upper()
        if key not in seen:
            seen.add(key)
            result.append(text)
    return result


def split_source_text(value):
    return unique_text_values(str(value or '').replace(';', ',').split(','))


def join_natural(items):
    items = [str(item).strip() for item in items if str(item).strip()]
    if not items:
        return ''
    if len(items) == 1:
        return items[0]
    if len(items) == 2:
        return f"{items[0]} and {items[1]}"
    return f"{', '.join(items[:-1])}, and {items[-1]}"


def source_business_phrase(sources):
    upper_sources = [source.upper() for source in sources]
    pieces = []

    if any('LEDGR' in source or 'LEDGER' in source for source in upper_sources):
        pieces.append('ledger')
    if any('BUD' in source for source in upper_sources):
        pieces.append('budget')
    if any('OPENPO' in source or 'PO' in source for source in upper_sources):
        pieces.append('open PO')

    if pieces:
        prefix_parts = []
        if any('MONTH' in source for source in upper_sources):
            prefix_parts.append('monthly')
        if any(source.startswith('AX') for source in upper_sources):
            prefix_parts.append('AX')
        prefix = f"{' '.join(prefix_parts)} " if prefix_parts else ''
        return f"{prefix}{join_natural(pieces)} data"

    if sources:
        return f"data from {', '.join(sources[:6])}"

    return 'the detected report data'


def build_start_here_facts(report_row, source_df, lineage_df, join_df, final_df):
    report = str(report_row.get('FEX Name', report_row.get('Report', 'Selected report')) or 'Selected report')

    if source_df is not None and not source_df.empty and 'Source Name' in source_df:
        real_source_df = (
            source_df[source_df['Notes'] == 'Original report source']
            if 'Notes' in source_df.columns
            else source_df
        )
        # Fall back to the full source list only if every detected source
        # turned out to be an intermediate HOLD table (edge case safeguard).
        if real_source_df.empty:
            real_source_df = source_df
        sources = unique_text_values(real_source_df['Source Name'].dropna().astype(str).tolist())
    else:
        sources = split_source_text(report_row.get('Source Tables', ''))

    hold_count = maybe_int(report_row.get('HOLD Lineage Steps'))
    if hold_count is None:
        hold_count = (
            int((lineage_df['Output Role'].astype(str).str.contains('HOLD', case=False, na=False)).sum())
            if lineage_df is not None and not lineage_df.empty and 'Output Role' in lineage_df
            else 0
        )

    join_count = maybe_int(report_row.get('Join / Match Count'))
    if join_count is None:
        join_count = len(join_df) if join_df is not None else 0

    final_output = ''
    if final_df is not None and not final_df.empty and 'Recommended Final Dataset' in final_df:
        final_output = str(final_df.iloc[0]['Recommended Final Dataset'] or '').strip()
    if not final_output:
        final_output = str(report_row.get('Recommended Final Dataset', '') or '').strip()
    if not final_output:
        final_output = 'final report-ready dataset/table'

    sql_need = str(report_row.get('SQL View Need', 'Needs Review') or 'Needs Review')
    recommended_layer = 'SQL View' if sql_need == 'Recommended' else 'Power Query'
    if sql_need == 'Optional':
        recommended_layer = 'SQL View or Power Query'

    return {
        'report': report,
        'sources': sources,
        'final_output': final_output,
        'hold_count': hold_count,
        'join_count': join_count,
        'formula_count': maybe_int(report_row.get('Formula Count')) or 0,
        'filter_count': maybe_int(report_row.get('Filter Count')) or 0,
        'duplicate_status': str(report_row.get('Duplicate Type', 'Unique') or 'Unique'),
        'recommended_layer': recommended_layer,
        'sql_need': sql_need,
        'complexity': complexity_label(report_complexity_score(report_row))[0],
    }


def fallback_report_summary(facts):
    source_count = len(facts['sources'])
    source_word = 'source' if source_count == 1 else 'sources'
    hold_word = 'step' if facts['hold_count'] == 1 else 'steps'
    formula_word = 'formula' if facts['formula_count'] == 1 else 'formulas'
    filter_word = 'filter' if facts['filter_count'] == 1 else 'filters'
    join_word = 'operation' if facts['join_count'] == 1 else 'operations'
    duplicate_status = facts['duplicate_status']
    source_text = ', '.join(facts['sources']) if facts['sources'] else 'the detected WebFOCUS sources'

    if duplicate_status in {'Exact Duplicate', 'Near Duplicate', 'Same Data Source'}:
        duplicate_text = (
            f"{duplicate_status} — rebuild once where possible and reuse the same "
            "Power BI approach for this group."
        )
    else:
        duplicate_text = "Unique — no duplicate group was detected for this report."

    if facts['recommended_layer'] == 'SQL View':
        direction = (
            "Build the preparation logic in a SQL view first, then connect Power BI "
            "and validate row counts/totals."
        )
    elif facts['recommended_layer'] == 'SQL View or Power Query':
        direction = (
            "Use a SQL view or Power Query for the preparation logic, then connect Power BI "
            "and validate row counts/totals."
        )
    else:
        direction = (
            "Build the preparation logic in Power Query, then create the Power BI report "
            "and validate row counts/totals."
        )

    return {
        'purpose': (
            f"Reads {source_text}, applies WebFOCUS preparation logic, "
            f"and produces {facts['final_output']}."
        ),
        'complexity': (
            f"{facts['complexity']} — {source_count} {source_word}, "
            f"{facts['hold_count']} HOLD/intermediate {hold_word}, "
            f"{facts['formula_count']} {formula_word}, "
            f"{facts['filter_count']} {filter_word}, and "
            f"{facts['join_count']} JOIN/MATCH {join_word}."
        ),
        'duplicate_status': duplicate_text,
        'recommended_direction': direction,
    }


def render_start_here(report_row, source_df, lineage_df, join_df, final_df):
    facts = build_start_here_facts(report_row, source_df, lineage_df, join_df, final_df)
    summary = fallback_report_summary(facts)
    source_text = ', '.join(facts['sources']) if facts['sources'] else 'No source tables detected'

    st.markdown(
        f"""
        <div class="wizard-card">
          <p><strong>Report:</strong> {escape(facts['report'])}</p>
          <p><strong>Purpose:</strong> {escape(summary['purpose'])}</p>
          <p><strong>Main sources:</strong> {escape(source_text)}</p>
          <p><strong>Final output:</strong> {escape(facts['final_output'])}</p>
          <p><strong>Migration complexity:</strong> {escape(summary['complexity'])}</p>
          <p><strong>Duplicate status:</strong> {escape(summary['duplicate_status'])}</p>
          <p><strong>Recommended direction:</strong> {escape(summary['recommended_direction'])}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_source_files_tables(source_df, report_row):
    if source_df is None or source_df.empty:
        st.info("No source files/tables were detected.")
        return

    df = source_df.copy()
    if 'Notes' in df.columns:
        real_df = df[df['Notes'] == 'Original report source']
        # Safeguard: if everything got flagged as HOLD-like, fall back to
        # showing the full list rather than an empty table.
        if not real_df.empty:
            df = real_df
    df['Source'] = df['Source Name']
    df['How detected'] = df['FILEDEF / Raw Source Reference'].apply(lambda x: 'FILEDEF' if str(x).strip() else 'Detected from TABLE FILE / DEFINE FILE')
    df['Type'] = df['Detected Source Type']
    df['Role in Report'] = df['Notes'].replace({'Original report source': 'Source table/file'})
    df['Power BI Action'] = df['Source Name'].apply(lambda x: source_role_text(x, report_row.get('SQL View Need')))
    show_table_or_info(df[['Source', 'How detected', 'Type', 'Role in Report', 'Power BI Action']], "No source files/tables were detected.")
    st.caption("Intermediate HOLD tables created by this report are listed separately below, not in this source list.")


def render_hold_lineage_inspector(lineage_df, report_row):
    st.write("WebFOCUS HOLD files are temporary datasets. In Power BI migration, these usually become SQL CTEs, SQL view steps, or Power Query staging queries.")
    if report_row.get('SQL View Need') == 'Recommended':
        st.info("Recommended: convert these HOLD steps into SQL CTEs inside one SQL view.")

    if lineage_df is None or lineage_df.empty:
        st.info("No HOLD lineage was detected.")
        return

    df = lineage_df.copy()
    hold_df = df[df['Output Table'].astype(str).str.len() > 0].copy()
    if hold_df.empty:
        hold_df = df.copy()

    hold_df['Order'] = hold_df['Step #']
    hold_df['Temporary Dataset'] = hold_df['Output Table'].replace('', 'Final output step')
    hold_df['What happens here'] = hold_df['What Happens In This Step']
    hold_df['Migration equivalent'] = hold_df['Output Role'].apply(
        lambda role: 'SQL CTE inside SQL view' if report_row.get('SQL View Need') == 'Recommended' else 'Power Query staging query'
    )
    show_table_or_info(hold_df[['Order', 'Temporary Dataset', 'What happens here', 'Migration equivalent']], "No HOLD lineage was detected.")


def render_joins_matches_inspector(join_df, report_row):
    if join_df is None or join_df.empty:
        st.success("No JOIN/MATCH statements were detected.")
        return

    st.write("JOIN rows can duplicate data if keys are not unique. MATCH FILE rows are higher risk because WebFOCUS MATCH behavior may not equal a normal SQL join.")
    st.write(f"This report has {len(join_df)} JOIN/MATCH operation(s). Because joins can duplicate rows, validate row counts after each join.")
    df = join_df.copy()
    df['Risk'] = df['Mapping Type'].apply(lambda x: 'High' if str(x).upper() == 'MATCH FILE' else 'Medium')
    df['Join / Match'] = df['Mapping Type']
    df['Left Side'] = df['From Table'].astype(str) + '[' + df['From Key'].astype(str) + ']'
    df['Right Side'] = df['To Table'].astype(str) + '[' + df['To Key'].astype(str) + ']'
    if report_row.get('SQL View Need') == 'Recommended':
        df['Recommended Power BI/SQL Action'] = 'Implement inside SQL view first. Use Power BI relationship only if the joined table remains separate.'
    else:
        df['Recommended Power BI/SQL Action'] = df['Suggested Power BI Action']
    df['Review'] = df['Review Reason']
    show_table_or_info(df[['Risk', 'Join / Match', 'Left Side', 'Right Side', 'Recommended Power BI/SQL Action', 'Review']], "No JOIN/MATCH statements were detected.")


def render_filters_parameters_inspector(filter_df):
    if filter_df is None or filter_df.empty:
        st.success("No filters or parameters were detected.")
        return

    df = filter_df.copy()
    df['Filter / Parameter'] = df['Filter Type'].astype(str) + ': ' + df['Expression'].astype(str)
    df['Meaning'] = df['Fields Used'].apply(lambda x: f"Limits rows using {x}" if str(x).strip() else 'Runtime/user input or report condition')
    df['Power BI Treatment'] = df.apply(short_filter_treatment, axis=1)
    field_col = 'Fields Used' if 'Fields Used' in df.columns else 'Fields'
    show_table_or_info(df[['Filter / Parameter', field_col, 'Meaning', 'Power BI Treatment']], "No filters or parameters were detected.")


def short_filter_treatment(row):
    filter_type = str(row.get('Filter Type', '')).upper()
    expression = str(row.get('Expression', ''))
    parameter = str(row.get('Parameter', ''))

    if filter_type == 'PARAMETER' or parameter.strip():
        return 'Power BI slicer / parameter'
    if filter_type == 'WHERE':
        return 'Fixed SQL filter' if 'SQL' in str(row.get('Power BI Guidance', '')).upper() else 'Power Query row filter'
    if filter_type == 'IF':
        return 'SQL WHERE / Power Query row filter'
    if '&' in expression:
        return 'Power BI slicer / parameter'
    return 'Review filter placement'


def render_calculations_mappings_inspector(formula_df, mapping_df):
    calc_tab, mapping_tab = st.tabs(["Calculations", "Mappings"])
    with calc_tab:
        if formula_df is None or formula_df.empty:
            st.info("No DEFINE/COMPUTE calculations were detected.")
        else:
            df = formula_df.copy()
            st.subheader("Calculation Groups")
            group_counts = {
                'Date parsing': int(df['Formula Type'].astype(str).str.contains('Date/Time', case=False, na=False).sum()),
                'String / concatenation': int(df['Formula Type'].astype(str).str.contains('Concatenation/String', case=False, na=False).sum()),
                'Conditional IF logic': int(df['Formula Type'].astype(str).str.contains('Conditional IF', case=False, na=False).sum()),
                'Numeric / arithmetic calculations': int(df['Formula Type'].astype(str).str.contains('Arithmetic', case=False, na=False).sum()),
                'Mappings / DECODE': int(df['Formula Type'].astype(str).str.contains('Decode/Mapping', case=False, na=False).sum()),
                'Unknown / review': int(df['Formula Type'].astype(str).str.contains('Direct/Other', case=False, na=False).sum()),
            }
            calculation_group_df = pd.DataFrame(
               [{'Calculation Group': k, 'Count': v} for k, v in group_counts.items()]
            )

            show_table_or_info(
                 calculation_group_df,
                 "No calculation groups were detected."
            )
            df['WebFOCUS Calculation'] = df['Formula Source'].astype(str) + ' ' + df['Field Name'].astype(str)
            df['Purpose'] = df['Formula Type']
            df['Recommended layer'] = df['Formula Type'].apply(recommend_formula_layer)
            for group_name, pattern in [
                ('Date parsing', 'Date/Time'),
                ('String / concatenation', 'Concatenation/String'),
                ('Conditional IF logic', 'Conditional IF'),
                ('Numeric / arithmetic calculations', 'Arithmetic'),
                ('Mappings / DECODE', 'Decode/Mapping'),
                ('Unknown / review', 'Direct/Other'),
            ]:
                group_df = df[df['Formula Type'].astype(str).str.contains(pattern, case=False, na=False)]
                if not group_df.empty:
                    with st.expander(f"{group_name} ({len(group_df)})", expanded=False):
                        group_df['Review Needed'] = group_df['Needs Manual Review'].replace('', 'Yes') if 'Needs Manual Review' in group_df.columns else 'Yes'
                        cols = [
                            'WebFOCUS Calculation',
                            'Purpose',
                            'Raw WebFOCUS Formula',
                            'Raw Columns Used',
                            'Recommended layer',
                            'Review Needed',
                        ]
                        show_table_or_info(group_df[[col for col in cols if col in group_df.columns]], "No calculations were detected.")
    with mapping_tab:
        render_mapping_cards(mapping_df)

    with st.expander("Show raw DEFINE / COMPUTE formula evidence"):
        cols = [
            col for col in [
                'Formula Source',
                'Field Name',
                'Formula Type',
                'Raw WebFOCUS Formula',
                'Raw Columns Used',
                'Needs Manual Review',
            ]
            if formula_df is not None and not formula_df.empty and col in formula_df.columns
        ]
        show_table_or_info(
    formula_df[cols] if cols else formula_df,
    "No formula evidence found.",
    large=True,
)


def sql_view_reasons(report_row, source_df, lineage_df, join_df):
    reasons = []
    source_count = len(source_df) if source_df is not None else 0
    hold_count = int((lineage_df['Output Role'].astype(str).str.contains('HOLD', case=False, na=False)).sum()) if lineage_df is not None and not lineage_df.empty and 'Output Role' in lineage_df else 0
    join_count = len(join_df) if join_df is not None else 0
    match_count = int((join_df['Mapping Type'].astype(str).eq('MATCH FILE')).sum()) if join_df is not None and not join_df.empty and 'Mapping Type' in join_df else 0

    if source_count >= 3:
        reasons.append(f"Multiple source tables detected: {source_count}")
    if hold_count >= 1:
        reasons.append(f"HOLD/intermediate steps detected: {hold_count}")
    if join_count >= 1:
        reasons.append(f"JOIN/MATCH logic detected: {join_count}")
    if match_count >= 1:
        reasons.append(f"MATCH FILE logic detected: {match_count}")
    if report_row.get('SQL View Need') == 'Not Needed':
        reasons.append("Simple enough for Power Query based on current parser rules")
    return reasons


def sql_identifier(value, fallback='cte_step'):
    text = str(value or '').strip()
    text = re.sub(r'[^A-Za-z0-9_]+', '_', text)
    text = text.strip('_').lower()
    if not text:
        text = fallback
    if re.match(r'^\d', text):
        text = f"t_{text}"
    return text


def sql_source_cte_name(source_name):
    return f"src_{sql_identifier(source_name, 'source')}"


def sql_view_name(report_row):
    return f"vw_{sql_identifier(Path(str(report_row.get('FEX Name', 'report'))).stem, 'report')}_base"


def build_sql_cte_outline(source_df, lineage_df, join_df, report_row):
    lines = []
    sources = source_df['Source Name'].dropna().astype(str).tolist() if source_df is not None and not source_df.empty else []
    hold_outputs = []
    if lineage_df is not None and not lineage_df.empty and 'Output Table' in lineage_df:
        hold_outputs = [x for x in lineage_df['Output Table'].dropna().astype(str).tolist() if x]

    lines.extend(sources or ['Detected source tables'])
    if hold_outputs:
        lines.append('   ↓')
        lines.extend(hold_outputs)
    if join_df is not None and not join_df.empty:
        lines.append('   ↓')
        lines.append('JOIN / MATCH logic')
    lines.append('   ↓')
    lines.append(sql_view_name(report_row))
    return '\n'.join(lines)


def build_sql_review_todos(source_df, lineage_df, join_df, filter_df, formula_df):
    todos = [
        'Verify physical database schema/table names before running this SQL.',
        'Replace SELECT * with the exact report fields needed.',
        'Validate row counts and totals against WebFOCUS output.',
    ]
    if join_df is not None and not join_df.empty:
        todos.append('Verify join type, join key formatting, null behavior, duplicates, and cardinality.')
        if (join_df['Mapping Type'].astype(str) == 'MATCH FILE').any():
            todos.append('MATCH FILE detected: WebFOCUS MATCH behavior may not equal a normal SQL JOIN. Validate OLD/NEW/AFTER/MORE behavior.')
        if (join_df['WebFOCUS Join Mode'].astype(str).str.upper() == 'JOIN TO ALL').any():
            todos.append('JOIN TO ALL detected: confirm one-to-many behavior and whether duplicate expansion is expected.')
    if filter_df is not None and not filter_df.empty:
        todos.append('Convert WebFOCUS WHERE/IF filters to SQL WHERE clauses only after confirming parameter behavior.')
    if formula_df is not None and not formula_df.empty:
        formula_types = ' '.join(formula_df['Formula Type'].dropna().astype(str).tolist())
        if 'Decode/Mapping' in formula_types:
            todos.append('DECODE mappings detected: consider mapping tables or reviewed SQL CASE expressions.')
        if any(token in formula_types for token in ['Date/Time', 'Parameter-based']):
            todos.append('Date/time or parameter formulas detected: review SQL dialect-specific conversion logic.')
    return todos


def generate_sql_view_draft(report_row, source_df, lineage_df, join_df, filter_df=None, formula_df=None):
    view_name = sql_view_name(report_row)
    sources = source_df['Source Name'].dropna().astype(str).tolist() if source_df is not None and not source_df.empty else []
    ctes = []

    for source in sources:
        ctes.append(
            f"""-- Source table detected from WebFOCUS
{sql_source_cte_name(source)} AS (
    SELECT
        *
    FROM {source}
)"""
        )

    previous_cte = sql_source_cte_name(sources[0]) if sources else 'source_table'
    hold_rows = []
    if lineage_df is not None and not lineage_df.empty and 'Output Table' in lineage_df:
        hold_rows = [
            row for _, row in lineage_df.sort_values('Step #').iterrows()
            if str(row.get('Output Table', '')).strip()
        ]

    for row in hold_rows:
        hold_name = str(row.get('Output Table', '')).strip()
        cte_name = sql_identifier(hold_name, f"hold_{row.get('Step #', 'step')}")
        input_name = str(row.get('Input Table(s)', '')).split(',')[0].strip()
        from_cte = sql_identifier(input_name, '') or previous_cte
        if input_name in sources:
            from_cte = sql_source_cte_name(input_name)

        ctes.append(
            f"""-- WebFOCUS HOLD equivalent: {hold_name}
{cte_name} AS (
    SELECT
        -- TODO: replace * with fields detected for {hold_name}
        *
    FROM {from_cte}
    -- TODO: apply formulas, aggregations, BY/ACROSS logic, and filters for {hold_name}
)"""
        )
        previous_cte = cte_name

    join_comment_lines = []
    if join_df is not None and not join_df.empty:
        for _, row in join_df.iterrows():
            join_comment_lines.append(
                f"    -- TODO: {row.get('Mapping Type', 'JOIN')} {row.get('From Table', '')}.{row.get('From Key', '')} "
                f"to {row.get('To Table', '')}.{row.get('To Key', '')}; verify join type/cardinality"
            )
            if row.get('Mapping Type') == 'MATCH FILE':
                join_comment_lines.append("    -- REVIEW: MATCH FILE may require UNION/FULL OUTER JOIN/staged logic depending on OLD/NEW/AFTER/MORE.")

    filter_comment_lines = []
    if filter_df is not None and not filter_df.empty:
        for _, row in filter_df.head(12).iterrows():
            if row.get('Filter Type') in {'WHERE', 'IF'}:
                filter_comment_lines.append(f"    -- TODO filter: {row.get('Expression', '')}")

    formula_comment_lines = []
    if formula_df is not None and not formula_df.empty:
        for _, row in formula_df.head(12).iterrows():
            formula_comment_lines.append(f"        -- TODO formula {row.get('Field Name', '')}: {row.get('Raw WebFOCUS Formula', '')}")

    final_cte = sql_identifier(report_row.get('Recommended Final Dataset') or f"final_{Path(str(report_row.get('FEX Name', 'report'))).stem}", 'final_dataset')
    final_source = previous_cte
    if not ctes:
        ctes.append(
            """-- TODO: no source CTEs were detected
source_table AS (
    SELECT *
    FROM TODO_SOURCE_TABLE
)"""
        )
        final_source = 'source_table'

    ctes.append(
        f"""-- Final report dataset blueprint
{final_cte} AS (
    SELECT
{chr(10).join(formula_comment_lines) if formula_comment_lines else '        *'}
    FROM {final_source}
{chr(10).join(join_comment_lines) if join_comment_lines else '    -- TODO: add JOIN/MATCH logic if required'}
{chr(10).join(filter_comment_lines) if filter_comment_lines else '    -- TODO: apply fixed filters if required'}
)"""
    )

    todo_lines = '\n'.join(f"-- REVIEW: {todo}" for todo in build_sql_review_todos(source_df, lineage_df, join_df, filter_df, formula_df))
    cte_sql = ',\n\n'.join(ctes)
    return f"""-- Rule-based SQL View Draft / SQL View Blueprint
-- Generated from parsed WebFOCUS structure.
-- This is a starting point, not production-ready SQL.
{todo_lines}

CREATE VIEW {view_name} AS

WITH
{cte_sql}

SELECT *
FROM {final_cte};
"""


def render_sql_view_recommendation_inspector(report_row, source_df, lineage_df, join_df, filter_df=None, formula_df=None):
    need = report_row.get('SQL View Need', 'Needs Review')
    view_name = sql_view_name(report_row)
    st.markdown(f"### SQL View Recommended: {'Yes' if need == 'Recommended' else 'Optional' if need == 'Optional' else 'No'}")
    for reason in sql_view_reasons(report_row, source_df, lineage_df, join_df):
        st.write(f"- {reason}")
    st.write(f"**Recommended SQL View Name:** `{view_name}`")
    st.write("**Preferred:** create this as a database view, then connect Power BI to the view.")
    st.write("**Alternative:** paste the final reviewed SELECT query into Power BI native SQL query if database permissions do not allow creating views.")

    st.subheader("SQL CTE Outline")
    st.code(build_sql_cte_outline(source_df, lineage_df, join_df, report_row), language='text')

    st.subheader("Rule-based SQL View Draft")
    st.markdown(
        """
        <div class="wizard-card">
          <h3>SQL Draft Status</h3>
          <p><strong>Generated by:</strong> Rule-based parser</p>
          <p><strong>Ready to run:</strong> No — review required</p>
          <p><strong>Use as:</strong> Starting blueprint</p>
          <p><strong>Must review:</strong> schema names, SELECT fields, JOIN types, MATCH FILE behavior, filters, and row counts</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.caption(
        "This SQL is generated from parsed WebFOCUS structure. It is intended as a starting point. "
        "A developer must verify schemas, data types, formulas, MATCH FILE behavior, joins, and row counts before production use."
    )
    sql_draft = generate_sql_view_draft(report_row, source_df, lineage_df, join_df, filter_df, formula_df)
    st.code(sql_draft, language='sql')
    st.download_button(
        "Download .sql",
        data=sql_draft.encode('utf-8'),
        file_name=f"{view_name}.sql",
        mime="text/sql",
        key=f"download_sql_{report_row.get('FEX Name', 'report')}_{report_row.get('File Path', '')}",
    )

    with st.expander("Show SQL review warnings only"):
        for todo in build_sql_review_todos(source_df, lineage_df, join_df, filter_df, formula_df):
            st.write(f"- {todo}")

    with st.expander("Show source trace"):
        trace_df = pd.DataFrame({
            'Trace Section': ['Sources', 'HOLD / lineage steps', 'JOIN / MATCH rows', 'Filters / parameters', 'Formulas / calculations'],
            'Detected Count': [
                len(source_df) if source_df is not None else 0,
                len(lineage_df) if lineage_df is not None else 0,
                len(join_df) if join_df is not None else 0,
                len(filter_df) if filter_df is not None else 0,
                len(formula_df) if formula_df is not None else 0,
            ],
        })
        st.dataframe(trace_df, use_container_width=True, hide_index=True)


def render_power_bi_approach_inspector(report_row, build_plan_df):
    need = report_row.get('SQL View Need', 'Needs Review')
    view_name = f"vw_{Path(str(report_row.get('FEX Name', 'report'))).stem.lower()}_base"
    if need == 'Recommended':
        st.write("**Recommended approach:** SQL View -> Power BI Power Query -> Report Page")
        steps = [
            f"Create SQL View: ask the database/report migration developer to create `{view_name}`.",
            f"Connect Power BI Desktop to `{view_name}`.",
            "Clean in Power Query: set data types, rename columns, remove unused columns, and keep report-needed fields.",
            "Build report page: create the final table, matrix, or chart visual.",
            "Validate: compare row counts, totals, filters, and join results against WebFOCUS output.",
        ]
    else:
        st.write("**Recommended approach:** Power Query -> Report Page")
        steps = [
            "Connect Power BI to the source file/table.",
            "Use Power Query for filters, type cleanup, and report-specific transformations.",
            "Create DAX measures only if final totals/KPIs need semantic-model calculations.",
            "Build the final table, matrix, or chart visual.",
            "Validate row counts, totals, filters, and output shape against WebFOCUS.",
        ]

    for idx, step in enumerate(steps, start=1):
        st.markdown(f"**Step {idx}**")
        st.write(step)

    if build_plan_df is not None and not build_plan_df.empty:
        with st.expander("Rule-based build steps"):
            show_table_or_info(build_plan_df, "No build steps found.")


def render_drilldown_output_inspector(report_row, final_df, drilldown_df, lineage_df=None):
    st.write("This section describes the final output detected from the WebFOCUS report.")
    final_dataset = final_df.iloc[0]['Recommended Final Dataset'] if final_df is not None and not final_df.empty else report_row.get('Recommended Final Dataset', 'Review final dataset')
    output_recommendation = 'Matrix visual / table visual'
    if str(report_row.get('Output Format', '')).upper().find('GRAPH') >= 0:
        output_recommendation = 'Chart visual'

    st.markdown(f"**Final Dataset Detected:** `{final_dataset}`")
    st.markdown(f"**Power BI Output Recommendation:** {output_recommendation}")
    hold_outputs = []
    if lineage_df is not None and not lineage_df.empty and 'Output Table' in lineage_df.columns:
        hold_outputs = [x for x in lineage_df['Output Table'].dropna().astype(str).tolist() if x]
    if hold_outputs:
        st.markdown("**Intermediate HOLD outputs:**")
        st.write(', '.join(dict.fromkeys(hold_outputs)))

    if final_df is not None and not final_df.empty:
        with st.expander("View final dataset details"):
            render_visual_plan(final_df)
    else:
        st.info(report_row.get('Output Format', 'No final output format was detected.'))

    st.subheader("Drilldown / URL Links")
    if drilldown_df is None or drilldown_df.empty:
        st.info("No drilldown detected.")
    else:
        df = drilldown_df.copy()
        df['WebFOCUS drilldown'] = df['raw_drilldown']
        df['Target report'] = df['target_report'].replace('', 'Review target')
        df['Parameter'] = df.apply(
            lambda row: row['parameter'] if str(row.get('parameter', '')).strip() else row.get('fields', ''),
            axis=1,
        )
        df['Power BI replacement'] = df['power_bi_replacement']
        show_table_or_info(df[['WebFOCUS drilldown', 'Target report', 'Parameter', 'Power BI replacement']], "No drilldown detected.")


def render_power_query_inspector(report_row):
    sql_needed = report_row.get('SQL View Need') == 'Recommended'
    if sql_needed:
        st.write("Power Query should be light cleanup only.")
        st.info(f"Because SQL View is recommended, Power Query should not rebuild the full WebFOCUS logic. Use Power Query only after `{sql_view_name(report_row)}` is created and validated.")
        steps = [
            f"Connect to {sql_view_name(report_row)}",
            "Confirm preview loads",
            "Set data types",
            "Rename business-facing columns",
            "Remove technical/helper columns",
            "Keep final report fields",
            "Load to model",
        ]
    else:
        st.write("Power Query should recreate the WebFOCUS staging flow.")
        steps = [
            "Load source files/tables",
            "Create staging queries",
            "Apply row filters",
            "Create calculated columns",
            "Merge source queries",
            "Create final dataset",
        ]

    for idx, step in enumerate(steps, start=1):
        st.checkbox(step, value=False, key=f"pq_inspector_{report_row['FEX Name']}_{idx}")


def render_data_model_inspector(report_row, source_df, mapping_df):
    if report_row.get('SQL View Need') == 'Recommended' and (mapping_df is None or mapping_df.empty):
        st.write("Recommended data model: Simple flat model from SQL view.")
        st.info(
            f"Use this model: main table `{sql_view_name(report_row)}`. "
            "Recommended for first build: start with one flat table from the SQL view. "
            "Add lookup tables only after validation."
        )
        optional_rows = [
            {'Table': sql_view_name(report_row), 'Role': 'Main report table'},
            {'Table': 'Date', 'Role': 'Optional date dimension if date filtering is needed'},
            {'Table': 'Product / Customer lookup', 'Role': 'Optional slicer/lookup tables if users need reusable dimensions'},
        ]
        st.dataframe(pd.DataFrame(optional_rows), use_container_width=True, hide_index=True)
        return

    st.write("Recommended data model: Fact/report table plus lookup tables where useful.")
    rows = [{
        'Table': report_row.get('Recommended Final Dataset') or 'final_report',
        'Role': 'Fact/report table',
    }]
    if mapping_df is not None and not mapping_df.empty:
        for table_name in sorted(mapping_df['Mapping Table Name'].dropna().unique()):
            rows.append({'Table': table_name, 'Role': 'Lookup/mapping table'})
    if source_df is not None and not source_df.empty and len(source_df) > 2:
        rows.append({'Table': 'Date', 'Role': 'Optional date dimension if date slicing is needed'})
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)


def infer_dax_measure_name(field_name):
    clean = str(field_name or '').replace('_', ' ').title().strip()
    if clean:
        return f"Total {clean}"
    return "Total Value"


def render_dax_inspector(report_row, field_df, formula_df):
    st.info("Do not move all WebFOCUS DEFINE formulas into DAX. Most row-level formulas should be handled in SQL View or Power Query.")
    candidates = []
    if field_df is not None and not field_df.empty:
        value_words = r'ORDER_VALUE|DOLLARS?_ORDERED|DOLLARS?_INVOICED|POUNDS?_ORDERED|POUNDS?_INVOICED|QTY|QUANTITY|RUN_HRS|DELAY_HRS|AMOUNT|COST|SALES|PRICE|COUNT|TOTAL'
        helper_words = r'DATE|DAY|OFFSET|RANK|SEQ|SEQUENCE|KEY|CODE|STATUS|FLAG|YEAR|MONTH|WEEK'
        field_col = 'Fields Used'
        if field_col in field_df.columns:
            for field in field_df[field_col].dropna().astype(str).unique():
                if re.search(value_words, field, re.IGNORECASE) and not re.search(helper_words, field, re.IGNORECASE):
                    candidates.append(field)

    if not candidates:
        st.info("No obvious DAX measures detected. Add DAX only for totals, KPIs, or interactive aggregations.")
        return

    final_table = sql_identifier(report_row.get('Recommended Final Dataset') or 'final_report', 'final_report')
    for field in list(dict.fromkeys(candidates))[:8]:
        measure_name = infer_dax_measure_name(field)
        st.code(f"{measure_name} =\nSUM ( {final_table}[{field}] )", language='DAX')


def render_data_model_and_dax_inspector(report_row, source_df, mapping_df, field_df, formula_df):
    st.subheader("Data Model")
    render_data_model_inspector(report_row, source_df, mapping_df)
    st.subheader("DAX")
    render_dax_inspector(report_row, field_df, formula_df)


def render_visuals_inspector(report_row, final_df, field_df):
    output_text = str(report_row.get('Output Format', '')).upper()
    if 'GRAPH' in output_text:
        visual_type = 'Chart visual'
    elif 'VBRSTK' in output_text:
        visual_type = 'Stacked column chart'
    elif 'PIE' in output_text:
        visual_type = 'Pie or donut chart'
    elif report_row.get('Type') == 'Matrix / pivot report':
        visual_type = 'Matrix visual'
    else:
        visual_type = 'Table visual'

    st.markdown(f"**Recommended Power BI Page:** {Path(str(report_row.get('FEX Name', 'report'))).stem.replace('_', ' ').title()}")
    st.markdown(f"**Visual 1:** {visual_type}")
    rows = []
    values = []
    if field_df is not None and not field_df.empty:
        shown_df = field_df[field_df.get('Is Field Shown In Report', '') == 'Yes'] if 'Is Field Shown In Report' in field_df else field_df
        for field in shown_df.get('Fields Used', pd.Series(dtype=str)).dropna().astype(str):
            if re.search(r'DOLLAR|AMT|AMOUNT|QTY|POUND|HOUR|TOTAL|COUNT|PRICE', field, re.IGNORECASE):
                values.append(field)
            else:
                rows.append(field)
    rows = list(dict.fromkeys(rows))
    values = list(dict.fromkeys(values))
    st.write("**Place these fields:**")
    st.write(f"Rows: {', '.join(rows[:8]) or 'Confirm report grouping fields'}")
    st.write("Columns: ACROSS/RANK field if the WebFOCUS report used ACROSS logic")
    st.write(f"Values: {', '.join(values[:8]) or 'Confirm numeric totals from SUM fields'}")
    st.write("Slicers: Date fields, customer fields, product fields, order/status fields, and WebFOCUS parameters.")
    st.warning("Review: confirm which numeric fields should be summed before creating final DAX.")


def render_detailed_report_summary(report_row, source_df, lineage_df, join_df, filter_df, formula_df):
    report = report_row.get('FEX Name', 'This report')
    sources = source_df['Source Name'].dropna().astype(str).tolist() if source_df is not None and not source_df.empty else []
    source_sentence = ', '.join(sources) if sources else 'the detected source tables/files'
    hold_count = int((lineage_df['Output Role'].astype(str).str.contains('HOLD', case=False, na=False)).sum()) if lineage_df is not None and not lineage_df.empty and 'Output Role' in lineage_df else 0
    join_count = len(join_df) if join_df is not None else 0
    filter_count = len(filter_df) if filter_df is not None else 0
    formula_count = len(formula_df) if formula_df is not None else 0
    sql_need = report_row.get('SQL View Need', 'Needs Review')

    summary = (
        f"{report} uses {source_sentence}. The report creates {hold_count} detected HOLD/intermediate step(s), "
        f"uses {join_count} JOIN/MATCH operation(s), applies {filter_count} filter/parameter rule(s), "
        f"and contains {formula_count} calculation/mapping row(s). "
    )
    if sql_need == 'Recommended':
        summary += (
            "Because the report contains multi-step source preparation, the recommended migration approach is to create "
            "a SQL view that reproduces the WebFOCUS data preparation logic. Power BI should connect to the SQL view "
            "and use Power Query only for light cleanup such as data types, naming, and final field selection. "
        )
    else:
        summary += (
            "Based on the detected logic, this can likely be migrated with Power Query source shaping and a Power BI report visual. "
        )
    summary += "The main validation focus should be row counts, totals, filter behavior, join cardinality, and final output shape."

    st.write(summary)


def render_walkthrough(lineage_df):
    if lineage_df.empty:
        st.info("No lineage steps were detected for this report.")
        return

    for _, row in lineage_df.sort_values('Step #').iterrows():
        step_title = f"Step {row['Step #']} - {row['Step Type']}: {row['Input Table(s)']}"
        with st.expander(step_title, expanded=int(row['Step #']) <= 3):
            st.markdown(f"<div class='step-title'>{row['What Happens In This Step']}</div>", unsafe_allow_html=True)
            st.write(f"Power BI action: {row['Power BI Action'] or 'Review this step and rebuild it in Power Query or the semantic model.'}")
            if row.get('Output Table'):
                st.write(f"Output table: {row['Output Table']} ({row['Output Role']})")
            if row.get('Power BI Table Suggestion'):
                st.write(f"Suggested Power BI table/query: {row['Power BI Table Suggestion']}")
            if row.get('Key Fields / BY / ACROSS'):
                st.write(f"Keys / grouping: {row['Key Fields / BY / ACROSS']}")
            if row.get('Formulas Created'):
                st.code(row['Formulas Created'], language='text')
            if row.get('Filters Applied'):
                st.code(row['Filters Applied'], language='text')


def render_pipeline(lineage_df, final_df):
    if lineage_df.empty:
        st.info("No visual pipeline could be generated.")
        return

    lines = []
    for _, row in lineage_df.sort_values('Step #').iterrows():
        input_value = str(row.get('Input Table(s)', '') or '').strip()
        output_value = str(row.get('Output Table', '') or row.get('Power BI Table Suggestion', '') or '').strip()
        action = str(row.get('What Happens In This Step', '') or '').strip()
        if input_value:
            lines.append(input_value)
        if action:
            lines.append(f"   -> {action}")
        if output_value:
            lines.append(output_value)
        lines.append("")

    if not final_df.empty:
        final_row = final_df.iloc[0]
        lines.append(str(final_row.get('Recommended Final Dataset', 'final dataset')))
        lines.append(f"   -> {final_row.get('Suggested Power BI Visual / Output', 'Power BI visual')}")

    st.code('\n'.join(lines).strip(), language='text')


def render_power_query_checklist(build_plan_df):
    if build_plan_df.empty:
        st.info("No Power Query checklist was generated.")
        return

    pq_rows = build_plan_df[
        build_plan_df['What To Build'].astype(str).str.contains('Power Query|staging|merge|source query|custom column|unpivot', case=False, na=False)
    ]
    if pq_rows.empty:
        pq_rows = build_plan_df

    for _, row in pq_rows.sort_values('Plan Step').iterrows():
        label = f"Step {row['Plan Step']}: {row['Power BI Layer'] or row['WebFOCUS Object']}"
        with st.expander(label, expanded=int(row['Plan Step']) <= 4):
            st.checkbox(row['What To Build'], value=False, key=f"pq_{row['File Name']}_{row['File Path']}_{row['Plan Step']}")
            st.write(row['Why'])
            if row.get('Manual Review') == 'Yes':
                st.warning("Manual review recommended for this step.")


def render_mapping_cards(mapping_df):
    if mapping_df.empty:
        st.info("No DECODE mapping table rows were detected.")
        return

    for table_name, group in mapping_df.groupby('Mapping Table Name'):
        with st.expander(f"{table_name} ({len(group)} rows detected)", expanded=False):
            first = group.iloc[0]
            st.write(f"Purpose: map `{first['Source Field']}` values into `{first['Derived Field']}`.")
            st.write(first['Suggested Power BI Action'])
            cols = [
                'Mapping Table Name',
                'Source Field',
                'Source Value',
                'Mapped Value',
                'Derived Field',
                'Suggested Power BI Action',
            ]
            st.dataframe(group[[col for col in cols if col in group.columns]].head(25), use_container_width=True, hide_index=True)
            csv_data = group.to_csv(index=False).encode('utf-8')
            st.download_button(
                "Download mapping CSV",
                data=csv_data,
                file_name=f"{table_name}.csv",
                mime="text/csv",
                key=f"download_{table_name}_{first['File Name']}_{first['File Path']}",
            )


def render_visual_plan(final_df):
    if final_df.empty:
        st.info("No final visual recommendation was generated.")
        return

    for _, row in final_df.iterrows():
        st.markdown(
            f"""
            <div class="wizard-card">
              <h3>{row['Recommended Final Dataset']}</h3>
              <p><strong>Dataset shape:</strong> {row['Dataset Shape']}</p>
              <p><strong>Visual/output:</strong> {row['Suggested Power BI Visual / Output']}</p>
              <p><strong>Reason:</strong> {row['Reason']}</p>
              {badge('Review before build', 'medium')}
            </div>
            """,
            unsafe_allow_html=True,
        )
        fields = [
            f"Values: {row['Measures / Value Columns'] or 'Confirm value fields'}",
            f"Axis/legend/category: {row['Legend / Category Fields'] or 'Confirm category fields'}",
            f"Source flow: {row['Source Tables / HOLD Flow'] or 'Review source flow'}",
        ]
        st.code('\n'.join(fields), language='text')


def collect_review_items(build_plan_df, joins_df, filters_df, formulas_df):
    items = []

    if not build_plan_df.empty:
        for _, row in build_plan_df[build_plan_df['Manual Review'].astype(str).eq('Yes')].iterrows():
            items.append(('Medium', row['Power BI Layer'] or row['WebFOCUS Object'], row['Why'], row['What To Build']))

    if not joins_df.empty:
        for _, row in joins_df.iterrows():
            priority = 'High' if str(row.get('WebFOCUS Join Mode', '')).upper() == 'JOIN TO ALL' else 'Medium'
            items.append((priority, 'Join key check', row.get('Review Reason', 'Confirm join behavior.'), row.get('Suggested Power BI Action', 'Review join.')))

    if not filters_df.empty:
        risky_filters = filters_df[filters_df['Parameter'].astype(str).str.len() > 0]
        for _, row in risky_filters.iterrows():
            items.append(('Medium', 'Parameter/filter check', row['Expression'], row['Power BI Guidance']))

    if not formulas_df.empty:
        risky_formulas = formulas_df[
            formulas_df['Formula Type'].astype(str).str.contains('Decode/Mapping|Date/Time|Parameter', case=False, na=False)
        ]
        for _, row in risky_formulas.iterrows():
            priority = 'High' if 'Decode/Mapping' in str(row['Formula Type']) else 'Medium'
            items.append((priority, f"Formula: {row['Field Name']}", row['Raw WebFOCUS Formula'], row['Suggested Power BI Expression / Action'] or 'Review formula rebuild.'))

    return items


def render_manual_review(build_plan_df, joins_df, filters_df, formulas_df):
    items = collect_review_items(build_plan_df, joins_df, filters_df, formulas_df)

    if not items:
        st.success("No high-priority manual review items were detected.")
        return

    priority_order = {'High': 0, 'Medium': 1, 'Low': 2}
    for idx, (priority, title, reason, action) in enumerate(sorted(items, key=lambda x: priority_order.get(x[0], 9)), start=1):
        level = priority.lower()
        with st.expander(f"{idx}. {priority} - {title}", expanded=idx <= 5):
            st.markdown(badge(priority, level if level in {'high', 'medium', 'low'} else ''), unsafe_allow_html=True)
            st.write(f"Why review: {reason}")
            st.write(f"Action: {action}")


def render_sql_view_plan(build_plan_df, report_row):
    sql_rows = pd.DataFrame()
    if build_plan_df is not None and not build_plan_df.empty:
        sql_rows = build_plan_df[
            build_plan_df['Power BI Layer'].astype(str).str.contains('SQL View', case=False, na=False)
        ]

    if sql_rows.empty and report_row.get('SQL View Need') == 'Not Needed':
        st.success("SQL View Need: Not Needed")
        st.write("This report appears suitable for Power Query and the Power BI visual layer.")
        return

    st.markdown(
        f"""
        <div class="wizard-card">
          <h3>SQL View Need: {report_row.get('SQL View Need', 'Needs Review')}</h3>
          <p><strong>Build Path:</strong> {report_row.get('Build Path', 'Needs Review')}</p>
          <p><strong>Action:</strong> {report_row.get('Power BI Action', 'Review SQL View need.')}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if sql_rows.empty:
        st.info("No explicit SQL View build step was generated. Review joins, HOLD tables, and performance needs.")
    else:
        for _, row in sql_rows.iterrows():
            with st.expander(f"Step {row['Plan Step']}: {row['Power BI Layer']}", expanded=True):
                st.write(row['What To Build'])
                st.write(row['Why'])
                st.warning("Validate row counts and join cardinality against WebFOCUS output.")


def render_dax_plan(formula_df, final_df):
    if formula_df is None or formula_df.empty:
        st.info("No DAX-specific formulas were detected. This may be mostly Power Query and visual setup.")
        return

    dax_candidates = formula_df[
        formula_df['Formula Type'].astype(str).str.contains('Arithmetic|Conditional|Date/Time|Direct/Other', case=False, na=False)
    ]
    if dax_candidates.empty:
        st.info("No clear DAX candidates were detected. Use Power Query for source shaping and mapping logic.")
        return

    st.write("Review these formulas and decide whether they belong in Power Query custom columns or DAX measures/calculated columns.")
    show_table_or_info(
        dax_candidates[[
            'Field Name',
            'Formula Type',
            'Raw WebFOCUS Formula',
            'Suggested Power BI Expression / Action',
            'Needs Manual Review',
        ]],
        "No DAX candidates found.",
    )


def render_fields_needed(field_df):
    if field_df is None or field_df.empty:
        st.info("No field list was detected.")
        return

    cols = [
        col for col in [
            'Source Table',
            'Fields Used',
            'Field Origin',
            'Field Role',
            'Is Field Shown In Report',
            'Formula Used',
        ]
        if col in field_df.columns
    ]
    show_table_or_info(field_df[cols], "No field list was detected.")


def render_filters_calcs(filter_df, formula_df):
    f1, f2 = st.tabs(["Filters", "Calculations"])
    with f1:
        show_table_or_info(filter_df, "No filters or parameters were detected.")
    with f2:
        show_table_or_info(formula_df, "No formulas were detected.")


def render_validation_checklist(report_row, join_df, final_df, drilldown_df=None):
    rows = build_validation_rows(report_row, join_df, final_df, drilldown_df)

    st.subheader("Migration Validation Checklist")
    st.caption("Use this before marking the report as rebuilt in Power BI. Work through each group, tick completed checks, and add tester notes if needed.")

    if not rows:
        st.info("No validation checks were generated for this report.")
        return

    report_key = re.sub(r'[^A-Za-z0-9_]+', '_', str(report_row.get('FEX Name', '')))
    checkbox_keys = [f"validation_{report_key}_{idx}" for idx in range(1, len(rows) + 1)]

    completed = sum(1 for key in checkbox_keys if st.session_state.get(key, False))
    total = len(rows)
    progress_value = completed / total if total else 0

    if completed == total:
        status_text = "Complete"
        status_class = "validation-complete"
    elif completed == 0:
        status_text = "Not started"
        status_class = "validation-not-started"
    else:
        status_text = "In progress"
        status_class = "validation-progress"

    st.markdown(
        f"""
        <div class="validation-summary-card">
            <div>
                <div class="validation-summary-title">{completed} / {total} checks completed</div>
                <div class="validation-summary-subtitle">Status: <span class="{status_class}">{status_text}</span></div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.progress(progress_value)

    grouped = defaultdict(list)
    for idx, row in enumerate(rows, start=1):
        grouped[row['Check Category']].append((idx, row))

    group_order = [
        'SQL / Data Validation',
        'Business Total Validation',
        'Report Logic Validation',
        'Interaction Validation',
    ]

    for category in group_order:
        items = grouped.get(category, [])
        if not items:
            continue
        with st.container(border=True):
            st.markdown(f"**{category}**")
            for idx, row in items:
                st.checkbox(
                    row['Validation Check'],
                    key=checkbox_keys[idx - 1],
                )

    st.text_area(
        "Validation notes",
        key=f"validation_notes_{report_key}",
        placeholder="Example: WebFOCUS row count = 12,450; Power BI row count = 12,450. Totals matched.",
        height=110,
    )

    reset_col_1, reset_col_2 = st.columns([0.78, 0.22])
    with reset_col_2:
        if st.button("Reset checklist", key=f"reset_validation_{report_key}", use_container_width=True):
            for key in checkbox_keys:
                if key in st.session_state:
                    del st.session_state[key]

            notes_key = f"validation_notes_{report_key}"
            if notes_key in st.session_state:
                del st.session_state[notes_key]

            st.rerun(scope="fragment")


def render_sources_hold_combined(source_df, lineage_df, report_row):
    st.subheader("Sources")
    st.markdown('<div class="tab-intro">Confirm which files and lookup tables feed the report before rebuilding it in Power BI.</div>', unsafe_allow_html=True)
    render_source_files_tables(source_df, report_row)
    with st.expander("Show raw FILEDEF/source evidence"):
        cols = [col for col in ['Source Name', 'Detected Source Type', 'FILEDEF / Raw Source Reference', 'Notes'] if col in source_df.columns]
        show_table_or_info(
    source_df[cols] if source_df is not None and not source_df.empty else source_df,
    "No source evidence found.",
    large=True,
)
    st.subheader("HOLD / Temporary Datasets")
    render_hold_lineage_inspector(lineage_df, report_row)
    with st.expander("Show lineage evidence"):
        show_table_or_info(
            lineage_df,
            "No HOLD lineage steps found for this report.",
            large=True,
        )


def render_joins_filters_combined(join_df, filter_df, report_row):
    st.subheader("Joins / Matches")
    render_joins_matches_inspector(join_df, report_row)
    with st.expander("Show raw JOIN/MATCH statements"):
        cols = [col for col in ['Mapping Type', 'From Table', 'From Key', 'To Table', 'To Key', 'Raw WebFOCUS Statement', 'Review Reason'] if col in join_df.columns]
        show_table_or_info(
    join_df[cols] if join_df is not None and not join_df.empty else join_df,
    "No JOIN/MATCH statements found.",
    large=True,
)
    st.subheader("Filters / Parameters")
    render_filters_parameters_inspector(filter_df)
    with st.expander("Show raw filter expressions"):
        cols = [col for col in ['Filter Type', 'Expression', 'Parameter', 'Fields Used', 'Power BI Guidance'] if col in filter_df.columns]
        show_table_or_info(
    filter_df[cols] if filter_df is not None and not filter_df.empty else filter_df,
    "No filter expressions found.",
    large=True,
)


def render_joins_tab(join_df, report_row):
    st.subheader("Joins")
    st.markdown('<div class="tab-intro">Review JOIN and MATCH logic, keys, and whether the relationship belongs in SQL, Power Query, or the Power BI model.</div>', unsafe_allow_html=True)
    render_joins_matches_inspector(join_df, report_row)
    with st.expander("Show raw JOIN/MATCH statements"):
        cols = [col for col in ['Mapping Type', 'From Table', 'From Key', 'To Table', 'To Key', 'Raw WebFOCUS Statement', 'Review Reason'] if col in join_df.columns]
        show_table_or_info(join_df[cols] if join_df is not None and not join_df.empty else join_df, "No JOIN/MATCH statements found.")


def render_filters_tab(filter_df):
    st.subheader("Filters")
    st.markdown('<div class="tab-intro">Translate WebFOCUS WHERE, IF, and parameter logic into Power Query filters, report slicers, or DAX rules.</div>', unsafe_allow_html=True)
    render_filters_parameters_inspector(filter_df)
    with st.expander("Show raw filter expressions"):
        cols = [col for col in ['Filter Type', 'Expression', 'Parameter', 'Fields Used', 'Power BI Guidance'] if col in filter_df.columns]
        show_table_or_info(filter_df[cols] if filter_df is not None and not filter_df.empty else filter_df, "No filter expressions found.")


# ---------------------------------------------------------------------------
# 2) ADD this function anywhere below render_ai_build_plan in your file:
# ---------------------------------------------------------------------------

@st.fragment
def render_build_plan_tab(
    report_row, source_df, lineage_df, join_df, filter_df, formula_df,
    mapping_df, final_df, field_df, drilldown_df=None, conditional_formatting_df=None,
):
    """Single consolidated Build Plan tab: all 11 migration artifacts in one
    place. Wrapped in @st.fragment so Generate/Regenerate only reruns this
    tab's content -- that's what stops the outer report tabs from resetting
    to 'Start Here'.

    Exactly one OpenAI call is made per report (cached in session_state,
    same cache/payload/prompt you already had). Sections that don't need the
    LLM are rendered from already-parsed data and always visible, even
    before the button is clicked.
    """
    report_key = re.sub(
        r'[^A-Za-z0-9_]+', '_',
        str(report_row.get('FEX Name', '')) + '_' + str(report_row.get('File Path', ''))
    )
    cache = st.session_state.setdefault('ai_build_plan_cache', {})
    client = get_openai_client()

    col_btn, col_note = st.columns([0.32, 0.68])
    with col_btn:
        label = "Generate Build Plan" if report_key not in cache else "Regenerate Build Plan"
        generate_clicked = st.button(
            label, key=f"build_plan_btn_{report_key}",
            type="primary", use_container_width=True,
        )
    with col_note:
        st.caption(
            "One OpenAI call for this report (cached). Sections marked "
            "**Deterministic** below need no AI call and are always shown."
        )

    if generate_clicked:
        if client is None:
            st.warning(
                "OpenAI is not configured (add OPENAI_API_KEY to "
                ".streamlit/secrets.toml) — sections 1, 2's notes, 4's risk "
                "notes, 8, 9, and 11 need it. Everything else below still works."
            )
        else:
            payload = build_ai_build_plan_payload(
                report_row, source_df, lineage_df, join_df, filter_df,
                formula_df, mapping_df, final_df, field_df,
                drilldown_df, conditional_formatting_df,
            )
            with st.spinner("Calling OpenAI (one request for this report)..."):
                cache[report_key] = generate_ai_build_plan(client, "gpt-5.4-mini", payload)

    ai_result = cache.get(report_key)
    ai_error = ai_result.get('error') if ai_result else None
    if ai_error:
        st.error(ai_error)
    ai = ai_result if (ai_result and not ai_error) else {}

    st.divider()

    # ---------------- 1. Power BI build plan ----------------
    st.markdown("### 1 · Power BI Build Plan")
    if ai:
        st.write(ai.get('executive_summary', '') or "Not returned.")
        grain = ai.get('expected_grain', '')
        if grain:
            st.info(f"**Expected grain:** {grain}")
        layers = ai.get('recommended_build_layers') or []
        if layers:
            st.dataframe(pd.DataFrame(layers), use_container_width=True, hide_index=True)
        workload = ai.get('estimated_workload_reduction') or {}
        if workload.get('value'):
            st.metric("Estimated planning-effort reduction", workload['value'])
            if workload.get('basis'):
                st.caption(workload['basis'])
    else:
        st.info("Click **Generate Build Plan** for an AI-written summary, grain, and build-layer recommendation.")

    # ---------------- 2. Query build order ----------------
    st.markdown("### 2 · Query Build Order — *Deterministic*")
    if lineage_df is not None and not lineage_df.empty:
        order_cols = [c for c in [
            'Step #', 'Step Type', 'Input Table(s)', 'Output Table',
            'What Happens In This Step',
        ] if c in lineage_df.columns]
        show_table_or_info(lineage_df.sort_values('Step #')[order_cols], "No staging steps detected.")
    else:
        st.info("No staging steps detected.")
    pq_steps = ai.get('power_query_steps') or []
    if pq_steps:
        st.write("**Non-obvious steps beyond the staging chain above (AI):**")
        for i, step in enumerate(pq_steps, 1):
            step_text = normalize_llm_text(step) if isinstance(step, (list, dict)) else str(step)
            st.checkbox(step_text, key=f"bp_pq_{report_key}_{i}")

    # ---------------- 3. HOLD-to-query mapping ----------------
    st.markdown("### 3 · HOLD-to-Query Mapping — *Deterministic*")
    if lineage_df is not None and not lineage_df.empty:
        hold_map = lineage_df[lineage_df['Output Table'].astype(str).str.len() > 0]
        if not hold_map.empty:
            cols = [c for c in [
                'Output Table', 'Output Role', 'Power BI Table Suggestion',
                'Key Fields / BY / ACROSS',
            ] if c in hold_map.columns]
            show_table_or_info(hold_map[cols], "No HOLD tables detected.")
        else:
            st.info("No named HOLD tables detected (report likely writes straight to final output).")
    else:
        st.info("No staging steps detected.")

    # ---------------- 4. Merge / join map ----------------
    st.markdown("### 4 · Merge / Join Map — *Deterministic, + AI risk notes*")
    if join_df is not None and not join_df.empty:
        cols = [c for c in [
            'Mapping Type', 'From Table', 'From Key', 'To Table', 'To Key',
            'WebFOCUS Join Mode', 'Output HOLD',
        ] if c in join_df.columns]
        show_table_or_info(join_df[cols], "No joins detected.")
    else:
        st.success("No JOIN/MATCH FILE logic detected.")
    relationships = ai.get('relationships') or []
    if relationships:
        st.write("**Risk notes (AI, grounded in the joins above):**")
        st.dataframe(pd.DataFrame(relationships), use_container_width=True, hide_index=True)

    # ---------------- 5. Power Query / SQL skeleton ----------------
    st.markdown("### 5 · Power Query / SQL Skeleton — *Deterministic*")
    st.caption("Generated from parsed structure only — review before running.")
    sql_draft = generate_sql_view_draft(report_row, source_df, lineage_df, join_df, filter_df, formula_df)
    st.code(sql_draft, language='sql')
    st.download_button(
        "Download .sql", data=sql_draft.encode('utf-8'),
        file_name=f"{sql_view_name(report_row)}.sql", mime="text/sql",
        key=f"bp_sql_dl_{report_key}",
    )

    # ---------------- 6 & 7. Visual blueprint + Slicers ----------------
    visual_plan = build_deterministic_visual_plan(lineage_df, final_df, filter_df)

    st.markdown("### 6 · Visual Blueprint — *Deterministic*")
    main_visuals = [v for v in visual_plan if v['visual_type'] in {'Matrix', 'Table', 'Card'}]
    if not main_visuals:
        st.info("Not enough detected grouping/measure fields to propose a visual yet.")
    for v in main_visuals:
        parts = [f"**{v['visual_type']}**"]
        for label in ('rows', 'columns', 'values', 'measures'):
            if v.get(label):
                parts.append(f"{label.title()}: {', '.join(v[label])}")
        st.write(' — '.join(parts))
        st.caption(v.get('purpose', ''))

    st.markdown("### 7 · Slicer Recommendations — *Deterministic*")
    slicer_visuals = [v for v in visual_plan if v['visual_type'] == 'Slicer']
    if not slicer_visuals:
        st.info("No simple `FIELD EQ 'value'` filters detected that map cleanly to a slicer.")
    for v in slicer_visuals:
        st.write(f"**Slicer:** {', '.join(v['fields'])} — default `{v['default_filter']}`")
        st.caption(v.get('purpose', ''))

    # ---------------- 8. Drillthrough mapping ----------------
    st.markdown("### 8 · Drillthrough Mapping — *Deterministic, + AI notes*")
    if drilldown_df is not None and not drilldown_df.empty:
        cols = [c for c in ['raw_drilldown', 'target_report', 'parameter', 'fields'] if c in drilldown_df.columns]
        show_table_or_info(drilldown_df[cols], "No drillthrough links detected.")
    else:
        st.info("No drillthrough/URL links detected.")
    drill_notes = [n for n in (ai.get('presentation_notes') or []) if n.get('type') == 'drillthrough']
    if drill_notes:
        st.write("**AI notes:**")
        for n in drill_notes:
            st.write(f"- {n.get('description', '')} → {n.get('powerbi_equivalent', '')}")

    # ---------------- 9. Conditional formatting plan ----------------
    st.markdown("### 9 · Conditional Formatting Plan — *Deterministic, + AI notes*")
    if conditional_formatting_df is not None and not conditional_formatting_df.empty:
        cols = [c for c in ['column', 'condition', 'style'] if c in conditional_formatting_df.columns]
        show_table_or_info(conditional_formatting_df[cols], "No conditional formatting rules detected.")
    else:
        st.info("No conditional formatting rules detected.")
    cf_notes = [n for n in (ai.get('presentation_notes') or []) if n.get('type') == 'conditional_formatting']
    if cf_notes:
        st.write("**AI notes:**")
        for n in cf_notes:
            st.write(f"- {n.get('description', '')} → {n.get('powerbi_equivalent', '')}")

    # ---------------- 10. Validation checklist ----------------
    st.markdown("### 10 · Validation Checklist — *Deterministic*")
    render_validation_checklist(report_row, join_df, final_df, drilldown_df)

    # ---------------- 11. Manual review warnings ----------------
    st.markdown("### 11 · Manual Review Warnings")
    priority_checklist = ai.get('priority_checklist') or []
    if priority_checklist:
        for i, item in enumerate(priority_checklist, 1):
            st.write(f"{i}. {normalize_llm_text(item) if isinstance(item, (list, dict)) else item}")
    else:
        st.info("Generate the build plan for an AI-ranked priority list.")

    for item in (ai.get('sequential_logic') or []):
        st.warning(f"**{item.get('field', '')}** — {item.get('why_risky', '')}")
        st.write(item.get('power_bi_approach', ''))

    dax_measures = ai.get('dax_measures') or []
    if dax_measures:
        with st.expander("DAX measure candidates (from section 1's build layers)"):
            for m in dax_measures:
                name = m.get('name', 'Measure')
                dax = m.get('dax', '').strip()
                prefix = f"{name} ="
                if dax.startswith(prefix):
                    dax = dax[len(prefix):].strip()
                st.code(f"{name} =\n{dax}", language='DAX')
                if m.get('risk'):
                    st.caption(f"⚠️ {m['risk']}")

    for w in ((ai_result or {}).get('_validation_warnings') or []):
        st.warning(f"⚠️ {w}")


# ---------------------------------------------------------------------------
# 3) CALL-SITE CHANGE
#    Find this block inside your report_tabs rendering (near the bottom of
#    the file, inside `if analysis_result:`):
#
#        with report_tabs[5]:
#            render_power_bi_build_plan(report_row, source_df, lineage_df,
#                join_df, filter_df, formula_df, mapping_df, final_df,
#                field_df, drilldown_df, conditional_formatting_df)
#
#    Replace it with:
#
#        with report_tabs[5]:
#            render_build_plan_tab(report_row, source_df, lineage_df,
#                join_df, filter_df, formula_df, mapping_df, final_df,
#                field_df, drilldown_df, conditional_formatting_df)
#
#    Also rename the tab label from "Power BI Build Plan" to "Build Plan" in:
#
#        report_tabs = st.tabs([
#            "Start Here",
#            "Sources & HOLD",
#            "Joins, Filters & Parameters",
#            "Calculations / Mappings",
#            "Output & Drilldowns",
#            "Build Plan",          # <-- renamed from "Power BI Build Plan"
#        ])
# ---------------------------------------------------------------------------


# ---------------------------------------------------------------------------
# NOTES / anything else worth adding?
#
# - Your 11 sections already cover the full pipeline end-to-end (build plan
#   -> query order -> HOLD mapping -> joins -> PQ/SQL -> visuals -> slicers
#   -> drillthrough -> conditional formatting -> validation -> risk list).
#   I didn't add a 12th section — nothing else is missing structurally.
#
# - If you later want a single downloadable artifact per report (a Word/PDF
#   "migration spec" combining all 11 sections instead of only the Excel
#   workbook), that's an easy follow-on using the same cached `ai_result` +
#   the deterministic dataframes you already have on hand here — happy to
#   build that next if useful.
#
# - If your Streamlit version is older than 1.33 and @st.fragment isn't
#   available, the fallback fix is to swap the top-level `st.tabs([...])`
#   for a `st.radio(..., horizontal=True, key="report_tab_choice")` styled
#   like tabs via CSS — radio buttons persist their selection through
#   session_state on rerun, tabs currently don't reliably at this nesting
#   depth. Say the word if you want that version instead.
# ---------------------------------------------------------------------------




def render_output_drilldowns_combined(report_row, final_df, drilldown_df, lineage_df):
    render_drilldown_output_inspector(report_row, final_df, drilldown_df, lineage_df)


if submit:
    st.session_state["analysis_has_run"] = True
    st.session_state.pop("report_explorer_choice", None)
    try:
        if mode == "Multiple FEX Files":
            if not uploaded_fex_files:
                st.error("Please upload at least one .fex file.")
                st.stop()

            all_fex_items = [
                ("uploaded_files", f.name, read_uploaded_fex(f))
                for f in uploaded_fex_files
            ]
        else:
            if not uploaded_zip:
                st.error("Please upload a ZIP file.")
                st.stop()

            all_fex_items = collect_fex_from_zip(uploaded_zip)

            if not all_fex_items:
                st.error("No .fex files found inside the ZIP.")
                st.stop()

        ra_uploaded = resource_analyzer_file is not None

        if ra_uploaded:
            allowed_program_names, raw_ra_values = read_resource_analyzer_file(resource_analyzer_file)
        else:
            allowed_program_names, raw_ra_values = set(), []

        if allowed_program_names:
            selected_fex_items, matched_pairs = filter_fex_items_by_resource_analyzer(
                all_fex_items,
                allowed_program_names,
            )

            if not selected_fex_items:
                st.warning(
                    "Resource Analyzer names were detected, but none matched the uploaded FEX files. "
                    "KashMap will process all uploaded FEX files instead."
                )
                selected_fex_items = all_fex_items
        else:
            if ra_uploaded:
                st.warning(
                    "No program/report/FEX names could be detected from the Resource Analyzer file. "
                    "KashMap will process all uploaded FEX files."
                )
            else:
                st.info("No Resource Analyzer file uploaded. This step is optional, so KashMap will process all uploaded FEX files.")

            selected_fex_items = all_fex_items
            allowed_program_names = {
                normalize_program_name(fex_name)
                for _, fex_name, _ in all_fex_items
            }
            matched_pairs = [
                (normalize_program_name(fex_name), fex_name)
                for _, fex_name, _ in all_fex_items
            ]

        (
            output_stream,
            errors,
            dup_group_count,
            unique_count,
            unparsed_count,
            migration_count,
            total_tables,
            duplicate_counts_map,
            display_tables,
        ) = build_output_workbook(
            selected_fex_items,
            allowed_program_names,
            matched_pairs,
            llm_options,
        )

        fn = output_name if output_name.lower().endswith(".xlsx") else f"{output_name}.xlsx"

        st.session_state["analysis_result"] = {
            "output_stream": output_stream,
            "errors": errors,
            "dup_group_count": dup_group_count,
            "unique_count": unique_count,
            "unparsed_count": unparsed_count,
            "migration_count": migration_count,
            "total_tables": total_tables,
            "duplicate_counts_map": duplicate_counts_map,
            "display_tables": display_tables,
            "selected_fex_count": len(selected_fex_items),
            "ra_uploaded": ra_uploaded,
            "fn": fn,
            "llm_options": llm_options,
        }

    except Exception as e:
        st.error(str(e))

analysis_result = st.session_state.get("analysis_result")

if analysis_result:
    try:
        output_stream = analysis_result["output_stream"]
        errors = analysis_result["errors"]
        dup_group_count = analysis_result["dup_group_count"]
        unique_count = analysis_result["unique_count"]
        unparsed_count = analysis_result["unparsed_count"]
        migration_count = analysis_result["migration_count"]
        total_tables = analysis_result["total_tables"]
        duplicate_counts_map = analysis_result["duplicate_counts_map"]
        display_tables = analysis_result["display_tables"]
        selected_fex_count = analysis_result["selected_fex_count"]
        ra_uploaded = analysis_result["ra_uploaded"]
        fn = analysis_result["fn"]
        overview_df = display_tables['overview']

        show_download_button(output_stream, fn, "download_top")

        st.markdown('<div class="section-label">Choose a WebFOCUS report to inspect</div>', unsafe_allow_html=True)
        if overview_df.empty:
            st.info("No report rows were available to inspect.")
        else:
            report_options = [
                f"{row['FEX Name']} | {row['File Path']} | {row['Duplicate Type']}"
                for _, row in overview_df.sort_values(['FEX Name', 'File Path']).iterrows()
            ]
            selected_option = st.selectbox(
                "Choose a report to inspect",
                report_options,
                key="report_explorer_choice",
                label_visibility="collapsed",
            )
            selected_name, selected_path, _ = [part.strip() for part in selected_option.split('|', 2)]

            selected_overview = overview_df[
                (overview_df['FEX Name'] == selected_name)
                & (overview_df['File Path'] == selected_path)
            ]

            if not selected_overview.empty:
                report_row = selected_overview.iloc[0]
                source_df = filter_report_df(display_tables['sources'], selected_name, selected_path)
                lineage_df = filter_report_df(display_tables['lineage'], selected_name, selected_path)
                build_plan_df = filter_report_df(display_tables['build_plan'], selected_name, selected_path)
                mapping_df = filter_report_df(display_tables['mapping_tables'], selected_name, selected_path)
                final_df = filter_report_df(display_tables['final_dataset'], selected_name, selected_path)
                field_df = filter_report_df(display_tables['fields'], selected_name, selected_path)
                formula_df = filter_report_df(display_tables['formulas'], selected_name, selected_path)
                filter_df = filter_report_df(display_tables['filters'], selected_name, selected_path)
                join_df = filter_report_df(display_tables['joins'], selected_name, selected_path)
                duplicate_df = filter_report_df(display_tables['duplicates'], selected_name, selected_path)
                drilldown_df = filter_report_df(display_tables['drilldowns'], selected_name, selected_path)
                conditional_formatting_df = filter_report_df(display_tables['conditional_formatting'], selected_name, selected_path)

                st.subheader(f"Report Inspector: {selected_name}")

                r1, r2, r3, r4, r5 = st.columns(5)
                r1.metric("Fields", int(report_row['Field Count']))
                r2.metric("Formulas", int(report_row['Formula Count']))
                r3.metric("Filters", int(report_row['Filter Count']))
                r4.metric("JOIN/MATCH", int(report_row['Join / Match Count']))
                r5.metric("Drilldowns", int(report_row.get('Drilldown Count', 0)))

                report_tabs = st.tabs([
                    "Start Here",
                    "Sources & HOLD",
                    "Joins, Filters & Parameters",
                    "Calculations / Mappings",
                    "Output & Drilldowns",
                    "Build Plan",
                ])

                with report_tabs[0]:
                    render_start_here(report_row, source_df, lineage_df, join_df, final_df)

                with report_tabs[1]:
                    render_sources_hold_combined(source_df, lineage_df, report_row)

                with report_tabs[2]:
                    render_joins_filters_combined(join_df, filter_df, report_row)

                with report_tabs[3]:
                    render_calculations_mappings_inspector(formula_df, mapping_df)

                with report_tabs[4]:
                    render_output_drilldowns_combined(report_row, final_df, drilldown_df, lineage_df)

                with report_tabs[5]:
                    render_build_plan_tab(report_row, source_df, lineage_df, join_df, filter_df, formula_df, mapping_df, final_df, field_df, drilldown_df, conditional_formatting_df)    

        if errors:
            st.warning(f"{len(errors)} file(s) had errors.")

            with st.expander("View Error Log"):
                for err in errors:
                    st.text(err)

    except Exception as e:
        st.error(str(e))
