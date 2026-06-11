import re
import zipfile
from io import BytesIO
from pathlib import Path
from collections import Counter, defaultdict

import pandas as pd
import streamlit as st
from openpyxl import Workbook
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

DETAIL_HEADERS = [
    'Folder', 'Fex name', 'Field Type', 'Field Role', 'Formula Step',
    'Multiple Formula (Y/N)', 'Field Name', 'Source/Table', 'Used In',
    'Formula', 'Raw Source Field',
]
DETAIL_WIDTHS = [38, 28, 22, 24, 14, 22, 30, 25, 14, 60, 40]

SHEET2_HEADERS = ['Folder', 'Fex Name', 'Has Duplicates']
SHEET2_WIDTHS = [40, 40, 18]

SHEET3_HEADERS = [
    'Group', 'FEX Files in Group', 'Folder', 'Fex Name', 'Source Tables', 'Total Fields',
]
SHEET3_WIDTHS = [14, 18, 38, 35, 55, 14]

SHEET4_HEADERS = ['Metric', 'Count']
SHEET4_WIDTHS = [45, 35]

SHEET5_HEADERS = ['Resource Analyzer Program', 'Matched FEX File']
SHEET5_WIDTHS = [55, 55]

FILTER_PARAM_HEADERS = [
    'Folder', 'Fex Name', 'Type', 'Expression', 'Parameters', 'Fields',
    'Power BI Mapping',
]
FILTER_PARAM_WIDTHS = [38, 28, 14, 70, 35, 35, 55]

FORMULA_MAPPING_HEADERS = [
    'Folder', 'Fex Name', 'Formula Source', 'Field Name', 'Format',
    'Formula Type', 'Formula', 'Raw Fields', 'Parameters',
    'Power BI Rebuild Option',
]
FORMULA_MAPPING_WIDTHS = [38, 28, 18, 30, 14, 24, 70, 35, 30, 65]

OUTPUT_FORMAT_HEADERS = [
    'Folder', 'Fex Name', 'Output Command', 'Output Name', 'Format',
    'Power BI Equivalent',
]
OUTPUT_FORMAT_WIDTHS = [38, 28, 22, 28, 16, 55]

JOIN_MATCH_HEADERS = [
    'Folder', 'Fex Name', 'Mapping Type', 'From Table', 'From Key',
    'Join Type', 'To Table', 'To Key', 'Output HOLD', 'Raw Statement',
    'Power BI Equivalent',
]
JOIN_MATCH_WIDTHS = [38, 28, 18, 28, 28, 16, 28, 28, 24, 70, 65]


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

    with st.expander("Resource Analyzer Debug Details"):
        for sheet_name, df in df_map.items():
            if df is None or df.empty:
                continue

            df = df.fillna('')

            st.write(f"Scanning sheet: {sheet_name}")
            st.write(f"Rows: {df.shape[0]}, Columns: {df.shape[1]}")

            preview_values = []

            for row_index in range(df.shape[0]):
                row_values = df.iloc[row_index].astype(str).tolist()

                for value in row_values:
                    value = str(value).strip()

                    if not value or value.lower() == 'nan':
                        continue

                    preview_values.append(value)

                    extracted = extract_program_tokens_from_text(value)

                    for item in extracted:
                        if item:
                            program_names.add(item)
                            raw_values.append((value, item))

            st.write("First values found in Resource Analyzer file:")
            st.write(preview_values[:50])

        st.write("Detected Resource Analyzer program names:")
        st.write(sorted(program_names))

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
        r'ON\s+TABLE\s+HOLD\s+AS\s+([A-Za-z_]\w*)',
        text,
        re.IGNORECASE
    ):
        hold_names.add(name.upper())

    hold_names.add('HOLD')

    return hold_names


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
                r'\bON\s+TABLE\s+PCHOLD(?:\s+AS\s+([A-Za-z_][\w-]*))?\s+FORMAT\s+([A-Za-z0-9_]+)',
                re.IGNORECASE
            )
        ),
        (
            'HOLD',
            re.compile(
                r'\bON\s+TABLE\s+HOLD(?:\s+AS\s+([A-Za-z_][\w-]*))?(?:\s+FORMAT\s+([A-Za-z0-9_]+))?',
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
        })

    match_block_pattern = re.compile(
        r'\bMATCH\s+FILE\s+(\S+)(.*?)(?=\nEND\b|\nMATCH\s+FILE\b|\Z)',
        re.IGNORECASE | re.DOTALL
    )

    for match in match_block_pattern.finditer(text):
        first_table = match.group(1)
        block = match.group(2)
        all_tables = [first_table] + re.findall(r'\bFILE\s+(\S+)', block, re.IGNORECASE)
        keys = re.findall(r'\bBY\s+([A-Za-z_][\w.]*)', block, re.IGNORECASE)
        hold = ''
        hold_match = re.search(r'\b(?:HOLD|PCHOLD)\s+AS\s+([A-Za-z_][\w-]*)', block, re.IGNORECASE)

        if hold_match:
            hold = hold_match.group(1)

        rows.append({
            'mapping_type': 'MATCH FILE',
            'from_table': first_table,
            'from_key': ', '.join(keys),
            'join_type': 'MATCH',
            'to_table': ', '.join(dict.fromkeys(all_tables[1:])),
            'to_key': ', '.join(keys),
            'output_hold': hold,
            'raw_statement': normalize_expression(match.group(0)),
            'power_bi': 'Use Power Query append/merge or model relationships depending on MATCH logic and AFTER/MORE usage.',
        })

    return rows


def parse_fex(fex_text):
    text = strip_comments(fex_text)
    explicit_hold_names = extract_hold_names(text)

    result = {
        'sources': [],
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

    return result


def compute_fex_fingerprint(parsed):
    real_tables = frozenset(t.upper() for t in parsed['real_sources'])

    all_fields = (
        frozenset(f['field'].upper() for f in parsed['source_fields'])
        | frozenset(f['field'].upper() for f in parsed['define_fields'])
        | frozenset(f['field'].upper() for f in parsed['compute_fields'])
    )

    if not real_tables and not all_fields:
        return None

    return real_tables, all_fields


def build_group_map(fex_fingerprints):
    groups = defaultdict(list)
    unparsed = []

    for folder, fex_name, fp in fex_fingerprints:
        if fp is None:
            unparsed.append((folder, fex_name))
        else:
            groups[fp].append((folder, fex_name))

    group_map = {}
    group_counter = 1

    for fp, members in groups.items():
        if len(members) > 1:
            label = f'Group {group_counter}'
            group_counter += 1

            for key in members:
                group_map[key] = label
        else:
            group_map[members[0]] = 'Unique'

    for key in unparsed:
        group_map[key] = 'Unparsed'

    return group_map, groups, unparsed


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
                item['power_bi'],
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
                item['power_bi'],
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
                item['join_type'],
                item['to_table'],
                item['to_key'],
                item['output_hold'],
                item['raw_statement'],
                item['power_bi'],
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


def _append_row_values(ws, values):
    ws.append([_excel_safe_value(v) for v in values])


def _setup_write_only_sheet(wb, title, headers, widths):
    ws = wb.create_sheet(title)
    _append_row_values(ws, headers)

    for col, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    return ws


def detail_value_rows(parsed, folder, fex_name):
    rows = []
    source_name_set = parsed['source_name_set']
    calculated_name_set = parsed['calculated_name_set']
    calculated_counts = parsed['calculated_counts']
    step_counter = defaultdict(int)

    def get_multiple_formula_flag(fn):
        if fn in calculated_counts:
            return 'Y' if calculated_counts.get(fn, 0) > 1 else 'N'
        return ''

    def add_row(field_type, field_name, source_table, used_in, formula='', raw='', formula_step=''):
        field_role = classify_field_role(field_name, source_name_set, calculated_name_set)
        rows.append([
            folder,
            fex_name,
            field_type,
            field_role,
            formula_step,
            get_multiple_formula_flag(field_name),
            field_name,
            source_table,
            used_in,
            formula,
            raw,
        ])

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

    return rows


def build_output_workbook_cloud_safe(fex_items, allowed_program_names, matched_pairs):
    errors = []
    total = len(fex_items)

    progress = st.progress(0)
    status = st.empty()

    status.text("Pass 1 of 2: Parsing selected FEX files...")

    parsed_results = []
    fex_fingerprints = []

    for idx, (folder, fex_name, content) in enumerate(fex_items, start=1):
        try:
            parsed = parse_fex(content)
            fp = compute_fex_fingerprint(parsed)
            parsed_results.append((folder, fex_name, parsed))
            fex_fingerprints.append((folder, fex_name, fp))
        except Exception as e:
            errors.append(f"{fex_name}: {e}")
            parsed_results.append((folder, fex_name, None))
            fex_fingerprints.append((folder, fex_name, None))

        progress.progress(idx / total * 0.50 if total else 1.0)

    group_map, groups, unparsed = build_group_map(fex_fingerprints)

    dup_group_count = sum(1 for m in groups.values() if len(m) > 1)
    unique_count = sum(1 for m in groups.values() if len(m) == 1)
    unparsed_count = len(unparsed)
    migration_count = dup_group_count + unique_count + unparsed_count

    unique_tables = {
        table.upper()
        for _, _, parsed in parsed_results
        if parsed is not None
        for table in parsed['real_sources']
    }
    total_tables = len(unique_tables)

    status.text("Pass 2 of 2: Creating low-memory Excel workbook...")
    wb = Workbook(write_only=True)

    ws_detail = _setup_write_only_sheet(wb, 'Sheet1', DETAIL_HEADERS, DETAIL_WIDTHS)
    ws_unique = _setup_write_only_sheet(wb, 'Unique Reports', SHEET2_HEADERS, SHEET2_WIDTHS)
    ws_groups = _setup_write_only_sheet(wb, 'Duplicate Groups', SHEET3_HEADERS, SHEET3_WIDTHS)
    ws_summary = _setup_write_only_sheet(wb, 'Summary Report', SHEET4_HEADERS, SHEET4_WIDTHS)
    ws_ra = _setup_write_only_sheet(wb, 'Resource Analyzer Match', SHEET5_HEADERS, SHEET5_WIDTHS)
    ws_filters = _setup_write_only_sheet(wb, 'Filters and Parameters', FILTER_PARAM_HEADERS, FILTER_PARAM_WIDTHS)
    ws_formulas = _setup_write_only_sheet(wb, 'Formula Mapping', FORMULA_MAPPING_HEADERS, FORMULA_MAPPING_WIDTHS)
    ws_formats = _setup_write_only_sheet(wb, 'Output Formats', OUTPUT_FORMAT_HEADERS, OUTPUT_FORMAT_WIDTHS)
    ws_join = _setup_write_only_sheet(wb, 'JOIN MATCH Mapping', JOIN_MATCH_HEADERS, JOIN_MATCH_WIDTHS)

    status.text("Writing main field mapping sheet...")
    for idx, (folder, fex_name, parsed) in enumerate(parsed_results, start=1):
        if parsed is None:
            continue
        try:
            for row_values in detail_value_rows(parsed, folder, fex_name):
                _append_row_values(ws_detail, row_values)
        except Exception as e:
            errors.append(f"{fex_name} write error: {e}")

        progress.progress(0.50 + idx / total * 0.20 if total else 0.70)

    status.text("Writing Unique Reports sheet...")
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
    for row_values in sorted(rows_to_write, key=lambda x: (x[0].lower(), x[1].lower())):
        _append_row_values(ws_unique, row_values)
    progress.progress(0.72)

    status.text("Writing Duplicate Groups sheet...")
    dup_groups = [(fp, m) for fp, m in groups.items() if len(m) > 1]
    unique_groups = [(fp, m) for fp, m in groups.items() if len(m) == 1]
    dup_groups.sort(
        key=lambda kv: int(re.search(r'\d+', group_map.get(kv[1][0], 'Group 0')).group())
    )
    for fp, members in dup_groups:
        real_tables_fp, all_fields_fp = fp
        group_label = group_map.get(members[0], '')
        group_size = len(members)
        tables_str = ', '.join(sorted(real_tables_fp))
        field_count = len(all_fields_fp)
        for folder, fex_name in sorted(members):
            _append_row_values(ws_groups, [group_label, group_size, folder, fex_name, tables_str, field_count])
    for fp, members in sorted(unique_groups, key=lambda kv: kv[1][0][1].lower()):
        real_tables_fp, all_fields_fp = fp
        folder, fex_name = members[0]
        _append_row_values(ws_groups, ['Unique', 1, folder, fex_name, ', '.join(sorted(real_tables_fp)), len(all_fields_fp)])
    for folder, fex_name in sorted(unparsed, key=lambda x: (x[0].lower(), x[1].lower())):
        _append_row_values(ws_groups, ['Unparsed', 1, folder, fex_name, '', 0])
    progress.progress(0.76)

    status.text("Writing Summary Report sheet...")
    for row_values in [
        ('Total Reports Listed in Resource Analyzer', len(allowed_program_names)),
        ('Total Resource Analyzer Reports Found and Processed', len(fex_items)),
        ('Total Consolidated after Duplicate Elimination', migration_count),
        ('Total Unique Tables Used', total_tables),
        ('', ''),
        ('All Unique Tables Used', 'Table Name'),
    ]:
        _append_row_values(ws_summary, row_values)
    for idx, table_name in enumerate(sorted(unique_tables), start=1):
        _append_row_values(ws_summary, [idx, table_name])
    progress.progress(0.80)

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
    progress.progress(0.84)

    status.text("Writing Filters and Parameters sheet...")
    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue
        for item in parsed['filter_parameter_mapping']:
            _append_row_values(ws_filters, [
                folder, fex_name, item['type'], item['expression'],
                ', '.join(item['parameters']), ', '.join(item['fields']), item['power_bi'],
            ])
    progress.progress(0.88)

    status.text("Writing Formula Mapping sheet...")
    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue
        for item in parsed['formula_mapping']:
            _append_row_values(ws_formulas, [
                folder, fex_name, item['formula_source'], item['field'], item['format'],
                item['formula_type'], item['formula'], ', '.join(item['raw_fields']),
                ', '.join(item['parameters']), item['power_bi'],
            ])
    progress.progress(0.92)

    status.text("Writing Output Formats sheet...")
    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue
        for item in parsed['output_formats']:
            _append_row_values(ws_formats, [
                folder, fex_name, item['command'], item['output_name'], item['format'], item['power_bi'],
            ])
    progress.progress(0.95)

    status.text("Writing JOIN MATCH Mapping sheet...")
    for folder, fex_name, parsed in parsed_results:
        if parsed is None:
            continue
        for item in parsed['join_match_mapping']:
            _append_row_values(ws_join, [
                folder, fex_name, item['mapping_type'], item['from_table'], item['from_key'],
                item['join_type'], item['to_table'], item['to_key'], item['output_hold'],
                item['raw_statement'], item['power_bi'],
            ])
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
    )


def build_output_workbook(fex_items, allowed_program_names, matched_pairs):
    if CLOUD_SAFE_WORKBOOK:
        return build_output_workbook_cloud_safe(
            fex_items,
            allowed_program_names,
            matched_pairs
        )

    (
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
    ) = prepare_workbook()

    errors = []
    total = len(fex_items)

    progress = st.progress(0)
    status = st.empty()

    status.text("Pass 1 of 2: Parsing selected FEX files...")

    parsed_results = []
    fex_fingerprints = []

    for idx, (folder, fex_name, content) in enumerate(fex_items, start=1):
        try:
            parsed = parse_fex(content)
            fp = compute_fex_fingerprint(parsed)

            parsed_results.append((folder, fex_name, parsed))
            fex_fingerprints.append((folder, fex_name, fp))

        except Exception as e:
            errors.append(f"{fex_name}: {e}")
            parsed_results.append((folder, fex_name, None))
            fex_fingerprints.append((folder, fex_name, None))

        progress.progress(idx / total * 0.45 if total else 1.0)

    group_map, groups, unparsed = build_group_map(fex_fingerprints)

    status.text("Pass 2 of 2: Writing Excel output...")

    for idx, (folder, fex_name, parsed) in enumerate(parsed_results, start=1):
        if parsed is None:
            continue

        try:
            append_rows(ws_detail, parsed, folder, fex_name)
        except Exception as e:
            errors.append(f"{fex_name} write error: {e}")

        progress.progress(0.45 + idx / total * 0.45 if total else 1.0)

    status.text("Writing report summary sheets...")
    write_sheet2(ws_sheet2, groups, unparsed)
    progress.progress(0.91)

    write_sheet3(ws_sheet3, groups, group_map, unparsed)
    progress.progress(0.92)

    dup_group_count = sum(1 for m in groups.values() if len(m) > 1)
    unique_count = sum(1 for m in groups.values() if len(m) == 1)
    unparsed_count = len(unparsed)

    migration_count = dup_group_count + unique_count + unparsed_count

    unique_tables = {
        table.upper()
        for _, _, parsed in parsed_results
        if parsed is not None
        for table in parsed['real_sources']
    }

    total_tables = len(unique_tables)

    write_sheet4(
        ws_sheet4,
        len(allowed_program_names),
        len(fex_items),
        migration_count,
        unique_tables
    )
    progress.progress(0.93)

    status.text("Writing Resource Analyzer match sheet...")
    write_sheet5(ws_sheet5, matched_pairs, allowed_program_names)
    progress.progress(0.94)

    status.text("Writing Filters and Parameters sheet...")
    write_filter_parameter_sheet(ws_filters, parsed_results)
    progress.progress(0.95)

    status.text("Writing Formula Mapping sheet...")
    write_formula_mapping_sheet(ws_formulas, parsed_results)
    progress.progress(0.96)

    status.text("Writing Output Formats sheet...")
    write_output_formats_sheet(ws_formats, parsed_results)
    progress.progress(0.97)

    status.text("Writing JOIN MATCH Mapping sheet...")
    write_join_match_sheet(ws_join_match, parsed_results)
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
    )


st.set_page_config(page_title="WebFOCUS Resource Analyzer Mapper", layout="wide")

st.title("WebFOCUS Resource Analyzer Mapper")

resource_analyzer_file = st.file_uploader(
    "Upload Resource Analyzer File",
    type=["xlsx", "xls", "csv"]
)

mode = st.radio("Input Type", ["Multiple FEX Files", "ZIP File"], horizontal=True)

if mode == "Multiple FEX Files":
    uploaded_fex_files = st.file_uploader(
        "Upload one or more .fex files",
        type=["fex"],
        accept_multiple_files=True,
    )
    uploaded_zip = None
else:
    uploaded_zip = st.file_uploader("Upload ZIP file containing FEX files", type=["zip"])
    uploaded_fex_files = []

output_name = st.text_input("Output file name", value="Resource_Analyzer_Filtered_Output.xlsx")

if st.button("Run Mapping", type="primary"):
    try:
        if not resource_analyzer_file:
            st.error("Please upload the Resource Analyzer file.")
            st.stop()

        allowed_program_names, raw_ra_values = read_resource_analyzer_file(resource_analyzer_file)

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

        if allowed_program_names:
            selected_fex_items, matched_pairs = filter_fex_items_by_resource_analyzer(
                all_fex_items,
                allowed_program_names
            )

            if not selected_fex_items:
                st.warning(
                    "Resource Analyzer names were detected, but none matched the uploaded FEX files. "
                    "So the app will process all FEX files from the ZIP instead."
                )

                selected_fex_items = all_fex_items
                allowed_program_names = {
                    normalize_program_name(fex_name)
                    for _, fex_name, _ in all_fex_items
                }
                matched_pairs = [
                    (normalize_program_name(fex_name), fex_name)
                    for _, fex_name, _ in all_fex_items
                ]
        else:
            st.warning(
                "No program/report/FEX names could be detected from the Resource Analyzer file. "
                "So the app will process all FEX files from the ZIP instead."
            )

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
        ) = build_output_workbook(
            selected_fex_items,
            allowed_program_names,
            matched_pairs
        )

        st.success(
            f"Completed. Reports processed: **{len(selected_fex_items)}**. "
            f"Final consolidated count: **{migration_count}**. "
            f"Total unique source tables: **{total_tables}**."
        )

        fn = output_name if output_name.lower().endswith(".xlsx") else f"{output_name}.xlsx"

        st.download_button(
            label="Download Output Excel",
            data=output_stream,
            file_name=fn,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        if errors:
            st.warning(f"{len(errors)} file(s) had errors.")

            with st.expander("View Error Log"):
                for err in errors:
                    st.text(err)

    except Exception as e:
        st.error(str(e))
