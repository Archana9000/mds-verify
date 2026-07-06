"""
MDS Verification Script Generator
Usage:
  python mds_verify.py <file>              - Discover schemas + generate SQL
  python mds_verify.py <file> --no-discover - Skip DB, use REF.* default

Accepts: .xlsx/.xlsm (Excel) or .sql/.txt (text with table/row descriptions)
Output: <filename>_verify.sql
"""

import sys
import os
import re
from datetime import datetime

# --- CONFIGURATION ---
DB_CONFIG = {
    "AALA1": {"host": "auaal0755", "port": "50102", "database": "AALA1", "user": "GAOK", "password": "Achu@104002"},
    "AALAB": {"host": "auaal0755", "port": "50101", "database": "AALAB", "user": "GAOK", "password": "Achu@104002"},
    "CPSA1": {"host": "auaal1138", "port": "50102", "database": "CPSA1", "user": "GAOK", "password": "Achu@104002"},
    "CPSAB": {"host": "auaal1138", "port": "50101", "database": "CPSAB", "user": "GAOK", "password": "Achu@104002"},
    "EVOA1": {"host": "auaal0752", "port": "50102", "database": "EVOA1", "user": "GAOK", "password": "Achu@104002"},
    "EVOAB": {"host": "auaal0752", "port": "50101", "database": "EVOAB", "user": "GAOK", "password": "Achu@104002"},
}
DISCOVERY_DBS = ["AALA1", "CPSA1", "EVOA1"]

# Columns to skip when building WHERE clause
SKIP_COLUMNS = {'changes', 'name', 'code', 'create_by', 'last_update_by', 'last_update_ts', 'create_ts'}


def kiro_generate_sql(table_name, schema_table, entry_note, context=None):
    """Use Kiro CLI to generate verification SQL for complex cases (data changes, ambiguous entries)"""
    import subprocess
    import shutil

    kiro_cmd = None
    if shutil.which('kiro-cli'):
        kiro_cmd = ['kiro-cli', 'chat', '--no-interactive', '--trust-all-tools']
    elif shutil.which('wsl'):
        kiro_cmd = ['wsl', '/home/gaok/.local/bin/kiro-cli', 'chat', '--no-interactive', '--trust-all-tools']
    else:
        return None

    context_str = ""
    if context:
        context_str = f"\nAdditional context: {context}"

    prompt = f"""Generate a DB2 verification SQL query for table {schema_table}.
Change description: {entry_note}
{context_str}

Rules:
- Output ONLY the SQL query, nothing else
- Must have columns: EXPECTED, ACTUAL, DIFF (where DIFF = EXPECTED - ACTUAL or ACTUAL - EXPECTED depending on case)
- Use WITH UR at the end
- For deletions: EXPECTED = 0, check record doesn't exist
- For data changes: verify the new value exists
- For additions: EXPECTED = count, verify records exist with correct date

Example format:
SELECT 0 AS EXPECTED, COUNT(*) AS ACTUAL, COUNT(*) AS DIFF FROM {schema_table} WHERE column = 'value' WITH UR;"""

    try:
        print(f"  [AI] Calling Kiro for {table_name}: {entry_note[:50]}...")
        result = subprocess.run(
            kiro_cmd + [prompt],
            capture_output=True, text=True, timeout=60
        )
        if result.returncode == 0:
            # Strip ANSI codes (including cursor hide/show sequences)
            clean_output = re.sub(r'\x1b\[[\?0-9;]*[a-zA-Z]', '', result.stdout).strip()
            clean_output = re.sub(r'\x1b\[[0-9;]*m', '', clean_output).strip()
            # Debug: show what we got
            print(f"  [AI] Raw length: {len(result.stdout)}, Clean length: {len(clean_output)}")
            # Extract SQL from output
            for line in clean_output.split('\n'):
                line = line.strip().lstrip('> ').strip()
                if line.upper().startswith('SELECT') and 'DIFF' in line.upper():
                    return line
            # Try multi-line SQL
            sql_lines = []
            capturing = False
            for line in clean_output.split('\n'):
                line = line.strip().lstrip('> ').strip()
                if line.upper().startswith('SELECT'):
                    capturing = True
                if capturing:
                    sql_lines.append(line)
                if capturing and line.rstrip().endswith(';'):
                    break
            if sql_lines:
                return ' '.join(sql_lines)
    except (subprocess.TimeoutExpired, FileNotFoundError, Exception) as e:
        print(f"  [AI] Kiro unavailable: {e}")

    return None


def extract_value(cell_value):
    """Extract actual DB value from cell like '10642 {AFC-AF1 HOM}' -> '10642' or 'BLD {Home Building}' -> 'BLD'"""
    if cell_value is None:
        return None
    s = str(cell_value).strip()
    if not s or s == 'None':
        return None
    # Pattern: "VALUE {description}" -> extract VALUE
    match = re.match(r'^([^\s{]+)\s*\{.*\}$', s)
    if match:
        return match.group(1).strip()
    # datetime objects
    if isinstance(cell_value, datetime):
        return cell_value.strftime('%Y-%m-%d')
    return s


def is_date_column(col_name):
    """Check if column is a date column"""
    return col_name and ('date' in col_name.lower() or col_name.upper() in ('EFF_DATE', 'EXP_DATE'))


def is_numeric(val):
    """Check if value is numeric"""
    try:
        float(val)
        return True
    except (ValueError, TypeError):
        return False


def parse_excel_file(filepath):
    """Parse Excel file - each sheet = one table"""
    try:
        import openpyxl
    except ImportError:
        print("ERROR: openpyxl not installed. Install with: pip install openpyxl")
        print("Or use a .sql/.txt file instead.")
        sys.exit(1)

    tables = []
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)

    for sheet_name in wb.sheetnames:
        if sheet_name.lower() in ('sheet1', 'summary', 'notes', 'instructions'):
            continue

        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if len(rows) < 2:
            continue

        # First row = headers
        headers = [str(h).strip() if h else '' for h in rows[0]]

        # Detect Changes column
        changes_col_idx = None
        for i, h in enumerate(headers):
            if h.lower() in ('changes', 'change', 'action'):
                changes_col_idx = i
                break

        # Data rows (skip header)
        data_rows = []
        amended_rows = []
        for row in rows[1:]:
            if any(row):
                data_rows.append(row)
                # Check if this row is an amendment/data change
                if changes_col_idx is not None and row[changes_col_idx]:
                    change_text = str(row[changes_col_idx]).lower()
                    if 'amend' in change_text or 'change' in change_text or 'update' in change_text or 'modif' in change_text:
                        amended_rows.append(row)

        if not data_rows:
            continue

        # Find key columns (skip metadata columns)
        key_col_indices = []
        key_col_names = []
        date_col_indices = []
        date_col_names = []

        for i, h in enumerate(headers):
            h_lower = h.lower().replace(' ', '_')
            if h_lower in SKIP_COLUMNS or not h:
                continue
            if is_date_column(h):
                date_col_indices.append(i)
                date_col_names.append(h)
            elif h_lower.endswith('_old'):
                continue
            else:
                key_col_indices.append(i)
                key_col_names.append(h)

        tables.append({
            'table': sheet_name,
            'headers': headers,
            'data_rows': data_rows,
            'amended_rows': amended_rows,
            'key_col_indices': key_col_indices,
            'key_col_names': key_col_names,
            'date_col_indices': date_col_indices,
            'date_col_names': date_col_names,
            'row_count': len(data_rows)
        })

    wb.close()
    return tables


def parse_text_file(filepath):
    """Parse SQL/text file like sometimesql.sql"""
    tables = []
    current_table = None
    current_rows = []

    with open(filepath, 'r', encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith('--'):
                continue

            # Table name (line without bullet/tab)
            if not re.match(r'^[•\-\*\t]', line) and '\t' not in line:
                if current_table and current_rows:
                    tables.append({'table': current_table, 'text_entries': current_rows})
                current_table = line.strip()
                current_rows = []
                continue

            # Bullet point
            clean = re.sub(r'^[•\-\*\t ]+', '', line).strip()

            # Pattern 1: "X rows ... effective DD/MM/YYYY"
            match = re.search(r'(\d+)\s+.*?effective\s+(\d{2}/\d{2}/\d{4})', clean, re.IGNORECASE)
            if match and current_table:
                count = int(match.group(1))
                date_str = match.group(2)
                date = datetime.strptime(date_str, '%d/%m/%Y').strftime('%Y-%m-%d')
                date_type = 'EXP_DATE' if 'expir' in clean.lower() else 'EFF_DATE'
                current_rows.append({'count': count, 'date': date, 'type': date_type})
                continue

            # Pattern 2: "X row(s) deleted" or "CODE deleted" or "deleted CODE"
            del_match = re.search(r'(\d+)\s+rows?\s+deleted', clean, re.IGNORECASE)
            if del_match and current_table:
                current_rows.append({'count': 0, 'type': 'DELETED', 'key': None})
                continue

            # Pattern 3: "SOMECODE deleted" or "deleted SOMECODE"
            del_code_match = re.search(r'([A-Z0-9_]+)\s+deleted|deleted\s+([A-Z0-9_]+)', clean, re.IGNORECASE)
            if del_code_match and current_table:
                code = del_code_match.group(1) or del_code_match.group(2)
                current_rows.append({'count': 0, 'type': 'DELETED', 'key': code})
                continue

            # Pattern 4: "1 row with ... data change" (note only, can't auto-verify)
            if re.search(r'data\s+change|cell\s+change|updated|modified', clean, re.IGNORECASE) and current_table:
                current_rows.append({'count': None, 'type': 'DATA_CHANGE', 'note': clean})

    if current_table and current_rows:
        tables.append({'table': current_table, 'text_entries': current_rows})

    return tables


def find_key_columns(table_name, headers, key_indices, key_names):
    """Find 1-2 best key columns for WHERE clause"""
    table_upper = table_name.upper()
    
    # Priority 1: Column matching table name (e.g., ENDORSEMENT_CODE for ENDORSEMENT)
    for i, (ki, kn) in enumerate(zip(key_indices, key_names)):
        kn_upper = kn.upper()
        if table_upper in kn_upper or kn_upper.replace('_CODE', '').replace('_ID', '') == table_upper:
            return [(ki, kn)]
    
    # Priority 2: Columns ending with _CODE or _ID
    code_cols = [(ki, kn) for ki, kn in zip(key_indices, key_names) 
                 if kn.upper().endswith('_CODE') or kn.upper().endswith('_ID')]
    if code_cols:
        return code_cols[:2]  # Max 2 key columns
    
    # Priority 3: First two non-description columns
    non_desc = [(ki, kn) for ki, kn in zip(key_indices, key_names)
                if not any(x in kn.lower() for x in ('description', 'dscr', 'text', 'heading', 'name', 'flag', 'order'))]
    if non_desc:
        return non_desc[:2]
    
    # Fallback: first column
    if key_indices:
        return [(key_indices[0], key_names[0])]
    return []


def generate_sql_from_excel(tables, discovered_schemas=None):
    """Generate verification SQL from Excel-parsed tables"""
    lines = []
    lines.append("SELECT current server as DatabaseName FROM sysibm.sysdummy1;")
    lines.append("SELECT current timestamp as StartTime FROM sysibm.sysdummy1;")
    lines.append("")

    for tbl in tables:
        table_name = tbl['table']
        row_count = tbl['row_count']
        data_rows = tbl['data_rows']
        key_indices = tbl['key_col_indices']
        key_names = tbl['key_col_names']
        date_indices = tbl['date_col_indices']
        date_names = tbl['date_col_names']

        schema_tables = get_schema_table(table_name, discovered_schemas)
        schema_table = schema_tables[0]  # Use first for generation
        
        # Track line position to duplicate for other schemas
        block_start = len(lines)
        lines.append(f"-- {schema_table} : {row_count} rows")

        # Strategy 1: Large dataset with dates -> use EFF_DATE AND EXP_DATE combined
        if row_count > 20 and date_indices:
            # Collect all date values per column
            date_conditions = []
            for di, dn in zip(date_indices, date_names):
                date_values = {}
                for row in data_rows:
                    val = extract_value(row[di]) if di < len(row) else None
                    if val:
                        date_values[val] = date_values.get(val, 0) + 1
                if date_values:
                    # Use the date that matches the row count
                    for date_val, count in date_values.items():
                        date_conditions.append((dn, date_val, count))

            # Combine EFF_DATE and EXP_DATE in one query if both present
            eff_dates = [(dn, dv, c) for dn, dv, c in date_conditions if 'EFF' in dn.upper()]
            exp_dates = [(dn, dv, c) for dn, dv, c in date_conditions if 'EXP' in dn.upper()]

            if eff_dates and exp_dates:
                # Combined query
                lines.append(f"SELECT")
                lines.append(f"   {row_count} AS EXPECTED,")
                lines.append(f"   COUNT(*) AS ACTUAL,")
                lines.append(f"   {row_count} - COUNT(*) AS DIFF")
                lines.append(f"FROM {schema_table}")
                where_parts = []
                for dn, dv, _ in eff_dates[:1]:
                    where_parts.append(f"DATE({dn}) = DATE('{dv}')")
                for dn, dv, _ in exp_dates[:1]:
                    where_parts.append(f"DATE({dn}) = DATE('{dv}')")
                lines.append(f"WHERE {' AND '.join(where_parts)}")
                lines.append("WITH UR;")
                lines.append("")
            elif eff_dates:
                dn, dv, _ = eff_dates[0]
                lines.append(f"SELECT")
                lines.append(f"   {row_count} AS EXPECTED,")
                lines.append(f"   COUNT(*) AS ACTUAL,")
                lines.append(f"   {row_count} - COUNT(*) AS DIFF")
                lines.append(f"FROM {schema_table}")
                lines.append(f"WHERE DATE({dn}) = DATE('{dv}')")
                lines.append("WITH UR;")
                lines.append("")
            elif exp_dates:
                dn, dv, _ = exp_dates[0]
                lines.append(f"SELECT")
                lines.append(f"   {row_count} AS EXPECTED,")
                lines.append(f"   COUNT(*) AS ACTUAL,")
                lines.append(f"   {row_count} - COUNT(*) AS DIFF")
                lines.append(f"FROM {schema_table}")
                lines.append(f"WHERE DATE({dn}) = DATE('{dv}')")
                lines.append("WITH UR;")
                lines.append("")

        # Strategy 2: Small dataset -> use 1-2 key columns with IN or compound OR
        elif row_count <= 20 and key_indices:
            best_keys = find_key_columns(table_name, tbl['headers'], key_indices, key_names)

            if len(best_keys) == 1:
                # Single key -> IN clause
                ki, kn = best_keys[0]
                values = []
                for row in data_rows:
                    val = extract_value(row[ki]) if ki < len(row) else None
                    if val:
                        values.append(val)

                if values:
                    unique_vals = list(dict.fromkeys(values))  # preserve order, dedupe
                    if all(is_numeric(v) for v in unique_vals):
                        val_list = ', '.join(unique_vals)
                    else:
                        val_list = ', '.join(f"'{v}'" for v in unique_vals)
                    
                    lines.append(f"SELECT")
                    lines.append(f"   {row_count} AS EXPECTED,")
                    lines.append(f"   COUNT(*) AS ACTUAL,")
                    lines.append(f"   {row_count} - COUNT(*) AS DIFF")
                    lines.append(f"FROM {schema_table}")
                    lines.append(f"WHERE {kn} IN ({val_list})")
                    lines.append("WITH UR;")
                    lines.append("")

            elif len(best_keys) >= 2:
                # 2 keys -> compound OR
                ki1, kn1 = best_keys[0]
                ki2, kn2 = best_keys[1]
                conditions = []
                for row in data_rows:
                    val1 = extract_value(row[ki1]) if ki1 < len(row) else None
                    val2 = extract_value(row[ki2]) if ki2 < len(row) else None
                    if val1 is None and val2 is None:
                        continue
                    parts = []
                    if val1:
                        if is_numeric(val1):
                            parts.append(f"{kn1} = {val1}")
                        else:
                            parts.append(f"{kn1} = '{val1}'")
                    if val2:
                        if is_numeric(val2):
                            parts.append(f"{kn2} = {val2}")
                        else:
                            parts.append(f"{kn2} = '{val2}'")
                    if parts:
                        conditions.append(f"({' AND '.join(parts)})")

                if conditions:
                    lines.append(f"SELECT")
                    lines.append(f"   {row_count} AS EXPECTED,")
                    lines.append(f"   COUNT(*) AS ACTUAL,")
                    lines.append(f"   {row_count} - COUNT(*) AS DIFF")
                    lines.append(f"FROM {schema_table}")
                    lines.append("WHERE")
                    lines.append("   " + " OR\n   ".join(conditions))
                    lines.append("WITH UR;")
                    lines.append("")

        # Strategy 3: Medium dataset (20-50) with a key column -> IN clause
        elif row_count <= 50 and key_indices:
            best_keys = find_key_columns(table_name, tbl['headers'], key_indices, key_names)
            if best_keys:
                ki, kn = best_keys[0]
                values = []
                for row in data_rows:
                    val = extract_value(row[ki]) if ki < len(row) else None
                    if val:
                        values.append(val)
                unique_vals = list(dict.fromkeys(values))
                if unique_vals:
                    if all(is_numeric(v) for v in unique_vals):
                        val_list = ', '.join(unique_vals)
                    else:
                        val_list = ', '.join(f"'{v}'" for v in unique_vals)
                    lines.append(f"SELECT")
                    lines.append(f"   {row_count} AS EXPECTED,")
                    lines.append(f"   COUNT(*) AS ACTUAL,")
                    lines.append(f"   {row_count} - COUNT(*) AS DIFF")
                    lines.append(f"FROM {schema_table}")
                    lines.append(f"WHERE {kn} IN ({val_list})")
                    lines.append("WITH UR;")
                    lines.append("")

        # Strategy 4: Fallback -> total count
        else:
            lines.append(f"SELECT")
            lines.append(f"   {row_count} AS EXPECTED,")
            lines.append(f"   COUNT(*) AS ACTUAL,")
            lines.append(f"   {row_count} - COUNT(*) AS DIFF")
            lines.append(f"FROM {schema_table}")
            lines.append("WITH UR;")
            lines.append("")

        # Strategy 5: Handle amended rows with Kiro AI
        amended_rows = tbl.get('amended_rows', [])
        if amended_rows:
            headers = tbl['headers']
            for arow in amended_rows:
                # Build context from the amended row
                row_data = {headers[i]: str(arow[i]) for i in range(min(len(headers), len(arow))) if arow[i] and headers[i] and headers[i].lower() not in SKIP_COLUMNS}
                change_desc = str(arow[0]) if arow[0] else "data change"
                context = f"Row data: {row_data}"
                ai_sql = kiro_generate_sql(table_name, schema_table, change_desc, context)
                if ai_sql:
                    lines.append(f"-- {schema_table} : amendment verification (AI-generated)")
                    lines.append(f"-- Change: {change_desc}")
                    lines.append(ai_sql)
                    lines.append("")
                else:
                    lines.append(f"-- {schema_table} : amendment verification (manual check needed)")
                    lines.append(f"-- Change: {change_desc}")
                    lines.append(f"-- Row: {row_data}")
                    lines.append("")

        # Duplicate the generated block for other schemas (if table exists in multiple)
        if len(schema_tables) > 1:
            block_lines = lines[block_start:]
            for other_schema_table in schema_tables[1:]:
                lines.append(f"-- *** Same verification for {other_schema_table} ***")
                for line in block_lines:
                    lines.append(line.replace(schema_table, other_schema_table))

    lines.append("SELECT current timestamp as EndTime FROM sysibm.sysdummy1;")
    return '\n'.join(lines)


def generate_sql_from_text(tables, discovered_schemas=None):
    """Generate verification SQL from text-parsed tables"""
    lines = []
    lines.append("SELECT current server as DatabaseName FROM sysibm.sysdummy1;")
    lines.append("SELECT current timestamp as StartTime FROM sysibm.sysdummy1;")
    lines.append("")

    for tbl in tables:
        table_name = tbl['table']
        schema_tables = get_schema_table(table_name, discovered_schemas)
        schema_table = schema_tables[0]  # Use first for generation
        block_start = len(lines)

        for entry in tbl['text_entries']:
            entry_type = entry['type']

            if entry_type in ('EFF_DATE', 'EXP_DATE'):
                count = entry['count']
                date = entry['date']
                label = "new rows (EFF_DATE)" if entry_type == "EFF_DATE" else "expired rows (EXP_DATE)"
                lines.append(f"-- {schema_table} : {count} {label} = {date}")
                lines.append(f"SELECT")
                lines.append(f"   {count} AS EXPECTED,")
                lines.append(f"   COUNT(*) AS ACTUAL,")
                lines.append(f"   {count} - COUNT(*) AS DIFF")
                lines.append(f"FROM {schema_table}")
                lines.append(f"WHERE DATE({entry_type}) = DATE('{date}')")
                lines.append("WITH UR;")
                lines.append("")

            elif entry_type == 'DELETED':
                key = entry.get('key')
                if key:
                    # Try to guess key column from table name
                    key_col = guess_key_column(table_name)
                    lines.append(f"-- {schema_table} : verify {key} deleted")
                    lines.append(f"SELECT")
                    lines.append(f"   0 AS EXPECTED,")
                    lines.append(f"   COUNT(*) AS ACTUAL,")
                    lines.append(f"   COUNT(*) AS DIFF")
                    lines.append(f"FROM {schema_table}")
                    lines.append(f"WHERE {key_col} = '{key}'")
                    lines.append("WITH UR;")
                    lines.append("")
                else:
                    # Try Kiro AI for ambiguous deletions
                    ai_sql = kiro_generate_sql(table_name, schema_table, "rows deleted - verify they no longer exist")
                    if ai_sql:
                        lines.append(f"-- {schema_table} : deletion verification (AI-generated)")
                        lines.append(ai_sql)
                        lines.append("")
                    else:
                        lines.append(f"-- {schema_table} : deletion verification (manual check needed - key not specified)")
                        lines.append("")

            elif entry_type == 'DATA_CHANGE':
                note = entry.get('note', '')
                # Try Kiro AI for data change verification
                ai_sql = kiro_generate_sql(table_name, schema_table, note)
                if ai_sql:
                    lines.append(f"-- {schema_table} : data change verification (AI-generated)")
                    lines.append(f"-- NOTE: {note}")
                    lines.append(ai_sql)
                    lines.append("")
                else:
                    lines.append(f"-- {schema_table} : data change - manual verification needed")
                    lines.append(f"-- NOTE: {note}")
                    lines.append("")

        # Duplicate the generated block for other schemas (if table exists in multiple)
        if len(schema_tables) > 1:
            block_lines = lines[block_start:]
            for other_schema_table in schema_tables[1:]:
                lines.append(f"-- *** Same verification for {other_schema_table} ***")
                for line in block_lines:
                    lines.append(line.replace(schema_table, other_schema_table))

    lines.append("SELECT current timestamp as EndTime FROM sysibm.sysdummy1;")
    return '\n'.join(lines)


def get_schema_table(table_name, discovered_schemas):
    """Get schema.table using the ACTUAL schema discovered from the database.
    Returns a LIST of all schema.table combinations found.
    If table exists in multiple schemas, all are returned.
    """
    if discovered_schemas and table_name.upper() in discovered_schemas:
        entries = discovered_schemas[table_name.upper()]
        # Return all unique schema.table combinations
        results = []
        seen = set()
        for entry in entries:
            schema_table = f"{entry['schema']}.{entry['table']}"
            if schema_table not in seen:
                results.append(schema_table)
                seen.add(schema_table)
        return results
    # Fallback when no discovery
    CPS_SCHEMA_TABLES = {
        'COVER_ITEM_RATE', 'LOCATION_TO_LOCATION', 'HAZARD_TYPE',
        'OCCUPATION_SCORE', 'RISK_RATE', 'RATE_TABLE', 'COVER_ITEM',
        'RISK_TYPE', 'RISK_CLASS', 'PREMIUM_ITEM', 'EXCESS_ITEM',
        'DISCOUNT_ITEM', 'LOADING_ITEM', 'SUM_INSURED_ITEM'
    }
    if table_name.upper() in CPS_SCHEMA_TABLES:
        return [f"CPS.{table_name}"]
    return [f"REF.{table_name}"]


def get_table_db(table_name, discovered_schemas):
    """Get which database a table belongs to (AALA1, CPSA1, EVOA1).
    Uses _pick_best_schema to select the best match.
    """
    if discovered_schemas and table_name.upper() in discovered_schemas:
        entries = discovered_schemas[table_name.upper()]
        best = _pick_best_schema(entries)
        return best.get('db', 'AALA1')
    # Known CPS tables (manual fallback when discovery unavailable)
    CPS_TABLES = {
        'COVER_ITEM_RATE', 'LOCATION_TO_LOCATION', 'HAZARD_TYPE',
        'OCCUPATION_SCORE', 'RISK_RATE', 'RATE_TABLE', 'COVER_ITEM',
        'RISK_TYPE', 'RISK_CLASS', 'PREMIUM_ITEM', 'EXCESS_ITEM',
        'DISCOUNT_ITEM', 'LOADING_ITEM', 'SUM_INSURED_ITEM'
    }
    # Known EVO tables
    EVO_TABLES = {
        'FARM_RISK', 'FARM_COVER', 'FARM_LOCATION', 'FARM_BUILDING',
        'FARM_VEHICLE', 'FARM_LIVESTOCK', 'FARM_CROP', 'FARM_MACHINERY',
        'EVO_RISK', 'EVO_COVER', 'EVO_LOCATION', 'EVO_ENDORSEMENT',
        'ALIVE_RISK', 'ALIVE_COVER', 'ALIVE_LOCATION'
    }
    if table_name.upper() in CPS_TABLES:
        return 'CPSA1'
    if table_name.upper() in EVO_TABLES:
        return 'EVOA1'
    return 'AALA1'  # default to AAL


# CPS databases
CPS_DBS = {'CPSA1', 'CPSAB', 'CPSS1', 'CPSSB', 'CPSU1', 'CPSP1'}
# EVO databases
EVO_DBS = {'EVOA1', 'EVOAB', 'EVOS1', 'EVOSB', 'EVOU1', 'EVOP1'}


def guess_key_column(table_name):
    """Guess the primary key column name from table name"""
    t = table_name.upper()
    # Common patterns
    if 'ENDORSEMENT' in t:
        return 'ENDORSEMENT_CODE'
    if 'COVER_ITEM' in t:
        return 'COVER_ITEM_CODE'
    if 'OCCUPATION' in t:
        return 'OCCUPATION_CODE'
    if 'ANZSIC' in t:
        return 'ANZSIC_CODE'
    if 'QUESTION' in t:
        return 'QUESTION_CODE'
    if 'RISK' in t:
        return 'RISK_TYPE'
    if 'LOCATION' in t:
        return 'LOC_ID'
    # Default: TABLE_NAME + _CODE
    return f"{t}_CODE"


def discover_schemas(table_names):
    """Connect to DBs and find schema for each table.
    Searches ALL databases and returns ALL matches.
    Prints a summary showing where each table was found.
    """
    try:
        import ibm_db
    except ImportError:
        print("WARNING: ibm_db not installed. Using REF.* as default schema.")
        print("Install with: pip install ibm_db")
        return None

    discovered = {}
    for db_name in DISCOVERY_DBS:
        config = DB_CONFIG[db_name]
        conn_str = f"DATABASE={config['database']};HOSTNAME={config['host']};PORT={config['port']};PROTOCOL=TCPIP;UID={config['user']};PWD={config['password']};"
        try:
            conn = ibm_db.connect(conn_str, "", "")
            print(f"  ✓ Connected to {db_name}")

            table_list = "','".join(t.strip().upper() for t in table_names)
            query = f"SELECT CREATOR, NAME FROM SYSIBM.SYSTABLES WHERE NAME IN ('{table_list}') AND CREATOR NOT LIKE 'SYS%' AND TYPE = 'T' WITH UR"
            try:
                stmt = ibm_db.exec_immediate(conn, query)
                # Try fetch_assoc first
                try:
                    row = ibm_db.fetch_assoc(stmt)
                    while row:
                        key = row['NAME'].strip().upper()
                        if key not in discovered:
                            discovered[key] = []
                        discovered[key].append({
                            "db": db_name,
                            "schema": row['CREATOR'].strip(),
                            "table": row['NAME'].strip()
                        })
                        row = ibm_db.fetch_assoc(stmt)
                except:
                    # Fall back to fetch_row/result
                    ibm_db.free_stmt(stmt)
                    stmt = ibm_db.exec_immediate(conn, query)
                    while ibm_db.fetch_row(stmt):
                        schema = ibm_db.result(stmt, 0).strip()
                        tabname = ibm_db.result(stmt, 1).strip()
                        key = tabname.upper()
                        if key not in discovered:
                            discovered[key] = []
                        discovered[key].append({
                            "db": db_name,
                            "schema": schema,
                            "table": tabname
                        })
            except Exception as e:
                print(f"    ⚠ Query failed on {db_name}: {e}")

            ibm_db.close(conn)
        except Exception as e:
            print(f"  ✗ Cannot connect to {db_name}: {e}")

    # Print discovery summary
    if discovered:
        print(f"\n  Schema Discovery Results:")
        print(f"  {'TABLE':<30} {'DB':<8} {'SCHEMA':<12} {'USED'}")
        print(f"  {'-'*30} {'-'*8} {'-'*12} {'-'*4}")
        for table_name in table_names:
            key = table_name.upper()
            if key in discovered:
                best = _pick_best_schema(discovered[key])
                for entry in discovered[key]:
                    marker = " ← " if entry == best else ""
                    print(f"  {key:<30} {entry['db']:<8} {entry['schema']:<12}{marker}")
            else:
                print(f"  {key:<30} {'?':<8} {'NOT FOUND':<12}")
        print()

    return discovered if discovered else None


# Schema priority order (lower index = higher priority)
SCHEMA_PRIORITY = ['REF', 'CPS', 'EVO', 'ALNZ', 'AILCOM', 'AILAFC']


def _pick_best_schema(entries):
    """Pick the best schema entry from multiple matches.
    Priority: REF > CPS > EVO > ALNZ > AILCOM > others
    """
    if len(entries) == 1:
        return entries[0]

    # Sort by schema priority
    def priority_key(entry):
        schema = entry['schema']
        if schema in SCHEMA_PRIORITY:
            return SCHEMA_PRIORITY.index(schema)
        return len(SCHEMA_PRIORITY)  # unknown schemas go last

    sorted_entries = sorted(entries, key=priority_key)
    return sorted_entries[0]

    return discovered if discovered else None


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)

    filepath = sys.argv[1]
    no_discover = '--no-discover' in sys.argv

    if not os.path.exists(filepath):
        print(f"ERROR: File not found: {filepath}")
        sys.exit(1)

    ext = os.path.splitext(filepath)[1].lower()

    if ext in ('.xlsx', '.xlsm'):
        tables = parse_excel_file(filepath)
        is_excel = True
    elif ext in ('.sql', '.txt'):
        tables = parse_text_file(filepath)
        is_excel = False
    else:
        print(f"ERROR: Unsupported file type: {ext}")
        sys.exit(1)

    if not tables:
        print("WARNING: No verification entries found.")
        sys.exit(1)

    if is_excel:
        table_names = [t['table'] for t in tables]
    else:
        table_names = [t['table'] for t in tables]

    print(f"Found {len(tables)} tables to verify")

    # Schema discovery
    discovered = None
    if not no_discover:
        print(f"\nDiscovering schemas from DB...")
        discovered = discover_schemas(table_names)
        if discovered:
            print(f"  ✅ Found schemas for {len(discovered)} tables\n")
        else:
            print("\n  ⚠️  WARNING: Schema discovery FAILED. Cannot determine correct schemas.")
            print("     Schemas/DB split may be INCORRECT. Fix DB connection and re-run.")
            print("     Use --no-discover only for local testing (defaults to REF.*).\n")
    else:
        print("\n  ⚠️  --no-discover mode: Using fallback schemas (REF/CPS/EVO).")
        print("     For TRUSTED output, run WITHOUT --no-discover (requires DB access).\n")

    # Generate SQL
    if is_excel:
        sql = generate_sql_from_excel(tables, discovered)
    else:
        sql = generate_sql_from_text(tables, discovered)

    # Split tables into AAL, CPS, and EVO
    aal_tables = []
    cps_tables = []
    evo_tables = []
    for t in tables:
        table_name = t['table']
        db = get_table_db(table_name, discovered)
        if db in CPS_DBS:
            cps_tables.append(t)
        elif db in EVO_DBS:
            evo_tables.append(t)
        else:
            aal_tables.append(t)

    # Generate separate SQL files
    base_name = os.path.splitext(filepath)[0]

    if aal_tables:
        if is_excel:
            aal_sql = generate_sql_from_excel(aal_tables, discovered)
        else:
            aal_sql = generate_sql_from_text(aal_tables, discovered)
        aal_file = base_name + '_AAL_verify.sql'
        with open(aal_file, 'w', encoding='utf-8') as f:
            f.write(aal_sql)
        print(f"Generated (AAL): {aal_file}  [{len(aal_tables)} tables]")

    if cps_tables:
        if is_excel:
            cps_sql = generate_sql_from_excel(cps_tables, discovered)
        else:
            cps_sql = generate_sql_from_text(cps_tables, discovered)
        cps_file = base_name + '_CPS_verify.sql'
        with open(cps_file, 'w', encoding='utf-8') as f:
            f.write(cps_sql)
        print(f"Generated (CPS): {cps_file}  [{len(cps_tables)} tables]")

    if evo_tables:
        if is_excel:
            evo_sql = generate_sql_from_excel(evo_tables, discovered)
        else:
            evo_sql = generate_sql_from_text(evo_tables, discovered)
        evo_file = base_name + '_EVO_verify.sql'
        with open(evo_file, 'w', encoding='utf-8') as f:
            f.write(evo_sql)
        print(f"Generated (EVO): {evo_file}  [{len(evo_tables)} tables]")

    # Also generate combined file (backward compatible)
    output_file = base_name + '_verify.sql'
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(sql)
    print(f"Generated (ALL): {output_file}  [{len(tables)} tables]")
    print(f"\nRun AAL file on AALSB/AALU1/AALP1, CPS file on CPSSB/CPSU1/CPSP1, EVO file on EVOSB/EVOU1/EVOP1.")


if __name__ == '__main__':
    main()
