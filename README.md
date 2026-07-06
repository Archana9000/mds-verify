# MDS Verify - SQL Verification Script Generator

Automated tool that generates DB2 verification SQL queries from Excel or text files. Parses MDS (Master Data Service) change specifications, discovers table schemas from databases, and produces ready-to-run verification scripts split by database (AAL, CPS, EVO).

## Features

- **Excel parsing** — Each sheet = one table, automatically extracts key columns, dates, and row counts
- **Text/SQL parsing** — Parses bullet-point change descriptions (additions, deletions, amendments)
- **Schema discovery** — Connects to DB2 databases to find correct schema for each table
- **Multi-DB split** — Generates separate SQL files for AAL, CPS, and EVO databases
- **AI-powered verification** — Uses Kiro CLI to generate SQL for complex cases (data changes, ambiguous deletions)
- **Smart key detection** — Automatically identifies best columns for WHERE clauses

## Setup

### 1. Install Python 3.6+
- Download from https://www.python.org/downloads/
- During install, tick "Add Python to PATH"

### 2. Install required library
```bash
pip install openpyxl
```

### 3. (Optional) Install ibm_db for schema discovery
```bash
pip install ibm_db
```
If not installed, use `--no-discover` flag (defaults to REF.* schema).

### 4. Update your credentials
Open `mds_verify.py` and update the `DB_CONFIG` section near the top:
```python
DB_CONFIG = {
    "AALA1": {"host": "auaal0755", "port": "50102", "database": "AALA1", "user": "YOUR_LANID", "password": "YOUR_PASSWORD"},
    ...
}
```
Replace user/password in all 6 database entries.

## Usage

### With schema discovery (recommended — connects to DB):
```bash
python mds_verify.py yourfile.xlsx
```

### Without DB connection (uses fallback schemas):
```bash
python mds_verify.py yourfile.xlsx --no-discover
```

### Supported input files:
| Format | Description |
|--------|-------------|
| `.xlsx` / `.xlsm` | Excel files — each sheet = one table to verify |
| `.sql` / `.txt` | Text files with table/row change descriptions |

## Output

Generates multiple SQL files:
- `<filename>_AAL_verify.sql` — Run on AALSB / AALU1 / AALP1
- `<filename>_CPS_verify.sql` — Run on CPSSB / CPSU1 / CPSP1
- `<filename>_EVO_verify.sql` — Run on EVOSB / EVOU1 / EVOP1
- `<filename>_verify.sql` — Combined (all tables)

Each SQL query returns: `EXPECTED`, `ACTUAL`, `DIFF` — if DIFF = 0, verification passed.

## Example

```bash
python mds_verify.py SME320.xlsx
```

Output:
```
Found 15 tables to verify
Discovering schemas from DB...
  ✓ Connected to AALA1
  ✓ Connected to CPSA1
  ✓ Connected to EVOA1
  ✅ Found schemas for 12 tables

Generated (AAL): SME320_AAL_verify.sql  [10 tables]
Generated (CPS): SME320_CPS_verify.sql  [3 tables]
Generated (EVO): SME320_EVO_verify.sql  [2 tables]
Generated (ALL): SME320_verify.sql  [15 tables]

Run AAL file on AALSB/AALU1/AALP1, CPS file on CPSSB/CPSU1/CPSP1, EVO file on EVOSB/EVOU1/EVOP1.
```

## How It Works

1. **Parse input** — Reads Excel sheets or text file to extract tables, row counts, key values, and dates
2. **Discover schemas** — Connects to AALA1, CPSA1, EVOA1 to find where each table lives
3. **Generate SQL** — Builds verification queries using the best strategy:
   - Large datasets (>20 rows) → filter by EFF_DATE / EXP_DATE
   - Small datasets (≤20 rows) → use key columns with IN clause or compound WHERE
   - Deletions → verify COUNT = 0
   - Data changes → AI-generated queries via Kiro CLI
4. **Split by DB** — Separates output into AAL, CPS, EVO files for correct execution

## AI-Powered Verification (Optional)

For complex cases (data amendments, ambiguous deletions), the tool can call Kiro CLI to generate verification SQL:

**Prerequisites:**
- kiro-cli installed and on PATH
- Works from WSL or Windows (auto-detects)

When the tool encounters a data change it can't auto-verify, it sends the context to Kiro AI which returns a targeted SQL query.

## Requirements

| Item | Required? |
|------|-----------|
| Python 3.6+ | Yes |
| openpyxl | Yes (for Excel files) |
| ibm_db | Optional (for schema discovery) |
| kiro-cli | Optional (for AI-generated SQL) |
| Network access to DB servers | Optional (for schema discovery) |

## Databases

| Database | Host | Port | Contains |
|----------|------|------|----------|
| AALA1 | auaal0755 | 50102 | AAL reference tables (REF schema) |
| CPSA1 | auaal1138 | 50102 | CPS pricing tables (CPS schema) |
| EVOA1 | auaal0752 | 50102 | Evolution/Farm tables (EVO schema) |
