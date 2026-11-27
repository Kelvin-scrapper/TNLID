"""
TNLID mapper — Taiwan Non-Life Insurance Industry Capital Utilization (Table 16-1)

Raw file layout (legacy binary .xls, opened with the xlrd engine — openpyxl
cannot read this format and is tried first only as a cheap compatibility
check in case the source ever switches to modern .xlsx):
  Row 0-1: title / unit header ("Unit : NT$ Million")
  Row 2:   year header — one Amount+% column pair per year, in chronological
           order (2011, 2012, ..., 2025, 2026/05, ...). The final pair is
           often a partial-year month (e.g. "2026/05") rather than a full
           year, and the exact rightmost period changes every release.
  Row 3:   sub-header ("Amount" / "%") for each pair
  Row 4+:  one row per investment category, Chinese + English label in col 0

Column selection never hardcodes a year — the rightmost column with a valid
year/month header AND real numeric data is always the latest available
period (see find_latest_amount_column / _parse_period_header). This is the
same semantic-anchor approach as the PDF column detection pattern in
PATTERNS.md: never count columns or assume a specific label, always anchor
to what's actually printed on the sheet.
"""

import os
import re
import sys

import pandas as pd

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

# <= 20 series -> hardcode directly (see PATTERNS.md / CLAUDE.md header-count rule)
COLUMN_HEADERS = {
    "codes": [
        None,
        "TNLID.BANLDEP.M", "TNLID.SECUR.M", "TNLID.GOVTREASBOND.M", "TNLID.FINBOND.M",
        "TNLID.STOCKS.M", "TNLID.CORPBOND.M", "TNLID.FUNDBENCERT.M", "TNLID.SECPROD.M",
        "TNLID.REALEST.M", "TNLID.INVEST.M", "TNLID.PRIVATUSE.M", "TNLID.LOANS.M",
        "TNLID.FORINVEST.M", "TNLID.AUTHPROJ.M", "TNLID.INVESTINVENT.M", "TNLID.DERIV.M",
        "TNLID.OTHERCAP.M", "TNLID.TOTALINV.M",
    ],
    "descriptions": [
        None,
        "Bank Deposits", "Securities", "Government & Treasury Bonds",
        "Financial bond, deposit receipt, bank draft and promissory note",
        "Stocks", "Corporation Bonds", "Funds & Benefit Certificates",
        "Securitized products and other", "Real Estates", "Investment",
        "Private Use", "Loans", "Foreign Investments",
        "Authorized Projects or Public Investment", "Investment on Insurance Enterprise",
        "Derivatives", "Other utilizations of capital (Approved)",
        "Total Amount of Capital Invested",
    ],
}

# code -> substring to find that row in column A. Kept separate from the
# (verbatim) descriptions above because the safest match text isn't always
# the full description — e.g. FINBOND's row label wraps mid-sentence in the
# sheet, so the pattern is deliberately a shorter, stable prefix of it.
_ROW_PATTERNS = {
    "TNLID.BANLDEP.M": "Bank Deposits",
    "TNLID.SECUR.M": "Securities",
    "TNLID.GOVTREASBOND.M": "Government & Treasury Bonds",
    "TNLID.FINBOND.M": "Financial bond, deposit receipt, bank draft",
    "TNLID.STOCKS.M": "Stocks",
    "TNLID.CORPBOND.M": "Corporation Bonds",
    "TNLID.FUNDBENCERT.M": "Funds & Benefit Certificates",
    "TNLID.SECPROD.M": "Securitized products and other",
    "TNLID.REALEST.M": "Real Estates",
    "TNLID.INVEST.M": "Investment",
    "TNLID.PRIVATUSE.M": "Private Use",
    "TNLID.LOANS.M": "Loans",
    "TNLID.FORINVEST.M": "Foreign Investments",
    "TNLID.AUTHPROJ.M": "Authorized Projects or Public Investment",
    "TNLID.INVESTINVENT.M": "Investment on Insurance Enterprise",
    "TNLID.DERIV.M": "Derivatives",
    "TNLID.OTHERCAP.M": "Other utilizations of capital",
    "TNLID.TOTALINV.M": "Total Amount of Capital Invested",
}

_PERIOD_HEADER_RE = re.compile(r"^(\d{4})(?:[/\-](\d{1,2}))?$")


def _parse_period_header(cell_value: str):
    """
    Parse a header cell like '2025', '2026/05', '2026-05' into (year, month),
    where month is 0 for an annual-only column. Returns None if the cell
    isn't a plausible period header.
    """
    m = _PERIOD_HEADER_RE.match(cell_value.strip())
    if not m:
        return None
    year = int(m.group(1))
    if not (1990 <= year <= 2100):
        return None
    month = int(m.group(2)) if m.group(2) else 0
    if month and not (1 <= month <= 12):
        return None
    return year, month


def find_row_by_pattern(df: pd.DataFrame, pattern: str, column_index: int = 0) -> int | None:
    """Find the row index whose column-0 text contains pattern (case-insensitive)."""
    for idx, row in df.iterrows():
        cell_value = str(row.iloc[column_index]) if pd.notna(row.iloc[column_index]) else ""
        if pattern.lower() in cell_value.lower():
            return idx
    return None


def find_latest_amount_column(df: pd.DataFrame) -> tuple[str | None, int | None]:
    """
    Find the rightmost column whose header is a valid year/month period and
    which has real numeric data beneath it. Never hardcodes a specific year —
    the sheet's own column order is chronological, so whichever valid period
    header sits furthest right is always the latest one the source publishes.
    """
    total_cols = len(df.columns)
    header_rows = range(min(6, len(df)))

    candidates = []  # (col_idx, period_str, header_text)
    for col_idx in range(1, total_cols):
        for row_idx in header_rows:
            cell_value = str(df.iloc[row_idx, col_idx]).strip()
            parsed = _parse_period_header(cell_value)
            if not parsed:
                continue
            year, month = parsed
            period_str = f"{year}-{month:02d}" if month else str(year)

            has_numeric_data = any(
                pd.notna(df.iloc[data_row, col_idx])
                and isinstance(df.iloc[data_row, col_idx], (int, float))
                and df.iloc[data_row, col_idx] != 0
                for data_row in range(4, len(df))
            )
            if has_numeric_data:
                candidates.append((col_idx, period_str, cell_value))
            break  # one header hit per column is enough

    if not candidates:
        print("[mapper] No column with a valid period header and data was found")
        return None, None

    # Columns run left-to-right in chronological order, so the rightmost
    # candidate is the latest period — no need to compare years/months.
    candidates.sort(key=lambda c: c[0])
    col_idx, period_str, header_text = candidates[-1]
    print(f"[mapper] Latest period column: {period_str} (col {col_idx}, header '{header_text}')")
    return period_str, col_idx


def parse_workbook(file_path: str) -> tuple[str | None, dict]:
    """Open the downloaded .xls and extract {code: value} for the latest period."""
    try:
        df = pd.read_excel(file_path, header=None, engine="openpyxl", dtype=object)
    except Exception:
        df = pd.read_excel(file_path, header=None, engine="xlrd")
    print(f"[mapper] Loaded workbook: {len(df)} rows x {len(df.columns)} cols")

    period, col_idx = find_latest_amount_column(df)
    if period is None:
        return None, {}

    data = {}
    for code, pattern in _ROW_PATTERNS.items():
        row_idx = find_row_by_pattern(df, pattern)
        if row_idx is None:
            print(f"[mapper] {code}: row not found (pattern '{pattern}')")
            continue
        raw_value = df.iloc[row_idx, col_idx]
        if pd.isna(raw_value):
            continue
        try:
            data[code] = float(str(raw_value).replace(",", "").replace(" ", ""))
        except ValueError:
            print(f"[mapper] {code}: value at row {row_idx} not numeric: {raw_value!r}")

    print(f"[mapper] Matched {len(data)}/{len(_ROW_PATTERNS)} series for period {period}")
    return period, data


def map_to_output(file_path: str, existing_path: str | None = None) -> pd.DataFrame:
    """
    Parse the downloaded workbook and merge its period's row into existing
    history. existing_path: prior DATA xlsx (rows 0/1 = headers, row 2+ = data).
    """
    existing_rows: dict[str, list] = {}
    if existing_path and os.path.exists(existing_path):
        ex = pd.read_excel(existing_path, header=None)
        for _, r in ex.iloc[2:].iterrows():
            period = str(r.iloc[0]) if pd.notna(r.iloc[0]) else None
            if period:
                existing_rows[period] = list(r)
        print(f"[mapper] Loaded {len(existing_rows)} existing rows from {existing_path}")

    period, data = parse_workbook(file_path)
    if period is None:
        raise ValueError(f"[mapper] Could not determine the latest reporting period from {file_path}")

    codes = COLUMN_HEADERS["codes"]
    row = [period] + [None] * (len(codes) - 1)
    for i, code in enumerate(codes[1:], start=1):
        val = data.get(code)
        if val is not None:
            row[i] = val

    if period in existing_rows:
        merged = list(existing_rows[period])
        for i, val in enumerate(row):
            if val is not None:
                merged[i] = val
        existing_rows[period] = merged
    else:
        existing_rows[period] = row

    sorted_rows = [existing_rows[p] for p in sorted(existing_rows)]
    all_rows = [COLUMN_HEADERS["codes"], COLUMN_HEADERS["descriptions"]] + sorted_rows
    return pd.DataFrame(all_rows)


SOURCE_URL = "https://www.tii.org.tw/tii/english/rd/importantIndices/"


def build_metadata_rows() -> list[dict]:
    codes = COLUMN_HEADERS["codes"][1:]
    descs = COLUMN_HEADERS["descriptions"][1:]
    rows = []
    for code, desc in zip(codes, descs):
        rows.append({
            "CODE":              code,
            "DESCRIPTION":       desc,
            "FREQUENCY":         "Monthly",
            "UNIT":              "NT$ Million",
            "SOURCE_NAME":       "Taiwan Insurance Institute (TII)",
            "SOURCE_URL":        SOURCE_URL,
            "DATASET":           "TNLID",
            "NEXT_RELEASE_DATE": "",
        })
    return rows
