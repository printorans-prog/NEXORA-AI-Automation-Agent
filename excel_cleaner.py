"""
Excel / CSV cleaning engine for NEXORA AI.

Input : a messy file (.xlsx or .csv)
Output: a clean pandas DataFrame + a log that says exactly what was changed.

The steps run in a fixed order (easy to explain in an interview):
    1. Tidy column names          5. Standardise text (Title Case, emails lowercase)
    2. Trim spaces / blank cells   6. Remove duplicate rows
    3. Drop empty rows & columns   7. Fill missing values
    4. Fix data types (numbers, dates, IDs)
"""
import re
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
import pandas as pd

import config


class CleaningError(Exception):
    """Raised with a friendly message when a file cannot be cleaned."""


@dataclass
class CleaningResult:
    df: pd.DataFrame
    log: list = field(default_factory=list)      # [{"step":..., "detail":..., "count":...}]
    stats: dict = field(default_factory=dict)    # headline numbers for the dashboard
    column_types: dict = field(default_factory=dict)  # {"amount": "number", ...}


# --------------------------------------------------------------------------- #
# 1. Loading
# --------------------------------------------------------------------------- #
def load_file(path):
    """Read the first sheet of an .xlsx file, or a .csv file, into a DataFrame."""
    path = Path(path)
    ext = path.suffix.lower()
    try:
        if ext == ".xlsx":
            df = pd.read_excel(path, engine="openpyxl")
        elif ext == ".csv":
            try:
                df = pd.read_csv(path, dtype=str)
            except UnicodeDecodeError:
                df = pd.read_csv(path, dtype=str, encoding="latin-1")
        else:
            raise CleaningError(f"Unsupported file type '{ext}'. Use .xlsx or .csv.")
    except CleaningError:
        raise
    except Exception as exc:  # corrupt file, wrong format, etc.
        raise CleaningError(f"Could not read the file: {exc}") from exc

    if df.empty:
        raise CleaningError("The file has no data rows.")
    return df


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def _snake(name, position):
    """'  Order Date ' -> 'order_date'. Empty names become 'column_<n>'."""
    text = re.sub(r"[^0-9a-zA-Z]+", "_", str(name).strip()).strip("_").lower()
    if not text or text.startswith("unnamed"):
        text = f"column_{position}"
    return text


def _last_word(col):
    return col.split("_")[-1]


def _is_id_column(col):
    return _last_word(col) in config.ID_HINTS


def _is_date_name(col):
    return any(hint in col for hint in config.DATE_HINTS)


def _is_free_text(col):
    return any(hint in col for hint in config.FREE_TEXT_HINTS)


_CURRENCY = re.compile(r"[₹$€£,\s]|rs\.?|inr|usd", re.IGNORECASE)


def _to_number(series):
    """Turn '₹1,200', '$ 45.5', 300 into floats. Anything unreadable becomes NaN."""
    if pd.api.types.is_numeric_dtype(series):
        return series.astype("float64")
    cleaned = series.astype("string").str.replace(_CURRENCY, "", regex=True)
    return pd.to_numeric(cleaned, errors="coerce").astype("float64")


def _parse_dates(series, dayfirst):
    """
    Parse mixed date text. ISO dates (2024-01-07) are read first, so the day-first
    setting can never flip them; everything else (05/01/2024, 08-Jan-2024) uses dayfirst.
    """
    iso = pd.to_datetime(series, errors="coerce", format="ISO8601")
    leftover = series.notna() & iso.isna()
    if leftover.any():
        other = pd.to_datetime(series[leftover], errors="coerce", dayfirst=dayfirst, format="mixed")
        iso = iso.copy()
        iso[leftover] = other
    return iso


def _as_id_text(value):
    """1001.0 -> '1001' (Excel often turns IDs into floats)."""
    if pd.isna(value):
        return np.nan
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _add(log, step, detail, count):
    """Only log a step if it actually changed something."""
    if count:
        log.append({"step": step, "detail": detail, "count": int(count)})


# --------------------------------------------------------------------------- #
# 2. The cleaning pipeline, split into reusable steps
#
# Phase 1 runs all of them in order (clean_dataframe). Phase 2's AI agent can run
# the later steps one at a time (e.g. "just remove duplicates").
#   prepare_dataframe  = steps 1-4  (structure: headers, spaces, empty rows, data types)
#   standardise_text   = step 5
#   remove_duplicates  = step 6
#   fill_missing_values= step 7
# --------------------------------------------------------------------------- #
def prepare_dataframe(raw, dayfirst=True):
    """
    Steps 1-4. Gives every later step a predictable table: tidy column names,
    trimmed text, no empty rows/columns, and real numbers/dates/IDs.
    Returns (df, column_types, log, info).
    """
    df = raw.copy()
    log = []
    rows_in, cols_in = df.shape

    # Step 1 - tidy column names ------------------------------------------------
    new_names, seen = [], {}
    for i, name in enumerate(df.columns, start=1):
        base = _snake(name, i)
        seen[base] = seen.get(base, 0) + 1
        new_names.append(base if seen[base] == 1 else f"{base}_{seen[base]}")
    renamed = sum(1 for a, b in zip(df.columns, new_names) if str(a) != b)
    df.columns = new_names
    _add(log, "Tidy column names", "Converted headers to lowercase_with_underscores", renamed)

    # Step 2 - trim spaces and turn blank strings into real blanks --------------
    trimmed = 0
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]) or pd.api.types.is_datetime64_any_dtype(df[col]):
            continue
        before = df[col].astype(object)
        after = before.map(lambda v: " ".join(v.split()) if isinstance(v, str) else v)
        after = after.map(lambda v: np.nan if isinstance(v, str) and v == "" else v)
        trimmed += int(((before != after) & before.notna() & after.notna()).sum())
        df[col] = after
    _add(log, "Trim extra spaces", "Removed leading/trailing/double spaces in text cells", trimmed)

    # Step 3 - drop completely empty rows and columns ---------------------------
    before_rows = len(df)
    df = df.dropna(how="all")
    _add(log, "Remove empty rows", "Rows where every cell was blank", before_rows - len(df))
    before_cols = df.shape[1]
    df = df.dropna(axis=1, how="all")
    _add(log, "Remove empty columns", "Columns where every cell was blank", before_cols - df.shape[1])
    if df.empty:
        raise CleaningError("After removing blank rows there was no data left.")
    empty_rows_removed = before_rows - len(df)

    # Step 4 - fix data types ---------------------------------------------------
    column_types = {}
    for col in df.columns:
        series = df[col]

        if _is_id_column(col):                                  # identifiers stay text
            df[col] = series.map(_as_id_text)
            column_types[col] = "id"
            continue

        if pd.api.types.is_datetime64_any_dtype(series):        # already a real date
            column_types[col] = "date"
            continue

        if _is_date_name(col):                                  # 'order_date' etc.
            parsed = _parse_dates(series, dayfirst)
            bad = series.notna().sum() - parsed.notna().sum()
            _add(log, f"Fix dates: {col}", "Unreadable dates set to blank", bad)
            df[col] = parsed.dt.normalize()
            column_types[col] = "date"
            continue

        non_null = series.dropna()
        if len(non_null):
            numbers = _to_number(series)
            readable = numbers.notna().sum() / len(non_null)
            if readable >= 0.8:                                 # mostly numbers -> numeric column
                was_text = not pd.api.types.is_numeric_dtype(series)
                bad = int(series.notna().sum() - numbers.notna().sum())
                _add(log, f"Fix numbers: {col}", "Unreadable values set to blank", bad)
                if was_text:
                    _add(log, f"Convert to number: {col}", "Removed currency symbols/commas", int(numbers.notna().sum()))
                df[col] = numbers
                column_types[col] = "number"
                continue

        column_types[col] = "text"

    info = {"rows_in": int(rows_in), "columns_in": int(cols_in),
            "empty_rows_removed": int(empty_rows_removed)}
    return df, column_types, log, info


def standardise_text(df, column_types, log, columns=None):
    """Step 5 - consistent capitalisation. `columns=None` means every text column."""
    df = df.copy()
    for col, kind in column_types.items():
        if kind != "text" or _is_free_text(col):
            continue
        if columns is not None and col not in columns:
            continue
        before = df[col].astype(object)
        if "email" in col:
            after = before.map(lambda v: v.lower() if isinstance(v, str) else v)
        else:
            after = before.map(lambda v: v.title() if isinstance(v, str) else v)
        changed = int(((before != after) & before.notna()).sum())
        _add(log, f"Standardise text: {col}", "Applied consistent capitalisation", changed)
        df[col] = after
    return df


def remove_duplicates(df, log, subset=None):
    """
    Step 6 - drop repeated rows (keeps the first). `subset` = only compare these columns.
    Run after standardise_text so 'john' and 'JOHN' count as the same.
    Returns (df, number_removed).
    """
    before_rows = len(df)
    df = df.drop_duplicates(subset=list(subset) if subset else None)
    removed = before_rows - len(df)
    detail = ("Rows identical to an earlier row" if not subset
              else "Rows with the same " + ", ".join(subset) + " as an earlier row")
    _add(log, "Remove duplicates", detail, removed)
    return df, removed


def fill_missing_values(df, column_types, log, strategy="auto", columns=None):
    """
    Step 7 - deal with blanks. Returns (df, number_filled).
      auto      numbers -> median, text/IDs -> 'Unknown'   (the Phase 1 behaviour)
      median / mean / zero   numbers only
      unknown                text/IDs only
      drop_rows              delete rows that have a blank in the chosen columns
    Dates are never invented, so blank dates stay blank.
    """
    df = df.copy()
    targets = list(columns) if columns else list(df.columns)

    if strategy == "drop_rows":
        before = len(df)
        df = df.dropna(subset=targets)
        where = ", ".join(columns) if columns else "any column"
        _add(log, "Drop rows with missing values", f"Removed rows with a blank in {where}", before - len(df))
        return df, 0

    filled = 0
    for col in targets:
        kind = column_types[col]
        n_missing = int(df[col].isna().sum())
        if not n_missing:
            continue
        if kind == "number" and strategy in ("auto", "median", "mean", "zero"):
            if strategy == "mean":
                value = df[col].mean()
                label = f"the mean ({value:g})"
            elif strategy == "zero":
                value = 0.0
                label = "zero"
            else:
                value = df[col].median()
                label = f"the median ({value:g})"
            if pd.isna(value):
                continue
            df[col] = df[col].fillna(value)
            _add(log, f"Fill missing: {col}", f"Filled blanks with {label}", n_missing)
            filled += n_missing
        elif kind in ("text", "id") and strategy in ("auto", "unknown"):
            df[col] = df[col].fillna("Unknown")
            _add(log, f"Fill missing: {col}", "Filled blanks with 'Unknown'", n_missing)
            filled += n_missing
    return df, filled


def clean_dataframe(raw, dayfirst=True):
    """Phase 1 one-click clean: all 7 steps in order. `dayfirst=True` reads 03/04/2024 as 3 April."""
    df, column_types, log, info = prepare_dataframe(raw, dayfirst)
    df = standardise_text(df, column_types, log)
    df, duplicates_removed = remove_duplicates(df, log)
    df, missing_filled = fill_missing_values(df, column_types, log)
    df = df.reset_index(drop=True)

    stats = {
        "rows_in": info["rows_in"],
        "rows_out": int(len(df)),
        "columns_in": info["columns_in"],
        "columns_out": int(df.shape[1]),
        "empty_rows_removed": info["empty_rows_removed"],
        "duplicates_removed": int(duplicates_removed),
        "missing_filled": int(missing_filled),
        "fixes_total": int(sum(item["count"] for item in log)),
    }
    return CleaningResult(df=df, log=log, stats=stats, column_types=column_types)
