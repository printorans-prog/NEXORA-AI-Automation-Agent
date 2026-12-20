"""
One 'task' = one thing the agent can do. In later phases the Claude agent will
choose which task to run; for now the Flask app calls clean_and_report() directly.
"""
import uuid
from datetime import datetime
from pathlib import Path

import pandas as pd

from nexora.excel_cleaner import clean_dataframe, load_file
from nexora.report_generator import build_report


def clean_and_report(input_path, output_dir, dayfirst=True, source_name=None):
    """Load -> clean -> write report workbook. Returns a plain dict (JSON friendly)."""
    input_path, output_dir = Path(input_path), Path(output_dir)
    source_name = source_name or input_path.name      # the name the user knows the file by
    output_dir.mkdir(parents=True, exist_ok=True)

    raw = load_file(input_path)
    result = clean_dataframe(raw, dayfirst=dayfirst)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    unique = uuid.uuid4().hex[:4]                      # two runs in the same second can't collide
    output_path = output_dir / f"{Path(source_name).stem}_cleaned_{stamp}_{unique}.xlsx"
    build_report(result, output_path, source_name=source_name)

    return {
        "output_file": output_path.name,
        "output_path": str(output_path),
        "stats": result.stats,
        "log": result.log,
        "column_types": result.column_types,
        "preview_columns": list(result.df.columns),
        "preview_rows": preview_rows(result, rows=10),
    }


def preview_rows(result, rows=10):
    """First few rows as plain strings for the dashboard (dates as 05-Jan-2024, blanks as '')."""
    out = []
    for record in result.df.head(rows).itertuples(index=False):
        line = []
        for col, value in zip(result.df.columns, record):
            if pd.isna(value):
                line.append("")
            elif result.column_types[col] == "date":
                line.append(value.strftime("%d-%b-%Y"))
            elif isinstance(value, float) and value.is_integer():
                line.append(f"{int(value):,}" if result.column_types[col] == "number" else str(int(value)))
            elif isinstance(value, float):
                line.append(f"{value:,.2f}")
            else:
                line.append(str(value))
        out.append(line)
    return out
