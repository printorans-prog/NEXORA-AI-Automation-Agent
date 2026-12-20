"""
The agent's toolbox - the ONLY things the AI is allowed to ask for.

TOOLS is the allowlist. The planner prompt, the validator and the executor all
read from it, so there is one single place that says what the agent can do.

Every tool has the same shape:    tool(state, args) -> {"message": str, "metrics": dict}
and works on a WorkState (the table as it is right now + a log of what was done).
"""
import copy
from dataclasses import dataclass, field

import pandas as pd

from nexora import excel_cleaner as ec
from nexora.excel_cleaner import CleaningResult
from nexora.report_generator import GROUP_HINTS, MEASURE_HINTS, _pick, folded_groups


class ToolError(Exception):
    """A tool could not do its job; the message is shown to the user."""


# --------------------------------------------------------------------------- #
# Work state: the table being worked on
# --------------------------------------------------------------------------- #
@dataclass
class WorkState:
    df: pd.DataFrame
    column_types: dict
    log: list
    info: dict
    duplicates_removed: int = 0
    missing_filled: int = 0
    summaries: list = field(default_factory=list)

    @classmethod
    def from_raw(cls, raw, dayfirst=True):
        """Load & prepare: tidy headers, trim spaces, drop empty rows, fix data types."""
        df, types, log, info = ec.prepare_dataframe(raw, dayfirst)
        return cls(df=df, column_types=types, log=log, info=info)

    def schema(self):
        """What the planner is allowed to know: column NAMES and TYPES only - never cell values."""
        return {
            "rows": int(len(self.df)),
            "columns": [{"name": c, "type": self.column_types[c]} for c in self.df.columns],
        }

    def snapshot(self):
        return (self.df.copy(), len(self.log), self.duplicates_removed,
                self.missing_filled, copy.deepcopy(self.summaries))

    def restore(self, snap):
        """Undo a failed tool so a half-finished step can never leak into the result."""
        self.df, log_len, self.duplicates_removed, self.missing_filled, self.summaries = snap
        del self.log[log_len:]

    def stats(self):
        return {
            "rows_in": self.info["rows_in"],
            "rows_out": int(len(self.df)),
            "columns_in": self.info["columns_in"],
            "columns_out": int(self.df.shape[1]),
            "empty_rows_removed": self.info["empty_rows_removed"],
            "duplicates_removed": int(self.duplicates_removed),
            "missing_filled": int(self.missing_filled),
            "fixes_total": int(sum(item["count"] for item in self.log)),
        }

    def to_result(self):
        """Same object Phase 1 uses, so the Phase 1 report writer can be reused as-is."""
        return CleaningResult(df=self.df.reset_index(drop=True), log=self.log,
                              stats=self.stats(), column_types=self.column_types)


# --------------------------------------------------------------------------- #
# The tools
# --------------------------------------------------------------------------- #
def tool_clean_all(state, args):
    state.df = ec.standardise_text(state.df, state.column_types, state.log)
    state.df, removed = ec.remove_duplicates(state.df, state.log)
    state.df, filled = ec.fill_missing_values(state.df, state.column_types, state.log)
    state.duplicates_removed += removed
    state.missing_filled += filled
    return {"message": f"Standardised text, removed {removed} duplicate row(s), filled {filled} missing value(s).",
            "metrics": {"duplicates_removed": removed, "missing_filled": filled}}


def tool_standardise_text(state, args):
    before = len(state.log)
    state.df = ec.standardise_text(state.df, state.column_types, state.log, columns=args.get("columns"))
    changed = sum(item["count"] for item in state.log[before:])
    return {"message": f"Made capitalisation consistent ({changed} cell(s) changed).",
            "metrics": {"cells_changed": changed}}


def tool_remove_duplicates(state, args):
    columns = args.get("columns")
    state.df, removed = ec.remove_duplicates(state.df, state.log, subset=columns)
    state.duplicates_removed += removed
    scope = "using " + ", ".join(columns) if columns else "comparing all columns"
    return {"message": f"Removed {removed} duplicate row(s), {scope}.",
            "metrics": {"duplicates_removed": removed}}


def tool_fill_missing(state, args):
    strategy = args.get("strategy", "auto")
    rows_before = len(state.df)
    state.df, filled = ec.fill_missing_values(state.df, state.column_types, state.log,
                                              strategy=strategy, columns=args.get("columns"))
    state.missing_filled += filled
    if strategy == "drop_rows":
        dropped = rows_before - len(state.df)
        return {"message": f"Dropped {dropped} row(s) that had missing values.",
                "metrics": {"rows_dropped": dropped}}
    return {"message": f"Filled {filled} missing value(s) (strategy: {strategy}).",
            "metrics": {"missing_filled": filled}}


def _month_label(ts):
    return ts.strftime("%b %Y")


def tool_sales_summary(state, args):
    df, types = state.df, state.column_types
    numeric = [c for c in df.columns if types[c] == "number"]
    if not numeric:
        raise ToolError("There is no numeric column to summarise.")

    measure = args.get("measure")
    if measure is None:
        non_qty = [c for c in numeric if not any(k in c for k in ("quantity", "qty"))] or numeric
        measure = _pick(non_qty, MEASURE_HINTS)

    group = args.get("group_by")
    if group is None:   # same automatic choice as the Phase 1 report
        candidates = [c for c in df.columns if types[c] == "text" and 2 <= df[c].nunique() <= 15
                      and c != "email" and "name" not in c]
        group = _pick(candidates, GROUP_HINTS) if candidates else None

    top_n = args.get("top_n")
    if group is None:
        summary = _overall_summary(df, measure)
    elif types[group] == "date":
        summary = _grouped_summary(df, df[group].dt.to_period("M"), group, measure, None, monthly=True)
    else:
        # Excel's SUMIFS ignores case ('Delhi' == 'delhi'), so we group the same way here.
        # Each group is shown with its most common spelling.
        folded, spelling = folded_groups(df[group])
        summary = _grouped_summary(df, folded, group, measure, top_n, monthly=False, spelling=spelling)

    state.summaries.append(summary)
    return {"message": f"Built summary: {summary['title']}.", "metrics": {"summary": summary["title"]}}


def _overall_summary(df, measure):
    col = df[measure]
    return {
        "kind": "overall", "title": f"{measure} - overall", "group": None, "measure": measure,
        "period": None, "headers": ["Statistic", measure],
        "rows": [["Total", float(col.sum())], ["Average", float(col.mean())],
                 ["Minimum", float(col.min())], ["Maximum", float(col.max())],
                 ["Rows", int(col.count())]],
        "notes": ["No suitable grouping column was found, so overall figures are shown."],
    }


def _grouped_summary(df, keys, group, measure, top_n, monthly, spelling=None):
    grouped = df.groupby(keys)[measure].agg(["sum", "size"])
    if monthly:
        grouped = grouped.sort_index()                                   # oldest month first
    else:
        grouped = grouped.sort_index().sort_values("sum", ascending=False, kind="stable")
    n_groups = len(grouped)
    if top_n:
        grouped = grouped.head(int(top_n))

    grand_total = float(df[measure].sum())
    grand_rows = int(len(df))
    listed_total = float(grouped["sum"].sum())
    listed_rows = int(grouped["size"].sum())

    def share(value):
        return float(value / grand_total) if grand_total else 0.0

    if monthly:
        labels = [_month_label(k.to_timestamp()) for k in grouped.index]
        raw_keys = [k.to_timestamp().to_pydatetime() for k in grouped.index]
    else:
        labels = raw_keys = [str(spelling[k]) for k in grouped.index]
    rows = [[lab, float(t), int(c), share(t)] for lab, (t, c) in zip(labels, grouped[["sum", "size"]].values)]

    notes, other = [], None
    if top_n and n_groups > len(grouped):
        notes.append(f"Showing the top {len(grouped)} of {n_groups} groups.")
    if listed_rows < grand_rows:
        other_total = grand_total - listed_total
        other = ["Other / blank", float(other_total), grand_rows - listed_rows, share(other_total)]
        if not top_n or n_groups <= len(grouped):
            notes.append(f"{grand_rows - listed_rows} row(s) have no {group} value and are shown as 'Other / blank'.")

    title = f"{measure} by {group}" + (" (monthly)" if monthly else "")
    return {
        "kind": "group", "title": title, "group": group, "measure": measure,
        "period": "month" if monthly else None,
        "headers": [group, f"Total {measure}", "Rows", "Share"],
        "keys": raw_keys, "rows": rows, "other": other,
        "total": [ "Grand total", grand_total, grand_rows, 1.0 if grand_total else 0.0],
        "notes": notes,
    }


# --------------------------------------------------------------------------- #
# The allowlist
# --------------------------------------------------------------------------- #
TOOLS = {
    "clean_all": {
        "description": "Standard full clean-up: consistent capitalisation, remove duplicate rows, "
                       "fill missing values (median for numbers, 'Unknown' for text).",
        "args": {},
        "run": tool_clean_all,
    },
    "standardise_text": {
        "description": "Make text capitalisation consistent (Title Case; emails lowercase).",
        "args": {"columns": "optional list of text column names (default: all text columns)"},
        "run": tool_standardise_text,
    },
    "remove_duplicates": {
        "description": "Delete repeated rows, keeping the first one.",
        "args": {"columns": "optional list of columns that define a duplicate (default: all columns)"},
        "run": tool_remove_duplicates,
    },
    "fill_missing": {
        "description": "Handle blank cells.",
        "args": {
            "strategy": "one of: auto (median for numbers, 'Unknown' for text - default), median, mean, "
                        "zero (numbers only), unknown (text only), drop_rows (delete rows with blanks)",
            "columns": "optional list of column names (default: all columns)",
        },
        "run": tool_fill_missing,
    },
    "sales_summary": {
        "description": "Total of a numeric column grouped by a text column, or by month if a date column "
                       "is given. Without arguments a sensible column pair is chosen automatically.",
        "args": {
            "group_by": "optional text column, or a date column for a monthly summary",
            "measure": "optional numeric column to add up (e.g. amount)",
            "top_n": "optional whole number 1-50: only show the biggest N groups (text columns only)",
        },
        "run": tool_sales_summary,
    },
}

ALLOWED_TOOLS = tuple(TOOLS)
FILL_STRATEGIES = ("auto", "median", "mean", "zero", "unknown", "drop_rows")
