"""
Plan validator - the security gate between the AI and the Python engine.

The AI's answer is treated as UNTRUSTED input. Each planned operation must:
  1. name a tool that is in the allowlist (nexora.tools.TOOLS),
  2. use only the argument names that tool declares,
  3. use values of the right type, and refer to columns that really exist
     (and have a suitable type for that tool).
Only operations that pass are executed. Everything else is reported as "rejected"
with a reason, so the user can see exactly what was blocked and why.
"""
import json

import config
from nexora.excel_cleaner import _snake
from nexora.tools import ALLOWED_TOOLS, FILL_STRATEGIES, TOOLS

MAX_COLUMNS_PER_OP = 50


def _jsonable(value):
    """Make sure whatever the AI sent can be shown in the dashboard."""
    try:
        return json.loads(json.dumps(value, default=str))
    except (TypeError, ValueError):
        return str(value)[:200]


def _resolve_column(name, types):
    """'Region ' / 'REGION' / 'order date' -> the real column name, or None."""
    if not isinstance(name, str) or not name.strip():
        return None
    lowered = {c.lower(): c for c in types}
    key = name.strip().lower()
    if key in lowered:
        return lowered[key]
    snake = _snake(name, 0)
    return snake if snake in types else None


def _available(types):
    return ", ".join(types)


def _column_list(value, types, allowed_kinds=None, label="columns"):
    """Validate a list of column names. Returns (canonical_list, error_message)."""
    if isinstance(value, str):
        value = [value]
    if not isinstance(value, list) or not value:
        return None, f"'{label}' must be a non-empty list of column names."
    if len(value) > MAX_COLUMNS_PER_OP:
        return None, f"Too many columns in '{label}' (limit {MAX_COLUMNS_PER_OP})."
    resolved = []
    for item in value:
        col = _resolve_column(item, types)
        if col is None:
            shown = str(item)[:40]
            return None, f"Column '{shown}' does not exist. Available columns: {_available(types)}."
        if allowed_kinds and types[col] not in allowed_kinds:
            return None, (f"Column '{col}' is a {types[col]} column, but this operation needs "
                          f"{' or '.join(allowed_kinds)} columns.")
        if col not in resolved:
            resolved.append(col)
    return resolved, None


def _whole_number(value, low, high):
    if isinstance(value, bool):
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if isinstance(value, str) and value.strip().isdigit():
        value = int(value.strip())
    if isinstance(value, int) and low <= value <= high:
        return value
    return None


# --------------------------------------------------------------------------- #
# Per-tool argument checks: each returns (clean_args, error_or_None)
# --------------------------------------------------------------------------- #
def _check_clean_all(args, types):
    return {}, None


def _check_standardise_text(args, types):
    clean = {}
    if "columns" in args:
        cols, err = _column_list(args["columns"], types, allowed_kinds=("text",))
        if err:
            return None, err
        clean["columns"] = cols
    return clean, None


def _check_remove_duplicates(args, types):
    clean = {}
    if "columns" in args:
        cols, err = _column_list(args["columns"], types)
        if err:
            return None, err
        clean["columns"] = cols
    return clean, None


def _check_fill_missing(args, types):
    clean = {}
    strategy = "auto"
    if "strategy" in args:
        strategy = str(args["strategy"]).strip().lower()
        if strategy not in FILL_STRATEGIES:
            return None, f"Unknown strategy '{str(args['strategy'])[:30]}'. Allowed: {', '.join(FILL_STRATEGIES)}."
        clean["strategy"] = strategy
    if "columns" in args:
        kinds = None
        if strategy in ("median", "mean", "zero"):
            kinds = ("number",)
        elif strategy == "unknown":
            kinds = ("text", "id")
        cols, err = _column_list(args["columns"], types, allowed_kinds=kinds)
        if err:
            return None, err
        clean["columns"] = cols
    return clean, None


def _check_sales_summary(args, types):
    if not any(kind == "number" for kind in types.values()):
        return None, "This file has no numeric column to summarise."
    clean = {}
    group_kind = None
    if "group_by" in args:
        col = _resolve_column(args["group_by"], types)
        if col is None:
            return None, f"Column '{str(args['group_by'])[:40]}' does not exist. Available columns: {_available(types)}."
        if types[col] not in ("text", "date"):
            return None, f"Cannot group by '{col}': it is a {types[col]} column. Use a text column or a date column."
        clean["group_by"] = col
        group_kind = types[col]
    if "measure" in args:
        col = _resolve_column(args["measure"], types)
        if col is None:
            return None, f"Column '{str(args['measure'])[:40]}' does not exist. Available columns: {_available(types)}."
        if types[col] != "number":
            return None, f"Cannot add up '{col}': it is a {types[col]} column, not a number column."
        clean["measure"] = col
    if "top_n" in args:
        n = _whole_number(args["top_n"], 1, 50)
        if n is None:
            return None, "'top_n' must be a whole number from 1 to 50."
        if group_kind == "date":
            return None, "'top_n' only works when grouping by a text column, not by month."
        clean["top_n"] = n
    return clean, None


CHECKS = {
    "clean_all": _check_clean_all,
    "standardise_text": _check_standardise_text,
    "remove_duplicates": _check_remove_duplicates,
    "fill_missing": _check_fill_missing,
    "sales_summary": _check_sales_summary,
}
assert set(CHECKS) == set(TOOLS), "every allowlisted tool needs an argument check"


# --------------------------------------------------------------------------- #
def _short(value, limit):
    return value.strip()[:limit] if isinstance(value, str) else ""


def validate_plan(plan, schema):
    """
    plan   : the dict the planner returned (untrusted)
    schema : {"rows": n, "columns": [{"name":..., "type":...}]}
    Returns a dict with the cleaned-up plan and a verdict for every operation.
    """
    result = {"ok": False, "error": None, "summary": "", "unsupported": "", "operations": []}

    if not isinstance(plan, dict):
        result["error"] = "The plan was not a JSON object."
        return result
    operations = plan.get("operations")
    if not isinstance(operations, list):
        result["error"] = "The plan has no 'operations' list."
        return result

    result["ok"] = True
    result["summary"] = _short(plan.get("summary"), 300)
    result["unsupported"] = _short(plan.get("unsupported"), 300)
    types = {c["name"]: c["type"] for c in schema["columns"]}

    for index, op in enumerate(operations, start=1):
        entry = {"index": index, "tool": "", "args": {}, "reason": "", "status": "rejected", "message": ""}
        result["operations"].append(entry)

        if index > config.MAX_PLAN_OPERATIONS:
            entry["message"] = f"Too many operations (limit {config.MAX_PLAN_OPERATIONS})."
            continue
        if not isinstance(op, dict):
            entry["message"] = "This step is not a JSON object."
            continue

        tool = op.get("tool")
        entry["tool"] = str(tool).strip()[:60] if tool is not None else ""
        entry["reason"] = _short(op.get("reason"), 200)
        raw_args = op.get("args")
        entry["args"] = _jsonable(raw_args) if raw_args is not None else {}

        name = entry["tool"].lower()
        if name not in ALLOWED_TOOLS:                                  # 1. the allowlist
            entry["message"] = (f"'{entry['tool']}' is not an approved tool. "
                                f"Approved tools: {', '.join(ALLOWED_TOOLS)}.")
            continue
        entry["tool"] = name

        if raw_args is None:
            raw_args = {}
        if not isinstance(raw_args, dict):
            entry["message"] = "Arguments must be a JSON object."
            continue
        unexpected = [k for k in raw_args if k not in TOOLS[name]["args"]]   # 2. argument names
        if unexpected:
            shown = ", ".join(str(k)[:30] for k in unexpected[:5])
            entry["message"] = f"Unexpected argument(s): {shown}. Allowed: {', '.join(TOOLS[name]['args']) or 'none'}."
            continue

        clean, error = CHECKS[name](raw_args, types)                   # 3. values and columns
        if error:
            entry["message"] = error
            continue
        entry["args"] = clean
        entry["status"] = "approved"
        entry["message"] = "Approved"

    return result
