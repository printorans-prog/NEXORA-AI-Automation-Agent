"""
The agent: instruction in, finished Excel report out.

    1. LOAD      read the file and prepare it (tidy headers, fix data types)   [always]
    2. PLAN      Claude (or the mock planner) turns the instruction into a JSON plan
    3. VALIDATE  every planned step is checked against the allowlist           [security gate]
    4. EXECUTE   approved steps run one by one on the Phase 1 engine, each timed and tracked
    5. EXPORT    the Excel workbook is written                                  [if anything succeeded]

Steps 1 and 5 are fixed "system" steps. Only steps 2-4 involve the AI, and the AI can
never run anything the validator has not approved.
"""
import json
import logging
import time
import uuid
from datetime import datetime
from pathlib import Path

from nexora.excel_cleaner import load_file
from nexora.planner import plan_instruction
from nexora.report_generator import build_report
from nexora.tasks import preview_rows
from nexora.tools import TOOLS, ToolError, WorkState
from nexora.validator import validate_plan

log = logging.getLogger(__name__)


def _ms(start):
    return int((time.perf_counter() - start) * 1000)


def _execute(state, operations):
    """Run approved operations in order. A failing step is rolled back and the run continues."""
    records = []
    for op in operations:
        if op["status"] != "approved":
            continue
        started = time.perf_counter()
        snapshot = state.snapshot()
        record = {"index": op["index"], "tool": op["tool"], "args": op["args"]}
        try:
            outcome = TOOLS[op["tool"]]["run"](state, op["args"])
            record.update(status="success", message=outcome["message"], metrics=outcome["metrics"])
        except ToolError as exc:                         # expected problem: explain it
            state.restore(snapshot)
            record.update(status="failed", message=str(exc), metrics={})
        except Exception:                                # unexpected bug: hide details, log them
            log.exception("Tool %s crashed", op["tool"])
            state.restore(snapshot)
            record.update(status="failed", message="Unexpected error while running this step.", metrics={})
        record["duration_ms"] = _ms(started)
        records.append(record)
    return records


def _overall_status(validated, records):
    approved = [o for o in validated["operations"] if o["status"] == "approved"]
    if not approved:
        return "no_plan"
    succeeded = sum(r["status"] == "success" for r in records)
    rejected = len(validated["operations"]) - len(approved)
    if succeeded == len(approved) and not rejected:
        return "success"
    return "partial" if succeeded else "failed"


def run_agent(input_path, instruction, output_dir, source_name=None, client=None, dayfirst=True):
    """Returns a JSON-friendly dict describing the plan, every step's status, and the results."""
    run_started = time.perf_counter()
    input_path, output_dir = Path(input_path), Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    source_name = source_name or input_path.name

    # 1. LOAD ------------------------------------------------------------------
    started = time.perf_counter()
    raw = load_file(input_path)
    state = WorkState.from_raw(raw, dayfirst=dayfirst)
    load_step = {
        "index": 0, "tool": "load_and_prepare", "args": {}, "system": True, "status": "success",
        "message": (f"Read {state.info['rows_in']} rows and {state.info['columns_in']} columns; "
                    "tidied headers, trimmed spaces, fixed data types."),
        "duration_ms": _ms(started),
    }
    schema = state.schema()

    # 2. PLAN ------------------------------------------------------------------
    started = time.perf_counter()
    planned = plan_instruction(instruction, schema, client=client)
    plan_ms = _ms(started)

    # 3. VALIDATE ----------------------------------------------------------------
    validated = validate_plan(planned["plan"], schema)

    # 4. EXECUTE -----------------------------------------------------------------
    records = _execute(state, validated["operations"]) if validated["ok"] else []
    status = _overall_status(validated, records)

    # 5. EXPORT ------------------------------------------------------------------
    output_file, export_step = None, None
    if any(r["status"] == "success" for r in records):
        started = time.perf_counter()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = output_dir / f"{Path(source_name).stem}_agent_{stamp}_{uuid.uuid4().hex[:4]}.xlsx"
        by_index = {r["index"]: r for r in records}
        steps = []
        for op in validated["operations"]:
            rec = by_index.get(op["index"])
            steps.append({
                "index": op["index"], "tool": op["tool"],
                "args": json.dumps(op["args"]) if op["args"] else "-",
                "validation": op["status"],
                "execution": rec["status"] if rec else "skipped",
                "message": rec["message"] if rec else op["message"],
            })
        mode = planned["mode"] + (f" ({planned['model']})" if planned["model"] else "")
        build_report(state.to_result(), output_path, source_name, summaries=state.summaries or None,
                     agent_run={"instruction": instruction, "planner": mode, "status": status,
                                "plan_summary": validated["summary"] or "-", "steps": steps})
        output_file = output_path.name
        export_step = {"index": len(validated["operations"]) + 1, "tool": "export_workbook", "args": {},
                       "system": True, "status": "success",
                       "message": "Wrote the Excel workbook (report, data, log and agent run).",
                       "duration_ms": _ms(started)}

    result = state.to_result()
    return {
        "status": status,
        "instruction": instruction,
        "planner": {"mode": planned["mode"], "model": planned["model"], "warning": planned["warning"],
                    "duration_ms": plan_ms},
        "plan": {"ok": validated["ok"], "error": validated["error"], "summary": validated["summary"],
                 "unsupported": validated["unsupported"], "operations": validated["operations"],
                 "raw": planned["plan"]},
        "execution": [load_step] + records + ([export_step] if export_step else []),
        "stats": result.stats,
        "log": result.log,
        # 'keys' (raw month dates) is only needed by the Excel writer, not by the browser
        "summaries": [{k: v for k, v in item.items() if k != "keys"} for item in state.summaries],
        "preview_columns": list(result.df.columns),
        "preview_rows": preview_rows(result, rows=10),
        "output_file": output_file,
        "duration_ms": _ms(run_started),
    }
