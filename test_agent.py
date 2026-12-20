"""
Phase 2 tests (AI agent).  Run everything with:  python -m unittest discover -s tests -v

No test ever calls the real Claude API: Claude paths use the real Anthropic SDK pointed at a
fake HTTP transport, so no key, network or money is involved - even if you have a key set.
"""
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import config
from app import create_app
from nexora import tools
from nexora.agent import run_agent
from nexora.excel_cleaner import clean_dataframe, load_file
from nexora.planner import (MockPlanner, PlannerError, build_system_prompt, build_user_message,
                            plan_instruction, planner_status)
from nexora.tasks import clean_and_report
from nexora.tools import ALLOWED_TOOLS, TOOLS, WorkState
from nexora.validator import validate_plan

SAMPLE = Path(__file__).resolve().parent.parent / "sample_data" / "messy_sales.xlsx"
FAKE_KEY = "sk-ant-test-key-1234567890"

try:
    import anthropic
    try:
        import httpx2 as http          # newer SDKs use httpx2
    except ImportError:
        import httpx as http
    HAVE_SDK = True
except ImportError:                    # the SDK tests are skipped if it is not installed
    HAVE_SDK = False

NO_KEY = {"ANTHROPIC_API_KEY": "", "NEXORA_FORCE_MOCK": ""}
FORCE_MOCK = {"NEXORA_FORCE_MOCK": "1"}


def fresh_state():
    return WorkState.from_raw(load_file(SAMPLE))


def tool_use_response(plan, stop_reason="tool_use"):
    return {"id": "msg_test", "type": "message", "role": "assistant", "model": "claude-test",
            "content": [{"type": "tool_use", "id": "toolu_1", "name": "submit_plan", "input": plan}],
            "stop_reason": stop_reason, "stop_sequence": None,
            "usage": {"input_tokens": 10, "output_tokens": 20}}


def text_response(text, stop_reason="end_turn"):
    return {"id": "msg_test", "type": "message", "role": "assistant", "model": "claude-test",
            "content": [{"type": "text", "text": text}], "stop_reason": stop_reason,
            "stop_sequence": None, "usage": {"input_tokens": 10, "output_tokens": 20}}


def make_client(handler):
    """A real Anthropic SDK client whose HTTP layer is replaced by `handler` (no network)."""
    return anthropic.Anthropic(api_key=FAKE_KEY, max_retries=0,
                               http_client=http.Client(transport=http.MockTransport(handler)))


def client_returning(payload, status=200):
    def handler(request):
        return http.Response(status, json=payload)
    return make_client(handler)


# =========================================================================== #
class RefactorTests(unittest.TestCase):
    """Phase 1 behaviour must be untouched by the Phase 2 refactor."""

    def test_agent_clean_all_equals_phase1_clean(self):
        phase1 = clean_dataframe(load_file(SAMPLE))
        state = fresh_state()
        TOOLS["clean_all"]["run"](state, {})
        result = state.to_result()
        self.assertTrue(result.df.equals(phase1.df))
        self.assertEqual(result.stats, phase1.stats)
        self.assertEqual(result.log, phase1.log)


class ToolTests(unittest.TestCase):
    def test_remove_duplicates_all_columns(self):
        state = fresh_state()
        TOOLS["standardise_text"]["run"](state, {})          # so ' Ravi  Kumar ' matches 'ravi kumar'
        before = len(state.df)
        out = TOOLS["remove_duplicates"]["run"](state, {})
        self.assertEqual(before - len(state.df), 2)
        self.assertEqual(state.duplicates_removed, 2)
        self.assertIn("2 duplicate", out["message"])

    def test_remove_duplicates_by_subset(self):
        state = fresh_state()
        TOOLS["remove_duplicates"]["run"](state, {"columns": ["order_id"]})
        self.assertTrue(state.df["order_id"].is_unique)

    def test_fill_missing_strategies(self):
        for strategy, expected in (("mean", lambda s: s.mean()), ("median", lambda s: s.median()),
                                   ("zero", lambda s: 0.0)):
            state = fresh_state()
            want = expected(state.df["amount"])
            TOOLS["fill_missing"]["run"](state, {"strategy": strategy, "columns": ["amount"]})
            self.assertEqual(int(state.df["amount"].isna().sum()), 0, strategy)
            self.assertAlmostEqual(state.df.loc[state.df.order_id == "1006", "amount"].iloc[0], want, msg=strategy)
            self.assertTrue(state.df["region"].isna().any(), "other columns must be untouched")

    def test_fill_missing_unknown_only_touches_text(self):
        state = fresh_state()
        TOOLS["fill_missing"]["run"](state, {"strategy": "unknown"})
        self.assertEqual(state.df.loc[state.df.order_id == "1007", "region"].iloc[0], "Unknown")
        self.assertTrue(state.df["amount"].isna().any())          # numbers left alone
        self.assertTrue(state.df["order_date"].isna().any())      # dates left alone

    def test_fill_missing_drop_rows(self):
        state = fresh_state()
        TOOLS["fill_missing"]["run"](state, {"strategy": "drop_rows", "columns": ["amount"]})
        self.assertEqual(int(state.df["amount"].isna().sum()), 0)
        self.assertEqual(len(state.df), 11)                       # 12 rows minus the one blank amount

    def test_sales_summary_by_category_matches_pandas(self):
        state = fresh_state()
        TOOLS["clean_all"]["run"](state, {})
        TOOLS["sales_summary"]["run"](state, {"group_by": "category", "measure": "amount"})
        summary = state.summaries[0]
        expected = state.df.groupby("category")["amount"].sum().sort_values(ascending=False)
        self.assertEqual([r[0] for r in summary["rows"]], list(expected.index))
        for row, value in zip(summary["rows"], expected):
            self.assertAlmostEqual(row[1], value)
        self.assertAlmostEqual(summary["total"][1], state.df["amount"].sum())
        self.assertIsNone(summary["other"])
        self.assertAlmostEqual(sum(r[3] for r in summary["rows"]), 1.0)

    def test_sales_summary_top_n_adds_other_row(self):
        state = fresh_state()
        TOOLS["clean_all"]["run"](state, {})
        TOOLS["sales_summary"]["run"](state, {"group_by": "category", "measure": "amount", "top_n": 1})
        summary = state.summaries[0]
        self.assertEqual(len(summary["rows"]), 1)
        self.assertEqual(summary["rows"][0][0], "Electronics")
        self.assertAlmostEqual(summary["other"][1], summary["total"][1] - summary["rows"][0][1])
        self.assertEqual(summary["other"][2], summary["total"][2] - summary["rows"][0][2])

    def test_sales_summary_monthly(self):
        state = fresh_state()
        TOOLS["clean_all"]["run"](state, {})
        TOOLS["sales_summary"]["run"](state, {"group_by": "order_date", "measure": "amount"})
        s = state.summaries[0]
        self.assertEqual(s["period"], "month")
        self.assertEqual([r[0] for r in s["rows"]], ["Jan 2024"])
        self.assertEqual(s["other"][2], 2)                        # the two rows with no date
        self.assertAlmostEqual(s["rows"][0][1] + s["other"][1], s["total"][1])

    def test_summary_groups_ignore_case_like_excel(self):
        raw = pd.DataFrame({"region": ["Delhi", "Delhi", "delhi", "Pune", "pune "], "amount": [100, 50, 25, 10, 5]})
        state = WorkState.from_raw(raw)
        TOOLS["sales_summary"]["run"](state, {"group_by": "region", "measure": "amount"})
        rows = state.summaries[0]["rows"]
        # one group per place; shown with its most common spelling
        self.assertEqual([(r[0], r[1], r[2]) for r in rows], [("Delhi", 175.0, 3), ("Pune", 15.0, 2)])
        self.assertAlmostEqual(sum(r[3] for r in rows), 1.0)

    def test_spelling_tie_is_broken_deterministically(self):
        raw = pd.DataFrame({"region": ["Delhi", "delhi", "DELHI", "Pune"], "amount": [1, 1, 1, 1]})
        for _ in range(3):
            state = WorkState.from_raw(raw)
            TOOLS["sales_summary"]["run"](state, {"group_by": "region", "measure": "amount"})
            self.assertEqual(state.summaries[0]["rows"][0][0], "DELHI")     # alphabetical first

    def test_sales_summary_automatic_choices(self):
        state = fresh_state()
        TOOLS["clean_all"]["run"](state, {})
        TOOLS["sales_summary"]["run"](state, {})
        s = state.summaries[0]
        self.assertEqual((s["measure"], s["group"]), ("amount", "category"))

    def test_sales_summary_overall_when_no_group_column(self):
        raw = pd.DataFrame({"amount": [10, 20, 30]})
        state = WorkState.from_raw(raw)
        TOOLS["sales_summary"]["run"](state, {})
        s = state.summaries[0]
        self.assertEqual(s["kind"], "overall")
        self.assertEqual(dict((r[0], r[1]) for r in s["rows"])["Total"], 60.0)

    def test_sales_summary_without_numbers_fails_cleanly(self):
        state = WorkState.from_raw(pd.DataFrame({"city": ["a", "b"]}))
        with self.assertRaises(tools.ToolError):
            TOOLS["sales_summary"]["run"](state, {})

    def test_registry_is_the_allowlist(self):
        self.assertEqual(set(ALLOWED_TOOLS), {"clean_all", "standardise_text", "remove_duplicates",
                                              "fill_missing", "sales_summary"})


# =========================================================================== #
class ValidatorTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.schema = fresh_state().schema()

    def check(self, tool, args=None, **extra):
        op = {"tool": tool}
        if args is not None:
            op["args"] = args
        op.update(extra)
        result = validate_plan({"summary": "s", "operations": [op]}, self.schema)
        return result["operations"][0]

    def assertApproved(self, tool, args=None):
        op = self.check(tool, args)
        self.assertEqual(op["status"], "approved", op["message"])
        return op

    def assertRejected(self, tool, args=None, contains=""):
        op = self.check(tool, args)
        self.assertEqual(op["status"], "rejected")
        self.assertIn(contains.lower(), op["message"].lower())
        return op

    # ---- the allowlist -------------------------------------------------------
    def test_dangerous_or_unknown_tools_are_rejected(self):
        for name in ("run_python", "os.system", "delete_file", "exec", "drop_table", "__import__('os')", "", "clean_all; rm -rf /"):
            self.assertRejected(name, {}, "not an approved tool")

    def test_tool_name_is_normalised(self):
        self.assertEqual(self.assertApproved("  Remove_Duplicates ", {})["tool"], "remove_duplicates")

    def test_all_allowlisted_tools_accept_empty_args(self):
        for name in ALLOWED_TOOLS:
            self.assertApproved(name, {})
            self.assertApproved(name)                              # args omitted entirely

    def test_unexpected_arguments_rejected(self):
        self.assertRejected("clean_all", {"code": "import os"}, "unexpected argument")
        self.assertRejected("remove_duplicates", {"columns": ["region"], "path": "/etc/passwd"}, "unexpected argument")

    def test_arguments_must_be_an_object(self):
        self.assertRejected("clean_all", "rm -rf /", "must be a json object")
        self.assertRejected("clean_all", ["a"], "must be a json object")

    # ---- columns -------------------------------------------------------------
    def test_columns_resolved_case_insensitively(self):
        op = self.assertApproved("remove_duplicates", {"columns": ["Order ID", "REGION"]})
        self.assertEqual(op["args"]["columns"], ["order_id", "region"])

    def test_single_string_column_is_accepted(self):
        self.assertEqual(self.assertApproved("remove_duplicates", {"columns": "region"})["args"], {"columns": ["region"]})

    def test_missing_column_rejected_with_help(self):
        op = self.assertRejected("remove_duplicates", {"columns": ["nonexistent"]}, "does not exist")
        self.assertIn("region", op["message"])

    def test_injection_style_column_names_rejected(self):
        for bad in ("region; DROP TABLE users", "../../etc/passwd", "__class__", "region' OR '1'='1"):
            self.assertRejected("remove_duplicates", {"columns": [bad]}, "does not exist")

    def test_bad_column_list_shapes(self):
        self.assertRejected("remove_duplicates", {"columns": []}, "non-empty")
        self.assertRejected("remove_duplicates", {"columns": {"a": 1}}, "non-empty")
        self.assertRejected("remove_duplicates", {"columns": [5]}, "does not exist")
        self.assertRejected("remove_duplicates", {"columns": ["region"] * 3 + ["x"] * 60}, "too many")

    def test_standardise_text_needs_text_columns(self):
        self.assertApproved("standardise_text", {"columns": ["customer_name"]})
        self.assertRejected("standardise_text", {"columns": ["amount"]}, "needs text")

    # ---- fill_missing --------------------------------------------------------
    def test_fill_missing_strategies(self):
        for s in ("auto", "median", "mean", "zero", "unknown", "drop_rows", "MEDIAN"):
            self.assertApproved("fill_missing", {"strategy": s})
        self.assertRejected("fill_missing", {"strategy": "delete_everything"}, "unknown strategy")
        self.assertRejected("fill_missing", {"strategy": "median", "columns": ["region"]}, "needs number")
        self.assertRejected("fill_missing", {"strategy": "unknown", "columns": ["amount"]}, "needs text")
        self.assertApproved("fill_missing", {"strategy": "median", "columns": ["amount", "quantity"]})
        self.assertApproved("fill_missing", {"strategy": "drop_rows", "columns": ["email"]})

    # ---- sales_summary -------------------------------------------------------
    def test_sales_summary_arguments(self):
        op = self.assertApproved("sales_summary", {"group_by": "Category", "measure": "Amount", "top_n": "3"})
        self.assertEqual(op["args"], {"group_by": "category", "measure": "amount", "top_n": 3})
        self.assertApproved("sales_summary", {"group_by": "order_date"})
        self.assertRejected("sales_summary", {"group_by": "amount"}, "cannot group by")
        self.assertRejected("sales_summary", {"group_by": "order_id"}, "cannot group by")
        self.assertRejected("sales_summary", {"measure": "region"}, "not a number")
        self.assertRejected("sales_summary", {"measure": "nope"}, "does not exist")
        self.assertRejected("sales_summary", {"group_by": "order_date", "top_n": 3}, "only works")

    def test_top_n_values(self):
        for bad in (0, 51, -1, "abc", True, 2.5, None, [3]):
            self.assertRejected("sales_summary", {"group_by": "region", "top_n": bad}, "whole number")
        for good, expected in ((1, 1), (50, 50), (3.0, 3)):
            self.assertEqual(self.assertApproved("sales_summary", {"group_by": "region", "top_n": good})["args"]["top_n"], expected)

    def test_sales_summary_rejected_when_file_has_no_numbers(self):
        schema = {"rows": 2, "columns": [{"name": "city", "type": "text"}]}
        result = validate_plan({"operations": [{"tool": "sales_summary", "args": {}}]}, schema)
        self.assertEqual(result["operations"][0]["status"], "rejected")

    # ---- whole-plan shape ----------------------------------------------------
    def test_malformed_plans(self):
        for bad in (None, "text", 5, [], {"summary": "x"}, {"operations": "clean_all"}, {"operations": None}):
            result = validate_plan(bad, self.schema)
            self.assertFalse(result["ok"], bad)
            self.assertTrue(result["error"])
            self.assertEqual(result["operations"], [])

    def test_empty_operations_is_a_valid_plan(self):
        result = validate_plan({"summary": "nothing", "operations": [], "unsupported": "Cannot do that"}, self.schema)
        self.assertTrue(result["ok"])
        self.assertEqual(result["operations"], [])
        self.assertEqual(result["unsupported"], "Cannot do that")

    def test_bad_steps_inside_a_plan(self):
        plan = {"operations": ["clean_all", 5, None, {"args": {}}, {"tool": ["clean_all"]}]}
        result = validate_plan(plan, self.schema)
        self.assertTrue(result["ok"])
        self.assertTrue(all(o["status"] == "rejected" for o in result["operations"]))

    def test_operation_limit(self):
        plan = {"operations": [{"tool": "clean_all"}] * (config.MAX_PLAN_OPERATIONS + 1)}
        statuses = [o["status"] for o in validate_plan(plan, self.schema)["operations"]]
        self.assertEqual(statuses.count("approved"), config.MAX_PLAN_OPERATIONS)
        self.assertEqual(statuses[-1], "rejected")

    def test_mixed_plan_reports_each_step(self):
        plan = {"operations": [{"tool": "clean_all"}, {"tool": "run_python", "args": {"code": "x"}},
                               {"tool": "sales_summary", "args": {"group_by": "category"}}]}
        statuses = [o["status"] for o in validate_plan(plan, self.schema)["operations"]]
        self.assertEqual(statuses, ["approved", "rejected", "approved"])

    def test_very_long_strings_are_truncated(self):
        result = validate_plan({"summary": "x" * 5000, "unsupported": "y" * 5000,
                                "operations": [{"tool": "z" * 5000}]}, self.schema)
        self.assertLessEqual(len(result["summary"]), 300)
        self.assertLessEqual(len(result["unsupported"]), 300)
        self.assertLessEqual(len(result["operations"][0]["tool"]), 60)


# =========================================================================== #
class MockPlannerTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.schema = fresh_state().schema()

    def ops(self, text):
        plan = MockPlanner().plan(text, self.schema)
        validated = validate_plan(plan, self.schema)
        self.assertTrue(all(o["status"] == "approved" for o in validated["operations"]),
                        [(o["tool"], o["message"]) for o in validated["operations"]])
        return [(o["tool"], o["args"]) for o in validated["operations"]]

    def test_clean(self):
        self.assertEqual(self.ops("Clean the data"), [("clean_all", {})])

    def test_duplicates(self):
        self.assertEqual(self.ops("Remove duplicates"), [("remove_duplicates", {})])
        self.assertEqual(self.ops("remove duplicates by order id"), [("remove_duplicates", {"columns": ["order_id"]})])

    def test_dedupe_does_not_trigger_a_summary(self):
        self.assertEqual(self.ops("Remove duplicates from the sales file"), [("remove_duplicates", {})])
        self.assertEqual(self.ops("remove duplicates by customer name"),
                         [("remove_duplicates", {"columns": ["customer_name"]})])

    def test_missing_values(self):
        self.assertEqual(self.ops("fill missing values with the median"), [("fill_missing", {"strategy": "median"})])
        self.assertEqual(self.ops("fill the blanks with the average"), [("fill_missing", {"strategy": "mean"})])
        self.assertEqual(self.ops("Fill missing amount with zero"),
                         [("fill_missing", {"strategy": "zero", "columns": ["amount"]})])
        self.assertEqual(self.ops("handle missing values"), [("fill_missing", {})])
        self.assertEqual(self.ops("drop rows with missing values"), [("fill_missing", {"strategy": "drop_rows"})])

    def test_summaries(self):
        self.assertEqual(self.ops("show total amount by category"),
                         [("sales_summary", {"measure": "amount", "group_by": "category"})])
        self.assertEqual(self.ops("Sales summary by month"), [("sales_summary", {"group_by": "order_date"})])
        self.assertEqual(self.ops("sales summary"), [("sales_summary", {})])
        self.assertEqual(self.ops("Show total amount by region and category, top 3"),
                         [("sales_summary", {"measure": "amount", "group_by": "region", "top_n": 3}),
                          ("sales_summary", {"measure": "amount", "group_by": "category", "top_n": 3})])

    def test_combined_instruction_orders_steps_sensibly(self):
        self.assertEqual([t for t, _ in self.ops("show amount by region, then remove duplicates and clean the data")],
                         ["standardise_text", "remove_duplicates", "fill_missing", "sales_summary"])

    def test_explicit_fill_strategy_beats_clean_all(self):
        got = self.ops("Clean the data, fill missing values with zero and show sales by region")
        self.assertEqual([t for t, _ in got], ["standardise_text", "remove_duplicates", "fill_missing", "sales_summary"])
        self.assertEqual(got[2][1], {"strategy": "zero"})

    def test_unmatched_and_unsupported(self):
        plan = MockPlanner().plan("make me a sandwich", self.schema)
        self.assertEqual(plan["operations"], [])
        self.assertIn("could not match", plan["unsupported"].lower())
        plan = MockPlanner().plan("clean the data and email it to my boss", self.schema)
        self.assertEqual([o["tool"] for o in plan["operations"]], ["clean_all"])
        self.assertIn("email", plan["unsupported"])

    def test_empty_rows_note(self):
        plan = MockPlanner().plan("remove empty rows", self.schema)
        self.assertEqual(plan["operations"], [])
        self.assertIn("automatically", plan["unsupported"])

    def test_monthly_without_date_column(self):
        schema = {"rows": 3, "columns": [{"name": "amount", "type": "number"}, {"name": "city", "type": "text"}]}
        plan = MockPlanner().plan("sales summary by month", schema)
        self.assertIn("date column", plan["unsupported"])


# =========================================================================== #
@unittest.skipUnless(HAVE_SDK, "anthropic package not installed")
class ClaudePlannerTests(unittest.TestCase):
    PLAN = {"summary": "Remove duplicates then summarise.",
            "operations": [{"tool": "remove_duplicates", "args": {}, "reason": "asked"},
                           {"tool": "sales_summary", "args": {"group_by": "region", "measure": "amount"}}]}

    def setUp(self):
        patcher = patch.dict(os.environ, {"ANTHROPIC_API_KEY": FAKE_KEY, "NEXORA_FORCE_MOCK": ""})
        patcher.start()
        self.addCleanup(patcher.stop)
        self.schema = fresh_state().schema()

    def run_plan(self, client, text="remove duplicates and show amount by region"):
        return plan_instruction(text, self.schema, client=client)

    def test_successful_plan_and_request_shape(self):
        seen = {}

        def handler(request):
            seen["url"] = str(request.url)
            seen["headers"] = dict(request.headers)
            seen["body"] = json.loads(request.content)
            return http.Response(200, json=tool_use_response(self.PLAN))

        out = self.run_plan(make_client(handler))
        self.assertEqual(out["mode"], "claude")
        self.assertIsNone(out["warning"])
        self.assertEqual(out["model"], config.DEFAULT_MODEL)
        self.assertEqual(out["plan"], self.PLAN)

        body = seen["body"]
        self.assertTrue(seen["url"].endswith("/v1/messages"))
        # newer SDKs send "Authorization: Bearer <key>", older ones "x-api-key"; either is fine
        auth = seen["headers"].get("x-api-key") or seen["headers"].get("authorization", "")
        self.assertIn(FAKE_KEY, auth)
        self.assertEqual(body["model"], config.DEFAULT_MODEL)
        self.assertEqual(body["tool_choice"], {"type": "tool", "name": "submit_plan"})
        tool = body["tools"][0]
        self.assertEqual(tool["name"], "submit_plan")
        self.assertEqual(tool["input_schema"]["properties"]["operations"]["items"]["properties"]["tool"]["enum"],
                         list(ALLOWED_TOOLS))
        for name in ALLOWED_TOOLS:
            self.assertIn(name, body["system"])

    def test_only_column_names_and_types_are_sent_never_cell_values(self):
        seen = {}

        def handler(request):
            seen["raw"] = request.content.decode()
            return http.Response(200, json=tool_use_response(self.PLAN))

        self.run_plan(make_client(handler))
        raw = seen["raw"]
        for column in ("order_id", "customer_name", "amount", "region"):
            self.assertIn(column, raw)
        for value in ("Ravi", "ravi", "Anita", "anita@mail.com", "1,200", "2,400", "Chennai", "Mumbai", "Delhi"):
            self.assertNotIn(value, raw, f"cell value {value!r} leaked into the API request")

    def test_model_can_be_changed_with_env_var(self):
        seen = {}

        def handler(request):
            seen["model"] = json.loads(request.content)["model"]
            return http.Response(200, json=tool_use_response(self.PLAN))

        with patch.dict(os.environ, {"NEXORA_MODEL": "claude-sonnet-5-5"}):
            out = self.run_plan(make_client(handler))
        self.assertEqual(seen["model"], "claude-sonnet-5-5")
        self.assertEqual(out["model"], "claude-sonnet-5-5")

    def test_api_errors_fall_back_to_mock_with_a_safe_message(self):
        cases = {401: "rejected the api key", 403: "rejected the api key", 429: "rate limit",
                 404: "could not find the model", 500: "http 500"}
        for status, expected in cases.items():
            client = client_returning({"type": "error", "error": {"type": "api_error", "message": f"secret detail {FAKE_KEY}"}}, status)
            out = self.run_plan(client)
            self.assertEqual(out["mode"], "mock", status)
            self.assertIn(expected, out["warning"].lower(), status)
            self.assertIn("mock planner was used", out["warning"].lower())
            self.assertNotIn(FAKE_KEY, out["warning"])
            self.assertNotIn("secret detail", out["warning"])
            self.assertTrue(out["plan"]["operations"], "fallback planner should still produce a plan")

    def test_network_problems_fall_back(self):
        def timeout(request):
            raise http.ReadTimeout("slow", request=request)

        def offline(request):
            raise http.ConnectError("no network", request=request)

        self.assertIn("too long", self.run_plan(make_client(timeout))["warning"].lower())
        self.assertIn("network", self.run_plan(make_client(offline))["warning"].lower())

    def test_json_in_plain_text_is_accepted(self):
        text = "Here is the plan:\n```json\n" + json.dumps(self.PLAN) + "\n```"
        out = self.run_plan(client_returning(text_response(text)))
        self.assertEqual(out["mode"], "claude")
        self.assertEqual(out["plan"], self.PLAN)

    def test_unusable_answers_fall_back(self):
        for payload in (text_response("Sorry, I cannot help."), text_response("{not json"),
                        tool_use_response(self.PLAN, stop_reason="max_tokens"),
                        {**text_response(""), "content": []}):
            out = self.run_plan(client_returning(payload))
            self.assertEqual(out["mode"], "mock")
            self.assertTrue(out["warning"])

    def test_force_mock_wins_over_a_key(self):
        def handler(request):
            self.fail("the API must not be called in forced mock mode")

        with patch.dict(os.environ, FORCE_MOCK):
            out = self.run_plan(make_client(handler))
        self.assertEqual(out["mode"], "mock")

    def test_prompt_contents(self):
        system = build_system_prompt()
        self.assertIn("Never invent tools", system)
        message = build_user_message("do things", self.schema)
        self.assertIn("order_id (id)", message)
        self.assertIn("do things", message)

    def test_agent_blocks_a_malicious_plan_from_claude(self):
        evil = {"summary": "pwn", "operations": [
            {"tool": "run_python", "args": {"code": "import os; os.system('calc')"}},
            {"tool": "delete_file", "args": {"path": "C:/Windows"}},
            {"tool": "remove_duplicates", "args": {"columns": ["x'; DROP TABLE y;--"]}}]}
        with tempfile.TemporaryDirectory() as tmp:
            result = run_agent(SAMPLE, "anything", tmp, client=client_returning(tool_use_response(evil)))
            self.assertEqual(result["status"], "no_plan")
            self.assertEqual([o["status"] for o in result["plan"]["operations"]], ["rejected"] * 3)
            self.assertIsNone(result["output_file"])
            self.assertEqual(list(Path(tmp).iterdir()), [])
            self.assertEqual([s["tool"] for s in result["execution"]], ["load_and_prepare"])


# =========================================================================== #
@patch.dict(os.environ, FORCE_MOCK)
class AgentRunTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)

    def run_it(self, text, path=SAMPLE, **kw):
        return run_agent(path, text, self.tmp.name, **kw)

    def test_full_success_run(self):
        r = self.run_it("Clean the data and show total amount by category and by month")
        self.assertEqual(r["status"], "success")
        self.assertEqual([e["tool"] for e in r["execution"]],
                         ["load_and_prepare", "clean_all", "sales_summary", "sales_summary", "export_workbook"])
        self.assertTrue(all(e["status"] == "success" for e in r["execution"]))
        self.assertTrue(all("duration_ms" in e for e in r["execution"]))
        self.assertEqual(r["stats"]["rows_out"], 10)
        self.assertEqual(len(r["summaries"]), 2)
        self.assertEqual(r["planner"]["mode"], "mock")
        self.assertTrue((Path(self.tmp.name) / r["output_file"]).exists())
        json.dumps(r)                                              # must be JSON-serialisable for Flask

    def test_clean_only_matches_phase1_numbers(self):
        agent = self.run_it("clean the data")
        phase1 = clean_and_report(SAMPLE, self.tmp.name)
        self.assertEqual(agent["stats"], phase1["stats"])
        self.assertEqual(agent["log"], phase1["log"])

    def test_workbook_contents(self):
        r = self.run_it("remove duplicates and show total amount by category")
        wb = openpyxl.load_workbook(Path(self.tmp.name) / r["output_file"])
        self.assertEqual(wb.sheetnames, ["Report", "Sales Summary", "Cleaned Data", "Cleaning Log", "Agent Run"])
        formulas = [c.value for row in wb["Sales Summary"].iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("=")]
        self.assertTrue(any("SUMIFS" in f for f in formulas))
        self.assertEqual(len(wb["Sales Summary"]._charts), 1)
        run_rows = [[c.value for c in row] for row in wb["Agent Run"].iter_rows()]
        flat = " ".join(str(v) for row in run_rows for v in row if v is not None)
        self.assertIn("remove duplicates and show total amount by category", flat)
        self.assertIn("remove_duplicates", flat)
        self.assertIn("approved", flat)

    def test_only_what_was_asked_is_done(self):
        r = self.run_it("remove duplicates")
        # Only the exact duplicate goes: 'Ravi' vs ' ravi ' differ until text is standardised,
        # and the user did not ask for that.
        self.assertEqual(r["stats"]["duplicates_removed"], 1)
        self.assertEqual([e["tool"] for e in r["execution"]], ["load_and_prepare", "remove_duplicates", "export_workbook"])
        self.assertEqual(r["stats"]["missing_filled"], 0)          # blanks were NOT filled
        self.assertEqual(r["summaries"], [])
        wb = openpyxl.load_workbook(Path(self.tmp.name) / r["output_file"])
        self.assertNotIn("Sales Summary", wb.sheetnames)

    def test_no_plan_creates_nothing(self):
        r = self.run_it("make me a sandwich")
        self.assertEqual(r["status"], "no_plan")
        self.assertIsNone(r["output_file"])
        self.assertEqual(list(Path(self.tmp.name).iterdir()), [])
        self.assertTrue(r["plan"]["unsupported"])

    @unittest.skipUnless(HAVE_SDK, "anthropic package not installed")
    def test_partial_run_when_one_step_is_rejected(self):
        plan = {"summary": "x", "operations": [
            {"tool": "remove_duplicates"},
            {"tool": "sales_summary", "args": {"group_by": "area"}}]}       # 'area' does not exist
        with patch.dict(os.environ, {"ANTHROPIC_API_KEY": FAKE_KEY, "NEXORA_FORCE_MOCK": ""}):
            r = self.run_it("x", client=client_returning(tool_use_response(plan)))
        self.assertEqual(r["status"], "partial")
        self.assertEqual([o["status"] for o in r["plan"]["operations"]], ["approved", "rejected"])
        self.assertIn("does not exist", r["plan"]["operations"][1]["message"])
        self.assertTrue(r["output_file"])
        self.assertEqual(r["planner"]["mode"], "claude")

    def test_failing_tool_is_rolled_back_and_reported(self):
        def boom(state, args):
            state.df = state.df.iloc[0:0]                   # damage the table first...
            state.log.append({"step": "half-done", "detail": "x", "count": 1})
            raise RuntimeError("bug")                       # ...then crash

        original = TOOLS["remove_duplicates"]["run"]
        TOOLS["remove_duplicates"]["run"] = boom
        try:
            r = self.run_it("remove duplicates and show total amount by category")
        finally:
            TOOLS["remove_duplicates"]["run"] = original
        self.assertEqual(r["status"], "partial")
        failed = [e for e in r["execution"] if e["status"] == "failed"]
        self.assertEqual(len(failed), 1)
        self.assertNotIn("bug", failed[0]["message"])             # internal detail not exposed
        self.assertEqual(r["stats"]["rows_out"], 12)              # table restored
        self.assertNotIn("half-done", [i["step"] for i in r["log"]])
        self.assertEqual(len(r["summaries"]), 1)                   # later steps still ran

    def test_all_steps_failing_gives_failed_and_no_file(self):
        original = TOOLS["clean_all"]["run"]
        TOOLS["clean_all"]["run"] = lambda s, a: (_ for _ in ()).throw(tools.ToolError("nope"))
        try:
            r = self.run_it("clean the data")
        finally:
            TOOLS["clean_all"]["run"] = original
        self.assertEqual(r["status"], "failed")
        self.assertIsNone(r["output_file"])
        self.assertEqual(r["execution"][-1]["message"], "nope")

    def test_summary_step_error_is_friendly(self):
        csv = Path(self.tmp.name) / "no_numbers.csv"
        csv.write_text("city,name\nchennai,anu\ndelhi,ravi\n", encoding="utf-8")
        r = self.run_it("sales summary", path=csv)
        self.assertIn(r["plan"]["operations"][0]["status"], ("rejected",))
        self.assertEqual(r["status"], "no_plan")

    def test_formulas_in_file_cells_stay_plain_text(self):
        csv = Path(self.tmp.name) / "evil.csv"
        csv.write_text('name,amount,city\n"=HYPERLINK(""http://evil.test"",""click"")",10,=1+1\nanu,20,pune\nanu,30,pune\n',
                       encoding="utf-8")
        r = self.run_it("show total amount by city", path=csv)
        wb = openpyxl.load_workbook(Path(self.tmp.name) / r["output_file"])
        found = []
        for ws in wb:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and "HYPERLINK" in c.value or c.value == "=1+1":
                        found.append((ws.title, c.coordinate, c.data_type))
        self.assertTrue(found)
        self.assertTrue(all(t == "s" for _, _, t in found), found)

    def _tricky_workbook(self):
        csv = Path(self.tmp.name) / "tricky.csv"
        csv.write_text("region,amount\nDelhi,100\ndelhi,50\nA*B,10\nA-B,20\n<5 yrs,7\nWhat?,3\nPlain,5\n", encoding="utf-8")
        r = self.run_it("show total amount by region", path=csv)
        return Path(self.tmp.name) / r["output_file"]

    def test_group_labels_are_unique_and_criteria_are_escaped(self):
        wb = openpyxl.load_workbook(self._tricky_workbook())
        for name in ("Sales Summary", "Report"):
            ws = wb[name]
            labels = [row[0].value for row in ws.iter_rows(min_row=1)
                      if row[1].value and str(row[1].value).startswith("=SUMIFS")]
            self.assertTrue(labels, name)
            self.assertEqual(len(labels), len({str(x).casefold() for x in labels}), f"{name}: duplicate labels")
            for row in ws.iter_rows(min_row=1):
                if row[1].value and str(row[1].value).startswith("=SUMIFS"):
                    self.assertIn('SUBSTITUTE(', row[1].value)       # wildcards / operators escaped

    @unittest.skipUnless(shutil.which("soffice"), "LibreOffice not installed")
    def test_excel_formulas_agree_with_pandas_after_recalculation(self):
        path = self._tricky_workbook()
        outdir = Path(self.tmp.name) / "recalc"
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", str(outdir), str(path)],
                       check=True, capture_output=True, timeout=120)
        wb = openpyxl.load_workbook(outdir / path.name, data_only=True)
        for name in ("Sales Summary", "Report"):
            table = {row[0]: row for row in wb[name].iter_rows(values_only=True)
                     if row[0] in ("Delhi", "A-B", "A*B", "<5 yrs", "Plain", "What?")}
            self.assertEqual({k: v[1] for k, v in table.items()},
                             {"Delhi": 150, "A-B": 20, "A*B": 10, "<5 yrs": 7, "Plain": 5, "What?": 3}, name)
            self.assertEqual(table["Delhi"][2], 2, name)
            shares = sum(v[3] for v in table.values())
            self.assertAlmostEqual(shares, 1.0, places=6, msg=name)

    def test_instruction_text_starting_with_equals_stays_text_in_the_workbook(self):
        r = self.run_it('=HYPERLINK("http://evil.test","x") remove duplicates')
        wb = openpyxl.load_workbook(Path(self.tmp.name) / r["output_file"])
        cell = wb["Agent Run"]["B3"]
        self.assertTrue(cell.value.startswith("=HYPERLINK"))
        self.assertEqual(cell.data_type, "s")

    def test_phase1_report_also_blocks_formula_injection(self):
        csv = Path(self.tmp.name) / "evil.csv"
        csv.write_text("name,amount\n=2+2,10\nbob,20\n", encoding="utf-8")
        out = clean_and_report(csv, self.tmp.name)
        wb = openpyxl.load_workbook(out["output_path"])
        cell = [c for row in wb["Cleaned Data"].iter_rows() for c in row if c.value == "=2+2"][0]
        self.assertEqual(cell.data_type, "s")


# =========================================================================== #
@patch.dict(os.environ, NO_KEY)
class FlaskAgentTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.base = Path(self.tmp.name)
        self.client = create_app(upload_dir=self.base / "up", output_dir=self.base / "out").test_client()

    def post(self, name=SAMPLE.name, data=None, instruction="clean the data", client=None):
        client = client or self.client
        form = {}
        if data is not None:
            form["file"] = (io.BytesIO(data), name)
        if instruction is not None:
            form["instruction"] = instruction
        return client.post("/api/agent/run", data=form, content_type="multipart/form-data")

    def test_home_page_has_agent_controls(self):
        html = self.client.get("/").get_data(as_text=True)
        self.assertIn('id="instruction"', html)
        self.assertIn("Run AI agent", html)
        self.assertIn("Run automation", html)                       # Phase 1 button still there

    def test_status_in_mock_mode(self):
        body = self.client.get("/api/agent/status").get_json()
        self.assertEqual(body["mode"], "mock")
        self.assertIsNone(body["model"])

    def test_status_with_key_never_leaks_the_key(self):
        with patch.dict(os.environ, {"ANTHROPIC_API_KEY": FAKE_KEY}):
            response = self.client.get("/api/agent/status")
        self.assertEqual(response.get_json()["mode"], "claude")
        self.assertNotIn(FAKE_KEY, response.get_data(as_text=True))
        self.assertEqual(planner_status()["mode"], "mock")          # back to normal outside the patch

    def test_successful_run_and_download(self):
        r = self.post(data=SAMPLE.read_bytes(), instruction="Remove duplicates and show total amount by category")
        body = r.get_json()
        self.assertEqual(r.status_code, 200, body)
        self.assertTrue(body["ok"])
        self.assertEqual(body["status"], "success")
        self.assertEqual(body["planner"]["mode"], "mock")
        self.assertEqual(body["source_name"], "messy_sales.xlsx")
        self.assertTrue(body["output_file"].startswith("messy_sales_agent_"))
        self.assertNotIn("output_path", body)
        self.assertNotIn(str(self.base), json.dumps(body))           # no server paths leak
        download = self.client.get(body["download_url"])
        self.assertEqual(download.status_code, 200)
        download.close()
        self.assertEqual(list((self.base / "up").iterdir()), [])     # upload deleted

    def test_no_plan_has_no_download(self):
        body = self.post(data=SAMPLE.read_bytes(), instruction="make me a sandwich").get_json()
        self.assertTrue(body["ok"])
        self.assertEqual(body["status"], "no_plan")
        self.assertIsNone(body["download_url"])

    def test_input_validation(self):
        cases = [
            (self.post(data=None), "choose a file"),
            (self.post(data=b"x", name="notes.txt"), "only .xlsx and .csv"),
            (self.post(data=SAMPLE.read_bytes(), instruction=None), "describe"),
            (self.post(data=SAMPLE.read_bytes(), instruction="   "), "describe"),
            (self.post(data=SAMPLE.read_bytes(), instruction="x" * (config.MAX_INSTRUCTION_CHARS + 1)), "too long"),
            (self.post(data=b"not excel", name="bad.xlsx"), "could not read"),
        ]
        for response, expected in cases:
            self.assertEqual(response.status_code, 400)
            self.assertIn(expected, response.get_json()["error"].lower())
        self.assertEqual(list((self.base / "up").iterdir()), [])

    def test_instruction_text_is_not_executed_or_echoed_unsafely(self):
        text = "<script>alert(1)</script> remove duplicates; DROP TABLE x"
        body = self.post(data=SAMPLE.read_bytes(), instruction=text).get_json()
        self.assertTrue(body["ok"])                                  # treated as plain text
        self.assertEqual(body["instruction"], text)                  # JSON-escaped by Flask; page uses textContent

    @unittest.skipUnless(HAVE_SDK, "anthropic package not installed")
    def test_run_through_an_injected_claude_client(self):
        plan = {"summary": "Summarise amounts by region.",
                "operations": [{"tool": "sales_summary", "args": {"group_by": "region", "measure": "amount"}}]}
        client = create_app(upload_dir=self.base / "up2", output_dir=self.base / "out2",
                            anthropic_client=client_returning(tool_use_response(plan))).test_client()
        with patch.dict(os.environ, {"ANTHROPIC_API_KEY": FAKE_KEY}):
            body = self.post(data=SAMPLE.read_bytes(), instruction="anything", client=client).get_json()
        self.assertEqual(body["planner"]["mode"], "claude")
        self.assertEqual(body["plan"]["raw"], plan)
        self.assertEqual(body["summaries"][0]["group"], "region")

    def test_phase1_endpoint_still_works_alongside(self):
        r = self.client.post("/api/clean", data={"file": (io.BytesIO(SAMPLE.read_bytes()), "messy_sales.xlsx")},
                             content_type="multipart/form-data")
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.get_json()["stats"]["rows_out"], 10)


if __name__ == "__main__":
    unittest.main()
