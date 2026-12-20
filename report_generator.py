"""
Builds the final Excel workbook with three sheets:

    Report        - data-quality summary, KPI table (live Excel formulas), group summary + chart
    Cleaned Data  - the cleaned table
    Cleaning Log  - every fix that was applied

Totals in the Report sheet are real Excel formulas (SUM, AVERAGE, SUMIFS...), so
they update if someone edits the Cleaned Data sheet.
"""
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "Arial"
NAVY = "1F3A5F"
LIGHT = "EAF0F8"
GREY = "F5F6F8"
thin = Side(style="thin", color="D0D5DD")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

MEASURE_HINTS = ("amount", "revenue", "sales", "total", "price", "cost", "value")
GROUP_HINTS = ("category", "region", "product", "status", "city", "department", "type")


def _font(bold=False, size=10, color="000000"):
    return Font(name=FONT, bold=bold, size=size, color=color)


def _header(cell):
    cell.font = _font(True, 10, "FFFFFF")
    cell.fill = PatternFill("solid", start_color=NAVY)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER


def _title(ws, cell, text):
    ws[cell] = text
    ws[cell].font = _font(True, 12, NAVY)


def _pick(columns, hints):
    """First column whose name contains a hint word (hint order = priority); else first column."""
    for hint in hints:
        for col in columns:
            if hint in col:
                return col
    return columns[0] if columns else None


# --------------------------------------------------------------------------- #
def _keep_as_text(cell):
    """
    openpyxl turns any string starting with '=' into a formula. File contents are untrusted,
    so a cell like =HYPERLINK(...) must stay plain text (this blocks "formula injection").
    """
    if isinstance(cell.value, str) and cell.value.startswith("="):
        cell.data_type = "s"
    return cell


def folded_groups(series):
    """
    Group a text column the way Excel compares text: ignoring case ('Delhi' == 'delhi').
    Returns (folded_keys, spelling) where spelling maps each key to its most common spelling.
    """
    folded = series.map(lambda v: v.casefold() if isinstance(v, str) else v)
    spelling = series.groupby(folded).agg(lambda s: s.mode().iloc[0])
    return folded, spelling


def _criteria(ref):
    """
    Criteria text for SUMIFS/COUNTIF that matches the label in `ref` literally.
    Excel treats * and ? as wildcards, ~ as an escape, and a leading > < = as an operator,
    so a category called 'A*B' or '<5 yrs' would otherwise match the wrong rows.
    """
    escaped = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({ref},"~","~~"),"*","~*"),"?","~?")'
    return f'"="&{escaped}'


def build_report(result, output_path, source_name, summaries=None, agent_run=None):
    df, types, stats = result.df, result.column_types, result.stats
    n = len(df)
    last = n + 1  # last data row in 'Cleaned Data' (row 1 = headers)

    wb = Workbook()
    ws_report = wb.active
    ws_report.title = "Report"
    ws_data = wb.create_sheet("Cleaned Data")
    ws_log = wb.create_sheet("Cleaning Log")

    # ---------------- Cleaned Data ---------------------------------------- #
    cols = list(df.columns)
    col_letter = {c: get_column_letter(i) for i, c in enumerate(cols, start=1)}
    for j, c in enumerate(cols, start=1):
        _header(ws_data.cell(row=1, column=j, value=c))
    for i, row in enumerate(df.itertuples(index=False), start=2):
        for j, (c, value) in enumerate(zip(cols, row), start=1):
            if pd.isna(value):
                value = None
            elif isinstance(value, pd.Timestamp):
                value = value.to_pydatetime()
            cell = _keep_as_text(ws_data.cell(row=i, column=j, value=value))
            cell.font = _font()
            cell.border = BORDER
            if types[c] == "date":
                cell.number_format = "dd-mmm-yyyy"
            elif types[c] == "number":
                cell.number_format = "#,##0.00" if (df[c] % 1 != 0).any() else "#,##0"
    for c in cols:
        longest = max([len(str(c))] + [len(str(v)) for v in df[c].head(200)])
        ws_data.column_dimensions[col_letter[c]].width = min(max(longest + 3, 12), 40)
    ws_data.freeze_panes = "A2"
    ws_data.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{last}"

    def rng(c):  # absolute range of one column in Cleaned Data
        L = col_letter[c]
        return f"'Cleaned Data'!${L}$2:${L}${last}"

    # ---------------- Cleaning Log ---------------------------------------- #
    for j, h in enumerate(["Step", "What was done", "Cells / rows affected"], start=1):
        _header(ws_log.cell(row=1, column=j, value=h))
    for i, item in enumerate(result.log, start=2):
        for j, key in enumerate(["step", "detail", "count"], start=1):
            cell = _keep_as_text(ws_log.cell(row=i, column=j, value=item[key]))
            cell.font = _font()
            cell.border = BORDER
    if not result.log:
        ws_log["A2"] = "No fixes were needed - the file was already clean."
        ws_log["A2"].font = _font()
    ws_log.column_dimensions["A"].width = 34
    ws_log.column_dimensions["B"].width = 56
    ws_log.column_dimensions["C"].width = 22
    ws_log.freeze_panes = "A2"

    # ---------------- Report ---------------------------------------------- #
    ws = ws_report
    ws.sheet_view.showGridLines = False
    ws["A1"] = "NEXORA AI - Data Cleaning Report"
    ws["A1"].font = _font(True, 16, NAVY)
    ws["A2"] = f"Source file: {source_name}   |   Generated: {datetime.now():%d-%b-%Y %H:%M}"
    ws["A2"].font = _font(False, 9, "667085")

    # Section 1 - data quality (numbers recorded by Python while cleaning)
    _title(ws, "A4", "1. Data quality summary")
    quality = [
        ("Rows in original file", stats["rows_in"]),
        ("Rows after cleaning", stats["rows_out"]),
        ("Empty rows removed", stats["empty_rows_removed"]),
        ("Duplicate rows removed", stats["duplicates_removed"]),
        ("Missing values filled", stats["missing_filled"]),
        ("Total fixes applied", stats["fixes_total"]),
    ]
    for i, (label, value) in enumerate(quality, start=5):
        a, b = ws.cell(row=i, column=1, value=label), ws.cell(row=i, column=2, value=value)
        for cell in (a, b):
            cell.font = _font()
            cell.border = BORDER
        a.fill = PatternFill("solid", start_color=LIGHT)
        b.number_format = "#,##0"
    row = 5 + len(quality) + 1

    # Section 2 - KPI table with live formulas
    numeric = [c for c in cols if types[c] == "number"]
    _title(ws, f"A{row}", "2. Key figures (live Excel formulas)")
    row += 1
    if numeric:
        for j, h in enumerate(["Column", "Total", "Average", "Min", "Max", "Count"], start=1):
            _header(ws.cell(row=row, column=j, value=h))
        for c in numeric[:8]:
            row += 1
            ws.cell(row=row, column=1, value=c)
            ws.cell(row=row, column=2, value=f"=SUM({rng(c)})")
            ws.cell(row=row, column=3, value=f"=AVERAGE({rng(c)})")
            ws.cell(row=row, column=4, value=f"=MIN({rng(c)})")
            ws.cell(row=row, column=5, value=f"=MAX({rng(c)})")
            ws.cell(row=row, column=6, value=f"=COUNT({rng(c)})")
            for j in range(1, 7):
                cell = ws.cell(row=row, column=j)
                cell.font = _font()
                cell.border = BORDER
                if 2 <= j <= 5:
                    cell.number_format = "#,##0.00"
                elif j == 6:
                    cell.number_format = "#,##0"
        row += 1
    else:
        ws.cell(row=row, column=1, value="No numeric columns found.").font = _font()
        row += 1

    dates = [c for c in cols if types[c] == "date" and df[c].notna().any()]
    if dates:
        d = dates[0]
        row += 1
        for label, fn in (("Earliest " + d, "MIN"), ("Latest " + d, "MAX")):
            a = ws.cell(row=row, column=1, value=label)
            b = ws.cell(row=row, column=2, value=f"={fn}({rng(d)})")
            a.font, b.font = _font(), _font()
            a.border = b.border = BORDER
            a.fill = PatternFill("solid", start_color=LIGHT)
            b.number_format = "dd-mmm-yyyy"
            row += 1

    # Section 3 - group summary + chart
    text_cols = [c for c in cols if types[c] == "text" and 2 <= df[c].nunique() <= 15
                 and c not in ("email",) and "name" not in c]
    measure_candidates = [c for c in numeric if not any(k in c for k in ("quantity", "qty"))] or numeric
    chart_anchor_row = None
    if text_cols and measure_candidates:
        g = _pick(text_cols, GROUP_HINTS)
        m = _pick(measure_candidates, MEASURE_HINTS)
        row += 1
        _title(ws, f"A{row}", f"3. {m} by {g}")
        row += 1
        for j, h in enumerate([g, f"Total {m}", "Rows", "Share of total"], start=1):
            _header(ws.cell(row=row, column=j, value=h))
        header_row = row
        # sort in Python (biggest first); the numbers themselves stay formulas
        folded, spelling = folded_groups(df[g])
        totals = df.groupby(folded)[m].sum().sort_index().sort_values(ascending=False, kind="stable")
        order = [spelling[k] for k in totals.index]
        first = row + 1
        total_row = first + len(order)
        for value in order:
            row += 1
            _keep_as_text(ws.cell(row=row, column=1, value=value))
            ws.cell(row=row, column=2, value=f"=SUMIFS({rng(m)},{rng(g)},{_criteria(f'A{row}')})")
            ws.cell(row=row, column=3, value=f"=COUNTIF({rng(g)},{_criteria(f'A{row}')})")
            ws.cell(row=row, column=4, value=f"=IF(B${total_row}=0,0,B{row}/B${total_row})")
            for j in range(1, 5):
                cell = ws.cell(row=row, column=j)
                cell.font = _font()
                cell.border = BORDER
            ws.cell(row=row, column=2).number_format = "#,##0.00"
            ws.cell(row=row, column=3).number_format = "#,##0"
            ws.cell(row=row, column=4).number_format = "0.0%"
        row += 1  # total row
        ws.cell(row=row, column=1, value="Total")
        ws.cell(row=row, column=2, value=f"=SUM(B{first}:B{row - 1})")
        ws.cell(row=row, column=3, value=f"=SUM(C{first}:C{row - 1})")
        ws.cell(row=row, column=4, value=f"=SUM(D{first}:D{row - 1})")
        for j in range(1, 5):
            cell = ws.cell(row=row, column=j)
            cell.font = _font(True)
            cell.border = BORDER
            cell.fill = PatternFill("solid", start_color=GREY)
        ws.cell(row=row, column=2).number_format = "#,##0.00"
        ws.cell(row=row, column=3).number_format = "#,##0"
        ws.cell(row=row, column=4).number_format = "0.0%"

        chart = BarChart()
        chart.type = "col"
        chart.title = f"{m} by {g}"
        chart.y_axis.title = m
        chart.x_axis.title = g
        chart.add_data(Reference(ws, min_col=2, min_row=header_row, max_row=total_row - 1), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=first, max_row=total_row - 1))
        chart.legend = None
        chart.roundedCorners = False
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.title.overlay = False
        chart.x_axis.title.overlay = False
        chart.y_axis.title.overlay = False
        chart.height, chart.width = 8, 14
        ws.add_chart(chart, "H4")
        row += 1

    ws.cell(row=row + 1, column=1,
            value="Notes: section 1 counts were recorded by Python during cleaning; "
                  "sections 2-3 are Excel formulas reading the 'Cleaned Data' sheet. "
                  "Blank dates are left blank on purpose.").font = _font(False, 9, "667085")

    ws.column_dimensions["A"].width = 30
    for L in "BCDEF":
        ws.column_dimensions[L].width = 16
    if summaries:
        _write_summaries(wb, summaries, rng)
    if agent_run:
        _write_agent_run(wb, agent_run)
    wb.save(output_path)
    return output_path


# --------------------------------------------------------------------------- #
# Phase 2: sheets written only when the AI agent produced them
# --------------------------------------------------------------------------- #
def _write_summaries(wb, summaries, rng):
    """'Sales Summary' sheet: one formula-driven table + bar chart per sales_summary step."""
    ws = wb.create_sheet("Sales Summary", 1)
    ws.sheet_view.showGridLines = False
    ws["A1"] = "Sales summaries"
    ws["A1"].font = _font(True, 16, NAVY)
    ws["A2"] = "Every figure is an Excel formula reading the 'Cleaned Data' sheet."
    ws["A2"].font = _font(False, 9, "667085")
    row = 4
    for summary in summaries:
        row = _write_one_summary(ws, summary, rng, row)
    ws.column_dimensions["A"].width = 26
    for letter in "BCD":
        ws.column_dimensions[letter].width = 18


def _style_row(ws, row, first_col, last_col, bold=False, fill=None):
    for j in range(first_col, last_col + 1):
        cell = ws.cell(row=row, column=j)
        cell.font = _font(bold)
        cell.border = BORDER
        if fill:
            cell.fill = PatternFill("solid", start_color=fill)


def _write_one_summary(ws, summary, rng, row):
    _title(ws, f"A{row}", summary["title"])
    row += 1
    start = row
    measure = summary["measure"]

    if summary["kind"] == "overall":
        for j, h in enumerate(summary["headers"], start=1):
            _header(ws.cell(row=row, column=j, value=h))
        formulas = [("Total", "SUM"), ("Average", "AVERAGE"), ("Minimum", "MIN"),
                    ("Maximum", "MAX"), ("Rows", "COUNT")]
        for label, fn in formulas:
            row += 1
            ws.cell(row=row, column=1, value=label)
            ws.cell(row=row, column=2, value=f"={fn}({rng(measure)})").number_format = "#,##0.00"
            _style_row(ws, row, 1, 2)
        for note in summary["notes"]:
            row += 1
            ws.cell(row=row, column=1, value=note).font = _font(False, 9, "667085")
        return row + 2

    group, monthly = summary["group"], summary["period"] == "month"
    for j, h in enumerate(summary["headers"], start=1):
        _header(ws.cell(row=row, column=j, value=h))
    header_row = row
    first = row + 1
    n = len(summary["keys"])
    last = first + n - 1
    has_other = summary["other"] is not None
    other_row = last + 1 if has_other else None
    total_row = (other_row or last) + 1

    for i, key in enumerate(summary["keys"]):
        row = first + i
        label = ws.cell(row=row, column=1, value=key)
        if monthly:
            label.number_format = "mmm yyyy"
            ws.cell(row=row, column=2, value=f'=SUMIFS({rng(measure)},{rng(group)},">="&A{row},{rng(group)},"<"&EDATE(A{row},1))')
            ws.cell(row=row, column=3, value=f'=COUNTIFS({rng(group)},">="&A{row},{rng(group)},"<"&EDATE(A{row},1))')
        else:
            _keep_as_text(label)
            ws.cell(row=row, column=2, value=f"=SUMIFS({rng(measure)},{rng(group)},{_criteria(f'A{row}')})")
            ws.cell(row=row, column=3, value=f"=COUNTIF({rng(group)},{_criteria(f'A{row}')})")
        ws.cell(row=row, column=4, value=f"=IF(B${total_row}=0,0,B{row}/B${total_row})")
        _style_row(ws, row, 1, 4)

    if has_other:   # rows not shown above (blank group, or outside the top N)
        ws.cell(row=other_row, column=1, value=summary["other"][0])
        ws.cell(row=other_row, column=2, value=f"=B{total_row}-SUM(B{first}:B{last})")
        ws.cell(row=other_row, column=3, value=f"=C{total_row}-SUM(C{first}:C{last})")
        ws.cell(row=other_row, column=4, value=f"=IF(B${total_row}=0,0,B{other_row}/B${total_row})")
        _style_row(ws, other_row, 1, 4)

    ws.cell(row=total_row, column=1, value="Grand total")
    ws.cell(row=total_row, column=2, value=f"=SUM({rng(measure)})")
    ws.cell(row=total_row, column=3, value=f"=ROWS({rng(measure)})")
    ws.cell(row=total_row, column=4, value=f"=SUM(D{first}:D{other_row or last})")
    _style_row(ws, total_row, 1, 4, bold=True, fill=GREY)

    for r in range(first, total_row + 1):
        ws.cell(row=r, column=2).number_format = "#,##0.00"
        ws.cell(row=r, column=3).number_format = "#,##0"
        ws.cell(row=r, column=4).number_format = "0.0%"

    note_row = total_row
    for note in summary["notes"]:
        note_row += 1
        ws.cell(row=note_row, column=1, value=note).font = _font(False, 9, "667085")

    chart = BarChart()
    chart.type = "col"
    chart.title = summary["title"]
    chart.y_axis.title = measure
    chart.x_axis.title = group
    chart.add_data(Reference(ws, min_col=2, min_row=header_row, max_row=last), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
    chart.legend = None
    chart.roundedCorners = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    if monthly:
        chart.x_axis.number_format = "mmm yyyy"
    chart.height, chart.width = 7.5, 14
    ws.add_chart(chart, f"F{header_row}")
    return max(note_row, header_row + 16) + 2


def _write_agent_run(wb, run):
    """'Agent Run' sheet: an audit trail of what was asked, planned, approved and executed."""
    ws = wb.create_sheet("Agent Run")
    ws.sheet_view.showGridLines = False
    ws["A1"] = "AI agent run"
    ws["A1"].font = _font(True, 16, NAVY)
    details = [("Instruction", run["instruction"]), ("Planner", run["planner"]),
               ("Plan summary", run["plan_summary"]), ("Overall status", run["status"])]
    for i, (label, value) in enumerate(details, start=3):
        a = ws.cell(row=i, column=1, value=label)
        b = _keep_as_text(ws.cell(row=i, column=2, value=value))
        a.font, b.font = _font(True), _font()
        a.fill = PatternFill("solid", start_color=LIGHT)
        b.alignment = Alignment(wrap_text=True, vertical="top")
    row = 3 + len(details) + 1
    for j, h in enumerate(["#", "Tool", "Arguments", "Validation", "Execution", "Result"], start=1):
        _header(ws.cell(row=row, column=j, value=h))
    for step in run["steps"]:
        row += 1
        for j, key in enumerate(["index", "tool", "args", "validation", "execution", "message"], start=1):
            cell = _keep_as_text(ws.cell(row=row, column=j, value=step[key]))
            cell.font = _font()
            cell.border = BORDER
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for letter, width in zip("ABCDEF", (14, 20, 34, 14, 14, 60)):
        ws.column_dimensions[letter].width = width
    ws.column_dimensions["B"].width = 40
