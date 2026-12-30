import io
import json
import urllib.request

import duckdb
import pyarrow as pa
import streamlit as st
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt
from python_calamine import CalamineWorkbook

MODEL = "qwen3.5:9b"
COLUMNS = ["Date", "Region", "Product", "Category", "Units", "Status",
           "Revenue", "Cost", "Profit"]
DONE = "FILTER (WHERE Status = 'Completed')"
MEASURES = {
    "revenue": "SUM(Revenue)",
    "profit": "SUM(Profit)",
    "cost": "SUM(Cost)",
    "units": f"SUM(Units) {DONE}",
    "completed_orders": f"COUNT(*) {DONE}",
    "all_orders": "COUNT(*)",
}
GROUPS = ["Region", "Product", "Category", "Status", "Month"]
FILTERS = ["Region", "Product", "Category", "Status"]


def load_orders(file_bytes):
    book = CalamineWorkbook.from_filelike(io.BytesIO(file_bytes))
    if "Orders" not in book.sheet_names:
        raise ValueError("The file needs a sheet named Orders")
    rows = book.get_sheet_by_name("Orders").to_python()
    if len(rows) < 2:
        raise ValueError("The Orders sheet has no data")
    header = rows[0]
    missing = [c for c in COLUMNS if c not in header]
    if missing:
        raise ValueError(f"Missing columns: {', '.join(missing)}")
    table = pa.table({c: [r[header.index(c)] for r in rows[1:]] for c in COLUMNS})
    con = duckdb.connect()
    con.register("orders", table)
    return con


def known_values(con):
    return {c: [r[0] for r in con.execute(
        f"SELECT DISTINCT {c} FROM orders ORDER BY 1").fetchall()] for c in FILTERS}


def make_plan(request_text, values):
    prompt = f"""Plan PowerPoint slides for this request: {request_text}
Data: sales orders for one year.
measure must be one of {list(MEASURES)}.
group_by must be one of {GROUPS}.
filters may use only these values: {json.dumps(values)}.
months is a list of month numbers 1-12, or empty for the whole year.
For a broad request, plan 5 or 6 different slides. Never plan more than 8.
Put anything you cannot answer with these options in "unsupported".
Reply only as JSON:
{{"slides": [{{"measure": "revenue", "group_by": "Region",
"filters": {{}}, "months": []}}], "unsupported": ""}}"""
    body = json.dumps({
        "model": MODEL, "messages": [{"role": "user", "content": prompt}],
        "stream": False, "think": False, "format": "json",
    }).encode()
    request = urllib.request.Request(
        "http://localhost:11434/api/chat", data=body,
        headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(request, timeout=300) as response:
        reply = json.load(response)
    return json.loads(reply["message"]["content"])


def run_slide(con, spec, values):
    measure, group = spec.get("measure"), spec.get("group_by")
    if measure not in MEASURES or group not in GROUPS:
        raise ValueError(f"Not supported: {measure} by {group}")
    where, params, notes = [], [], []
    for column, wanted in (spec.get("filters") or {}).items():
        wanted = wanted if isinstance(wanted, list) else [wanted]
        if column not in FILTERS or not wanted or any(w not in values[column] for w in wanted):
            raise ValueError(f"Unknown filter: {column} = {wanted}")
        where.append(f"{column} IN ({','.join('?' * len(wanted))})")
        params += wanted
        notes.append(f"{column}: {', '.join(wanted)}")
    months = spec.get("months") or []
    if months:
        if any(m not in range(1, 13) for m in months):
            raise ValueError(f"Unknown months: {months}")
        where.append(f"month(Date) IN ({','.join('?' * len(months))})")
        params += months
        notes.append("Months: " + ", ".join(str(m) for m in months))
    label = "strftime(Date, '%b')" if group == "Month" else group
    order = "MIN(month(Date))" if group == "Month" else "value DESC"
    condition = "WHERE " + " AND ".join(where) if where else ""
    result = con.execute(
        f"SELECT {label} AS name, {MEASURES[measure]} AS value FROM orders "
        f"{condition} GROUP BY name ORDER BY {order}", params).fetchall()
    result = [(name, float(value or 0)) for name, value in result]
    if not result:
        raise ValueError("No rows match that filter")
    return result, "; ".join(notes) or "All data"


def make_title(spec, rows):
    names = {"units": "units sold", "completed_orders": "completed order count",
             "all_orders": "order count"}
    text = names.get(spec["measure"], spec["measure"])
    best = max(value for _, value in rows)
    leaders = [name for name, value in rows if value == best]
    if len(rows) == 1 or len(leaders) > 1:
        return f"{text.capitalize()} by {spec['group_by'].lower()}"
    return f"{leaders[0]} has the highest {text}"


def add_slide(prs, spec, rows, note):
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = make_title(spec, rows)
    slide.shapes.title.text_frame.paragraphs[0].font.size = Pt(28)
    data = CategoryChartData()
    data.categories = [name for name, _ in rows]
    data.add_series(spec["measure"], [value for _, value in rows])
    kind = XL_CHART_TYPE.LINE_MARKERS if spec["group_by"] == "Month" else XL_CHART_TYPE.COLUMN_CLUSTERED
    chart = slide.shapes.add_chart(
        kind, Inches(0.5), Inches(1.7), Inches(9), Inches(4.9), data).chart
    chart.has_title = False
    chart.has_legend = False
    chart.font.size = Pt(12)
    chart.value_axis.has_major_gridlines = False
    chart.value_axis.tick_labels.number_format = "#,##0"
    chart.value_axis.tick_labels.number_format_is_linked = False
    box = slide.shapes.add_textbox(Inches(0.5), Inches(6.7), Inches(9), Inches(0.4))
    box.text_frame.text = f"{spec['measure'].replace('_', ' ').capitalize()} | {note}"
    box.text_frame.paragraphs[0].font.size = Pt(12)


st.title("Excel to PPT")
file = st.file_uploader("Upload an Excel file", type="xlsx")
question = st.text_area("What should the presentation show?",
                        "Give me an overview of the year's sales")

if file and st.button("Create slides"):
    try:
        con = load_orders(file.getvalue())
        values = known_values(con)
        with st.spinner("Planning slides..."):
            plan = make_plan(question, values)
        if plan.get("unsupported"):
            st.warning(f"Not covered: {plan['unsupported']}")
        prs = Presentation()
        for spec in (plan.get("slides") or [])[:8]:
            try:
                rows, note = run_slide(con, spec, values)
            except (ValueError, TypeError, AttributeError) as error:
                st.warning(f"Skipped a slide. {error}")
                continue
            add_slide(prs, spec, rows, note)
            st.subheader(make_title(spec, rows))
            st.caption(f"{spec['measure']} by {spec['group_by']} | {note}")
            st.table([{spec["group_by"]: n, "Value": f"{v:,.0f}"} for n, v in rows])
        if len(prs.slides) == 0:
            st.error("No slides could be made. Try asking about sales, profit or orders.")
        else:
            output = io.BytesIO()
            prs.save(output)
            st.download_button("Download PPT", output.getvalue(), "deck.pptx")
    except (ValueError, OSError, duckdb.Error, pa.ArrowException) as error:
        st.error(str(error))
