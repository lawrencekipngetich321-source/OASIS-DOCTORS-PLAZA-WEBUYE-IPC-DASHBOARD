import io, json, re
from datetime import date
from pathlib import Path

import docx, openpyxl
import pandas as pd
import plotly.express as px
import streamlit as st
from docx.table import Table
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table as PTable
from xml.sax.saxutils import escape

ROOT = Path(__file__).parent
DATA, LOGO = ROOT / "data", str(ROOT / "assets" / "logo.png")
PURPLE, INDIGO, TEAL, MINT = "#582C83", "#24096D", "#00B2A9", "#EAF8F8"
FACILITY = "Oasis Doctors Plaza, Webuye"
RATING = {"Strength": "#00877F", "Needs improvement": "#B7791F", "Weakness": "#B83251", "Not assessed": "#777788"}
TOOLS = {
    "TB/IPC audit": "Facility_IPC_and_TB_PC_Comprehensive_Audit_Tool.docx",
    "Patient safety audit": "Hospital_Patient_Safety_Audit_Checklist.docx",
    "Staff safety audit": "Hospital_Staff_Safety_Audit_Tool.docx",
}
# keyword in area name -> recommended action
ACTIONS = [
    ("hand", "Restock hand-rub points, run WHO 5-moments coaching and observe compliance monthly."),
    ("ppe|protective|respirat", "Set minimum PPE/respirator stock, fit-check staff and spot-check correct use."),
    ("waste|sharp", "Re-train on segregation and sharps safety; inspect bins and disposal records weekly."),
    ("clean|environment|laundry", "Publish cleaning schedules, assign owners and verify with supervisor checklists."),
    ("steril|decontam|equipment", "Enforce decontamination SOPs, maintenance logs and dirty-to-clean workflow."),
    ("ventilat|cough|triage|screen|isolat|flow|diagnos", "Screen at entry, fast-track coughing patients and keep airflow open and checked."),
    ("train|orient|compet|education", "Draw up a training calendar, record attendance and test competency."),
    ("medic|transfus|antimicro", "Apply independent double-checks and review charts with pharmacy monthly."),
    ("fire|emergency|outbreak", "Run drills, test equipment and keep escalation contacts displayed."),
    ("incident|report|exposure|surveil|monitor|audit|quality", "Simplify reporting, review events monthly and share trends with staff."),
    ("govern|leader|committee|polic|document|plan", "Appoint accountable leads, update SOPs and minute monthly reviews."),
]

# ---------- data ----------
@st.cache_data
def load_tool(fname):
    d = docx.Document(DATA / fname)
    sections, title = [], "General"
    for el in d.element.body:
        if el.tag.endswith("}p"):
            text = "".join(t.text or "" for t in el.iter() if t.tag.endswith("}t")).strip()
            if text and not text.startswith("Section result"):
                title = text
        elif el.tag.endswith("}tbl"):
            rows = [[c.text.strip() for c in r.cells] for r in Table(el, d).rows]
            if len(rows[0]) >= 5 and rows[0][1].lower().startswith("audit checkpoint"):
                items = [(r[0], r[1]) for r in rows[1:] if r[1]]
                name = re.sub(r"^[A-Z]*\d+\.\s*", "", title).capitalize()
                name = re.sub(r"\b(ipc|tb|ohs|hai|ppe)\b", lambda m: m[0].upper(), name, flags=re.I)
                if items[0][0].startswith("TB") and not name.lower().startswith("tb"):
                    name = "TB: " + name
                sections.append((name, items))
    return sections

@st.cache_data
def load_sheet(fname, sheet):
    rows = list(openpyxl.load_workbook(DATA / fname, data_only=True)[sheet].iter_rows(values_only=True))
    h = next(i for i, r in enumerate(rows) if str(r[0]).strip() == "No.")
    keep = [j for j, v in enumerate(rows[h]) if v and len(str(v).strip()) > 1]
    body = [r for r in rows[h + 1:] if str(r[0] or "").strip().isdigit()]
    return pd.DataFrame([["" if r[j] is None else str(r[j]) for j in keep] for r in body],
                        columns=[str(rows[h][j]).strip() for j in keep]).loc[:, lambda d: ~d.columns.duplicated()]

# ---------- persistent state ----------
ss = st.session_state

def save(key):
    ss.store[key] = ss["w_" + key]

def kept(widget, label, key, *args, default="", **kw):
    """Widget whose value survives page changes."""
    if "w_" + key not in ss:
        ss["w_" + key] = ss.store.get(key, default)
    return widget(label, *args, key="w_" + key, on_change=save, args=(key,), **kw)

def restore(upload_key, target):
    f = ss.get(upload_key)
    if not f:
        return
    try:
        data = json.load(f)
        assert isinstance(data, dict)
    except Exception:
        ss.load_error = "That file is not a saved dashboard file."
        return
    ss[target] = data
    if target == "store":
        for k in [k for k in ss if str(k).startswith(("w_", "ed_"))]:
            del ss[k]

# ---------- analysis ----------
def analyse(tool, store):
    out = []
    for s, (area, items) in enumerate(load_tool(TOOLS[tool])):
        ans = [store.get(f"{tool}|{s}|{i}") for i in range(len(items))]
        yes, no, na = ans.count("Yes"), ans.count("No"), ans.count("N/A")
        pct = round(100 * yes / (yes + no), 1) if yes + no else None
        rating = ("Not assessed" if pct is None else "Strength" if pct >= 85
                  else "Needs improvement" if pct >= 60 else "Weakness")
        out.append(dict(area=area, yes=yes, no=no, na=na, total=len(items), pct=pct, rating=rating,
                        gaps=[q for (_, q), a in zip(items, ans) if a == "No"]))
    return out

def overall(res):
    y, n = sum(r["yes"] for r in res), sum(r["no"] for r in res)
    return round(100 * y / (y + n), 1) if y + n else None

def fmt(p):
    return "Not assessed" if p is None else f"{p}%"

def recommend(res):
    recs = []
    for r in sorted((r for r in res if r["gaps"]), key=lambda r: r["pct"]):
        level, due = (("High", "within 2 weeks") if r["pct"] < 60 else
                      ("Medium", "within 1 month") if r["pct"] < 85 else ("Low", "within 3 months"))
        action = next((a for k, a in ACTIONS if re.search(k, r["area"].lower())),
                      "Assign an owner, close each failed checkpoint and re-audit.")
        recs.append(f"{level} priority, {due}. {r['area']} ({r['pct']}%): {action} "
                    f"First gap to close: {r['gaps'][0]}")
    return recs

def changes(tool, res):
    if not ss.baseline:
        return []
    old = {r["area"]: r["pct"] for r in analyse(tool, ss.baseline)}
    return [(r["area"], old[r["area"]], r["pct"], round(r["pct"] - old[r["area"]], 1))
            for r in res if r["pct"] is not None and old.get(r["area"]) is not None]

def summary(res):
    done = sum(r["yes"] + r["no"] + r["na"] for r in res)
    total = sum(r["total"] for r in res)
    count = {k: sum(r["rating"] == k for r in res) for k in RATING}
    return (f"Overall compliance: {fmt(overall(res))}. {done} of {total} checkpoints answered. "
            f"{count['Strength']} strong areas, {count['Needs improvement']} needing improvement, "
            f"{count['Weakness']} weak, {count['Not assessed']} not assessed.")

def meta():
    g = lambda k: ss.store.get(k) or "-"
    return (f"{FACILITY} | Department: {g('dept')} | Auditor: {g('auditor')} | "
            f"Audit date: {g('adate')} | Report date: {date.today():%d %b %Y}")

# ---------- exports ----------
def make_pdf(tools):
    buf, sty = io.BytesIO(), getSampleStyleSheet()
    for n in ("Title", "Heading1", "Heading2"):
        sty[n].textColor = colors.HexColor(PURPLE)
    P = lambda t, s="BodyText": Paragraph(escape(str(t)), sty[s])
    story = [Image(LOGO, width=200, height=54), P("IPC and safety audit report", "Title"), P(meta())]
    for tool in tools:
        res = analyse(tool, ss.store)
        rows = [["Area", "Yes", "No", "N/A", "Score", "Rating"]] + [
            [P(r["area"]), r["yes"], r["no"], r["na"], fmt(r["pct"]), P(r["rating"])] for r in res]
        table = PTable(rows, colWidths=[205, 32, 32, 32, 75, 100], repeatRows=1, style=[
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(PURPLE)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor(MINT)]),
            ("GRID", (0, 0), (-1, -1), .4, colors.HexColor(TEAL)), ("VALIGN", (0, 0), (-1, -1), "TOP")])
        story += [P(tool, "Heading1"), P(summary(res)), Spacer(1, 8), table]
        story += [P("System recommendations", "Heading2")] + [P(x) for x in recommend(res) or ["No failed checkpoints recorded."]]
        ch = changes(tool, res)
        if ch:
            story += [P("Change since previous audit", "Heading2")] + [P(f"{a}: {o}% to {n}% ({d:+} points)") for a, o, n, d in ch]
        story += [P("Auditor’s recommendations", "Heading2"), P(ss.store.get("rec|" + tool) or "None recorded.")]
    story += [Spacer(1, 30), P("Auditor signature: ____________    IPC chair signature: ____________")]
    SimpleDocTemplate(buf, pagesize=A4, leftMargin=36, rightMargin=36).build(story)
    return buf.getvalue()

def make_pptx(tools):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    rgb = lambda h: RGBColor.from_string(h.lstrip("#"))

    def text(slide, lines, x, y, w, h, size=16, color=INDIGO, bold=False):
        tf = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
        tf.word_wrap = True
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text, p.space_after = str(line), Pt(8)
            p.font.size, p.font.bold, p.font.color.rgb = Pt(size), bold, rgb(color)

    def slide(title):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for y, h, c in ((0, 1.1, PURPLE), (1.1, .08, TEAL)):
            b = s.shapes.add_shape(1, 0, Inches(y), prs.slide_width, Inches(h))
            b.fill.solid()
            b.fill.fore_color.rgb = rgb(c)
            b.line.fill.background()
        text(s, [title], .5, .25, 12.3, .7, 26, "#FFFFFF", True)
        s.shapes.add_picture(LOGO, Inches(10.9), Inches(6.75), width=Inches(2.2))
        return s

    def bullets(title, lines, per=5):
        for i in range(0, len(lines), per):
            text(slide(title), lines[i:i + per], .6, 1.5, 12.1, 5, 16)

    cover = slide(FACILITY)
    text(cover, ["IPC and safety audit report"], .8, 2.4, 11.5, 1, 40, PURPLE, True)
    text(cover, [meta()] + [f"{t}: {fmt(overall(analyse(t, ss.store)))}" for t in tools], .8, 3.8, 11.5, 2.5, 18)
    for tool in tools:
        res = analyse(tool, ss.store)
        bullets(tool + ": overview", [summary(res)])
        scored = [r for r in res if r["pct"] is not None]
        for i in range(0, len(scored), 10):
            part = scored[i:i + 10][::-1]
            cd = CategoryChartData()
            cd.categories = [r["area"][:60] for r in part]
            cd.add_series("Compliance %", [r["pct"] for r in part])
            chart = slide(tool + ": compliance by area").shapes.add_chart(
                XL_CHART_TYPE.BAR_CLUSTERED, Inches(.5), Inches(1.4), Inches(12.3), Inches(5.3), cd).chart
            chart.has_legend = False
            chart.value_axis.minimum_scale, chart.value_axis.maximum_scale = 0, 100
            chart.font.size = Pt(12)
            plot = chart.plots[0]
            plot.has_data_labels = True
            plot.series[0].format.fill.solid()
            plot.series[0].format.fill.fore_color.rgb = rgb(TEAL)
        bullets(tool + ": recommendations", recommend(res) or ["No failed checkpoints recorded."], 4)
        note = ss.store.get("rec|" + tool) or "None recorded."
        bullets(tool + ": auditor’s recommendations", [note[i:i + 600] for i in range(0, len(note), 600)], 2)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()

def exports(tools, key):
    if st.button("Prepare PDF and PowerPoint", key="prep" + key, type="primary"):
        a, b = st.columns(2)
        a.download_button("Download PDF", make_pdf(tools), f"{key}.pdf", "application/pdf", on_click="ignore" if st.__version__ >= "1.43" else None)
        b.download_button("Download PowerPoint", make_pptx(tools), f"{key}.pptx",
                          "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                          on_click="ignore" if st.__version__ >= "1.43" else None)

# ---------- pages ----------
def hero(title, sub):
    st.markdown(f'<div class="hero"><h1>{title}</h1><p>{sub}</p></div>', unsafe_allow_html=True)

def bar(res):
    df = pd.DataFrame([r for r in res if r["pct"] is not None])
    if df.empty:
        st.info("Answer some checkpoints to see scores and charts.")
        return
    fig = px.bar(df, x="pct", y="area", color="rating", color_discrete_map=RATING, orientation="h",
                 text="pct", labels={"pct": "Compliance %", "area": "", "rating": ""}, range_x=[0, 108])
    fig.update_layout(height=160 + 32 * len(df), yaxis={"categoryorder": "array", "categoryarray": df.area[::-1].tolist()},
                      margin=dict(l=0, r=0, t=10, b=0), legend=dict(orientation="h", y=1.02, yanchor="bottom"))
    st.plotly_chart(fig)

def analysis(tool):
    res = analyse(tool, ss.store)
    st.write(summary(res))
    bar(res)
    cols = st.columns(3)
    for col, rating, title in zip(cols, list(RATING)[:3], ["Strengths", "To improve", "Weaknesses"]):
        col.subheader(title)
        for r in res:
            if r["rating"] == rating:
                col.markdown(f"**{r['pct']}%** {r['area']}")
    ch = changes(tool, res)
    if ch:
        st.subheader("Change since previous audit")
        st.dataframe(pd.DataFrame(ch, columns=["Area", "Previous %", "Current %", "Change"]), hide_index=True)
    else:
        st.caption("Upload a previous audit file in the sidebar to see which areas improved or declined.")
    st.subheader("System recommendations")
    for x in recommend(res) or ["No failed checkpoints recorded."]:
        st.markdown("- " + x)

def audit_page(tool):
    hero(tool, "Tick Yes, No or N/A for each checkpoint. Scores update as you go.")
    sections = load_tool(TOOLS[tool])
    fill, ana = st.tabs(["Fill the tool", "Analysis"])
    with fill:
        s = st.selectbox("Section", range(len(sections)), key="sec" + tool,
                         format_func=lambda i: f"{i + 1}. {sections[i][0]}")
        for i, (no, q) in enumerate(sections[s][1]):
            with st.container(border=True):
                kept(st.radio, f"**{no}**  {q}", f"{tool}|{s}|{i}", ["Yes", "No", "N/A"], default=None, horizontal=True)
        kept(st.text_area, "Evidence and comments for this section", f"ev|{tool}|{s}")
    with ana:
        analysis(tool)
    st.subheader("Your recommendations")
    kept(st.text_area, "Recommendations, responsible person and due date", "rec|" + tool, height=130)
    exports([tool], tool.replace("/", "-").replace(" ", "_"))

def plan_page(title, fname, sheet, tracker=None):
    hero(title, "October 2026 to September 2027. Edit cells to record progress.")
    name, months = title, ["Oct", "Nov", "Dec", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep"]
    df = load_sheet(fname, sheet)
    if tracker:
        with st.expander("Full work plan", expanded=True):
            st.dataframe(df, hide_index=True)
        df = load_sheet(fname, tracker)
    df = df.rename(columns={c: c.title() for c in df.columns if c.title() in months})
    df = df[[c for c in df.columns if c not in months and not c.startswith("Remarks")] + months +
            [c for c in df.columns if c.startswith("Remarks")][:1]]
    key = "ed_" + name
    if key not in ss:
        saved = ss.store.get("wp|" + name)
        ss["base" + name] = pd.DataFrame(saved) if saved else df
    opts = ["", "Planned", "Done", "Partial", "Missed"]
    cfg = {m: st.column_config.SelectboxColumn(m, options=opts) for m in months}
    out = st.data_editor(ss["base" + name], key=key, column_config=cfg, hide_index=True)
    ss.store["wp|" + name] = out.to_dict("records")
    cells = out[months].fillna("").stack()
    used = cells[cells != ""]
    a, b, c = st.columns(3)
    a.metric("Activities", len(out))
    b.metric("Month entries recorded", len(used))
    c.metric("Done", f"{100 * (used == 'Done').mean():.0f}%" if len(used) else "-")
    st.download_button("Download work plan (CSV)", out.to_csv(index=False), f"{name}.csv", "text/csv")

def tbipc_plan():
    plan_page("TB IPC work plan", "TB_IPC_Work_Plan_from_Oct_2026-Sept_2027.xlsx", "TB IPC Work Plan 2026", "Monthly Implementation")

def ipc_plan():
    plan_page("IPC annual work plan", "IPC_Annual_Workplan_from_Oct_2026_to_Sept_2027.xlsx", "IPC Annual Workplan")

def overview():
    hero(FACILITY, "Infection prevention, TB control and safety dashboard")
    for col, tool in zip(st.columns(3), TOOLS):
        col.metric(tool, fmt(overall(analyse(tool, ss.store))))
    st.subheader("Audit details")
    a, b, c = st.columns(3)
    with a: kept(st.text_input, "Department / unit", "dept")
    with b: kept(st.text_input, "Auditor(s)", "auditor")
    with c: kept(st.text_input, "Audit date", "adate")

def tbipc_audit(): audit_page("TB/IPC audit")
def patient_audit(): audit_page("Patient safety audit")
def staff_audit(): audit_page("Staff safety audit")

def final_report():
    hero("Final report", "All three audits by area of assessment")
    for tool in TOOLS:
        st.header(tool)
        analysis(tool)
        st.markdown("**Auditor’s recommendations**")
        st.write(ss.store.get("rec|" + tool) or "None recorded.")
    exports(list(TOOLS), "Oasis_final_audit_report")

# ---------- layout ----------
st.set_page_config(page_title="Oasis IPC dashboard", page_icon="🏥", layout="wide")
ss.setdefault("store", {})
ss.setdefault("baseline", {})
st.markdown(f"""<style>
[data-testid="stSidebar"] {{background:{MINT}; border-top:14px solid {PURPLE};}}
.hero {{background:linear-gradient(165deg,{INDIGO} 40%,{TEAL} 120%); padding:1.6rem 2rem;
        border-radius:0 0 48px 48px; margin-bottom:1.2rem;}}
.hero h1,.hero p {{color:#fff; margin:0; padding:0;}}
[data-testid="stMetric"] {{background:{MINT}; border-left:6px solid {TEAL}; padding:1rem; border-radius:8px;}}
</style>""", unsafe_allow_html=True)

pg = st.navigation([
    st.Page(overview, title="Overview", default=True),
    st.Page(tbipc_plan, title="TB IPC work plan"),
    st.Page(ipc_plan, title="IPC annual work plan"),
    st.Page(tbipc_audit, title="TB/IPC audit tool"),
    st.Page(patient_audit, title="Patient safety audit"),
    st.Page(staff_audit, title="Staff safety audit"),
    st.Page(final_report, title="Final report"),
])
with st.sidebar:
    st.image(LOGO)
    st.download_button("Save my work", json.dumps(ss.store, default=str), f"oasis_audit_{date.today()}.json", "application/json")
    st.file_uploader("Reopen saved work", type="json", key="up_now")
    st.button("Load saved work", on_click=restore, args=("up_now", "store"))
    st.file_uploader("Previous audit (for comparison)", type="json", key="up_old")
    st.button("Compare with it", on_click=restore, args=("up_old", "baseline"))
    if "load_error" in ss:
        st.error(ss.pop("load_error"))
pg.run()
