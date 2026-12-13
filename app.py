import io, json, re, sqlite3
from contextlib import closing
from datetime import date, timedelta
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

from layout import INDIGO, MINT, PURPLE, RATING, TEAL, apply_style, bar, hero, logo

ROOT = Path(__file__).parent
FACILITY = "Oasis Doctors Plaza, Webuye"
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
def find(fname):
    """Look in data/ first, then next to app.py."""
    for path in (ROOT / "data" / fname, ROOT / fname):
        if path.exists():
            return path
    st.error(f"Missing file: {fname}. Upload it to the data folder of your GitHub repository.")
    st.stop()

@st.cache_data
def load_tool(fname):
    d = docx.Document(find(fname))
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
    rows = list(openpyxl.load_workbook(find(fname), data_only=True)[sheet].iter_rows(values_only=True))
    h = next(i for i, r in enumerate(rows) if str(r[0]).strip() == "No.")
    keep = [j for j, v in enumerate(rows[h]) if v and len(str(v).strip()) > 1]
    body = [r for r in rows[h + 1:] if str(r[0] or "").strip().isdigit()]
    return pd.DataFrame([["" if r[j] is None else str(r[j]) for j in keep] for r in body],
                        columns=[str(rows[h][j]).strip() for j in keep]).loc[:, lambda d: ~d.columns.duplicated()]

# ---------- storage ----------
ss = st.session_state
DB = ROOT / "records.db"
YEARS = [f"{y}/{str(y + 1)[2:]}" for y in range(2025, 2035)]
QS = ["1st quarter (Oct-Dec)", "2nd quarter (Jan-Mar)", "3rd quarter (Apr-Jun)", "4th quarter (Jul-Sep)"]
WARDS = ["Whole facility", "Outpatient", "General ward", "Maternity", "Newborn unit", "Paediatric ward",
         "Theatre", "Laboratory", "Pharmacy", "TB clinic", "Casualty"]
TYPES = ["IPC/TBIPC assessment", "Routine spot check", "Observational practice audit", "Environmental audit"]
SEV = ["Critical", "High", "Medium", "Low"]
MONTHS = ["Oct", "Nov", "Dec", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep"]
NOW_Y = max(0, min(len(YEARS) - 1, date.today().year - (date.today().month < 10) - 2025))
NOW_Q = (date.today().month - 10) % 12 // 3

def db(sql, args=()):
    with closing(sqlite3.connect(DB, timeout=20)) as c, c:
        c.execute("create table if not exists r(k text primary key, v text)")
        c.execute("create table if not exists f(k text primary key, pdf blob, ppt blob)")
        return c.execute(sql, args).fetchall()

def get(k):
    row = db("select v from r where k=?", (k,))
    return json.loads(row[0][0]) if row else None

def put(k, v):
    db("insert or replace into r values(?,?)", (k, json.dumps(v, default=str)))

def audits():
    return [(k.split("|")[1:], json.loads(v)) for k, v in db("select k,v from r where k like 'audit|%'")]

def field(widget, label, rk, name, *args, **kw):
    d = ss.drafts[rk]
    key = f"w|{rk}|{name}|{ss.n}"
    if key not in ss:
        v = d.get(name)
        if widget is st.date_input:
            v = date.fromisoformat(v) if v else None
            kw["value"] = None
        elif widget is not st.radio:
            v = v or ""
        ss[key] = v
    def keep():
        d[name] = str(ss[key]) if widget is st.date_input and ss[key] else ss[key]
    widget(label, *args, key=key, on_change=keep, **kw)

# ---------- analysis ----------
def rating(p):
    return "Not assessed" if p is None else "Strength" if p >= 85 else "Needs improvement" if p >= 60 else "Weakness"

def analyse(tool, recs):
    out = []
    for s, (area, items) in enumerate(load_tool(TOOLS[tool])):
        ans = [[r.get(f"{s}|{i}") for r in recs] for i in range(len(items))]
        yes, no, na = (sum(a.count(x) for a in ans) for x in ("Yes", "No", "N/A"))
        pct = round(100 * yes / (yes + no), 1) if yes + no else None
        out.append(dict(area=area, yes=yes, no=no, na=na, total=len(items) * max(1, len(recs)), pct=pct,
                        rating=rating(pct), gaps=[q for (_, q), a in zip(items, ans) if "No" in a]))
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
        recs.append(f"{level} priority, {due}. {r['area']} ({r['pct']}%): {action} First gap: {r['gaps'][0]}")
    return recs

def summary(res):
    c = {k: sum(r["rating"] == k for r in res) for k in RATING}
    return (f"Overall compliance: {fmt(overall(res))}. {c['Strength']} strong areas, {c['Needs improvement']} "
            f"needing improvement, {c['Weakness']} weak, {c['Not assessed']} not assessed.")

def period(tool, y, q):
    return [v for p, v in audits() if p[:3] == [tool, y, str(q)]]

def results(tool):
    return analyse(tool, period(tool, *ss.rp))

def previous(y, q):
    return (y, q - 1) if q else (f"{int(y[:4]) - 1}/{y[2:4]}", 3)

def changes(tool, res):
    old = {r["area"]: r["pct"] for r in analyse(tool, period(tool, *previous(*ss.rp)))}
    return [(r["area"], old[r["area"]], r["pct"], round(r["pct"] - old[r["area"]], 1))
            for r in res if r["pct"] is not None and old[r["area"]] is not None]

def quarters(tool):
    y = ss.rp[0]
    p = [overall(analyse(tool, period(tool, y, q))) for q in range(4)]
    return [{"Audit": tool, "Comparison": f"Q{i + 1} to Q{i + 2}", "Earlier %": a, "Later %": b,
             "Change": None if a is None or b is None else round(b - a, 1)} for i, (a, b) in enumerate(zip(p, p[1:]))]

def headline():
    out = []
    for t in TOOLS:
        out.append(f"{t}. {summary(results(t))}")
        out += [f"{t}, {r['Comparison']}: {r['Earlier %']}% to {r['Later %']}% ({r['Change']:+} points)"
                for r in quarters(t) if r["Change"] is not None]
    return out

def notes(tool):
    return "\n".join(f"{p[3]}: {v['rec']}" for p, v in audits()
                     if p[:3] == [tool, ss.rp[0], str(ss.rp[1])] and v.get("rec"))

def meta():
    y, q = ss.rp
    who = {f"{v.get('name')} ({v.get('date', 'no date')})" for t in TOOLS for v in period(t, y, q) if v.get("name")}
    return f"{FACILITY} | {y}, {QS[q]} | Audited by: {', '.join(sorted(who)) or '-'} | Report date: {date.today():%d %b %Y}"
# ---------- exports ----------
def make_pdf(tools):
    buf, sty = io.BytesIO(), getSampleStyleSheet()
    for n in ("Title", "Heading1", "Heading2"):
        sty[n].textColor = colors.HexColor(PURPLE)
    P = lambda t, s="BodyText": Paragraph(escape(str(t)), sty[s])
    story = [Image(logo(), width=200, height=54), P("IPC and safety audit report", "Title"), P(meta()), P("Summary of all three audits", "Heading1")] + [P(x) for x in headline()]
    for tool in tools:
        res = results(tool)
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
            story += [P("Comparison with previous quarter", "Heading2")] + [P(f"{a}: {o}% to {n}% ({d:+} points)") for a, o, n, d in ch]
        story += [P("Auditor’s recommendations", "Heading2"), P(notes(tool) or "None recorded.")]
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
        s.shapes.add_picture(logo(), Inches(10.9), Inches(6.75), width=Inches(2.2))
        return s

    def bullets(title, lines, per=5):
        for i in range(0, len(lines), per):
            text(slide(title), lines[i:i + per], .6, 1.5, 12.1, 5, 16)

    cover = slide(FACILITY)
    text(cover, ["IPC and safety audit report"], .8, 2.4, 11.5, 1, 40, PURPLE, True)
    text(cover, [meta()] + [f"{t}: {fmt(overall(results(t)))}" for t in tools], .8, 3.8, 11.5, 2.5, 18)
    bullets("Summary of all three audits", headline(), 6)
    for tool in tools:
        res = results(tool)
        ch = changes(tool, res)
        if ch:
            bullets(tool + ": change since previous quarter", [f"{a}: {o}% to {n}% ({d:+})" for a, o, n, d in ch], 8)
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
        note = notes(tool) or "None recorded."
        bullets(tool + ": auditor’s recommendations", [note[i:i + 600] for i in range(0, len(note), 600)], 2)
    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()

def pick_period(key):
    a, b = st.columns(2)
    y = a.selectbox("Year", YEARS, index=NOW_Y, key="y" + key)
    q = b.selectbox("Quarter", range(4), index=NOW_Q, format_func=QS.__getitem__, key="q" + key)
    return y, q

def audit_page(tool):
    hero(tool, "Choose the period and unit, tick each checkpoint, then sign and save.")
    y, q = pick_period(tool)
    a, b = st.columns(2)
    ward = a.selectbox("Ward / unit", WARDS, key="wd" + tool)
    kind = b.selectbox("Audit type", TYPES, key="ty" + tool)
    rk = f"audit|{tool}|{y}|{q}|{ward}|{kind}"
    if rk not in ss.drafts:
        ss.drafts[rk] = get(rk) or {}
    d, sections = ss.drafts[rk], load_tool(TOOLS[tool])
    st.caption("Saved record" if get(rk) else "Not saved yet")
    s = st.selectbox("Section", range(len(sections)), key="sec" + tool,
                     format_func=lambda i: f"{i + 1}. {sections[i][0]}")
    for i, (no, text) in enumerate(sections[s][1]):
        with st.container(border=True):
            field(st.radio, f"**{no}**  {text}", rk, f"{s}|{i}", ["Yes", "No", "N/A"], horizontal=True)
    field(st.text_area, "Evidence and comments for this section", rk, f"ev|{s}")
    st.subheader("Analysis")
    res = analyse(tool, [d])
    st.write(summary(res))
    bar(res)
    for x in recommend(res):
        st.markdown("- " + x)
    field(st.text_area, "Your recommendations", rk, "rec")
    st.subheader("Person administering the audit")
    a, b = st.columns(2)
    with a: field(st.text_input, "Name", rk, "name")
    with b: field(st.date_input, "Date of audit", rk, "date")
    if st.button("Save audit", type="primary"):
        if d.get("name") and d.get("date"):
            put(rk, d)
            st.success(f"Saved for {y}, {QS[q]}, {ward}.")
        else:
            st.error("Enter your name and the date of audit before saving.")
    sure = st.checkbox("I want to clear this record, including the saved copy")
    if st.button("Clear entries", disabled=not sure):
        db("delete from r where k=?", (rk,))
        db("delete from r where k like ?", (f"capa|{rk}|%",))
        ss.drafts[rk] = {}
        ss.n += 1
        st.rerun()

def plan_page(title, fname, sheet, tracker=None):
    hero(title, "One saved work plan for each year (October to September).")
    y = st.selectbox("Plan year", YEARS, index=NOW_Y, key="py" + title)
    df = load_sheet(fname, sheet)
    if tracker:
        with st.expander("Full work plan"):
            st.dataframe(df, hide_index=True)
        df = load_sheet(fname, tracker)
    df = df.rename(columns={c: c.title() for c in df.columns if c.title() in MONTHS})
    df = df[[c for c in df.columns if c not in MONTHS and not c.startswith("Remarks")] + MONTHS
            + [c for c in df.columns if c.startswith("Remarks")][:1]]
    rk = f"plan|{title}|{y}"
    key = f"ed|{rk}|{ss.n}"
    if key not in ss:
        saved = ss.drafts.get(rk) or get(rk)
        ss["base" + rk] = pd.DataFrame(saved) if saved else df
    cfg = {m: st.column_config.SelectboxColumn(m, options=["", "Planned", "Done", "Partial", "Missed"]) for m in MONTHS}
    out = st.data_editor(ss["base" + rk], key=key, column_config=cfg, hide_index=True, num_rows="dynamic")
    ss.drafts[rk] = out.to_dict("records")
    cells = out[MONTHS].fillna("").stack()
    used = cells[cells != ""]
    st.metric("Recorded month entries done", f"{100 * (used == 'Done').mean():.0f}%" if len(used) else "-")
    if st.button("Save work plan", type="primary"):
        put(rk, ss.drafts[rk])
        st.success(f"Saved for {y}.")
    sure = st.checkbox("I want to clear this year's entries")
    if st.button("Clear entries", disabled=not sure):
        db("delete from r where k=?", (rk,))
        ss.drafts.pop(rk, None)
        ss.n += 1
        st.rerun()
    st.download_button("Download (CSV)", out.to_csv(index=False), f"{title} {y[:4]}.csv", "text/csv")

def tbipc_plan():
    plan_page("TB IPC work plan", "TB_IPC_Work_Plan_from_Oct_2026-Sept_2027.xlsx", "TB IPC Work Plan 2026", "Monthly Implementation")

def ipc_plan():
    plan_page("IPC annual work plan", "IPC_Annual_Workplan_from_Oct_2026_to_Sept_2027.xlsx", "IPC Annual Workplan")

PILLARS = {"Hand hygiene": "hand", "PPE use": "ppe|protective|respirat", "Waste and sharps": "waste|sharp",
           "Environmental cleaning": "clean|environment|laundry", "Isolation and airborne": "isolat|ventilat|cough|triage|airborne",
           "Devices and care bundles": "device|bundle|catheter|inject|surg"}

def findings(recs):
    rows = []
    for p, v in recs:
        rk = "audit|" + "|".join(p)
        for s, (area, items) in enumerate(load_tool(TOOLS[p[0]])):
            pct = analyse(p[0], [v])[s]["pct"]
            for i, (_, text) in enumerate(items):
                if v.get(f"{s}|{i}") != "No":
                    continue
                sev = ("Critical" if re.search("sharp|needle|steril|isolat|blood|oxygen|post-exposure", text, re.I)
                       else "High" if pct < 60 else "Medium" if pct < 85 else "Low")
                k = f"capa|{rk}|{s}|{i}"
                a = get(k) or {}
                start = date.fromisoformat(v["date"]) if v.get("date") else date.today()
                due = date.fromisoformat(a["due"]) if a.get("due") else start + timedelta(days=dict(zip(SEV, (7, 14, 30, 90)))[sev])
                closed = date.fromisoformat(a["closed"]) if a.get("closed") else None
                status = a.get("status", "Open")
                flag = "Verified closed" if status == "Verified closed" else "Overdue" if due < date.today() else status
                rows.append(dict(key=k, Gap=text, Area=area, Ward=p[3], Year=p[1], Quarter=int(p[2]) + 1,
                                 Severity=sev, Flag=flag, Owner=a.get("owner", ""), Due=due, Status=status, Closed=closed))
    return rows

def overview():
    hero(FACILITY, "IPC performance dashboard")
    everything = audits()
    with st.expander("Filters", expanded=True):
        c = st.columns(3)
        fy = c[0].multiselect("Year", sorted({p[1] for p, _ in everything}))
        fq = c[1].multiselect("Quarter", range(4), format_func=QS.__getitem__)
        fm = c[2].multiselect("Month", MONTHS)
        c = st.columns(4)
        fw = c[0].multiselect("Ward / unit", WARDS)
        ft = c[1].multiselect("Audit type", TYPES)
        fa = c[2].multiselect("Audit tool", list(TOOLS))
        fs = c[3].multiselect("Severity", SEV)
        target = st.slider("Target compliance %", 50, 100, 85)
    recs = [(p, v) for p, v in everything
            if (not fy or p[1] in fy) and (not fq or int(p[2]) in fq) and (not fw or p[3] in fw)
            and (not ft or p[4] in ft) and (not fa or p[0] in fa)
            and (not fm or (v.get("date") and f"{date.fromisoformat(v['date']):%b}" in fm))]
    if not recs:
        st.info("No saved audits match. Fill an audit tool and click Save audit.")
        return
    scored = [(p, v, analyse(p[0], [v])) for p, v in recs]
    every = [r for _, _, res in scored for r in res]
    acts = [a for a in findings(recs) if not fs or a["Severity"] in fs]
    due = [a for a in acts if a["Status"] == "Verified closed" or a["Due"] < date.today()]
    ontime = [a for a in due if a["Status"] == "Verified closed" and a["Closed"] and a["Closed"] <= a["Due"]]
    k = st.columns(4)
    k[0].metric("Overall compliance", fmt(overall(every)))
    k[1].metric("Audits completed", len(recs))
    k[2].metric("Critical / high findings", sum(a["Severity"] in SEV[:2] for a in acts))
    k[3].metric("Actions closed on time", f"{100 * len(ontime) / len(due):.0f}%" if due else "None due")

    def grouped(groups):
        out = [dict(area=n, pct=overall(r), rating=rating(overall(r))) for n, r in groups.items()]
        bar([o for o in out if o["pct"] is not None])

    t1, t2, t3, t4 = st.tabs(["Wards and units", "Audit domains", "Trends and re-audit", "Corrective actions"])
    with t1:
        grouped({w: [r for p, _, res in scored if p[3] == w for r in res] for w in sorted({p[3] for p, _ in recs})})
    with t2:
        dom = {}
        for r in every:
            name = next((n for n, x in PILLARS.items() if re.search(x, r["area"], re.I)), "Other areas")
            dom.setdefault(name, []).append(r)
        grouped(dom)
    with t3:
        rows = []
        for y, q, t in sorted({(p[1], int(p[2]), p[0]) for p, _ in recs}):
            pct = overall([r for p, _, res in scored if (p[1], int(p[2]), p[0]) == (y, q, t) for r in res])
            if pct is not None:
                rows.append({"Period": f"{y} Q{q + 1}", "Audit": t, "Compliance %": pct})
        if rows:
            fig = px.line(pd.DataFrame(rows), x="Period", y="Compliance %", color="Audit", markers=True, range_y=[0, 105])
            fig.update_xaxes(type="category", categoryorder="category ascending")
            fig.add_hline(y=target, line_dash="dash", annotation_text="Target")
            st.plotly_chart(fig)
        st.markdown("**Re-audit of previously flagged gaps**")
        lookup = {tuple(p): v for p, v in everything}
        re_rows = []
        for p, v in recs:
            y, q = previous(p[1], int(p[2]))
            old = lookup.get((p[0], y, str(q), p[3], p[4]))
            for s, (_, items) in enumerate(load_tool(TOOLS[p[0]])) if old else []:
                for i, (_, text) in enumerate(items):
                    if old.get(f"{s}|{i}") == "No" and v.get(f"{s}|{i}") in ("Yes", "No"):
                        re_rows.append({"Gap": text, "Ward": p[3], "Period": f"{p[1]} Q{int(p[2]) + 1}",
                                        "Result": "Improved" if v[f"{s}|{i}"] == "Yes" else "Still failing"})
        if re_rows:
            st.dataframe(pd.DataFrame(re_rows), hide_index=True)
        else:
            st.caption("Appears once the same ward and audit type is saved in two consecutive quarters.")
    with t4:
        if not acts:
            st.success("No failed checkpoints for these filters.")
            return
        cols = ["Gap", "Area", "Ward", "Year", "Quarter", "Severity", "Flag", "Owner", "Due", "Status", "Closed"]
        edited = st.data_editor(
            pd.DataFrame(acts).set_index("key")[cols], hide_index=True, disabled=cols[:7],
            key=f"capa{ss.n}{fy}{fq}{fm}{fw}{ft}{fa}{fs}",
            column_config={"Status": st.column_config.SelectboxColumn(options=["Open", "In progress", "Verified closed"], required=True),
                           "Due": st.column_config.DateColumn(), "Closed": st.column_config.DateColumn()})
        if st.button("Save corrective actions", type="primary"):
            for key, r in edited.iterrows():
                closed = r["Closed"] if pd.notna(r["Closed"]) else date.today() if r["Status"] == "Verified closed" else None
                put(key, dict(owner=r["Owner"] or "", status=r["Status"], closed=closed if r["Status"] == "Verified closed" else None,
                              due=r["Due"] if pd.notna(r["Due"]) else None))
            ss.n += 1
            st.rerun()

def tbipc_audit(): audit_page("TB/IPC audit")
def patient_audit(): audit_page("Patient safety audit")
def staff_audit(): audit_page("Staff safety audit")

def final_report():
    hero("Final report", "Summary of all three audits for each year and quarter")
    ss.rp = pick_period("report")
    st.caption(meta())
    for x in headline():
        st.markdown("- " + x)
    st.subheader("Consecutive quarter comparison")
    st.dataframe(pd.DataFrame([r for t in TOOLS for r in quarters(t)]), hide_index=True)
    for tool in TOOLS:
        st.header(tool)
        res = results(tool)
        bar(res)
        for x in recommend(res):
            st.markdown("- " + x)
        ch = changes(tool, res)
        if ch:
            st.markdown("**Change by area since the previous quarter**")
            st.dataframe(pd.DataFrame(ch, columns=["Area", "Previous %", "Current %", "Change"]), hide_index=True)
        st.write(notes(tool))
    key = f"{ss.rp[0]}|{ss.rp[1]}"
    name = f"Oasis_report_{ss.rp[0][:4]}_Q{ss.rp[1] + 1}"
    if st.button("Save report for this quarter", type="primary"):
        db("insert or replace into f values(?,?,?)", (key, make_pdf(list(TOOLS)), make_pptx(list(TOOLS))))
    saved = db("select pdf,ppt from f where k=?", (key,))
    if saved:
        a, b = st.columns(2)
        a.download_button("Download PDF", saved[0][0], name + ".pdf", "application/pdf", on_click="ignore")
        b.download_button("Download PowerPoint", saved[0][1], name + ".pptx", on_click="ignore")
        if st.button("Delete saved report"):
            db("delete from f where k=?", (key,))
            st.rerun()

def restore():
    try:
        for k, v in json.load(ss.backup).items():
            put(k, v)
        ss.drafts, ss.n = {}, ss.n + 1
    except Exception:
        ss.load_error = "Choose a backup file downloaded from this dashboard."

# ---------- layout ----------
st.set_page_config(page_title="Oasis IPC dashboard", page_icon="🏥", layout="wide")
ss.setdefault("drafts", {})
ss.setdefault("n", 0)
ss.setdefault("rp", (YEARS[NOW_Y], NOW_Q))
apply_style()
pg = st.navigation([st.Page(f, title=t, default=f is overview) for f, t in [
    (overview, "Overview"), (tbipc_plan, "TB IPC work plan"), (ipc_plan, "IPC annual work plan"),
    (tbipc_audit, "TB/IPC audit tool"), (patient_audit, "Patient safety audit"),
    (staff_audit, "Staff safety audit"), (final_report, "Final report")]])
with st.sidebar:
    st.image(logo())
    st.download_button("Download backup", json.dumps({k: json.loads(v) for k, v in db("select k,v from r")}),
                       f"oasis_backup_{date.today()}.json", "application/json")
    st.file_uploader("Restore a backup", type="json", key="backup")
    if st.button("Restore") and ss.backup:
        restore()
    if "load_error" in ss:
        st.error(ss.pop("load_error"))
pg.run()
