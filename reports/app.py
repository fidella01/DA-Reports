"""
app.py - Report Maker v2
Upload many files (Excel, CSV, PDF) -> key numbers, plain-English summary,
interactive charts with filters, and a combined multi-day view.

Start:  python -m streamlit run app.py     (or double-click run_app.bat)
Needs:  pip install streamlit plotly   (plus the libraries from before)
Keep this file next to auto_report.py and insights.py.
"""
import html as _html
import tempfile
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

import auto_report
import history
import insights
from auto_report import build_report
from exports import make_excel, make_pdf
from insights import (ORDER, by_group, by_group_period, by_period, combine_files, fmt,
                      guess_columns, kpis, pick_date_source, plain_summary, prepare_view,
                      group_looks_wrong, overlapping_files, parse_renames, station_alerts,
                      station_moves, target_table)

PASSWORD = ""  # e.g. PASSWORD = "mysecret"  (leave "" for no password)
ALLOWED = ["csv", "tsv", "xlsx", "xls", "pdf", "json", "parquet"]
NAMES_FILE = Path(__file__).resolve().parent / "station_names.txt"
DEFAULT_NAMES = "A(12,13) = UTC A (12,13)\nB (14) = UTC B (14)\n"


def as_days(s):
    """Real dates when the labels are dates, so the chart axis shows days (not clock times)."""
    parsed = pd.to_datetime(s, format="%Y-%m-%d", errors="coerce")
    return parsed if parsed.notna().all() else s


def style_days(fig, days):
    if pd.api.types.is_datetime64_any_dtype(days):
        span = (days.max() - days.min()).days
        fig.update_xaxes(tickformat="%d %b", **({"dtick": "D1"} if span <= 20 else {}))
    else:
        fig.update_xaxes(type="category")
    fig.update_xaxes(title_text="")
    return fig

st.set_page_config(page_title="Report Maker", page_icon="📊", layout="wide")

APP_VERSION = "2026.12.11-d"
_old = [n for n, m in (("auto_report.py", auto_report), ("insights.py", insights))
        if getattr(m, "VERSION", None) != APP_VERSION]
if _old:
    st.error(f"⚠️ **These files are old: {', '.join(_old)}.** The app cannot work properly until they are replaced "
             "with the newest versions. Delete the old file in your 'reports' folder first, then copy the new one "
             "in. Its name must be exactly the same, with no '(1)' at the end.")
    st.stop()

# ---- Brand colours: change these two lines (and the same colours in run_app.bat) to restyle ----
BRAND_GREEN = "#17A34A"
BRAND_BLACK = "#111111"
# Station colours: all different from each other and from the brand green, so a line is never
# mistaken for the interface. Each station keeps the same colour on every chart.
PALETTE = ["#2563EB", "#F97316", "#7C3AED", "#DB2777", "#0891B2", "#CA8A04",
           "#4B5563", "#DC2626", "#9333EA", "#0EA5E9", "#B45309", "#BE185D"]


def short(x):
    """85,181,432 -> 85.2M, for a quick read next to the full number."""
    for n, s in [(1e9, "B"), (1e6, "M"), (1e3, "K")]:
        if abs(x) >= n:
            return f"{x / n:.1f}{s}"
    return f"{x:,.0f}"


def card(label, value, sub="", sub_class=""):
    return (f'<div class="kcard"><div class="lab">{_html.escape(str(label))}</div>'
            f'<div class="val">{_html.escape(str(value))}</div>'
            f'<div class="sub {sub_class}">{_html.escape(str(sub))}</div></div>')


def station_colors(names):
    return {n: PALETTE[i % len(PALETTE)] for i, n in enumerate(sorted(names))}


st.markdown(f"""<style>
.brand-bar {{background:{BRAND_BLACK};color:#fff;padding:14px 22px;border-radius:10px;
  border-bottom:4px solid {BRAND_GREEN};margin-bottom:14px;font-size:1.6rem;font-weight:700;}}
.brand-bar span {{color:{BRAND_GREEN};}}
[data-testid="stMetric"] {{background:#F1F5F2;border-left:5px solid {BRAND_GREEN};
  padding:12px 16px;border-radius:8px;}}
[data-testid="stSidebar"] {{border-right:3px solid {BRAND_GREEN};}}
.kgrid {{display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:14px;margin:6px 0 10px;}}
.kcard {{background:#F1F5F2;border-left:5px solid {BRAND_GREEN};padding:14px 18px;border-radius:8px;min-width:0;}}
.kcard .lab {{font-size:.85rem;color:#4B5563;}}
.kcard .val {{font-size:1.8rem;font-weight:600;line-height:1.25;color:#111;overflow-wrap:anywhere;}}
.kcard .sub {{font-size:.85rem;color:#4B5563;margin-top:4px;}}
.kcard .sub.up {{color:#166534;font-weight:600;}}
.kcard .sub.down {{color:#B91C1C;font-weight:600;}}
</style>""", unsafe_allow_html=True)


@st.cache_data(show_spinner="Reading your files...")
def load(keys):
    return combine_files(history.read_many([k[0] for k in keys]))


@st.cache_data(show_spinner="Building Excel file...")
def excel_bytes(d, label, group, alerts, target):
    return make_excel(d, label, group, alerts, target)


@st.cache_data(show_spinner="Building PDF...")
def pdf_bytes(d, label, group, alerts, target):
    return make_pdf(d, label, group, alerts, target)


@st.cache_data(show_spinner="Building full report...")
def full_report(name, data):
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / Path(name).name
        src.write_bytes(data)
        out = Path(tmp) / "r.html"
        build_report(src, output=str(out), title=f"Report: {src.stem}")
        return out.read_text(encoding="utf-8")


# ---------- password ----------
if PASSWORD and st.text_input("Password", type="password") != PASSWORD:
    st.info("Enter the password to continue.")
    st.stop()

# ---------- sidebar: upload ----------
st.sidebar.caption(f"Version {APP_VERSION}")
st.sidebar.header("1. Add new files")
uploaded = st.sidebar.file_uploader("Add today's file(s): Excel, CSV or PDF", type=ALLOWED,
                                    accept_multiple_files=True)
seen = st.session_state.setdefault("seen", {})
for f in uploaded or []:
    data = f.getvalue()
    h = history.sha(data)
    if seen.get(f.name) == h:
        continue
    seen[f.name] = h
    status = history.add_file(f.name, data)
    if status == "added":
        st.sidebar.success(f"Saved: {f.name}")
    elif status == "updated":
        st.sidebar.info(f"Updated (the file was different): {f.name}")
    elif status == "unchanged":
        st.sidebar.info(f"Already saved, skipped: {f.name}")
    else:
        st.sidebar.warning(f"{f.name} has the same content as {status.split(':', 1)[1]}. Skipped.")

saved = history.list_files()
st.sidebar.caption(f"📁 {len(saved)} file(s) saved. They stay here, so add each day only once.")

st.markdown('<div class="brand-bar">📊 Report <span>Maker</span></div>', unsafe_allow_html=True)
if not saved:
    st.write("Turn your daily files into clear numbers, trends and a short summary.")
    c1, c2, c3 = st.columns(3)
    c1.markdown("### 1️⃣ Add a file\nUse the panel on the left. Add one day, or many at once.")
    c2.markdown("### 2️⃣ It is saved\nCome back tomorrow and add only the new day. Your history stays.")
    c3.markdown("### 3️⃣ Read the trends\nNumbers, a plain summary and charts you can click.")
    st.stop()

raw, problems = load(tuple((s["name"], s["hash"]) for s in saved))
for name, msg in problems:
    st.warning(f"Skipped **{name}**: {msg}")
if raw.empty:
    st.error("No data could be read from the saved files.")
    st.stop()
for msg in overlapping_files(raw):
    st.warning(msg)

if "Table title" in raw.columns:
    raw = raw.rename(columns={"Table title": "Station (heading above each table)"})

# ---------- sidebar: columns + filters ----------
helpers = ["Source file", "File date", "File days"]
cols = [c for c in raw.columns if c not in helpers]
g0, v0, d0 = guess_columns(raw)

st.sidebar.header("2. What do you want to see?")
value = st.sidebar.selectbox("Which numbers?", cols, index=cols.index(v0) if v0 in cols else 0,
                             help="The column with the figures to add up, e.g. MOMO RECORD or an amount.")
FROM_NAME = "(use the date in the file name)"
date_opts = [FROM_NAME, ORDER] + cols
best = pick_date_source(raw, d0)
default_date = FROM_NAME if best is None else best
with st.sidebar.expander("Advanced: change the columns"):
    group_col = st.selectbox("Column with the station names", cols,
                             index=cols.index(g0) if g0 in cols else 0)
    date_choice = st.selectbox("Where do the dates come from?", date_opts,
                               index=date_opts.index(default_date))
    drop_totals = st.checkbox("Ignore TOTAL rows", value=True, help="Stops totals being counted twice.")
    label = st.text_input("Name for the numbers", value=str(value))
    rn_text = st.text_area("Rename stations (one per line: old name = new name)", height=110,
                           value=NAMES_FILE.read_text(encoding="utf-8") if NAMES_FILE.exists() else DEFAULT_NAMES)
    if st.button("Save these names"):
        NAMES_FILE.write_text(rn_text, encoding="utf-8")
        st.success("Saved")

if group_col == value:
    st.sidebar.warning("The station names and the numbers are the same column. "
                       "Open 'Advanced' and pick the column with the station names.")
d = prepare_view(raw, group_col, value, None if date_choice == FROM_NAME else date_choice, drop_totals,
                 parse_renames(rn_text))
if d.empty:
    st.error("Nothing to show with these choices. Open 'Advanced: change the columns' in the left panel.")
    st.stop()
# plain wording for the screen: "station" unless the column clearly means something else
group = "station" if group_col.lower().startswith("station") else str(group_col).lower()

st.sidebar.caption(f"Days found: {len(by_period(d))} (from {raw['Source file'].nunique()} files)")
d_all = d.copy()  # everything read, before any filter
left_out = sorted(set(raw["Source file"]) - set(d["Source file"]))
if left_out:
    first_cols = ", ".join(c for c in raw.loc[raw["Source file"] == left_out[0]].dropna(axis=1, how="all").columns
                           if c not in helpers)
    st.warning(f"⚠️ **{len(left_out)} file(s) were read but left out**, because they have no usable figures in "
               f"'{value}' or no station names: {', '.join(left_out[:5])}{' ...' if len(left_out) > 5 else ''}. "
               f"The first one has these columns: {first_cols}. If one of them is the right column, choose it "
               "under 'Which numbers?', or tell me what the columns are called.")
    st.caption(f"First rows of {left_out[0]}, exactly as the app read them:")
    st.dataframe(raw.loc[raw["Source file"] == left_out[0]].dropna(axis=1, how="all").drop(columns=helpers, errors="ignore").head(6),
                 hide_index=True, use_container_width=True)
undated = sorted(d.loc[d["Period"].isna(), "Source file"].unique())
if undated:
    st.warning(f"⚠️ I could not read a date from {len(undated)} file name(s), so they are shown by file name "
               f"and left out of the date range: {', '.join(undated[:5])}{' ...' if len(undated) > 5 else ''}. "
               "Put the date in the file name (for example 05-10-2026) or choose a date column under "
               "Advanced.")
COLORS = station_colors(d["Group"].unique())
st.sidebar.header("3. Filter")
chosen = st.sidebar.multiselect(f"Which {group}s?", sorted(d["Group"].unique()),
                                placeholder=f"All {group}s. Click here to pick specific ones.")
if chosen:
    d = d[d["Group"].isin(chosen)]
st.sidebar.caption(f"Showing {d['Group'].nunique()} {group}(s)")
data_range = ""
if d["Period"].notna().any():
    lo, hi = d["Period"].min().date(), d["Period"].max().date()
    st.sidebar.caption(f"Data from {lo:%d %b %Y} to {hi:%d %b %Y}")
    data_range = f"The app has data from {lo:%d %b %Y} to {hi:%d %b %Y}."
    if lo != hi:
        mode = st.sidebar.selectbox("Period", ["All data", "Last 7 days", "Last 30 days", "A month",
                                               "Custom dates"],
                                    help="'Last' means the last days in your data.")
        start = end = None
        if mode == "Last 7 days":
            start, end = hi - pd.Timedelta(days=6), hi
        elif mode == "Last 30 days":
            start, end = hi - pd.Timedelta(days=29), hi
        elif mode == "A month":
            months = list(d["Period"].dropna().dt.to_period("M").unique())
            months.sort()
            pick = st.sidebar.selectbox("Month", months, index=len(months) - 1,
                                        format_func=lambda m: m.strftime("%B %Y"))
            start, end = pick.start_time.date(), pick.end_time.date()
        elif mode == "Custom dates":
            rng = st.sidebar.date_input("Dates", value=(lo, hi))
            if isinstance(rng, tuple) and len(rng) == 2:
                start, end = rng
        if start is not None:
            start, end = pd.Timestamp(start), pd.Timestamp(end)
            d = d[d["Period"].isna() | ((d["Period"] >= start) & (d["Period"] < end + pd.Timedelta(days=1)))]
if d.empty:
    st.warning("No data in these dates or stations. " + data_range + " Change the filters in the left panel.")
    st.stop()

st.sidebar.header("4. Targets & alerts")
target = st.sidebar.number_input(f"Daily target per {group} (0 = no target)", min_value=0.0, value=0.0,
                                 step=100000.0, format="%.0f")
drop = st.sidebar.slider("Alert when sales drop by more than (%)", 5, 60, 20)

k, g, p = kpis(d), by_group(d), by_period(d)
bad_group = group_looks_wrong(d)
alerts = station_alerts(d, target, drop).iloc[0:0] if bad_group else station_alerts(d, target, drop)

if bad_group:
    st.warning(f"⚠️ I could not find the station names in your files ({d['Group'].nunique()} different "
               "values found, many with digits). Open **Advanced: change the columns** in the left panel "
               "and pick the column that holds the station names. Alerts are off until then.")
else:
    names = sorted(d["Group"].unique())
    st.success(f"✅ Found {len(names)} {group}s: {', '.join(names[:6])}{' ...' if len(names) > 6 else ''}"
               f"  |  Adding up: **{label}**")
with st.expander("🔍 What the app read from your files (check the columns here)"):
    st.caption("If the headings or columns look wrong or shifted, tell me what you see here.")
    st.dataframe(raw.drop(columns=helpers).head(25), hide_index=True, use_container_width=True)

# ---------- tabs ----------
t1, t2, t3, t4, t5, t6 = st.tabs(["📌 Overview", "📈 Trends", f"🏷️ By {group}",
                                  f"🚨 Alerts ({len(alerts)})", "⬇️ Downloads", "📁 Files"])

with t1:
    st.subheader("In plain words")
    for line in plain_summary(d, label, group):
        st.markdown(f"- {line}")
    st.caption(f"Based on {len(saved)} saved file(s).")
    st.subheader("Key numbers")
    chg = k["change_pct"]
    if chg is None:
        last_sub, last_cls = "per day in the latest report (only one day so far)", ""
    else:
        last_sub = f"{'▲' if chg >= 0 else '▼'} {abs(chg):.1f}% compared with the report before"
        last_cls = "up" if chg >= 0 else "down"
    st.markdown('<div class="kgrid">'
                + card(f"Total {label}", f"{k['total']:,.0f}", f"about {short(k['total'])}")
                + card("Average per day", f"{k['avg_per_day']:,.0f}", f"over {k['days']} day(s)")
                + card(f"Top {group}", k["best_group"], f"{k['best_group_value']:,.0f} in total")
                + card("Latest report, per day", f"{k['latest_value']:,.0f}", last_sub, last_cls)
                + '</div>', unsafe_allow_html=True)
    if k["groups"] > 1:
        st.caption(f"Lowest {group}: {k['worst_group']} ({fmt(k['worst_group_value'])})")
    if len(alerts):
        st.warning(f"🚨 {len(alerts)} alert(s) for the latest report. See the Alerts tab.")
    else:
        st.success("✅ No alerts for the latest report.")

with t2:
    if len(p) < 2:
        st.info(f"Only {len(p)} day found, so there is no trend yet. "
                f"Dates found: {', '.join(map(str, p.index))}. "
                "A trend needs the days to be separate: either one file per day, or a file that shows "
                "each day on its own (a date column, or a column for each day). "
                "You can also try 'Where do the dates come from?' under Advanced in the left panel.")
    else:
        tr = p.reset_index()
        tr.columns = ["Day", "Value"]
        tr["Change vs previous day %"] = (tr["Value"].pct_change() * 100).round(1)
        plot = tr.assign(Day=as_days(tr["Day"]))
        fig = px.line(plot, x="Day", y="Value", markers=True, title=f"Total {label} per day",
                      labels={"Value": label})
        fig.update_traces(line_color=BRAND_BLACK, marker_color=BRAND_GREEN)
        st.plotly_chart(style_days(fig, plot["Day"]), use_container_width=True)

        gp, moves = by_group_period(d), station_moves(d)
        names = sorted(gp["Group"].unique())
        mode = st.radio(f"Which {group}s to show", ["All", "Top 5", "Biggest risers", "Biggest fallers",
                                                    "I will choose"], horizontal=True)
        if mode == "Top 5":
            show = list(g.head(5).index)
        elif mode == "Biggest risers":
            show = list(moves.sort_values("Change %", ascending=False).head(3)["Name"])
        elif mode == "Biggest fallers":
            show = list(moves.sort_values("Change %").head(3)["Name"])
        elif mode == "I will choose":
            show = st.multiselect(f"Pick {group}s", names, default=names[:3])
        else:
            show = names
        sel = gp[gp["Group"].isin(show)]
        if sel.empty:
            st.info(f"No {group}s to show with this choice.")
        else:
            sel = sel.assign(Day=as_days(sel["Day"]))
            fig = px.line(sel, x="Day", y="Value", color="Group", markers=True,
                          color_discrete_map=COLORS, title=f"{label} per day, by {group}",
                          labels={"Group": group.capitalize(), "Value": label})
            fig.update_layout(legend=dict(orientation="h", y=-0.25, title_text=""))
            st.plotly_chart(style_days(fig, sel["Day"]), use_container_width=True)

        if len(moves):
            st.markdown(f"**How each {group} changed, first day to last day**")
            c1, c2 = st.columns(2)
            cols_ = ["Name", "First", "Last", "Change %"]
            c1.caption("Rising fastest")
            c1.dataframe(moves.sort_values("Change %", ascending=False).head(3)[cols_].round(0),
                         hide_index=True, use_container_width=True)
            c2.caption("Falling fastest")
            c2.dataframe(moves.sort_values("Change %").head(3)[cols_].round(0),
                         hide_index=True, use_container_width=True)
        st.markdown("**Day-by-day change**")
        st.dataframe(tr.rename(columns={"Value": label}), hide_index=True, use_container_width=True)

with t3:
    gt = g.rename("Total").reset_index().rename(columns={"Group": "Name"})
    gt["Share %"] = (gt["Total"] / gt["Total"].sum() * 100).round(1)
    left, right = st.columns([3, 2])
    fig3 = px.bar(gt.sort_values("Total"), x="Total", y="Name", orientation="h", color="Name",
                  color_discrete_map=COLORS, title=f"{label} by {group}",
                  labels={"Total": label, "Name": group})
    fig3.update_layout(showlegend=False)
    left.plotly_chart(fig3, use_container_width=True)
    show = gt.rename(columns={"Name": f"{group} ", "Total": f"{label} (total)"})
    right.dataframe(show, hide_index=True, use_container_width=True)

with t4:
    st.caption(f"Checks the latest report ({k['latest_label']}) against your target and against each "
               f"{group}'s own history. Set the target and sensitivity in the left panel.")
    if len(alerts):
        for r in alerts.itertuples():
            (st.error if r.Level == "High" else st.warning)(f"**{r.Name}**: {r.Why}")
        st.dataframe(alerts, hide_index=True, use_container_width=True)
    else:
        st.success("Nothing to flag: every " + group + " is within its normal range.")
    if target:
        st.subheader(f"How often each {group} reached the target of {fmt(target)} per day")
        tt = target_table(d, target)
        st.dataframe(tt, hide_index=True, use_container_width=True)
        st.plotly_chart(px.bar(tt, x="Name", y="Hit rate %", range_y=[0, 100],
                               title="Days target met (%)",
                               color_discrete_sequence=[BRAND_GREEN]), use_container_width=True)

with t5:
    st.subheader("Reports to send")
    c1, c2 = st.columns(2)
    c1.download_button("📗 Download Excel report", excel_bytes(d, label, group, alerts, target),
                       "sales_report.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    c2.download_button("📕 Download PDF report", pdf_bytes(d, label, group, alerts, target),
                       "sales_report.pdf", "application/pdf")
    st.caption("Both include the summary, key numbers, alerts and trends for the dates and "
               f"{group}s currently selected in the left panel.")
    st.subheader("Detailed automatic report for each file")
    pick = st.selectbox("Choose a saved file", [s["name"] for s in saved], key="pick_report")
    try:
        html_doc = full_report(pick, history.read_file(pick))
        st.download_button(f"⬇️ Detailed report for {pick}", html_doc, f"{Path(pick).stem}_report.html",
                           "text/html", key="dl_pick")
    except Exception as ex:
        st.warning(f"{pick}: {ex}")

with t6:
    st.caption("Everything you added is kept here, so you only add each day once. The files live in the "
               "'history' folder next to app.py. Back that folder up.")
    info = raw.groupby("Source file").agg(start=("File date", "first"), days=("File days", "first"),
                                          rows=("File days", "size"))
    used = d_all.groupby("Source file").agg(rows=("Value", "size"), first=("Period", "min"), last=("Period", "max"))
    table = []
    for s in saved:
        stem = Path(s["name"]).stem
        row = info.loc[stem] if stem in info.index else None
        u = used.loc[stem] if stem in used.index else None
        if u is None or pd.isna(u["first"]):
            date_used = "no date" if u is not None else ""
        elif u["first"] == u["last"]:
            date_used = str(u["first"].date())
        else:
            date_used = f"{u['first'].date()} to {u['last'].date()}"
        table.append({"File": s["name"],
                      "Date in file name": "" if row is None or pd.isna(row["start"]) else str(row["start"].date()),
                      "Date the app used": date_used,
                      "Rows used": 0 if u is None else int(u["rows"]),
                      "Status": "Used" if u is not None else "LEFT OUT",
                      "Added on": s["added"].replace("T", " ")})
    st.dataframe(pd.DataFrame(table), hide_index=True, use_container_width=True)
    st.subheader("Remove files")
    to_remove = st.multiselect("Pick the files to remove (for example one added by mistake)",
                               [s["name"] for s in saved])
    if to_remove and st.button(f"Remove {len(to_remove)} file(s)"):
        history.remove(to_remove)
        for n in to_remove:
            st.session_state["seen"].pop(n, None)
        st.rerun()
    with st.expander("Remove everything"):
        sure = st.checkbox("Yes, delete ALL saved files. This cannot be undone.")
        if sure and st.button("Delete all saved files"):
            history.remove([s["name"] for s in saved])
            st.session_state["seen"].clear()
            st.rerun()

    with st.expander("🔎 Check the numbers (the data behind every chart)"):
        st.caption("One row per station per file, after cleaning names and removing TOTAL rows. "
                   "If a chart looks wrong, compare these rows with your original file.")
        vlabel = label if label.lower() != group.lower() else f"{label} (value)"
        view = d.rename(columns={"Group": group.capitalize(), "Value": vlabel, "Period": "Date",
                                 "Days": "Days covered", "Source file": "File"})
        view["Date"] = view["Date"].dt.date
        view = view[["Date", group.capitalize(), vlabel, "Days covered", "File"]]
        st.dataframe(view, hide_index=True, use_container_width=True)
        st.download_button("⬇️ Download these rows as CSV", view.to_csv(index=False).encode("utf-8"),
                           "checked_numbers.csv", "text/csv")
