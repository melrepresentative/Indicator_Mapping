"""
Partner Report -> MIS Input  (Streamlit)

Upload the MIS input file and partner LF reports, check the detected details,
and download the filled MIS file. Matching is by Indicator_Code; there is no mapping file.
"""
from collections import Counter

import pandas as pd
import streamlit as st

import converter as cv

st.set_page_config(page_title="Partner Report → MIS Input", page_icon="📊", layout="wide")

st.markdown(
    """
    <style>
      h1, h2, h3 {color:#2A3357;}
      .stDownloadButton button, .stButton button {border-radius:999px;}
      div[data-testid="stMetricValue"] {color:#485B9A;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("Partner Report → MIS Input")
st.caption("Upload the MIS input file and the partner LF reports. The app matches rows by Indicator_Code and fills "
           "Annual_Target and Q3 / Q4 achievement into the MIS file.")

APP_VERSION = "2026-12-30d"
if getattr(cv, "VERSION", None) != APP_VERSION:
    st.warning("app.py and converter.py are from different versions. Download both files again and "
               "replace the old ones in this folder.")

with st.sidebar:
    st.header("Options")
    ytd_add = st.toggle("Q4_YTD = Q3 + Q4 for cumulative counts", value=True,
                        help="On: year-to-date, as the template asks (Q4_YTD = Q3 achievement + Q4 achievement). "
                             "Point-in-time and stock indicators always use the quarter's own value. "
                             "Off: Q4_YTD = Q4 achievement exactly as reported.")
    repair = st.checkbox("Repair broken Check formulas", value=True,
                         help="The template's Check columns show #REF! because a column was deleted. This rebuilds them.")

# ------------------------------------------------------------------ step 1: MIS file
st.subheader("1. Upload the MIS input file")
up_mis = st.file_uploader("MIS_Input_[Project]_[Year].xlsx (empty template, or a file you filled before)", type="xlsx")
if not up_mis:
    st.info("Upload the MIS input file first. Codes and entry types come from its Indicator_List sheet. "
            "If it already has rows (for example from Q3), matching rows are updated and new ones are added.")
    st.stop()
mis_bytes = up_mis.getvalue()
try:
    cfg = cv.load_config(mis_bytes)
except Exception as e:  # noqa: BLE001
    st.error(f"Could not read the MIS file: {e}")
    st.stop()

# ------------------------------------------------------------------ step 2: partner reports
st.subheader("2. Upload partner LF reports")
files = st.file_uploader("Drop one or more partner report files (.xlsx)", type="xlsx", accept_multiple_files=True)
if not files:
    st.info("File names like **CHAIN_KDHW_M&E Report_2026_Q3_....xlsx** give the project, partner, year and quarter. "
            "Upload all partners together: files that have an Indicator_Code column (like KDHW) supply the codes for "
            "files that don't.")
    st.stop()

reports, failed = [], []
for f in files:
    try:
        reports.append(cv.parse_report(f.getvalue(), f.name, cfg))
    except Exception as e:  # noqa: BLE001
        failed.append((f.name, str(e)))
for name, err in failed:
    st.error(f"**{name}**: {err}")
if not reports:
    st.stop()

# ------------------------------------------------------------------ step 3: check detected details
st.subheader("3. Check what the app found")
st.caption("Project, Partner, Year and Quarter come from the file name; State_Region from the report. Fix anything wrong here.")
rows = []
for r in reports:
    rows.append({
        "File": r.filename,
        "Project": r.project,
        "Partner": r.partner_key,
        "State_Region": r.state_detected or None,
        "Year": r.year,
        "Quarter": r.report_quarter,
        "Indicator rows found": len(r.records),
        "Has Indicator_Code": "yes" if any(x.code_raw for x in r.records) else "no",
    })
edited = st.data_editor(
    pd.DataFrame(rows),
    hide_index=True,
    width="stretch",
    disabled=["File", "Indicator rows found", "Has Indicator_Code"],
    column_config={
        "State_Region": st.column_config.SelectboxColumn(options=cfg.states),
        "Project": st.column_config.SelectboxColumn(options=cfg.projects),
        "Quarter": st.column_config.NumberColumn(min_value=1, max_value=4, step=1),
        "Year": st.column_config.NumberColumn(format="%d", step=1),
    },
)
overrides = {}
for _, e in edited.iterrows():
    overrides[e.File] = {"project": e.Project or "", "partner": e.Partner or "",
                         "state": e.State_Region if isinstance(e.State_Region, str) else "", "year": int(e.Year)}
for r in reports:
    r.report_quarter = int(edited.loc[edited.File == r.filename, "Quarter"].iloc[0])

# ------------------------------------------------------------------ step 4: unmatched rows
first = cv.convert(reports, cfg, overrides, ytd_add=ytd_add)
picks = {}
if first.unmatched:
    um = pd.DataFrame(first.unmatched)
    for col in ("ID", "Indicator", "Suggested", "Partner", "Where", "File"):
        if col not in um.columns:
            um[col] = ""
    if "Group" not in um.columns:  # older converter.py: build the group key here
        um["Group"] = um["ID"].fillna("").astype(str).where(um["ID"].fillna("").astype(str) != "",
                                                             um["Indicator"].fillna("").astype(str))
    grp = (um.groupby("Group", sort=False)
             .agg(ID=("ID", "first"), Indicator=("Indicator", "first"), Suggested=("Suggested", "first"),
                  Partners=("Partner", lambda x: ", ".join(sorted(set(x)))), Rows=("Where", "size"))
             .reset_index())
    st.subheader("4. Pick codes for rows without a match")
    st.caption(f"{len(um)} rows in {len(grp)} indicators have no Indicator_Code in any uploaded file. Pick a code to "
               "include an indicator (it applies to every partner listed), or leave it blank to leave it out. "
               "Picks are used for this run only.")
    names = {c: r.Indicator for c, r in cfg.indicator_list.iterrows()}
    options = [""] + [f"{c} — {n[:70]}" for c, n in names.items()]
    grp.insert(0, "Pick", "")
    ed = st.data_editor(
        grp[["Pick", "ID", "Indicator", "Suggested", "Partners", "Rows", "Group"]],
        hide_index=True, width="stretch", key="picker",
        disabled=["ID", "Indicator", "Suggested", "Partners", "Rows", "Group"],
        column_config={"Pick": st.column_config.SelectboxColumn("Pick a code", options=options, width="large"),
                       "Group": None},
    )
    chosen = {g: p.split(" — ")[0] for g, p in zip(ed.Group, ed.Pick) if p}
    for _, r in um.iterrows():
        if r.Group in chosen:
            picks[(r.File, r.Where)] = chosen[r.Group]
    step = "5"
else:
    step = "4"

# ------------------------------------------------------------------ review and download
st.subheader(f"{step}. Review and download")
res = cv.convert(reports, cfg, overrides, picks, ytd_add=ytd_add)
data = cv.write_workbook(res, mis_bytes, repair=repair)

lv = Counter(f.level for f in res.flags)
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Target rows", len(res.target_rows))
c2.metric("Achievement rows", len(res.ach_rows))
c3.metric("Left out (no code)", len(res.unmatched))
c4.metric("Need a look", lv["error"] + lv["warning"])
c5.metric("Notes", lv["info"])

projects = sorted({r["Project"] for r in res.ach_rows}) or ["Project"]
years = sorted({str(r["Year"]) for r in res.ach_rows}) or ["Year"]
fname = f"MIS_Input_{'+'.join(projects)}_{'+'.join(years)}.xlsx"
st.download_button(f"⬇ Download {fname}", data, file_name=fname, type="primary",
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
st.caption("The file also has a Conversion_Log sheet listing everything below.")

tab_issue, tab_t, tab_a, tab_skip = st.tabs(["Needs a look", "Target", "Achievement", "Notes and skipped rows"])
flag_df = pd.DataFrame([f.__dict__ for f in res.flags]) if res.flags else pd.DataFrame(columns=["level", "partner", "source", "code", "message"])
flag_df.columns = ["Level", "Partner", "Source", "Indicator_Code", "Message"]
with tab_issue:
    d = flag_df[flag_df.Level.isin(["error", "warning"])]
    if d.empty:
        st.success("Nothing needs a look.")
    else:
        st.dataframe(d, hide_index=True, width="stretch")
with tab_t:
    t = pd.DataFrame(res.target_rows)
    if not t.empty:
        st.dataframe(t[["Project", "Partner", "Year", "Indicator_Code", "Indicator", "Annual_Target", "Remarks"]],
                     hide_index=True, width="stretch")
with tab_a:
    a = pd.DataFrame(res.ach_rows)
    if not a.empty:
        st.dataframe(a[["Project", "Partner", "Year", "State_Region", "Indicator_Code", "Indicator", "Entry_Type",
                        "Q1_YTD", "Q2_YTD", "Q3_YTD", "Q4_YTD", "Remarks"]], hide_index=True, width="stretch")
with tab_skip:
    st.dataframe(flag_df[flag_df.Level == "info"], hide_index=True, width="stretch")

with st.expander("How the app works"):
    st.markdown(
        """
- **Project, Partner, Year, Quarter** come from the file name (CHAIN_BPHWT_M&E Report_2026_Q3_... gives CHAIN,
  BPHWT, 2026, Q3). Fix them at step 3 if needed.
- **Matching:** 1) the file's own Indicator_Code column, 2) the same LF ID (or wording) in another uploaded file
  that has a code, 3) the exact indicator name in the MIS file's Indicator_List. Anything else is listed at step 4.
- **Annual_Target** = the LF's annual / period target column (e.g. *2026 May - 2026 Dec*), one row per
  Project + Partner + Year + code. Blank or TBC stays empty and is listed.
- **Achievement** = the Q3 Achievement and Q4 Achievement columns. Q3_YTD = Q3. Q4_YTD = Q3 + Q4 for cumulative
  counts (switch in the sidebar); point-in-time and facility / committee counts use the Q4 value.
- Percentages and rates are left out (MIS rule). Rows that map to the same code are added together.
- Every run adds a Conversion_Log sheet to the downloaded file.
        """
    )
