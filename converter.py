"""
Partner report -> MIS input file converter.

Reads any partner report layout:
  * every sheet is scanned and the header row is found automatically
  * columns are recognised by name (Indicator_Code, ID, indicator, target, achievement/actual/result,
    Q1..Q4 / Jan-Mar ... Oct-Dec / YTD / annual or period target, quarter, year, state, partner, project)
  * wide layouts (one column per quarter, also two-row headers) and long layouts (a Quarter column)
Rows are matched to the MIS file's Indicator_List by Indicator_Code. Where a partner file has no code
column, the code is taken from another uploaded file that has the same LF ID or wording (e.g. KDHW, IEC+CHDN),
then from an exact indicator name in the MIS file. Anything left over is returned as "unmatched" so the app
can ask the user to pick a code. There is no mapping file.

Command line:
    py converter.py "reports/*.xlsx" --mis "MIS_Input_[Project]_[Year].xlsx" -o MIS_Input_CHAIN_2026.xlsx
"""
from __future__ import annotations

import datetime as dt
import difflib
import io
import re
import sys
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
import pandas as pd

VERSION = "2026-12-30d"
HERE = Path(__file__).parent

# Built-in rules (there is no mapping file any more)
STATE_ALIASES = {"karen": "Kayin", "kayin": "Kayin", "karenni": "Kayah", "kayah": "Kayah", "mon": "Mon",
                 "tanintharyi": "Tanintharyi", "chin": "Chin", "kachin": "Kachin", "rakhine": "Rakhine"}
# Codes that are a running stock (facilities, committees): Q4_YTD = the Q4 value, never Q3 + Q4.
STOCK_CODES = {"T02-05-I01", "T02-04-I03", "T02-03-I01", "T02-02-I04", "T02-01-I01"}
CHECKS = [
    ("T01-02-I09", "T01-02-I08", "Diarrhoea treated must not exceed diarrhoea cases"),
    ("T01-02-I11", "T01-02-I10", "Pneumonia treated must not exceed pneumonia cases"),
    ("T01-02-I03", "T01-02-I02", "ANC4 must not exceed ANC1"),
    ("T01-02-I05", "T01-02-I04", "Institutional deliveries must not exceed deliveries"),
    ("T14-02-I02", "T14-02-I01", "Staff trained on PSEA must not exceed staff"),
    ("T14-02-I04", "T14-02-I03", "Offices with PSEA mechanism must not exceed offices"),
    ("T14-01-I02", "T14-01-I01", "Feedback addressed must not exceed feedback received"),
]
def _find_template() -> Path:
    """Look for the template in templates/ or next to this file, under any MIS_Input*.xlsx name."""
    for c in [HERE / "templates" / "MIS_Input_template.xlsx", HERE / "MIS_Input_template.xlsx"]:
        if c.exists():
            return c
    for folder in (HERE / "templates", HERE):
        if folder.is_dir():
            for c in sorted(folder.glob("MIS_Input*.xlsx")):
                if not c.name.startswith("~$"):
                    return c
    return HERE / "templates" / "MIS_Input_template.xlsx"


DEFAULT_TEMPLATE = _find_template()

NOT_REPORTED = {"tbc", "tbd", "na", "n/a", "-", "--", "nil", "none", "pending", "nr"}
CODE_RE = re.compile(r"^T\d{2}-\d{2}-I\d{2}$", re.I)
ID_RE = re.compile(r"^[A-Z]{1,4}\s*\d+(\.\d+)*[a-z]?$", re.I)
PERCENT_RE = re.compile(r"^\s*(percentage|percent|proportion|%|rate\b|ratio\b)|\(%\)|\bin %", re.I)
MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split()
SKIP_HDR = re.compile(r"comment|reason|remark|note|deviation|variance|definition|calculation|source|verification|"
                      r"baseline|hierarchy|strategy|%|percent|disaggreg|frequency|means of", re.I)


# =========================================================================== helpers
@dataclass
class Flag:
    level: str          # error | warning | info
    partner: str
    source: str
    code: str
    message: str


CODE_FIND = re.compile(r"T\s*(\d{1,2})\s*[-_.\u2010-\u2015\u2212 ]?\s*(\d{1,2})\s*[-_.\u2010-\u2015\u2212 ]?\s*I\s*(\d{1,2})", re.I)


def canon_code(v) -> str:
    """'t01-01-i01', ' T01–01–I01 ', 'T01 01 I01 (OPD)' -> 'T01-01-I01'. '' if no code in it."""
    if v is None or isinstance(v, bool):
        return ""
    s = re.sub(r"[\u00a0\u200b\u200c\u200d\u2060\ufeff]", " ", str(v))
    m = CODE_FIND.search(s)
    return f"T{int(m.group(1)):02d}-{int(m.group(2)):02d}-I{int(m.group(3)):02d}" if m else ""


def parse_num(v):
    """(number or None, status) status: ok | blank | not_reported | percent | text"""
    if v is None:
        return None, "blank"
    if isinstance(v, bool):
        return None, "text"
    if isinstance(v, (int, float)):
        return float(v), "ok"
    s = str(v).strip()
    if s == "":
        return None, "blank"
    if s.lower() in NOT_REPORTED:
        return None, "not_reported"
    if s.endswith("%"):
        return None, "percent"
    try:
        return float(s.replace(",", "")), "ok"
    except ValueError:
        return None, "text"


def clean(v):
    if v is None:
        return None
    return int(v) if float(v).is_integer() else round(v, 4)


def norm(s) -> str:
    return re.sub(r"\s+", " ", str(s if s is not None else "").replace("_", " ")).strip().lower()


def ntext(s) -> str:
    """normalise indicator wording for matching"""
    s = norm(s)
    s = re.sub(r"\(cumulative\)|\(unique count\)", "", s)
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def quarter_of(text) -> int | None:
    """Q3, Quarter 3, 3rd quarter, Jul-Sep, 2026-Q3 ... -> 3"""
    if text is None:
        return None
    if isinstance(text, (int, float)) and float(text) in (1, 2, 3, 4):
        return int(text)
    t = norm(text)
    m = re.search(r"(?<![a-z])q\s*([1-4])(?!\d)", t) or re.search(r"quarter\s*([1-4])\b", t) \
        or re.search(r"\b([1-4])(?:st|nd|rd|th)\s*quarter", t)
    if m:
        return int(m.group(1))
    ms = [MONTHS.index(w[:3]) + 1 for w in re.findall(r"[a-z]+", t) if w[:3] in MONTHS]
    if len(ms) >= 2:
        a, b = ms[0], ms[-1]
        if b - a == 2 and a in (1, 4, 7, 10):
            return (a + 2) // 3
    return None


def is_period_range(text) -> bool:
    """'2026 May - 2026 Dec', 'Jan-Dec 2026', 'LoP' style headers that are not a single quarter"""
    t = norm(text)
    ms = [w[:3] for w in re.findall(r"[a-z]+", t) if w[:3] in MONTHS]
    return (len(ms) >= 2 or bool(re.search(r"20\d\d\s*-\s*20\d\d", t))) and quarter_of(t) is None


def _as_file(src):
    if isinstance(src, (bytes, bytearray)):
        return io.BytesIO(src)
    if hasattr(src, "seek"):
        src.seek(0)
    return src


# =========================================================================== config
@dataclass
class Config:
    ind_map: pd.DataFrame
    code_rules: dict
    partners: pd.DataFrame
    annex_map: pd.DataFrame
    state_aliases: dict
    checks: list
    settings: dict
    indicator_list: pd.DataFrame = None
    states: list = field(default_factory=list)
    projects: list = field(default_factory=list)
    _names: dict = field(default_factory=dict)

    def code_info(self, code: str) -> dict:
        il = self.indicator_list
        code = canon_code(code) or code
        if not code or il is None or code not in il.index:
            return {}
        return il.loc[code].to_dict()

    def partner_row(self, key: str):
        p = self.partners
        rows = p[p.Key.str.lower() == str(key).lower()]
        return None if rows.empty else rows.iloc[0]

    def _scope(self, project, partner):
        m = self.ind_map
        ok = ((m.Project == "") | (m.Project.str.lower() == str(project).lower())) & \
             ((m.Partner == "") | (m.Partner.str.lower() == str(partner).lower()))
        m = m[ok].copy()
        m["_spec"] = (m.Project != "").astype(int) + (m.Partner != "").astype(int) * 2
        return m.sort_values("_spec", ascending=False)

    def map_by_id(self, lf_id, project, partner):
        if not lf_id:
            return None
        m = self._scope(project, partner)
        m = m[m.LF_ID.str.upper().str.replace(r"\s+", " ", regex=True) == lf_id.upper()]
        return None if m.empty else m.iloc[0]

    def map_by_text(self, text, project, partner):
        t = ntext(text)
        if not t:
            return None
        m = self._scope(project, partner)
        m = m[m.Indicator_Text.map(ntext) == t]
        return None if m.empty else m.iloc[0]

    def rule_for_code(self, code):
        if code in self.code_rules:
            return self.code_rules[code]
        et = self.code_info(code).get("Entry_Type", "")
        return "latest" if "point-in-time" in et.lower() else "sum"

    def suggest(self, text, n=3):
        """codes whose indicator name (or mapping wording) is most like text"""
        q = _tokens(text)
        if not q:
            return []
        if not self._names:
            self._names = {ntext(r.Indicator): c for c, r in self.indicator_list.iterrows()}
            for _, r in self.ind_map.iterrows():
                if r.MIS_Indicator_Code and r.Indicator_Text:
                    self._names.setdefault(ntext(r.Indicator_Text), r.MIS_Indicator_Code)
        tq = ntext(text)
        scored = []
        for k, c in self._names.items():
            t = _tokens(k)
            if not t:
                continue
            inter = len(q & t)
            score = 0.5 * inter / len(q) + 0.3 * inter / len(q | t) + 0.2 * difflib.SequenceMatcher(None, tq, k).ratio()
            scored.append((score, c))
        scored.sort(reverse=True)
        out, seen = [], set()
        for sc, c in scored:
            if c not in seen and sc >= 0.3:
                out.append((c, round(sc, 2)))
                seen.add(c)
            if len(out) == n:
                break
        return out


STOP = set("number of the a an who with in at for and to by from on per this that are is be were was received receiving "
           "receive reached supported programme program areas area period reporting during".split())
SYN = [(r"\bunder ?(5|five)\b|\bu5\b|\bunder-five\b", " under5 "), (r"\bchildren\b|\bchild\b", " child "),
       (r"\bmeasles\b|\bmcv ?1?\b|measles containing vaccine", " mcv "), (r"\bfp\b", " family planning "),
       (r"\banc ?1\b", " anc once "), (r"\banc ?4\b", " anc four "), (r"\bopd\b", " outpatient consultations ")]


def _tokens(text) -> set:
    t = " " + ntext(text) + " "
    for pat, rep in SYN:
        t = re.sub(pat, rep, t)
    return {w[:-1] if len(w) > 3 and w.endswith("s") else w for w in t.split() if w not in STOP}


def load_config(mis_src=None) -> Config:
    """Everything comes from the MIS input file: Indicator_List (codes, Entry_Type) and Lists (projects, states)."""
    mis_src = DEFAULT_TEMPLATE if mis_src is None else mis_src
    empty_map = pd.DataFrame(columns=["Project", "Partner", "LF_ID", "Indicator_Text", "MIS_Indicator_Code", "Rule", "Include", "Note"])
    cfg = Config(empty_map, {c: "latest" for c in STOCK_CODES},
                 pd.DataFrame(columns=["Key", "MIS_Partner_Name", "Default_State_Region"]),
                 pd.DataFrame(columns=["Annex", "Field", "MIS_Indicator_Code", "Rule", "Include"]),
                 dict(STATE_ALIASES), list(CHECKS), {"LF_Sheet": "LF"})
    tx = pd.ExcelFile(_as_file(mis_src))
    for need in ("Indicator_List", "Target", "Achievement"):
        if need not in tx.sheet_names:
            raise ValueError(f"This does not look like the MIS input file: it has no '{need}' sheet.")
    il = tx.parse("Indicator_List", dtype=str).fillna("")
    il["Indicator_Code"] = il["Indicator_Code"].map(lambda c: canon_code(c) or str(c).strip())
    il = il[il.Indicator_Code != ""].drop_duplicates("Indicator_Code")
    cfg.indicator_list = il.set_index("Indicator_Code")
    lists = tx.parse("Lists", dtype=str).fillna("") if "Lists" in tx.sheet_names else pd.DataFrame()
    cfg.states = [x for x in lists.get("State_Region", []) if x]
    cfg.projects = [x for x in lists.get("Project", []) if x]
    for x in cfg.states:
        cfg.state_aliases.setdefault(norm(x), x)
    return cfg


# =========================================================================== reading
@dataclass
class Record:
    sheet: str
    row: int
    code_raw: str = ""      # canonical code (T01-01-I01), or what was typed if it is not a code
    code_typed: str = ""    # the cell as typed, for messages
    lf_id: str = ""
    text: str = ""
    frequency: str = ""
    project: str = ""
    partner: str = ""
    state: str = ""
    year: int | None = None
    annual_raw: object = None
    quarters: dict = field(default_factory=dict)   # q -> {"target": raw, "ach": raw, "ytd": bool}

    @property
    def key(self):
        return f"{self.sheet}!{self.row}"


@dataclass
class Report:
    filename: str
    project: str
    partner_key: str
    year: int
    report_quarter: int
    state_detected: str
    records: list
    annex: dict
    annex_notes: list
    flags: list
    layouts: list          # (sheet, "wide"/"long", header_row)


def detect_from_filename(name: str):
    stem = Path(name).stem
    parts = [p.strip() for p in stem.split("_")]
    project = parts[0] if len(parts) > 1 else ""
    partner = parts[1] if len(parts) > 2 else ""
    y = re.search(r"(20\d\d)[ _-]*Q([1-4])", stem, re.I)
    year = int(y.group(1)) if y else (int(re.search(r"20\d\d", stem).group(0)) if re.search(r"20\d\d", stem) else None)
    q = int(y.group(2)) if y else None
    return project, partner, year, q


def classify(h: str):
    """role of a header text -> dict"""
    t = norm(h)
    if not t:
        return None
    if re.search(r"\bcodes?\b", t) and not re.search(r"post|zip|area|township|village|facility|hf|pcode|geo", t):
        return {"role": "code"}
    if re.fullmatch(r"(lf |logframe |indicator |ref(erence)? )?(id|no\.?|ref|#|sr\.? ?no)", t):
        return {"role": "id"}
    if re.fullmatch(r"(reporting )?(quarter|period|reporting period)", t):
        return {"role": "quarter"}
    if re.fullmatch(r"(reporting )?year|fy|fiscal year", t):
        return {"role": "year"}
    if re.fullmatch(r"state|region|state ?/ ?region|state region", t):
        return {"role": "state"}
    if re.fullmatch(r"partner|organi[sz]ation|ip|implementing partner|partner name", t):
        return {"role": "partner"}
    if re.fullmatch(r"project|project name|grant", t):
        return {"role": "project"}
    if "frequency" in t:
        return {"role": "frequency"}
    if "indicator" in t and not re.search(r"code|definition|calculation|\bid\b", t) and not re.search(r"target|achiev|actual|result", t):
        pri = 3 if "key indicator" in t else (2 if re.search(r"name|title|description|statement", t) else 1)
        return {"role": "text", "pri": pri}
    if SKIP_HDR.search(t) and not re.search(r"\bytd\b", t):
        return None
    q = quarter_of(t)
    ytd = bool(re.search(r"\bytd\b|year to date|cumulative|\bcum\b", t))
    is_t = bool(re.search(r"target|plan\b|planned|\btgt\b", t))
    is_a = bool(re.search(r"achie|achiv|actual|result|reached|value|progress|output", t)) or (ytd and not is_t)
    if is_t and re.search(r"annual|year|total|overall|life of|\blop\b|period", t) and q is None:
        return {"role": "annual"}
    if is_period_range(t) and not is_a:
        return {"role": "annual"}
    if q is not None and (is_t or is_a):
        return {"role": "value", "q": q, "kind": "target" if is_t else "ach", "ytd": ytd and not is_t}
    if q is not None:
        return {"role": "qonly", "q": q}       # e.g. a parent header "Q3" over Target / Achievement
    if is_t:
        return {"role": "target"}
    if is_a:
        return {"role": "ach", "ytd": ytd}
    return None


def _ffill_parent(ws, r, ncol):
    """values of row r with merged / blank cells filled from the left (for two-row headers)"""
    vals = [ws.cell(r, c + 1).value for c in range(ncol)]
    out, last = [], None
    for v in vals:
        if v not in (None, ""):
            last = v
        out.append(last)
    return out


def find_tables(ws):
    """yield (header_row, {col: role-dict}) for indicator tables on a sheet"""
    maxr = min(ws.max_row, 40)
    ncol = min(ws.max_column, 80)
    best = None
    for r in range(1, maxr + 1):
        row = [ws.cell(r, c + 1).value for c in range(ncol)]
        if sum(v not in (None, "") for v in row) < 2:
            continue
        if sum(isinstance(v, (int, float)) and not isinstance(v, bool) for v in row) > 1:
            continue        # a data row, not a header
        parent = _ffill_parent(ws, r - 1, ncol) if r > 1 else [None] * ncol
        raw_parent = [ws.cell(r - 1, c + 1).value for c in range(ncol)] if r > 1 else [None] * ncol
        roles = {}
        for c, v in enumerate(row):
            h = v
            if v in (None, "") and raw_parent[c] not in (None, ""):
                h = raw_parent[c]            # two-row header: label sits in the row above
            elif parent[c] is not None and quarter_of(parent[c]) is not None and quarter_of(v) is None:
                h = f"{parent[c]} {v if v is not None else ''}"
            rd = classify(h) if h not in (None, "") else None
            if rd:
                roles[c] = rd
        rset = [d["role"] for d in roles.values()]
        has_key = any(x in rset for x in ("code", "id", "text"))
        n_val = sum(x in ("value", "target", "ach", "annual") for x in rset)
        wide = sum(x == "value" for x in rset)
        long_ = "quarter" in rset and any(x in rset for x in ("target", "ach"))
        if has_key and (wide >= 1 or long_ or n_val >= 2):
            score = n_val * 2 + len(roles)
            if best is None or score > best[0]:
                best = (score, r, roles)
    if best:
        yield best[1], best[2]


def parse_report(src, filename: str, cfg: Config) -> Report:
    flags = []
    raw = src.getvalue() if hasattr(src, "getvalue") else src
    wb = openpyxl.load_workbook(_as_file(raw), data_only=True)
    try:
        wbf = openpyxl.load_workbook(_as_file(raw), data_only=False)   # to see formulas with no saved value
    except Exception:  # noqa: BLE001
        wbf = None
    project, partner, year, rq = detect_from_filename(filename)
    records, layouts = [], []
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        _fill_merged_text(ws)
        for hr, roles in find_tables(ws):
            recs, layout = _read_table(ws, hr, roles, wbf[ws.title] if wbf is not None and ws.title in wbf.sheetnames else None)
            if recs:
                records.extend(recs)
                layouts.append((ws.title, layout, hr))
    if not records:
        raise ValueError(f"{filename}: no indicator table found. A sheet needs an Indicator_Code, ID or indicator column "
                         "plus target / achievement columns (or a Quarter column).")
    # partner from a 'Q3 <Partner> Comment' header if the file name has none
    if not partner:
        for ws in wb.worksheets:
            for c in ws[1]:
                m = re.match(r"^q[1-4] (.+) comment$", norm(c.value))
                if m and m.group(1) != "reach":
                    partner = m.group(1).upper()
    if year is None:
        ys = [r.year for r in records if r.year]
        year = max(ys) if ys else dt.date.today().year
    if rq is None:
        have = [q for r in records for q, v in r.quarters.items() if parse_num(v.get("ach"))[1] == "ok"]
        rq = max(have) if have else 4
        flags.append(Flag("info", partner, "File name", "", f"Quarter not in the file name; using Q{rq} (latest quarter with achievements). Change it in the app if wrong."))
    annex, notes, state = parse_annexes(wb, cfg)
    if not state:
        sts = {cfg.state_aliases.get(norm(r.state)) for r in records if r.state}
        state = next(iter(sts)) if len(sts) == 1 and None not in sts else ""
    return Report(filename, project, partner, year, rq, state, records, annex, notes, flags, layouts)


def _fill_merged_text(ws):
    """Merged cells keep their value only in the top-left cell. Copy text values into the whole range
    (so an indicator name merged over two rows is seen on both). Numbers are not copied, to avoid double counting."""
    for rng in list(ws.merged_cells.ranges):
        v = ws.cell(rng.min_row, rng.min_col).value
        if not isinstance(v, str):
            continue
        ws.unmerge_cells(str(rng))
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                ws.cell(r, c).value = v


def _read_table(ws, hr, roles, wsf=None):
    def first(role, key=None):
        cs = [c for c, d in roles.items() if d["role"] == role]
        if key:
            cs.sort(key=key)
        return cs
    # pick the best ID column by its values, the best text column by priority
    data = list(ws.iter_rows(min_row=hr + 1, values_only=True))
    def col_vals(c):
        return [r[c] for r in data if c < len(r) and r[c] not in (None, "")]

    def formula_at(r_no, c):
        """formula text of a cell whose saved value is empty (file saved without calculated values)"""
        if wsf is None or c is None:
            return None
        v = wsf.cell(r_no, c + 1).value
        v = getattr(v, "text", v)
        return v if isinstance(v, str) and v.startswith("=") else None

    def formula_cells(c):
        return [i for i in range(len(data)) if (data[i][c] if c < len(data[i]) else None) in (None, "") and formula_at(hr + 1 + i, c)]
    id_cols = first("id")
    id_col = max(id_cols, key=lambda c: sum(bool(ID_RE.match(str(v).strip())) for v in col_vals(c)), default=None)
    # code column: the header column with codes in it, or any column that is mostly codes
    def n_codes(c):
        return sum(bool(canon_code(v)) for v in col_vals(c))
    code_cols = first("code")
    code_col = max(code_cols, key=n_codes, default=None)
    if code_col is None or (n_codes(code_col) == 0 and not formula_cells(code_col)):
        best = None
        for c in range(max((len(r) for r in data), default=0)):
            vs = col_vals(c)
            k = sum(bool(canon_code(v)) for v in vs)
            if vs and k >= 2 and k >= len(vs) // 2 and (best is None or k > best[0]):
                best = (k, c)
        if best:
            code_col = best[1]
    text_col = max(first("text"), key=lambda c: (roles[c]["pri"], -c), default=None)
    get = lambda r, c: r[c] if c is not None and c < len(r) else None
    single = {k: (first(k) or [None])[0] for k in ("frequency", "project", "partner", "state", "year", "quarter")}
    annual_col = (first("annual") or [None])[0]
    wide = {c: d for c, d in roles.items() if d["role"] == "value"}
    long_t = (first("target") or [None])[0]
    long_a = [c for c, d in roles.items() if d["role"] == "ach"]
    is_long = single["quarter"] is not None and (long_t is not None or long_a)

    recs = {}
    for i, row in enumerate(data):
        r_no = hr + 1 + i
        typed = get(row, code_col)
        if typed in (None, "") and formula_at(r_no, code_col):
            f = formula_at(r_no, code_col)
            typed = canon_code(f) or "(formula with no saved value)"
        typed = "" if typed is None else str(typed).strip()
        code = canon_code(typed) or typed
        lf_id = re.sub(r"\s+", " ", str(get(row, id_col) or "").strip()).upper()
        text = re.sub(r"\s+", " ", str(get(row, text_col) or "").strip())
        if lf_id and not ID_RE.match(lf_id) and not code:
            lf_id = ""   # section labels like 'Outputs'
        if not (code or lf_id or text):
            continue
        meta = dict(frequency=str(get(row, single["frequency"]) or "").strip(),
                    project=str(get(row, single["project"]) or "").strip(),
                    partner=str(get(row, single["partner"]) or "").strip(),
                    state=str(get(row, single["state"]) or "").strip())
        yv = get(row, single["year"])
        year = int(parse_num(yv)[0]) if parse_num(yv)[1] == "ok" else None
        if is_long:
            q = quarter_of(get(row, single["quarter"]))
            if year is None:
                m = re.search(r"20\d\d", str(get(row, single["quarter"]) or ""))
                year = int(m.group(0)) if m else None
            k = (code or lf_id or ntext(text), meta["partner"], meta["state"], meta["project"], year)
            rec = recs.get(k) or Record(ws.title, r_no, code, typed, lf_id, text, year=year, **meta)
            recs[k] = rec
            if annual_col is not None and parse_num(get(row, annual_col))[1] == "ok":
                rec.annual_raw = get(row, annual_col)
            if q is None:
                continue
            ytd_flag = any(roles[c].get("ytd") for c in long_a)
            a_val = next((get(row, c) for c in long_a if get(row, c) not in (None, "")), None)
            rec.quarters[q] = {"target": get(row, long_t), "ach": a_val, "ytd": ytd_flag}
        else:
            rec = Record(ws.title, r_no, code, typed, lf_id, text, year=year, annual_raw=get(row, annual_col), **meta)
            for c, d in wide.items():
                slot = rec.quarters.setdefault(d["q"], {"target": None, "ach": None, "ytd": False})
                if d["kind"] == "target":
                    slot["target"] = get(row, c)
                else:
                    if slot["ach"] in (None, "") or d.get("ytd"):
                        slot["ach"] = get(row, c)
                        slot["ytd"] = d.get("ytd", False)
            vals = [rec.annual_raw] + [v for s in rec.quarters.values() for v in (s["target"], s["ach"])]
            if all(v in (None, "") for v in vals) and not code:
                continue    # heading rows
            recs[(i,)] = rec
    return list(recs.values()), ("long" if is_long else "wide")


def parse_annexes(wb, cfg: Config):
    """Detect the state from annex sheets. (Also reads the PSEA / feedback summary rows; the conversion
    no longer uses these counts, they are kept for reference only.)"""
    out, notes, state = {}, [], ""
    for ws in wb.worksheets:
        t = ws.title.lower()
        if not t.startswith(("anx", "anex", "annex")):
            continue
        if not state:
            for row in ws.iter_rows(max_row=60, max_col=4, values_only=True):
                for v in row[:3]:
                    if v and norm(v) in cfg.state_aliases:
                        state = cfg.state_aliases[norm(v)]
                        break
                if state:
                    break
        if "psea" in t:
            for r in range(1, 30):
                vals = [norm(c.value) for c in ws[r]]
                if any(v.startswith("number of staffs who trai") for v in vals):
                    want = {
                        "staff_trained": lambda v: v.startswith("number of staffs who trai"),
                        "staff_total": lambda v: v.startswith("total number of staff"),
                        "offices_with_mechanism": lambda v: v.startswith("number of ip offices"),
                        "offices_total": lambda v: v.startswith("total number of ip office"),
                    }
                    data = [c.value for c in ws[r + 1]]
                    for f, test in want.items():
                        col = next((i for i, v in enumerate(vals) if test(v)), None)
                        if col is None:
                            continue
                        raw = data[col] if col < len(data) else None
                        n, st = parse_num(raw)
                        if st == "ok":
                            out[f] = n
                        else:
                            notes.append(f"Anx_PSEA {f}: summary row value is {'blank' if st == 'blank' else repr(str(raw)[:40])}; not used.")
                    for num, den in (("staff_trained", "staff_total"), ("offices_with_mechanism", "offices_total")):
                        if out.get(den) == 0:
                            notes.append(f"Anx_PSEA {den} is 0; {num} and {den} not used.")
                            out.pop(den, None); out.pop(num, None)
                        elif (num in out) != (den in out):
                            notes.append(f"Anx_PSEA has only one of {num} / {den}; neither used.")
                            out.pop(den, None); out.pop(num, None)
                    break
        if "feedback" in t:
            tot_col = start = None
            for r in range(1, 12):
                vals = [norm(c.value) for c in ws[r]]
                tc = next((i for i, v in enumerate(vals) if v.startswith("total (not including")), None)
                if tc is not None:
                    tot_col, start = tc + 3, r + 1
                    break
            if tot_col is not None:
                seen = set()
                for r in range(start, start + 6):
                    row = [c.value for c in ws[r]]
                    label = " ".join(norm(v) for v in row[:6] if isinstance(v, str))
                    for key, kw in (("received", "feedback receiv"), ("addressed", "feedback addres")):
                        if kw in label and key not in seen:
                            seen.add(key)
                            n, st = parse_num(row[tot_col] if tot_col < len(row) else None)
                            if st == "ok":
                                out[key] = n
                            else:
                                notes.append(f"Anx_Feedback {key}: value is not a number")
    return out, notes, state


# =========================================================================== matching
@dataclass
class Match:
    code: str
    rule: str
    how: str           # file code | mapping ID | mapping text | indicator name | your pick
    status: str        # ok | skip | unmatched
    note: str = ""
    suggestions: list = field(default_factory=list)


def learn_codes(reports, overrides, cfg):
    """From rows that carry a valid Indicator_Code (e.g. KDHW, IEC+CHDN), learn which code goes with each
    LF ID and each indicator wording in the same project, so other partners' files without codes can match."""
    by_id, by_text = defaultdict(set), defaultdict(set)
    for rep in reports:
        proj = (overrides.get(rep.filename, {}).get("project") or rep.project or "").upper()
        for r in rep.records:
            c = r.code_raw or ""
            if not cfg.code_info(c) or PERCENT_RE.search(r.text or ""):
                continue
            p = (r.project or proj).upper()
            if r.lf_id:
                by_id[(p, r.lf_id)].add(c)
            if ntext(r.text):
                by_text[(p, ntext(r.text))].add(c)
    return by_id, by_text


def match_record(rec: Record, project, partner_key, cfg: Config, picks: dict, filename: str, learned=None) -> Match:
    pick = picks.get((filename, rec.key))
    text_is_pct = bool(PERCENT_RE.search(rec.text or ""))
    m_id = cfg.map_by_id(rec.lf_id, project, partner_key)
    m_tx = None if m_id is not None else cfg.map_by_text(rec.text, project, partner_key)
    mrow = m_id if m_id is not None else m_tx
    rule = (mrow.Rule if mrow is not None and mrow.Rule in ("sum", "latest") else "")

    if pick:
        if pick == "(skip)":
            return Match("", "", "your pick", "skip", "You chose to skip this row.")
        return Match(pick, rule or cfg.rule_for_code(pick), "your pick", "ok")
    if text_is_pct:
        note = mrow.Note if mrow is not None and mrow.Note else "Percentage or rate. The MIS takes numerator and denominator counts, not %."
        if rec.code_raw:
            note = f"The row has code {rec.code_raw}, but it is a percentage or rate, so its value is not a count. " \
                   "The MIS takes numerator and denominator counts, not %."
        return Match("", "", "percentage", "skip", note)
    if rec.code_raw:   # a code filled in the partner file always wins
        code = rec.code_raw
        if cfg.code_info(code):
            note = ""
            if mrow is not None and mrow.MIS_Indicator_Code and mrow.MIS_Indicator_Code != code:
                note = f"File code {code} used; the mapping says {mrow.MIS_Indicator_Code}."
            return Match(code, rule or cfg.rule_for_code(code), "file code", "ok", note)
        if rec.code_typed.startswith("(formula"):
            note = "The Indicator_Code cell is a formula with no saved value. Open the file in Excel, save it, and upload it again."
        elif CODE_RE.match(code):
            note = f"Indicator_Code {code} in the file is not in the MIS file's Indicator_List. Fix the code in the partner file or the MIS file."
        else:
            note = f"Indicator_Code '{rec.code_typed}' in the file is not a code like T01-01-I01. Fix it in the partner file."
        return Match("", "", "file code", "badcode", note)
    if mrow is not None:
        how = "mapping ID" if m_id is not None else "mapping text"
        if mrow.Include != "Y" or not mrow.MIS_Indicator_Code:
            return Match("", "", how, "skip", mrow.Note or "Include = N on the mapping.")
        code = mrow.MIS_Indicator_Code
        if not cfg.code_info(code):
            return Match("", "", how, "unmatched", f"Mapping code {code} is not in the template's Indicator_List.", cfg.suggest(rec.text))
        return Match(code, rule or cfg.rule_for_code(code), how, "ok")
    # same LF ID / wording carries a code in another uploaded file (same project)
    if learned:
        by_id, by_text = learned
        found = by_id.get((str(project).upper(), rec.lf_id), set()) if rec.lf_id else set()
        how = "code from another file (same ID)"
        if not found:
            found = by_text.get((str(project).upper(), ntext(rec.text)), set())
            how = "code from another file (same wording)"
        if len(found) == 1:
            code = next(iter(found))
            return Match(code, cfg.rule_for_code(code), how, "ok", f"{how.capitalize()}: {code}.")
        if len(found) > 1:
            return Match("", "", how, "unmatched", f"Other files give different codes for this row: {', '.join(sorted(found))}.",
                         [(c, 1.0) for c in sorted(found)])
    # exact indicator name in the template
    t = ntext(rec.text)
    if t:
        for c, r in cfg.indicator_list.iterrows():
            if ntext(r.Indicator) == t:
                return Match(c, cfg.rule_for_code(c), "indicator name", "ok")
    return Match("", "", "", "unmatched", "No Indicator_Code in the file, and no other uploaded file or MIS indicator name matches it.", cfg.suggest(rec.text))


# =========================================================================== conversion
@dataclass
class Result:
    target_rows: list
    ach_rows: list
    flags: list
    reports: list
    unmatched: list        # dicts for the app's picker


def convert(reports: list, cfg: Config, overrides: dict | None = None, picks: dict | None = None, ytd_add: bool = True) -> Result:
    """overrides: {filename: {project, partner, state, year}}; picks: {(filename, 'Sheet!row'): code or '(skip)'}
    ytd_add: True = for cumulative counts Q4_YTD = Q3 + Q4 (year to date); False = each quarter as reported."""
    overrides, picks = overrides or {}, picks or {}
    flags, unmatched = [], []
    acc = {}

    def add(key, meta, target, ytd, src):
        a = acc.setdefault(key, {"meta": meta, "target": [], "ytd": defaultdict(list), "src": [], "files": set()})
        if a["files"] and cur_file[0] not in a["files"]:
            flags.append(Flag("warning", meta["partner"], src, meta["code"],
                              f"{meta['code']} for {meta['partner']} also comes from {', '.join(sorted(a['files']))}; the values were added together. "
                              "If the same data is in both files, upload only one."))
        a["files"].add(cur_file[0])
        a["target"].append(target)
        for q, v in ytd.items():
            a["ytd"][q].append(v)
        a["src"].append(src)

    learned = learn_codes(reports, overrides, cfg)
    cur_file = [""]
    for rep in reports:
        cur_file[0] = rep.filename
        ov = overrides.get(rep.filename, {})
        prow = cfg.partner_row(rep.partner_key) if rep.partner_key else None
        f_partner = ov.get("partner") or (prow.MIS_Partner_Name if prow is not None and prow.MIS_Partner_Name else rep.partner_key)
        f_project = ov.get("project") or rep.project
        f_year = int(ov.get("year") or rep.year)
        f_state = ov.get("state") or (prow.Default_State_Region if prow is not None and prow.Default_State_Region else rep.state_detected)
        flags.extend(rep.flags)
        tag = f_partner or rep.filename
        rq = rep.report_quarter
        seen_codes = {}

        for rec in rep.records:
            partner = (cfg.partner_row(rec.partner).MIS_Partner_Name if rec.partner and cfg.partner_row(rec.partner) is not None
                       else rec.partner) or f_partner
            project = rec.project or f_project
            year = rec.year or f_year
            state = cfg.state_aliases.get(norm(rec.state), rec.state) if rec.state else f_state
            src = f"{rec.sheet}!{rec.row}" + (f" ({rec.lf_id})" if rec.lf_id and not re.fullmatch(r"\d+", rec.lf_id) else "")
            mt = match_record(rec, project, rep.partner_key or partner, cfg, picks, rep.filename, learned)
            if mt.status == "unmatched":
                unmatched.append(dict(Group=f"{project}|{rec.lf_id or ntext(rec.text)}", File=rep.filename, Where=rec.key, ID=rec.lf_id, Code_in_file=rec.code_raw,
                                      Indicator=rec.text[:160], Partner=partner,
                                      Suggested=", ".join(f"{c} ({s:.0%})" for c, s in mt.suggestions),
                                      _suggest=[c for c, _ in mt.suggestions]))
                flags.append(Flag("info", partner, src, rec.code_raw, f"No code, left out: {mt.note} ({rec.text[:70]}). Pick a code in the app to include it."))
                continue
            if mt.status == "badcode":
                flags.append(Flag("warning", partner, src, rec.code_typed, f"Left out: {mt.note}"))
                continue
            if mt.status == "skip":
                flags.append(Flag("info", partner, src, rec.code_raw, f"Skipped: {mt.note}"))
                continue
            code, rule, info = mt.code, mt.rule, cfg.code_info(mt.code)
            if mt.note:
                flags.append(Flag("info", partner, src, code, mt.note))
            if project != "ORG" and code.startswith("T00"):
                flags.append(Flag("warning", partner, src, code, f"{code} is for Project = ORG only (template rule). Skipped. Map this row to another code or report it under ORG."))
                continue
            k = (partner, state, year, code, rec.lf_id or rec.text)
            if k in seen_codes and seen_codes[k] != rec.sheet:
                flags.append(Flag("warning", partner, src, code, f"Same indicator also found on sheet '{seen_codes[k]}'; this copy ignored."))
                continue
            seen_codes[k] = rec.sheet

            # ---- target: the annual / period target column only
            per, per_st = parse_num(rec.annual_raw)
            target = per if per_st == "ok" else None
            if per_st not in ("ok", "blank"):
                flags.append(Flag("warning", partner, src, code, f"Annual target is '{_s(rec.annual_raw)}'; Annual_Target left empty."))
            elif per_st == "blank" and any(v.get("ach") not in (None, "") for v in rec.quarters.values()):
                flags.append(Flag("info", partner, src, code, "Annual target is blank; Annual_Target left empty."))
            if info.get("Result_Level") == "Reference":
                target = None

            # ---- achievement: the Qn Achievement columns (Q3 and Q4 in the LF)
            qa = {}
            for q in range(1, 5):
                if q not in rec.quarters or q > rq:
                    continue
                slot = rec.quarters[q]
                n, st = parse_num(slot.get("ach"))
                if st == "ok":
                    qa[q] = (n, bool(slot.get("ytd")))
                elif st != "blank" or rec.frequency.lower().startswith("quarter"):
                    lvl = "warning" if rec.frequency.lower().startswith("quarter") else "info"
                    what = "blank" if st == "blank" else f"'{_s(slot.get('ach'))}'"
                    flags.append(Flag(lvl, partner, src, code, f"Q{q} achievement is {what}; Q{q}_YTD left empty."))
            ytd, running, seen_q = {}, 0.0, []
            for q, (n, is_ytd) in sorted(qa.items()):
                if is_ytd or not ytd_add or rule == "latest":
                    ytd[q] = n          # YTD column, point-in-time / stock indicator, or "as reported" mode
                else:
                    # cumulative count: Qn_YTD = all reported quarters so far (e.g. Q4_YTD = Q3 + Q4)
                    running += n
                    ytd[q] = running
                    missing = [x for x in rec.quarters if x < q and x not in qa and x <= rq]
                    if missing:
                        flags.append(Flag("warning", partner, src, code,
                                          f"Q{q}_YTD adds only the reported quarters; Q{', Q'.join(map(str, missing))} had no value."))
            add((project, partner, year, state, code), dict(project=project, partner=partner, year=year, state=state, code=code, rule=rule),
                target, ytd, src)

    # ---- validate partner / state / project per output row, build rows
    tgt_rows, ach_rows, checked, tgt_index = [], [], set(), {}
    for key, a in acc.items():
        m = a["meta"]
        ck = (m["project"], m["partner"], m["state"])
        if ck not in checked:
            checked.add(ck)
            if not m["state"] and m["project"] != "ORG":
                flags.append(Flag("error", m["partner"], "State", "", "State_Region unknown. Set it in the app's table (step 2)."))
            elif m["state"] and cfg.states and m["state"] not in cfg.states:
                flags.append(Flag("error", m["partner"], "State", "", f"State_Region '{m['state']}' is not in the template's list."))
            if cfg.projects and m["project"] not in cfg.projects:
                flags.append(Flag("error", m["partner"], "Project", "", f"Project '{m['project']}' is not in the template's Project list."))
            if not m["partner"]:
                flags.append(Flag("error", "", "Partner", "", "Partner unknown. Set it in the app."))
        info = cfg.code_info(m["code"])
        n_src = len(a["src"])
        t_vals = [t for t in a["target"] if t is not None]
        target = sum(t_vals) if t_vals else None
        if t_vals and len(t_vals) < len(a["src"]):
            flags.append(Flag("warning", m["partner"], ", ".join(a["src"]), m["code"], "Some combined rows had no target; Annual_Target adds only the ones that did."))
        ytd = {}
        for q, vals in a["ytd"].items():
            ytd[q] = sum(vals)
            if n_src > 1 and len(vals) < n_src:
                flags.append(Flag("warning", m["partner"], ", ".join(a["src"]), m["code"],
                                  f"Q{q}_YTD adds only {len(vals)} of the {n_src} combined rows (the others had no Q{q} value)."))
        if n_src > 1:
            flags.append(Flag("info", m["partner"], ", ".join(a["src"]), m["code"], f"{n_src} report rows added together into {m['code']}."))
        remarks = "From " + ", ".join(a["src"])
        base = dict(Project=m["project"], Partner=m["partner"], Year=m["year"], Indicator_Code=m["code"],
                    Indicator=info.get("Indicator", ""), Entry_Type=info.get("Entry_Type", ""), Result_Level=info.get("Result_Level", ""),
                    _rule=m["rule"], _annex=m.get("annex", False))
        if info.get("Result_Level") != "Reference" and target is not None:
            tk = (m["project"], m["partner"], m["year"], m["code"])
            if tk in tgt_index:     # the Target sheet has no State_Region: add states together
                tr = tgt_index[tk]
                tr["Annual_Target"] = clean((tr["Annual_Target"] or 0) + target)
                tr["Remarks"] += "; " + ", ".join(a["src"])
                flags.append(Flag("info", m["partner"], ", ".join(a["src"]), m["code"], "Targets from more than one State_Region added together (the Target sheet has no state column)."))
            else:
                tgt_index[tk] = {**base, "Annual_Target": clean(target), "Remarks": remarks}
                tgt_rows.append(tgt_index[tk])
        if all(ytd.get(q) is None for q in range(1, 5)):
            continue
        ach_rows.append({**base, "State_Region": m["state"], **{f"Q{q}_YTD": clean(ytd.get(q)) for q in range(1, 5)}, "Remarks": remarks})

    # ---- sanity checks
    by, tby = defaultdict(dict), defaultdict(dict)
    for r in ach_rows:
        by[(r["Project"], r["Partner"], r["Year"], r["State_Region"])][r["Indicator_Code"]] = r
    for r in tgt_rows:
        tby[(r["Project"], r["Partner"], r["Year"])][r["Indicator_Code"]] = r
    for k, codes in by.items():
        for small, big, msg in cfg.checks:
            if small in codes and big in codes:
                for q in range(1, 5):
                    x, y = codes[small].get(f"Q{q}_YTD"), codes[big].get(f"Q{q}_YTD")
                    if x is not None and y is not None and x > y:
                        flags.append(Flag("warning", k[1], "Check", small, f"{msg}: Q{q}_YTD {x} > {y} ({big})."))
    for k, codes in tby.items():
        for small, big, msg in cfg.checks:
            if small in codes and big in codes:
                x, y = codes[small]["Annual_Target"], codes[big]["Annual_Target"]
                if x is not None and y is not None and x > y:
                    flags.append(Flag("warning", k[1], "Check", small, f"{msg}: Annual_Target {x} > {y} ({big})."))
    for r in ach_rows:
        if r["Entry_Type"] != "Score (point-in-time)":
            for q in range(1, 5):
                v = r.get(f"Q{q}_YTD")
                if isinstance(v, float):
                    flags.append(Flag("warning", r["Partner"], r["Remarks"], r["Indicator_Code"], f"Q{q}_YTD {v} is not a whole number."))
                if r["Entry_Type"] == "Cumulative count" and q > 1:
                    p = r.get(f"Q{q-1}_YTD")
                    if v is not None and p is not None and v < p:
                        flags.append(Flag("warning", r["Partner"], r["Remarks"], r["Indicator_Code"], f"Q{q}_YTD {v} is lower than Q{q-1}_YTD {p}."))

    sort = lambda r: (r["Partner"], r["Indicator_Code"])
    return Result(sorted(tgt_rows, key=sort), sorted(ach_rows, key=sort), flags, reports, unmatched)


def _s(v):
    return "" if v is None else str(v).strip()


# =========================================================================== writing the MIS file
T_COLS = {"Project": "A", "Partner": "B", "Year": "C", "Indicator_Code": "D", "Annual_Target": "L", "Remarks": "N"}
A_COLS = {"Project": "A", "Partner": "B", "Year": "C", "State_Region": "D", "Indicator_Code": "E",
          "Q1_YTD": "M", "Q2_YTD": "N", "Q3_YTD": "O", "Q4_YTD": "P", "Remarks": "R"}


def repair_check_formulas(wb) -> int:
    """The template's Check columns contain #REF! (a column was deleted). Rebuild them."""
    fixed = 0
    ws = wb["Target"]
    for r in range(2, ws.max_row + 1):
        c = ws[f"M{r}"]
        if isinstance(c.value, str) and "#REF!" in c.value:
            c.value = (f'=IF(AND($D{r}="",COUNT($L{r})>0),"Select Indicator_Code",IF($D{r}="","",TRIM('
                       f'IF(OR($A{r}="",$B{r}="",$C{r}=""),"Project/Partner/Year missing. ","")'
                       f'&IF(COUNTIFS($A:$A,$A{r},$B:$B,$B{r},$C:$C,$C{r},$D:$D,$D{r})>1,"Duplicate row. ","")'
                       f'&IF(AND($A{r}="ORG",LEFT($D{r},3)<>"T00"),"ORG rows are for T00 codes only. ","")'
                       f'&IF(AND($A{r}<>"ORG",$A{r}<>"",LEFT($D{r},3)="T00"),"T00 codes are for Project = ORG only. ","")'
                       f'&IF(AND($K{r}<>"Score (point-in-time)",ISNUMBER($L{r})),IF($L{r}<>INT($L{r}),"Whole numbers only. ",""),"")'
                       f'&IF(AND($J{r}="Reference",$L{r}<>""),"No target needed for Reference rows. ",""))))')
            fixed += 1
    ws = wb["Achievement"]
    for r in range(2, ws.max_row + 1):
        c = ws[f"Q{r}"]
        if isinstance(c.value, str) and "#REF!" in c.value:
            c.value = c.value.replace(f'&IF(AND($K{r}="Reference",#REF!<>""),"No target needed for Reference rows. ","")', "")
            fixed += 1
    return fixed


def write_workbook(res: Result, mis_src=DEFAULT_TEMPLATE, repair=True) -> bytes:
    """Fill the uploaded MIS input file. Rows already in it with the same key get the new values; new rows are added."""
    base = mis_src
    wb = openpyxl.load_workbook(_as_file(base))
    flags = list(res.flags)
    if repair:
        n = repair_check_formulas(wb)
        if n:
            flags.append(Flag("info", "", "Template", "", f"Rebuilt {n} Check formulas that showed #REF! in the template (a deleted column)."))
    _fill(wb["Target"], res.target_rows, T_COLS, ["Project", "Partner", "Year", "Indicator_Code"], flags, True)
    _fill(wb["Achievement"], res.ach_rows, A_COLS, ["Project", "Partner", "Year", "State_Region", "Indicator_Code"], flags, True)

    ls = wb["Lists"]
    for col, vals in (("B", {r["Partner"] for r in res.ach_rows + res.target_rows}), ("A", {r["Project"] for r in res.ach_rows + res.target_rows})):
        have = {str(ls[f"{col}{r}"].value).strip() for r in range(2, ls.max_row + 1) if ls[f"{col}{r}"].value}
        nxt = 2
        while ls[f"{col}{nxt}"].value not in (None, ""):
            nxt += 1
        for v in sorted(v for v in vals - have if v):
            ls[f"{col}{nxt}"] = v
            nxt += 1

    if "Conversion_Log" in wb.sheetnames:
        del wb["Conversion_Log"]
    lg = wb.create_sheet("Conversion_Log")
    lg.append(["Level", "Partner", "Source", "Indicator_Code", "Message"])
    order = {"error": 0, "warning": 1, "info": 2}
    for f in sorted(flags, key=lambda f: (order.get(f.level, 3), f.partner, f.source)):
        lg.append([f.level, f.partner, f.source, f.code, f.message])
    from openpyxl.styles import Font, PatternFill
    for c in lg[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="485B9A")
    for col, w in zip("ABCDE", (9, 12, 26, 14, 110)):
        lg.column_dimensions[col].width = w
    lg.freeze_panes = "A2"
    res.flags[:] = flags
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _fill(ws, rows, cols, keycols, flags, merge):
    existing, last = {}, 1
    for r in range(2, ws.max_row + 1):
        vals = [ws[f"{cols[k]}{r}"].value for k in keycols]
        if any(v not in (None, "") for v in vals[:2] + vals[3:]):
            existing[tuple(str(v).strip() if v is not None else "" for v in vals)] = r
            last = r
    nxt = last + 1
    for row in rows:
        key = tuple(str(row[k]) for k in keycols)
        r = existing.get(key) if merge else None
        if r is None:
            r, nxt = nxt, nxt + 1
            for k in keycols:
                ws[f"{cols[k]}{r}"] = row[k]
        for k, col in cols.items():
            if k in keycols:
                continue
            v = row.get(k)
            if k == "Remarks":
                ws[f"{col}{r}"] = v
                continue
            if v is None:
                continue
            if merge and row.get("_annex") and row.get("_rule") == "sum" and k.startswith("Q"):
                q = int(k[1])
                if q > 1:
                    pn, st = parse_num(ws[f"{cols[f'Q{q-1}_YTD']}{r}"].value)
                    if st == "ok":
                        v = clean(pn + v)
            ws[f"{col}{r}"] = v
    if nxt > 1002:
        flags.append(Flag("error", "", ws.title, "", f"{ws.title} now has {nxt-2} rows; the template's formulas only go to row 1001."))


# =========================================================================== CLI
def main(argv):
    import argparse
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("reports", nargs="+")
    ap.add_argument("-o", "--out", default="MIS_Input_output.xlsx")
    ap.add_argument("--mis", "--template", dest="template", default=str(DEFAULT_TEMPLATE), help="the MIS input file to fill")
    ap.add_argument("--as-reported", action="store_true", help="Q4_YTD = Q4 achievement as reported (not Q3 + Q4)")
    a = ap.parse_args(argv)
    import glob
    paths = [p for arg in a.reports for p in (sorted(glob.glob(arg)) if any(ch in arg for ch in "*?[") else [arg])]
    cfg = load_config(a.template)
    reps = [parse_report(open(p, "rb").read(), Path(p).name, cfg) for p in paths]
    res = convert(reps, cfg, ytd_add=not a.as_reported)
    Path(a.out).write_bytes(write_workbook(res, open(a.template, "rb").read()))
    lv = defaultdict(int)
    for f in res.flags:
        lv[f.level] += 1
    print(f"Wrote {a.out}: {len(res.target_rows)} target rows, {len(res.ach_rows)} achievement rows; "
          f"{len(res.unmatched)} unmatched; {lv['error']} errors, {lv['warning']} warnings, {lv['info']} notes.")
    for r in reps:
        print(f"  {r.filename}: {', '.join(f'{s} ({l}, header row {h})' for s, l, h in r.layouts)}")
    for u in res.unmatched:
        print(f"  UNMATCHED {u['File'][:30]} {u['Where']} {u['ID']} {u['Indicator'][:60]} -> {u['Suggested']}")


if __name__ == "__main__":
    main(sys.argv[1:])
