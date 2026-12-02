"""
Allied Health Survey — Chapter 4 Analysis App
=============================================
Study: The Relationship Between Factors of Healthcare-Related Careers and Senior High
School Students' Decision in Choosing Allied Healthcare Programs at Saint John School.

Pre-configured from the paper (Chapters I and III) and the survey questionnaire:
  SOP 1  Profile (age, gender, grade & section, intended course) -> frequency & percentage
  SOP 2  Part II Financial Factors, Part III Career Factors       -> weighted mean (IV)
  SOP 3  Part IV / Part V Decision in Choosing Allied Health       -> weighted mean (DV)
  SOP 4  Part II x Part IV and Part III x Part V                    -> Pearson r, alpha = 0.05

Run:  streamlit run app.py
Storage: local SQLite file research.db (default) with an automatic CSV backup after every
change, or Google Sheets when .streamlit/secrets.toml has a [gsheets] section (see DEPLOY.md).
"""
from __future__ import annotations

# --- Launcher: "python app.py" or an editor's Run button restarts the app properly ---------------
# Streamlit apps must run through `streamlit run`, and the libraries live in this folder's .venv.
import os as _os
import subprocess as _subprocess
import sys as _sys
from pathlib import Path as _Path


def _inside_streamlit() -> bool:
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        return get_script_run_ctx() is not None
    except Exception:
        return False


if __name__ == "__main__" and not _inside_streamlit():
    _here = _Path(__file__).resolve().parent
    _venv_py = _here / ".venv" / ("Scripts/python.exe" if _os.name == "nt" else "bin/python")
    _py = str(_venv_py) if _venv_py.exists() else _sys.executable
    if not _venv_py.exists():
        print("No .venv folder found; using this Python. If a module is missing, run:\n"
              f'  "{_sys.executable}" -m pip install -r "{_here / "requirements.txt"}"')
    _sys.exit(_subprocess.call([_py, "-m", "streamlit", "run", str(_here / "app.py"), *_sys.argv[1:]], cwd=str(_here)))
# -----------------------------------------------------------------------------------------------

import datetime as dt
import html
import io
import math
import os
import re
import sqlite3
import uuid
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
import streamlit as st  # noqa: E402
from docx import Document  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Inches, Pt  # noqa: E402
from scipy import stats  # noqa: E402

# ---------------------------------------------------------------------------
# 1. STUDY CONFIGURATION (taken from the paper and questionnaire)
# ---------------------------------------------------------------------------
APP_DIR = Path(__file__).resolve().parent
DB_PATH = Path(os.environ.get("RESEARCH_DB", APP_DIR / "research.db"))
BACKUP_DIR = DB_PATH.parent / "backups"
BACKUPS_TO_KEEP = 40
ALPHA = 0.05
TARGET_N = 60

STUDY_TITLE = ("The Relationship Between Factors of Healthcare-Related Careers and Senior High "
               "School Students' Decision in Choosing Allied Healthcare Programs at Saint John School")
H_A = ("There is a significant relationship between factors of healthcare-related careers and senior "
       "high school students' decision in choosing allied healthcare programs at Saint John School.")

AGES = ["16 years old", "17 years old", "18 years old"]
GENDERS = ["Male", "Female"]
SECTIONS = ["12 - STEM 1", "12 - STEM 2", "12 - STEM 3", "12 - STEM 4", "12 - ABM 1", "12 - ABM 2",
            "12 - GAS 1", "11 - MOSES", "11 - ABRAHAM", "11 - SAMUEL", "11 - ELIJAH", "11 - MICAH",
            "11 - JONAH"]
COURSES = {
    "BSN": "Bachelor of Science in Nursing (BSN)",
    "BSMT": "Bachelor of Science in Medical Technology (BSMT)",
    "BSPharm": "Bachelor of Science in Pharmacy (BSPharm)",
    "BSPT": "Bachelor of Science in Physical Therapy (BSPT)",
    "BSRT": "Bachelor of Science in Radiologic Technology (BSRT)",
}
OTHERS = "Others"

# Likert weights as printed on the questionnaire (SA = 5 ... SD = 1)
LIKERT = {5: ("SA", "Strongly Agree"), 4: ("A", "Agree"), 3: ("N", "Neutral"),
          2: ("D", "Disagree"), 1: ("SD", "Strongly Disagree")}
# Mean score ranges and descriptive equivalents (questionnaire scoring table)
BANDS = [  # (upper bound inclusive, rating, IV descriptive equivalent, DV descriptive equivalent)
    (1.80, "Strongly Disagree", "Very Low Influence", "Very Low Decision Level"),
    (2.60, "Disagree", "Low Influence", "Low Decision Level"),
    (3.40, "Neutral", "Moderate Influence", "Moderate Decision Level"),
    (4.20, "Agree", "High Influence", "High Decision Level"),
    (5.00, "Strongly Agree", "Very High Influence", "Very High Decision Level"),
]
BAND_RANGES = ["1.00–1.80", "1.81–2.60", "2.61–3.40", "3.41–4.20", "4.21–5.00"]

ITEMS = {
    "Q1": "The affordability of tuition and other school fees is an important consideration in an allied health program.",
    "Q2": "My family's financial capacity is sufficient to support the expenses of an allied health course.",
    "Q3": "Scholarship grants and financial aid programs are accessible to students pursuing allied health programs.",
    "Q4": "Allied health professions provide a stable long-term income after graduation.",
    "Q5": "Healthcare careers offer a competitive future salary and compensation package.",
    "Q6": "There is a consistently high job market demand for allied healthcare workers in local hospitals and clinics.",
    "Q7": "Allied health programs offer diverse career paths and flexible work settings after graduation.",
    "Q8": "Healthcare professions provide a high level of long-term job security.",
    "Q9": "The allied health field offers wide opportunities for professional growth and career advancement.",
    "Q10": "There are abundant overseas employment opportunities for graduates of allied health programs.",
    "Q11": "I am willing to enroll in an allied health program if the tuition and laboratory fees fit my family's budget.",
    "Q12": "Having access to scholarships or financial assistance pushes me to officially decide on taking an allied health course in college.",
    "Q13": "I plan to enroll in an allied health program after Senior High School because it offers long-term financial stability.",
    "Q14": "The expected salary influence my decision to prepare for admission to an allied health program.",
    "Q15": "The financial return on investment from future healthcare earnings convinces me to choose an allied health course over a non-healthcare degree.",
    "Q16": "High employment demand in hospitals and healthcare facilities is a major reason why I am choosing an allied health course.",
    "Q17": "The availability of diverse career options and specializations makes me confident in my decision to pursue an allied health program over other courses.",
    "Q18": "Clear opportunities for career growth and promotion strengthen my decision to take an allied health course.",
    "Q19": "The assurance of high job security in the medical field solidifies my decision to pursue an allied health degree.",
    "Q20": "The opportunity to work abroad makes me firmly decide to take an allied health program in college.",
}
Q_COLS = list(ITEMS)
# Each part restarts at 1 on the paper questionnaire; the saved columns stay Q1-Q20 so old data still loads.
Q_NUM = {q: str(i % 5 + 1) for i, q in enumerate(Q_COLS)}

PARTS = [
    {"key": "II", "title": "Financial Factors", "role": "IV", "sop": "2.1", "items": Q_COLS[0:5]},
    {"key": "III", "title": "Career Factors", "role": "IV", "sop": "2.2", "items": Q_COLS[5:10]},
    {"key": "IV", "title": "Decision in Choosing Allied Health Programs (Financial)", "role": "DV", "sop": "3", "items": Q_COLS[10:15]},
    {"key": "V", "title": "Decision in Choosing Allied Health Programs (Career)", "role": "DV", "sop": "3", "items": Q_COLS[15:20]},
]
PART = {p["key"]: p for p in PARTS}
PAIRS = [("II", "IV"), ("III", "V")]  # Chapter III: Part II x Part IV, Part III x Part V

PROFILE = [  # (column, label in tables, SOP number) in the order of SOP 1
    ("age", "Age", "1.1"),
    ("gender", "Gender", "1.2"),
    ("grade_section", "Grade and Section", "1.3"),
    ("course", "Intended Allied Healthcare Course", "1.4"),
]
PROFILE_OPTIONS = {"age": AGES, "gender": GENDERS, "grade_section": SECTIONS, "course": list(COURSES.values())}

COLUMNS = (["id", "q_no", "age", "gender", "grade_section", "course"] + Q_COLS
           + ["encoded_by", "created_at", "updated_at"])

# ---------------------------------------------------------------------------
# 2. SMALL HELPERS
# ---------------------------------------------------------------------------

def q2(x: float) -> Decimal:
    """Round half-up to 2 decimals, exactly as a mean is reported in the paper."""
    return Decimal(repr(float(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def f2(x) -> str:
    return "—" if x is None or (isinstance(x, float) and not math.isfinite(x)) else str(q2(x))


def band_index(mean: float) -> int:
    m = q2(mean)
    for i, (hi, *_rest) in enumerate(BANDS):
        if m <= Decimal(str(hi)):
            return i
    return len(BANDS) - 1


def interpret(mean: float, role: str) -> str:
    if mean is None or not math.isfinite(mean):
        return "—"
    b = BANDS[band_index(mean)]
    return b[2] if role == "IV" else b[3]


def apa_num(x: float, decimals: int = 2) -> str:
    """APA style for values bounded by 1 (r, p): no leading zero."""
    s = f"{abs(x):.{decimals}f}".lstrip("0") or "0"
    return ("−" if x < 0 else "") + s


def apa_p(p: float) -> str:
    if not math.isfinite(p):
        return "—"
    return "< .001" if p < 0.001 else "= " + apa_num(p, 3)


def norm(s) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(s or "").lower()).strip()


PH_TIME = dt.timezone(dt.timedelta(hours=8), "PHT")  # cloud servers run on UTC; the Philippines has no DST


def now_iso() -> str:
    return dt.datetime.now(PH_TIME).replace(microsecond=0, tzinfo=None).isoformat(sep=" ")


def r_strength(r: float) -> str:
    a = abs(r)
    if not math.isfinite(a):
        return "—"
    label = ("Very weak" if a < 0.20 else "Weak" if a < 0.40 else "Moderate" if a < 0.60
             else "Strong" if a < 0.80 else "Very strong")
    if a < 0.005:
        return "No correlation"
    return f"{label} {'positive' if r > 0 else 'negative'}"


LIKERT_WORDS = {"strongly agree": 5, "sa": 5, "agree": 4, "a": 4, "neutral": 3, "n": 3, "undecided": 3,
                "disagree": 2, "d": 2, "strongly disagree": 1, "sd": 1}


def to_likert(v):
    """Accepts 1–5, 'Strongly Agree', 'SA', '5 - Strongly Agree'. Returns int or None."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    s = str(v).strip()
    if not s:
        return None
    try:
        n = float(s)
        return int(n) if n.is_integer() and 1 <= n <= 5 else None
    except ValueError:
        pass
    t = norm(s)
    if t in LIKERT_WORDS:
        return LIKERT_WORDS[t]
    m = re.match(r"^([1-5])\s+(.*)$", t)
    if m and (m.group(2) in LIKERT_WORDS):
        return int(m.group(1))
    return None


def clean_age(v) -> str | None:
    s = str(v or "").strip()
    if not s or s.lower() == "nan":
        return None
    m = re.search(r"\d+", s)
    if m:
        n = int(m.group())
        return f"{n} years old" if 16 <= n <= 18 else f"{OTHERS}: {n} years old"
    return f"{OTHERS}: {s}"


def clean_gender(v) -> str | None:
    s = str(v or "").strip()
    if not s or s.lower() == "nan":
        return None
    t = norm(s)
    if t in ("male", "m", "boy"):
        return "Male"
    if t in ("female", "f", "girl"):
        return "Female"
    return f"{OTHERS}: {s}"


def clean_section(v) -> str | None:
    s = str(v or "").strip()
    if not s or s.lower() == "nan":
        return None
    key = norm(s).replace(" ", "")
    for opt in SECTIONS:
        if norm(opt).replace(" ", "") == key:
            return opt
    return f"{OTHERS}: {s}"


def clean_course(v) -> str | None:
    s = str(v or "").strip()
    if not s or s.lower() == "nan":
        return None
    t = norm(s)
    words = set(t.split())
    for abbr, full in COURSES.items():
        if abbr.lower() in words or norm(full) == t or norm(full.split(" (")[0]) == t:
            return full
    return f"{OTHERS}: {s}"


def esc(x) -> str:
    return html.escape(str(x))


# ---------------------------------------------------------------------------
# 3. STORAGE (SQLite by default, Google Sheets when configured)
# ---------------------------------------------------------------------------
class DuplicateNumber(Exception):
    pass


def _empty_df() -> pd.DataFrame:
    return pd.DataFrame(columns=COLUMNS)


def _coerce(df: pd.DataFrame) -> pd.DataFrame:
    for c in COLUMNS:
        if c not in df.columns:
            df[c] = None
    df = df[COLUMNS].copy()
    df["q_no"] = pd.to_numeric(df["q_no"], errors="coerce").astype("Int64")
    for q in Q_COLS:
        df[q] = pd.to_numeric(df[q], errors="coerce").astype("Int64")
        df.loc[~df[q].isin([1, 2, 3, 4, 5]), q] = pd.NA
    for c in ["id", "age", "gender", "grade_section", "course", "encoded_by", "created_at", "updated_at"]:
        df[c] = df[c].astype("string")
    return df.sort_values("q_no", na_position="last").reset_index(drop=True)


class SQLiteStore:
    kind = "Local database (research.db)"

    def __init__(self, path: Path):
        self.path = path
        q_defs = ", ".join(f"{q.lower()} INTEGER CHECK ({q.lower()} BETWEEN 1 AND 5)" for q in Q_COLS)
        with self._conn() as con:
            con.execute(
                "CREATE TABLE IF NOT EXISTS responses (id TEXT PRIMARY KEY, q_no INTEGER UNIQUE NOT NULL, "
                f"age TEXT, gender TEXT, grade_section TEXT, course TEXT, {q_defs}, "
                "encoded_by TEXT, created_at TEXT, updated_at TEXT)")

    def _conn(self):
        con = sqlite3.connect(self.path, timeout=15)
        con.execute("PRAGMA journal_mode=WAL")
        con.execute("PRAGMA synchronous=FULL")
        return con

    @staticmethod
    def _db_cols():
        return [c.lower() if c in ITEMS else c for c in COLUMNS]

    def load(self) -> pd.DataFrame:
        with self._conn() as con:
            df = pd.read_sql_query("SELECT * FROM responses", con)
        df = df.rename(columns={q.lower(): q for q in Q_COLS})
        return _coerce(df)

    def _row(self, rec: dict):
        return [None if pd.isna(rec.get(c)) else (int(rec[c]) if c in ITEMS or c == "q_no" else rec.get(c))
                for c in COLUMNS]

    def insert_many(self, recs: list[dict]):
        cols = self._db_cols()
        sql = f"INSERT INTO responses ({', '.join(cols)}) VALUES ({', '.join('?' * len(cols))})"
        try:
            with self._conn() as con:
                con.executemany(sql, [self._row(r) for r in recs])
        except sqlite3.IntegrityError as e:
            raise DuplicateNumber(str(e)) from e
        self.backup()

    def update(self, rid: str, rec: dict):
        cols = [c for c in self._db_cols() if c not in ("id", "created_at")]
        vals = [v for c, v in zip(COLUMNS, self._row(rec)) if c not in ("id", "created_at")]
        try:
            with self._conn() as con:
                con.execute(f"UPDATE responses SET {', '.join(c + '=?' for c in cols)} WHERE id=?", vals + [rid])
        except sqlite3.IntegrityError as e:
            raise DuplicateNumber(str(e)) from e
        self.backup()

    def delete(self, rid: str):
        with self._conn() as con:
            con.execute("DELETE FROM responses WHERE id=?", (rid,))
        self.backup()

    def delete_all(self):
        self.backup(tag="before-delete-all")
        if self.backup_error:  # never wipe the data without a copy
            raise RuntimeError(f"the backup failed first ({self.backup_error}), so nothing was deleted")
        with self._conn() as con:
            con.execute("DELETE FROM responses")

    backup_error: str | None = None

    def backup(self, tag: str = ""):
        """Writes a timestamped CSV copy after every change; keeps the newest BACKUPS_TO_KEEP files.
        A failed backup never fails the save before it: the save is already on disk, so the error is
        kept in backup_error for the page to show instead."""
        try:
            BACKUP_DIR.mkdir(exist_ok=True)
            stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S-%f")[:-3]
            self.load().to_csv(BACKUP_DIR / f"responses_{stamp}{'-' + tag if tag else ''}.csv", index=False, encoding="utf-8-sig")
            for old in sorted(BACKUP_DIR.glob("responses_*.csv"))[:-BACKUPS_TO_KEEP]:
                if "before-delete-all" not in old.name:
                    try:
                        old.unlink(missing_ok=True)
                    except OSError:
                        pass  # open in Excel; a later save removes it
            self.backup_error = None
        except Exception as e:
            self.backup_error = str(e)

    def db_bytes(self) -> bytes:
        """A consistent copy of the database file for download, built in memory (safe when several
        phones download at once)."""
        mem = sqlite3.connect(":memory:")
        try:
            with self._conn() as con:
                con.backup(mem)
            data = bytearray(mem.serialize())
            data[18:20] = b"\x01\x01"  # header bytes 18-19: WAL mode -> plain single-file database
            return bytes(data)
        finally:
            mem.close()


class GSheetsStore:
    """Google Sheets backend for Streamlit Community Cloud.

    One row per questionnaire in the tab 'responses' (created, with its header row, if missing).
    New responses go in with the Sheets 'append' call, which Google applies one at a time, so two
    phones saving at the same moment never overwrite each other. Edits and deletes touch only their
    own row. Google Sheets' version history (File -> Version history) is the backup.
    """
    kind = "Google Sheets"
    WORKSHEET = "responses"
    backup_error = None

    def __init__(self, spreadsheet: str, service_account: dict, client=None):
        if client is None:
            import gspread
            client = gspread.service_account_from_dict(dict(service_account))
        book = client.open_by_url(spreadsheet) if spreadsheet.startswith("http") else client.open_by_key(spreadsheet)
        try:
            self.ws = book.worksheet(self.WORKSHEET)
        except Exception:
            self.ws = book.add_worksheet(title=self.WORKSHEET, rows=200, cols=len(COLUMNS))
        header = self.ws.row_values(1)
        if not header:
            self.ws.update(values=[COLUMNS], range_name="A1")
        elif header[:len(COLUMNS)] != COLUMNS:
            raise RuntimeError("the first row of the 'responses' tab isn't this app's header row. "
                               "Rename that tab, and the app will create a fresh 'responses' tab.")

    @staticmethod
    def _cell(rec: dict, c: str):
        v = rec.get(c)
        if v is None or (not isinstance(v, str) and pd.isna(v)):
            return ""
        return int(v) if (c in ITEMS or c == "q_no") else str(v)

    @staticmethod
    def _changed():
        load_responses.clear()  # every phone sees the change on its next tap

    def load(self) -> pd.DataFrame:
        rows = self.ws.get_all_values()  # a failed read raises; it is never treated as an empty sheet
        if len(rows) <= 1:
            return _coerce(_empty_df())
        body = [(r + [""] * len(COLUMNS))[:len(COLUMNS)] for r in rows[1:]]
        df = pd.DataFrame(body, columns=COLUMNS).replace("", None)
        return _coerce(df.dropna(how="all"))

    def _row_of(self, rid: str) -> int:
        ids = self.ws.col_values(1)
        if rid not in ids:
            raise KeyError("that response is no longer in the sheet (someone may have deleted it). Tap Refresh")
        return ids.index(rid) + 1  # 1-based sheet row

    def insert_many(self, recs: list[dict]):
        nos = set(self.load()["q_no"].dropna().astype(int))  # read fresh right before writing
        dup = [r["q_no"] for r in recs if int(r["q_no"]) in nos]
        if dup:
            raise DuplicateNumber(f"q_no {dup}")
        self.ws.append_rows([[self._cell(r, c) for c in COLUMNS] for r in recs],
                            value_input_option="RAW", insert_data_option="INSERT_ROWS", table_range="A1")
        self._changed()

    def update(self, rid: str, rec: dict):
        df = self.load()
        if ((df["q_no"] == rec["q_no"]) & (df["id"] != rid)).any():
            raise DuplicateNumber(str(rec["q_no"]))
        old = df[df["id"] == rid]
        merged = {**(old.iloc[0].to_dict() if len(old) else {}), **rec, "id": rid}
        if len(old):
            merged["created_at"] = old.iloc[0]["created_at"]
        self.ws.update(values=[[self._cell(merged, c) for c in COLUMNS]], range_name=f"A{self._row_of(rid)}",
                       value_input_option="RAW")
        self._changed()

    def delete(self, rid: str):
        self.ws.delete_rows(self._row_of(rid))
        self._changed()

    def delete_all(self):
        self.ws.clear()
        self.ws.update(values=[COLUMNS], range_name="A1")
        self._changed()

    def backup(self, tag: str = ""):
        pass  # Google Sheets keeps version history

    def db_bytes(self) -> bytes | None:
        return None


def _secret(path: list[str], default=None):
    try:
        node = st.secrets
        for p in path:
            node = node[p]
        return node
    except Exception:
        return default


USE_SHEETS = _secret(["gsheets", "spreadsheet"]) is not None


@st.cache_resource(show_spinner="Connecting to storage…")
def get_store():
    if USE_SHEETS:
        return GSheetsStore(str(_secret(["gsheets", "spreadsheet"])), _secret(["gsheets", "service_account"], {}))
    return SQLiteStore(DB_PATH)


@st.cache_data(ttl=20, show_spinner=False)
def load_responses() -> pd.DataFrame:
    """Shared for all phones for up to 20 s, which keeps Google Sheets under its read quota.
    Every save clears it, so the person saving always sees their change at once."""
    return get_store().load()


# ---------------------------------------------------------------------------
# 4. STATISTICS
# ---------------------------------------------------------------------------

def frequency_table(df: pd.DataFrame, col: str):
    vals = df[col].dropna().astype(str)
    vals = vals[vals.str.strip() != ""]
    n = len(vals)
    others = vals[vals.str.startswith(OTHERS + ":")]
    grouped = vals.where(~vals.str.startswith(OTHERS + ":"), OTHERS)
    counts = grouped.value_counts()
    cats = list(PROFILE_OPTIONS[col]) + ([OTHERS] if len(others) else [])
    rows = []
    for c in cats:
        f = int(counts.get(c, 0))
        rows.append({"Category": c, "f": f, "%": (f / n * 100) if n else float("nan")})
    t = pd.DataFrame(rows)
    # rank by frequency, ties share the average rank
    t["Rank"] = t["f"].rank(ascending=False, method="average")
    return t, n, others.str.replace(OTHERS + ": ", "", regex=False).value_counts()


def item_stats(df: pd.DataFrame, q: str) -> dict:
    s = df[q].dropna().astype(int)
    f = {k: int((s == k).sum()) for k in (5, 4, 3, 2, 1)}
    n = int(len(s))
    sfx = int(sum(k * v for k, v in f.items()))
    wm = sfx / n if n else float("nan")
    sd = float(s.std(ddof=1)) if n > 1 else float("nan")
    return {"item": q, "f": f, "n": n, "sfx": sfx, "wm": wm, "sd": sd}


def part_results(df: pd.DataFrame, part: dict) -> dict:
    items = [item_stats(df, q) for q in part["items"]]
    valid = [it for it in items if it["n"]]
    # rank by the reported (2-decimal) mean; ties share the average rank
    rep = pd.Series([float(q2(it["wm"])) if it["n"] else np.nan for it in items])
    ranks = rep.rank(ascending=False, method="average")
    for it, rk in zip(items, ranks):
        it["rank"] = rk
    overall = sum(it["wm"] for it in valid) / len(valid) if valid else float("nan")
    return {"part": part, "items": items, "overall": overall}


def composite(df: pd.DataFrame, part: dict) -> pd.Series:
    """Each respondent's mean score in the part (only respondents who answered all its items)."""
    block = df[part["items"]].astype("Float64")
    return block.mean(axis=1, skipna=False).astype(float)


def pearson_results(df: pd.DataFrame, a: dict, b: dict) -> dict:
    x_all, y_all = composite(df, a), composite(df, b)
    mask = x_all.notna() & y_all.notna()
    x, y = x_all[mask].to_numpy(float), y_all[mask].to_numpy(float)
    n = len(x)
    out = {"a": a, "b": b, "n": n, "x": x, "y": y, "excluded": int(len(df) - n)}
    if n < 3:
        out["error"] = "At least 3 respondents with complete answers in both parts are needed."
        return out
    sx, sy, sxy, sx2, sy2 = x.sum(), y.sum(), (x * y).sum(), (x * x).sum(), (y * y).sum()
    num = n * sxy - sx * sy
    den = math.sqrt((n * sx2 - sx ** 2) * (n * sy2 - sy ** 2))
    if den == 0:
        out["error"] = "One of the two variables has no variation (every respondent has the same score)."
        return out
    r = num / den
    df_ = n - 2
    if abs(r) >= 1:
        t, p = math.copysign(math.inf, r), 0.0
    else:
        t = r * math.sqrt(df_) / math.sqrt(1 - r * r)
        p = float(2 * stats.t.sf(abs(t), df_))
    t_crit = float(stats.t.ppf(1 - ALPHA / 2, df_))
    r_crit = t_crit / math.sqrt(df_ + t_crit ** 2)
    sp = stats.pearsonr(x, y)
    slope, icept = np.polyfit(x, y, 1)
    out.update(sx=sx, sy=sy, sxy=sxy, sx2=sx2, sy2=sy2, num=num, den=den, r=r, df=df_, t=t, p=p,
               t_crit=t_crit, r_crit=r_crit, sig=p < ALPHA, scipy_r=float(sp.statistic), scipy_p=float(sp.pvalue),
               mx=x.mean(), my=y.mean(), sdx=x.std(ddof=1), sdy=y.std(ddof=1), slope=slope, icept=icept)
    return out


# ---------------------------------------------------------------------------
# 5. CHARTS (300 dpi PNG) AND WORD EXPORT (APA 7 tables)
# ---------------------------------------------------------------------------
ACCENT = "#1d5f86"


def _png(fig) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return buf.getvalue()


def _style(ax):
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.tick_params(labelsize=9)


def freq_chart(t: pd.DataFrame, label: str) -> bytes:
    t = t[t["f"] > 0] if (t["f"] > 0).any() else t
    fig, ax = plt.subplots(figsize=(6.5, 0.45 * len(t) + 1.0))
    y = np.arange(len(t))[::-1]
    ax.barh(y, t["%"].fillna(0), color=ACCENT, height=0.6)
    ax.set_yticks(y, [str(c) if len(str(c)) < 40 else str(c)[:38] + "…" for c in t["Category"]])
    for yi, (f, pct) in zip(y, zip(t["f"], t["%"].fillna(0))):
        ax.text(pct + 1, yi, f"{pct:.2f}% (f = {f})", va="center", fontsize=8)
    ax.set_xlim(0, max(100, float(t["%"].fillna(0).max()) + 25))
    ax.set_xlabel("Percentage of respondents (%)", fontsize=9)
    ax.set_title(f"Respondents by {label}", fontsize=10, loc="left")
    _style(ax)
    return _png(fig)


def wm_chart(res: dict) -> bytes:
    part, items = res["part"], res["items"]
    fig, ax = plt.subplots(figsize=(6.5, 3.2))
    y = np.arange(len(items))[::-1]
    vals = [it["wm"] if it["n"] else 0 for it in items]
    ax.barh(y, vals, color=ACCENT, height=0.6)
    ax.set_yticks(y, [Q_NUM[it["item"]] for it in items])
    for hi in [b[0] for b in BANDS[:-1]]:
        ax.axvline(hi, color="#9aa7b1", lw=0.8, ls="--")
    for yi, v in zip(y, vals):
        ax.text(v + 0.04, yi, f2(v) if v else "—", va="center", fontsize=8)
    if math.isfinite(res["overall"]):  # a statement, not an expression: Streamlit prints bare expressions on the page
        ax.axvline(res["overall"], color="#b3261e", lw=1.2)
    ax.set_xlim(1, 5.4)
    ax.set_xlabel("Weighted mean (dashed lines: 1.80, 2.60, 3.40, 4.20 cut-offs; red: overall)", fontsize=8)
    ax.set_title(f"Part {part['key']}: {part['title']}", fontsize=10, loc="left")
    _style(ax)
    return _png(fig)


def scatter_chart(pr: dict) -> bytes:
    fig, ax = plt.subplots(figsize=(5.5, 4.2))
    pts = pd.DataFrame({"x": pr["x"].round(2), "y": pr["y"].round(2)}).value_counts().reset_index(name="k")
    ax.scatter(pts["x"], pts["y"], s=25 + 35 * (pts["k"] - 1), color=ACCENT, alpha=0.6, edgecolor="white", lw=0.5)
    xs = np.linspace(1, 5, 50)
    ax.plot(xs, pr["icept"] + pr["slope"] * xs, color="#b3261e", lw=1.4)
    ax.set_xlim(0.9, 5.1)
    ax.set_ylim(0.9, 5.1)
    ax.set_xlabel(f"Part {pr['a']['key']}: {pr['a']['title']} (mean score)", fontsize=8)
    ax.set_ylabel(f"Part {pr['b']['key']} (mean score)", fontsize=8)
    ax.set_title(f"r({pr['df']}) = {apa_num(pr['r'])}, p {apa_p(pr['p'])}, n = {pr['n']}", fontsize=10, loc="left")
    _style(ax)
    ax.grid(alpha=0.25)
    return _png(fig)


def _border(cell, **edges):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcPr.append(borders)
    for edge, val in edges.items():
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), "8")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)


def _new_doc() -> Document:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    return doc


def docx_add_table(doc, num: int, title: str, df: pd.DataFrame, note: str, total_row: bool):
    p = doc.add_paragraph()
    p.add_run(f"Table {num}").bold = True
    p.paragraph_format.space_after = Pt(0)
    p = doc.add_paragraph()
    p.add_run(title).italic = True
    tbl = doc.add_table(rows=len(df) + 1, cols=len(df.columns))
    for j, c in enumerate(df.columns):
        cell = tbl.cell(0, j)
        cell.text = str(c)
        _border(cell, top="single", bottom="single")
    for i, row in enumerate(df.itertuples(index=False), start=1):
        for j, v in enumerate(row):
            cell = tbl.cell(i, j)
            cell.text = "" if v is None else str(v)
            if i == len(df):
                _border(cell, bottom="single")
            if total_row and i == len(df):
                _border(cell, top="single")
    for row in tbl.rows:
        for j, cell in enumerate(row.cells):
            for par in cell.paragraphs:
                par.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
                for run in par.runs:
                    run.font.size = Pt(11)
    if note:
        p = doc.add_paragraph()
        p.add_run("Note. ").italic = True
        p.add_run(note)
    doc.add_paragraph()


def docx_add_figure(doc, num: int, title: str, png: bytes):
    p = doc.add_paragraph()
    p.add_run(f"Figure {num}").bold = True
    p.paragraph_format.space_after = Pt(0)
    doc.add_paragraph().add_run(title).italic = True
    doc.add_picture(io.BytesIO(png), width=Inches(6))._inline.docPr.set("descr", title)  # alt text
    doc.add_paragraph()


def docx_bytes(build) -> bytes:
    doc = _new_doc()
    build(doc)
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# 6. CHAPTER 4 RESULTS (cached per dataset)
# ---------------------------------------------------------------------------

@st.cache_data(show_spinner="Computing Chapter 4 tables…", max_entries=8)
def analyze(df: pd.DataFrame) -> dict:
    N = len(df)
    out = {"N": N, "tables": [], "complete": int(df[Q_COLS].notna().all(axis=1).sum())}
    tnum, fnum = 0, 0

    # SOP 1 — frequency and percentage
    for col, label, sop in PROFILE:
        tnum += 1
        fnum += 1
        t, n, others = frequency_table(df, col)
        show = pd.DataFrame({
            label: t["Category"],
            "f": t["f"].astype(int).astype(str),
            "%": [f2(v) if n else "—" for v in t["%"]],
            "Rank": [("—" if f == 0 else (str(int(r)) if float(r).is_integer() else f"{r:.1f}")) for f, r in zip(t["f"], t["Rank"])],
        })
        show.loc[len(show)] = ["Total", str(n), "100.00" if n else "—", ""]
        note = f"N = {n}. f = frequency; % = (f ÷ N) × 100."
        if len(others):
            note += " Others: " + "; ".join(f"{k} ({v})" for k, v in others.items()) + "."
        if N - n:
            note += f" {N - n} respondent(s) left this item blank."
        nz = t[t["f"] > 0].sort_values("f", ascending=False)
        draft = ""
        if len(nz):
            top = nz.iloc[0]
            draft = (f"In terms of {label.lower()}, most of the respondents were {top['Category']} "
                     f"(f = {int(top['f'])}, {f2(top['%'])}%)")
            if len(nz) > 1:
                low = nz.iloc[-1]
                draft += f", while the fewest were {low['Category']} (f = {int(low['f'])}, {f2(low['%'])}%)"
            draft += "."
        audit = {
            "N (valid answers)": n,
            "Σf (must equal N)": int(t["f"].sum()),
            "Σ% (before rounding)": f"{t['%'].sum():.6f}" if n else "—",
        }
        if len(nz):
            top = nz.iloc[0]
            audit["Worked example"] = f"P = ({int(top['f'])} ÷ {n}) × 100 = {top['%']:.4f} → {f2(top['%'])}%"
        out["tables"].append({
            "kind": "freq", "sop": f"SOP {sop}", "num": tnum, "fig": fnum,
            "title": f"Frequency and Percentage Distribution of the Respondents in Terms of {label}",
            "fig_title": f"Percentage Distribution of the Respondents in Terms of {label}",
            "table": show, "note": note, "draft": draft, "audit": audit, "total_row": True,
            "png": freq_chart(t, label), "slug": f"table{tnum}_{col}"})

    # SOP 2 and 3 — weighted mean per part
    part_res = {}
    for part in PARTS:
        tnum += 1
        fnum += 1
        res = part_results(df, part)
        part_res[part["key"]] = res
        role = part["role"]
        rows = []
        for it in res["items"]:
            rows.append({"Indicators": f"{Q_NUM[it['item']]}. {ITEMS[it['item']]}", "WM": f2(it["wm"]) if it["n"] else "—",
                         "SD": f2(it["sd"]) if it["n"] > 1 else "—", "Verbal Interpretation": interpret(it["wm"], role) if it["n"] else "—",
                         "Rank": "—" if not it["n"] else (str(int(it["rank"])) if float(it["rank"]).is_integer() else f"{it['rank']:.1f}")})
        rows.append({"Indicators": "Overall Weighted Mean", "WM": f2(res["overall"]), "SD": "",
                     "Verbal Interpretation": interpret(res["overall"], role), "Rank": ""})
        show = pd.DataFrame(rows)
        n_item = max([it["n"] for it in res["items"]] + [0])
        note = (f"N = {n_item}. WM = weighted mean (Σfx ÷ N); SD = standard deviation. Scale: 4.21–5.00 "
                f"{BANDS[4][2 if role == 'IV' else 3]}; 3.41–4.20 {BANDS[3][2 if role == 'IV' else 3]}; 2.61–3.40 "
                f"{BANDS[2][2 if role == 'IV' else 3]}; 1.81–2.60 {BANDS[1][2 if role == 'IV' else 3]}; 1.00–1.80 "
                f"{BANDS[0][2 if role == 'IV' else 3]}.")
        valid = [it for it in res["items"] if it["n"]]
        draft = ""
        if valid:
            hi = max(valid, key=lambda it: it["wm"])
            lo = min(valid, key=lambda it: it["wm"])
            draft = (f"Part {part['key']} ({part['title']}) obtained an overall weighted mean of {f2(res['overall'])}, "
                     f"interpreted as {interpret(res['overall'], role)}. The highest-rated indicator was indicator {Q_NUM[hi['item']]} "
                     f"(WM = {f2(hi['wm'])}, {interpret(hi['wm'], role)}), while the lowest was indicator {Q_NUM[lo['item']]} "
                     f"(WM = {f2(lo['wm'])}, {interpret(lo['wm'], role)}).")
        audit_rows = [{"Item": Q_NUM[it["item"]], "f(5)": it["f"][5], "f(4)": it["f"][4], "f(3)": it["f"][3], "f(2)": it["f"][2],
                       "f(1)": it["f"][1], "N": it["n"], "Σfx": it["sfx"],
                       "WM = Σfx ÷ N": f"{it['sfx']} ÷ {it['n']} = {it['wm']:.4f}" if it["n"] else "—",
                       "Band": f"{BAND_RANGES[band_index(it['wm'])]}" if it["n"] else "—"} for it in res["items"]]
        title_word = "Financial Factors" if part["key"] == "II" else "Career Factors" if part["key"] == "III" else None
        title = (f"Level of the {title_word} of Healthcare-Related Careers" if title_word
                 else f"Level of the Respondents' {part['title']}")
        out["tables"].append({
            "kind": "wm", "sop": f"SOP {part['sop']}", "num": tnum, "fig": fnum, "part": part,
            "title": f"{title} (Part {part['key']})",
            "fig_title": f"Weighted Means of the Indicators of Part {part['key']}: {part['title']}",
            "table": show, "note": note, "draft": draft, "total_row": True, "audit_df": pd.DataFrame(audit_rows),
            "overall_formula": (" + ".join(f"{it['wm']:.4f}" for it in valid) + f" ÷ {len(valid)} = {res['overall']:.4f}") if valid else "—",
            "png": wm_chart(res), "slug": f"table{tnum}_part{part['key']}"})

    # SOP 4 — Pearson r
    tnum += 1
    prs = [pearson_results(df, PART[a], PART[b]) for a, b in PAIRS]
    rows = []
    for pr in prs:
        var = f"{pr['a']['title']} (Part {pr['a']['key']}) and {pr['b']['title']} (Part {pr['b']['key']})"
        if "error" in pr:
            rows.append({"Variables": var, "n": str(pr["n"]), "r": "—", "Degree of Correlation": "—", "p": "—", "Decision": "—", "Interpretation": "—"})
        else:
            rows.append({"Variables": var, "n": str(pr["n"]), "r": apa_num(pr["r"]), "Degree of Correlation": r_strength(pr["r"]),
                         "p": ("< .001" if pr["p"] < 0.001 else apa_num(pr["p"], 3)),
                         "Decision": "Reject H₀" if pr["sig"] else "Fail to reject H₀",
                         "Interpretation": "Significant" if pr["sig"] else "Not significant"})
    figs = []
    for pr in prs:
        if "error" not in pr:
            fnum += 1
            figs.append({"fig": fnum, "pr": pr, "png": scatter_chart(pr),
                         "title": f"Scatter Plot of Part {pr['a']['key']} ({pr['a']['title']}) and Part {pr['b']['key']} ({pr['b']['title']}) Mean Scores"})
    drafts = []
    for pr in prs:
        if "error" in pr:
            continue
        drafts.append(
            f"The relationship between {pr['a']['title'].lower()} and the {pr['b']['title'][0].lower() + pr['b']['title'][1:]} "
            f"was {r_strength(pr['r']).lower()}, r({pr['df']}) = {apa_num(pr['r'])}, p {apa_p(pr['p'])}. "
            + ("Since p is less than .05, the null hypothesis is rejected and the alternative hypothesis is accepted; "
               "the relationship is significant." if pr["sig"] else
               "Since p is not less than .05, the null hypothesis is not rejected; the relationship is not significant."))
    out["tables"].append({
        "kind": "pearson", "sop": "SOP 4", "num": tnum, "prs": prs, "figs": figs,
        "title": "Test of Significant Relationship Between the Factors of Healthcare-Related Careers and the Respondents' Decision in Choosing Allied Health Programs",
        "table": pd.DataFrame(rows),
        "note": (f"Pearson product-moment correlation (two-tailed), α = .05. Each respondent's score is the mean of the five items "
                 f"in each part; only respondents who answered all items of both parts are included. H₀: There is no significant "
                 f"relationship. Hₐ: {H_A}"),
        "draft": " ".join(drafts), "total_row": False, "slug": f"table{tnum}_pearson"})

    # Word exports
    for t in out["tables"]:
        def one(doc, t=t):
            docx_add_table(doc, t["num"], t["title"], t["table"], t["note"], t["total_row"])
        t["docx"] = docx_bytes(one)

    def all_tables(doc):
        doc.add_paragraph().add_run("CHAPTER IV — Presentation, Analysis, and Interpretation of Data").bold = True
        for t in out["tables"]:
            docx_add_table(doc, t["num"], t["title"], t["table"], t["note"], t["total_row"])
            if t.get("draft"):
                doc.add_paragraph(t["draft"])
            if t["kind"] in ("freq", "wm"):
                docx_add_figure(doc, t["fig"], t["fig_title"], t["png"])
            else:
                for f in t["figs"]:
                    docx_add_figure(doc, f["fig"], f["title"], f["png"])
    out["docx_all"] = docx_bytes(all_tables)
    return out


def practice_data(n: int = 60, seed: int = 2026) -> pd.DataFrame:
    """Made-up responses for preview only — never saved."""
    rng = np.random.default_rng(seed)
    rows = []
    for i in range(1, n + 1):
        sec = SECTIONS[rng.integers(len(SECTIONS))]
        g11 = sec.startswith("11")
        age = AGES[rng.integers(0, 2)] if g11 else AGES[rng.integers(1, 3)]
        fin, car = 3.2 + rng.normal(0, .6), 3.6 + rng.normal(0, .55)
        cl = lambda v: int(min(5, max(1, round(v))))  # noqa: E731
        rec = {"id": f"practice-{i}", "q_no": i, "age": age, "gender": GENDERS[int(rng.random() < .6)],
               "grade_section": sec, "course": list(COURSES.values())[rng.choice(5, p=[.4, .25, .15, .12, .08])]}
        for q in Q_COLS[0:5]:
            rec[q] = cl(fin + rng.normal(0, .7))
        for q in Q_COLS[5:10]:
            rec[q] = cl(car + rng.normal(0, .7))
        for q in Q_COLS[10:15]:
            rec[q] = cl(fin * .6 + 1.4 + rng.normal(0, .8))
        for q in Q_COLS[15:20]:
            rec[q] = cl(car * .5 + 1.9 + rng.normal(0, .8))
        rows.append(rec)
    return _coerce(pd.DataFrame(rows))


# ---------------------------------------------------------------------------
# 7. IMPORT (Google Forms export, Excel, or the earlier HTML tool's CSV)
# ---------------------------------------------------------------------------

def map_import_columns(cols: list[str]) -> dict:
    mapping, used = {}, set()
    stmt_keys = {q: norm(s)[:60] for q, s in ITEMS.items()}
    for c in cols:
        n = norm(c)
        if not n or n in ("timestamp",) or "name" in n.split():
            continue
        target = None
        for q, key in stmt_keys.items():
            if q not in used and (key in n or (len(n) > 25 and n in norm(ITEMS[q]))):
                target = q
                break
        if target is None:
            m = re.fullmatch(r"q\s?(\d{1,2})", n)
            if m and f"Q{int(m.group(1))}" in ITEMS:
                target = f"Q{int(m.group(1))}"
        if target is None:
            words = set(n.split())
            if words & {"gender", "sex"}:
                target = "gender"
            elif "age" in words:
                target = "age"
            elif "section" in words:
                target = "grade_section"
            elif "course" in words:
                target = "course"
            elif words & {"respondent", "questionnaire", "no", "number"}:
                target = "q_no"
        if target and target not in used:
            mapping[c] = target
            used.add(target)
    return mapping


def build_import(raw: pd.DataFrame, start_no: int, existing: set[int], encoder: str):
    mapping = map_import_columns(list(raw.columns))
    recs, skipped, problems = [], [], 0
    next_no = start_no
    for _, row in raw.iterrows():
        if row.isna().all():
            continue
        rec = {"id": uuid.uuid4().hex, "encoded_by": encoder or "Import", "created_at": now_iso(), "updated_at": now_iso()}
        for src, tgt in mapping.items():
            v = row[src]
            if tgt in ITEMS:
                rec[tgt] = to_likert(v)
                if rec[tgt] is None and not (pd.isna(v) or str(v).strip() == ""):
                    problems += 1
            elif tgt == "age":
                rec[tgt] = clean_age(v)
            elif tgt == "gender":
                rec[tgt] = clean_gender(v)
            elif tgt == "grade_section":
                rec[tgt] = clean_section(v)
            elif tgt == "course":
                rec[tgt] = clean_course(v)
            elif tgt == "q_no":
                num = pd.to_numeric(v, errors="coerce")
                ok = pd.notna(num) and float(num).is_integer() and 1 <= num < 1_000_000
                rec[tgt] = int(num) if ok else None  # blank, 0, negative or 2.5 gets the next free number
        if not rec.get("q_no"):
            while next_no in existing:
                next_no += 1
            rec["q_no"] = next_no
        if rec["q_no"] in existing:
            skipped.append(rec["q_no"])
            continue
        existing.add(rec["q_no"])
        recs.append(rec)
    return recs, mapping, skipped, problems


# ---------------------------------------------------------------------------
# 8. USER INTERFACE
# ---------------------------------------------------------------------------
st.set_page_config(page_title="Group 3 EncodingWare", page_icon=":material/bar_chart:", layout="centered",
                   initial_sidebar_state="collapsed")

st.markdown("""
<style>
.block-container {padding-top: 1.4rem; padding-bottom: 5rem; max-width: 880px;}
/* Big tap targets for Likert buttons on phones */
[data-testid="stButtonGroup"] button {min-height: 46px; min-width: 54px; font-weight: 600; font-size: 1rem;}
[data-testid="stButtonGroup"] {flex-wrap: wrap;}
/* A chosen answer is solid ink, so answered rows read apart from unanswered ones while scrolling (white on #1d5f86 is 6.9:1) */
[data-testid="stButtonGroup"] button[data-selected]:not([data-disabled]) {background: #1d5f86; color: #fff; border-color: #1d5f86;}
div[role="radiogroup"] label {padding: 6px 10px 6px 0;}
[data-testid="stTab"] {padding: 10px 12px; font-size: 0.98rem;}
/* Likert statements are the real widget labels (read by screen readers), sized as body text */
[data-testid="stButtonGroup"] [data-testid="stWidgetLabel"] p {font-size: 0.98rem; line-height: 1.4; margin-top: 0.4rem;}
/* Streamlit's default caption grey is 3.9:1 on white; this is 6:1 */
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p {color: #565d68; opacity: 1;}
input::placeholder, textarea::placeholder {color: #6b7079; opacity: 1;}
/* Heading levels run h1 > h2 > h3 for screen readers; sizes stay as before */
[data-testid="stHeading"] h2 {font-size: 1.5rem;}
.stMarkdown h3 {font-size: 1.2rem;}
p, td, li {text-wrap: pretty;}
.part-head {margin-top: 1.2rem; padding: 6px 10px; border-left: 4px solid #1d5f86; background: rgba(29,95,134,.08); font-weight: 600;}
/* APA 7 table look: horizontal rules only */
.apa-wrap {overflow-x: auto; -webkit-overflow-scrolling: touch; margin: 0.25rem 0 0.6rem;}
.apa-num {font-weight: 700; margin: 0;}
.apa-title {font-style: italic; margin: 0 0 6px 0;}
table.apa {border-collapse: collapse; width: 100%; font-family: "Times New Roman", Times, serif; font-size: 15px;}
table.apa th {border-top: 1.5px solid currentColor; border-bottom: 1px solid currentColor; padding: 6px 8px; text-align: center; font-weight: 600;}
table.apa td {padding: 5px 8px; text-align: center; vertical-align: top;}
table.apa th:first-child, table.apa td:first-child {text-align: left;}
table.apa tr:last-child td {border-bottom: 1.5px solid currentColor;}
table.apa tr.total td {border-top: 1px solid currentColor; font-weight: 600;}
.apa-note {font-size: 0.85rem; margin-top: 4px;}
.draft {border-left: 3px solid #9aa7b1; padding: 4px 10px; font-size: 0.95rem;}
@media (max-width: 640px) {
  table.apa {font-size: 13px;}
  table.apa td.long {min-width: 210px;}
  [data-testid="stTab"] {padding: 8px 8px; font-size: 0.9rem;}
}
</style>
""", unsafe_allow_html=True)

# Optional passcode (set `passcode = "..."` in .streamlit/secrets.toml)
PASSCODE = _secret(["passcode"])
if USE_SHEETS and not PASSCODE:  # an online app has a public link: never show responses without a passcode
    st.title("Group 3 EncodingWare")
    st.error("This online app has no passcode yet, so it won't show any data. In Streamlit Cloud open the app's "
             "Settings → Secrets and add a line like:  passcode = \"your-group-passcode\"")
    st.stop()
if PASSCODE and not st.session_state.get("unlocked"):
    st.title("Group 3 EncodingWare")
    code = st.text_input("Group passcode", type="password")
    if st.button("Open", type="primary"):
        if code == str(PASSCODE):
            st.session_state["unlocked"] = True
            st.rerun()
        else:
            st.error("That passcode is wrong. Ask the group leader for it.")
    st.stop()

try:
    store = get_store()
except Exception as e:
    st.title("Group 3 EncodingWare")
    sa_email = _secret(["gsheets", "service_account", "client_email"], "the service account's email")
    st.error(f"Couldn't open the Google Sheet: {e}")
    st.markdown(f"Check that:\n1. the sheet is shared with **{sa_email}** as **Editor**,\n"
                "2. the Google Sheets API is enabled in your Google Cloud project, and\n"
                "3. the `spreadsheet` link in Secrets is the sheet's full address.")
    st.stop()
try:
    data = load_responses() if USE_SHEETS else store.load()
    load_error = None
except Exception as e:  # keep the app usable and say what failed
    data, load_error = _empty_df(), str(e)

st.title("Group 3 EncodingWare")
st.caption("Data analysis")
if load_error:
    st.error(f"The saved responses couldn't be loaded: {load_error}")

n_saved = len(data)
st.progress(min(1.0, n_saved / TARGET_N), text=f"{n_saved} of {TARGET_N} questionnaires encoded")

if st.session_state.get("flash"):
    st.toast(st.session_state.pop("flash"), icon=":material/check_circle:")  # floats in view wherever the encoder has scrolled
if getattr(store, "backup_error", None):  # getattr: a server started before this update caches the old store
    st.warning(f"The automatic CSV backup failed ({store.backup_error}). Responses are still saved in the database. "
               "Download a CSV in Responses → Backups, and close any backup file that is open in Excel.")

tab_encode, tab_ch4, tab_data, tab_help = st.tabs(["Encode", "Chapter 4", "Responses", "Help"], key="tab", on_change="rerun")


def response_form(prefix: str, defaults: dict | None, submit_label: str):
    """Paper-questionnaire layout. Returns (record, errors) on submit, else (None, None)."""
    d = defaults or {}

    def radio_with_others(label, options, value, key):
        idx, other = None, ""
        if value:
            if value in options:
                idx = options.index(value)
            elif str(value).startswith(OTHERS):
                idx, other = len(options), str(value).split(":", 1)[-1].strip()
        choice = st.radio(label, options + [OTHERS], index=idx, horizontal=True, key=f"{prefix}_{key}")
        if choice == OTHERS:  # outside the form, so the box appears the moment Others is picked
            other = st.text_input(f"{label}: please specify", value=other, key=f"{prefix}_{key}_o", max_chars=80)
        return choice, other

    # Part I sits outside st.form: a form can't show a field only when "Others" is picked.
    box = st.container(border=True)
    with box:
        default_no = int(d.get("q_no") or 1)
        q_no = st.number_input("Questionnaire no.", min_value=1, step=1, value=default_no, key=f"{prefix}_qno",
                               help="Write this number on the paper questionnaire too, so each one is encoded once.")
        st.markdown('<div class="part-head">Part I. Profile</div>', unsafe_allow_html=True)
        age_digits = re.search(r"\d+", str(d.get("age") or ""))
        age_txt = st.text_input("Age", value=age_digits.group() if age_digits else "", max_chars=2,
                                placeholder="e.g. 17", key=f"{prefix}_age")
        gender, gender_o = radio_with_others("Gender", GENDERS, d.get("gender"), "gender")
        sec_val = d.get("grade_section")
        sec_idx = SECTIONS.index(sec_val) if sec_val in SECTIONS else None
        section = st.selectbox("Grade and Section", SECTIONS, index=sec_idx, placeholder="Choose section",
                               key=f"{prefix}_sec")
        course_opts = list(COURSES.values())
        course, course_o = radio_with_others("Intended Allied Healthcare Course", course_opts, d.get("course"), "course")

    with box, st.form(prefix, border=False):
        answers = {}
        for part in PARTS:
            st.markdown(f'<div class="part-head">Part {part["key"]}. {part["title"]}</div>', unsafe_allow_html=True)
            for q in part["items"]:
                dv = d.get(q)
                answers[q] = st.segmented_control(
                    f"{Q_NUM[q]}. {ITEMS[q]}", options=[5, 4, 3, 2, 1], format_func=lambda v: LIKERT[v][0],
                    default=int(dv) if dv is not None and not pd.isna(dv) else None, key=f"{prefix}_{q}")
        st.caption("SA = Strongly Agree (5) · A = Agree (4) · N = Neutral (3) · D = Disagree (2) · SD = Strongly Disagree (1)")
        submitted = st.form_submit_button(submit_label, type="primary", width="stretch")

    if not submitted:
        return None, None
    errors = []

    def pick(choice, spec, label):
        if choice is None:
            errors.append(f"{label} is not answered.")
            return None
        if choice == OTHERS:
            if not spec.strip():
                errors.append(f"{label}: you chose Others, so write it in the box under that question.")
                return None
            return f"{OTHERS}: {spec.strip()}"
        return choice

    age_txt = age_txt.strip()
    age_ok = re.fullmatch(r"\d{2}", age_txt) is not None
    if not age_ok:
        errors.append("Age must be a 2-digit number, like 17.")
    rec = {"q_no": int(q_no), "age": clean_age(age_txt) if age_ok else None, "gender": pick(gender, gender_o, "Gender"),
           "grade_section": section, "course": pick(course, course_o, "Intended course")}
    if section is None:
        errors.append("Grade and Section is not chosen.")
    for part in PARTS:
        missing = [Q_NUM[q] for q in part["items"] if answers[q] is None]
        if missing:
            errors.append(f"Part {part['key']} not answered yet: no. " + ", ".join(missing) + ".")
    rec.update(answers)
    return rec, errors


# ---------------- Encode tab ----------------
with tab_encode:
    st.header("Encode a paper questionnaire")
    encoders = sorted(["Jamil", "Lorraine", "Rajid", "Timothy", "Billy", "Dizen", "Chealian", "Russel", "Emmanuel", "Hayne"])
    prev = st.session_state.get("encoder")
    enc = st.selectbox("Your name (encoder)", encoders, index=encoders.index(prev) if prev in encoders else None,
                       key="encoder_input", placeholder="Select your name",
                       help="Saved with each response so the group can check who encoded what.") or ""
    st.session_state["encoder"] = enc
    used_nos = set(data["q_no"].dropna().astype(int))
    next_no = next(i for i in range(1, 10_000) if i not in used_nos)
    fv = st.session_state.setdefault("form_v", 0)
    rec, errors = response_form(f"enc{fv}", {"q_no": next_no}, "Save response")
    if rec is not None:
        if rec["q_no"] in used_nos:
            errors.append(f"Questionnaire no. {rec['q_no']} is already encoded. Check the paper's number, or edit it in Responses.")
        if not enc.strip():
            errors.insert(0, "Select your name (encoder) at the top first.")
        if errors:
            st.error("Not saved yet:\n\n- " + "\n- ".join(errors))
        else:
            rec.update(id=uuid.uuid4().hex, encoded_by=enc.strip(), created_at=now_iso(), updated_at=now_iso())
            try:
                store.insert_many([rec])
                st.session_state["form_v"] = fv + 1
                st.session_state["flash"] = f"Saved questionnaire no. {rec['q_no']}. The form is cleared for the next one."
                st.rerun()
            except DuplicateNumber:
                st.error(f"Questionnaire no. {rec['q_no']} was just saved by someone else. Use the next number.")
            except Exception as e:
                st.error(f"Not saved: {e}. Your answers are still on the form; try Save again.")

# ---------------- Chapter 4 tab ----------------

def apa_html(num: int, title: str, df: pd.DataFrame, note: str, total_row: bool) -> str:
    head = "".join(f"<th>{esc(c)}</th>" for c in df.columns)
    body = []
    for i, row in enumerate(df.itertuples(index=False)):
        cls = ' class="total"' if total_row and i == len(df) - 1 else ""
        cells = "".join(("<td class='long'>" if j == 0 else "<td>") + esc(v) + "</td>" for j, v in enumerate(row))
        body.append(f"<tr{cls}>{cells}</tr>")
    return (f'<p class="apa-num">Table {num}</p><p class="apa-title">{esc(title)}</p>'
            f'<div class="apa-wrap"><table class="apa"><thead><tr>{head}</tr></thead><tbody>{"".join(body)}</tbody></table></div>'
            f'<p class="apa-note"><i>Note.</i> {esc(note)}</p>')


def figure(num: int, title: str, png: bytes):
    """A figure folded away under its title, with its own PNG download inside."""
    with st.expander(f"Figure {num}: {title}"):
        st.image(png, width="stretch", alt=f"Figure {num}. {title}")
        st.download_button(f"Download figure {num} (.png)", png, f"figure{num}.png", "image/png",
                           on_click="ignore", key=f"d_fig{num}", width="stretch")


with tab_ch4:
    preview = st.toggle("Preview with made-up practice data (nothing is saved)", key="preview",
                        help="Shows what every table looks like with 60 invented respondents. Turn off for your real data.")
    view_df = practice_data() if preview else data
    if preview:
        st.warning("PRACTICE DATA — these numbers are invented. Do not copy them into your paper.")
    if len(view_df) == 0:
        st.info("No responses yet. Encode questionnaires in the Encode tab, import your Google Forms sheet in "
                "Responses, or turn on the practice preview above.")
    elif tab_ch4.open:  # lazy tab: tables and 300-dpi charts are built only while Chapter 4 is open
        res = analyze(view_df)
        st.markdown(f"**N = {res['N']}** questionnaires · **{res['complete']}** with all 20 items answered")
        st.download_button("Download all Chapter 4 tables and figures (.docx)", res["docx_all"],
                           "Chapter4_tables_and_figures.docx",
                           "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                           on_click="ignore", type="primary", width="stretch", key="d_all")
        st.caption("On a phone: tap a .docx button, then open the file in the Google Docs app and copy the table. "
                   "PNG figures can be inserted straight into Google Docs (Insert → Image).")

        headings = {"SOP 1.1": "SOP 1 · Demographic profile of the respondents",
                    "SOP 2.1": "SOP 2 · Factors of healthcare-related courses",
                    "SOP 3": "SOP 3 · Influence on the decision in choosing allied health programs",
                    "SOP 4": "SOP 4 · Significant relationship (hypothesis test)"}
        shown = set()
        for t in res["tables"]:
            if t["sop"] in headings and t["sop"] not in shown:
                st.divider()
                st.header(headings[t["sop"]])
                shown.add(t["sop"])
            st.markdown(apa_html(t["num"], t["title"], t["table"], t["note"], t["total_row"]), unsafe_allow_html=True)
            st.download_button(f"Download Table {t['num']} (.docx)", t["docx"], f"{t['slug']}.docx",
                               "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                               on_click="ignore", key=f"d_{t['slug']}_docx")
            if t["kind"] in ("freq", "wm"):
                figure(t["fig"], t["fig_title"], t["png"])
            for f in t.get("figs", []):
                figure(f["fig"], f["title"], f["png"])
            if t.get("draft"):
                st.markdown(f'<div class="draft"><b>Draft interpretation</b> (check and edit before using): {esc(t["draft"])}</div>',
                            unsafe_allow_html=True)

            # ---- Audit & Formula Check (for the defense) ----
            with st.expander("Audit & Formula Check", icon=":material/fact_check:"):
                if t["kind"] == "freq":
                    st.markdown("**Test:** frequency and percentage · **Formula:** P = (f ÷ N) × 100")
                    st.table(pd.DataFrame({"Check": list(t["audit"]), "Value": [str(v) for v in t["audit"].values()]}))
                    st.markdown("**Decision:** descriptive only — no hypothesis is tested in SOP 1, so there is no *df* or *p*-value.")
                elif t["kind"] == "wm":
                    st.markdown("**Test:** weighted mean · **Formula:** WM = Σfx ÷ N, where x = 5 (SA), 4 (A), 3 (N), 2 (D), 1 (SD)")
                    st.dataframe(t["audit_df"], hide_index=True, width="stretch")
                    st.markdown(f"**Overall WM** = ({t['overall_formula']})")
                    st.markdown("**Interpretation rule:** the mean is rounded to 2 decimals (half up) and placed in its range: "
                                "1.00–1.80, 1.81–2.60, 2.61–3.40, 3.41–4.20, 4.21–5.00. SD is the sample standard deviation (N − 1).")
                    st.markdown("**Decision:** descriptive only — SOP 2 and 3 describe levels, so there is no *df* or *p*-value.")
                else:
                    for pr in t["prs"]:
                        st.markdown(f"**Part {pr['a']['key']} × Part {pr['b']['key']}**")
                        if "error" in pr:
                            st.info(pr["error"])
                            continue
                        rows = [
                            ("Sample size, n", f"{pr['n']}" + (f" ({pr['excluded']} excluded: incomplete answers)" if pr["excluded"] else "")),
                            ("x = mean of", ", ".join(pr["a"]["items"]) + f"  (M = {pr['mx']:.4f}, SD = {pr['sdx']:.4f})"),
                            ("y = mean of", ", ".join(pr["b"]["items"]) + f"  (M = {pr['my']:.4f}, SD = {pr['sdy']:.4f})"),
                            ("Σx, Σy", f"{pr['sx']:.4f}, {pr['sy']:.4f}"),
                            ("Σxy", f"{pr['sxy']:.4f}"),
                            ("Σx², Σy²", f"{pr['sx2']:.4f}, {pr['sy2']:.4f}"),
                            ("r = [nΣxy − ΣxΣy] ÷ √{[nΣx² − (Σx)²][nΣy² − (Σy)²]}", f"{pr['num']:.4f} ÷ {pr['den']:.4f} = {pr['r']:.6f}"),
                            ("Degrees of freedom, df = n − 2", f"{pr['df']}"),
                            ("Test statistic, t = r√df ÷ √(1 − r²)", f"{pr['t']:.6f}"),
                            ("Exact p-value (two-tailed)", f"{pr['p']:.10f}  ({pr['p']:.3e})"),
                            ("Critical t at α = .05 (two-tailed)", f"±{pr['t_crit']:.4f}"),
                            ("Critical r at α = .05", f"±{pr['r_crit']:.4f}"),
                            ("SciPy cross-check (scipy.stats.pearsonr)", f"r = {pr['scipy_r']:.6f}, p = {pr['scipy_p']:.3e}"),
                            ("Degree of correlation", r_strength(pr["r"])),
                            ("Shared variance, r²", f"{pr['r'] ** 2:.4f} ({pr['r'] ** 2 * 100:.2f}%)"),
                        ]
                        st.table(pd.DataFrame(rows, columns=["Quantity", "Value"]))
                        if pr["sig"]:
                            st.success(f"Decision (α = .05): p = {pr['p']:.3e} < .05 and |r| = {abs(pr['r']):.4f} > {pr['r_crit']:.4f}. "
                                       "Reject H₀ and accept Hₐ: there is a significant relationship between "
                                       f"{pr['a']['title'].lower()} and the respondents' decision ({pr['b']['title']}).")
                        else:
                            st.warning(f"Decision (α = .05): p = {pr['p']:.4f} ≥ .05 and |r| = {abs(pr['r']):.4f} ≤ {pr['r_crit']:.4f}. "
                                       "Fail to reject H₀: the relationship is not significant.")
                    st.caption("A significant r shows association, not cause. The two decision rules (p vs α, |r| vs critical r) always agree.")

# ---------------- Responses tab ----------------
with tab_data:
    st.header("Saved responses")
    if st.button("Refresh", icon=":material/refresh:", width="stretch"):
        load_responses.clear()
        st.rerun()

    if n_saved:
        show = data.drop(columns=["id"]).rename(columns={"q_no": "No.", "age": "Age", "gender": "Gender",
                                                         "grade_section": "Section", "course": "Course",
                                                         "encoded_by": "Encoded by", "created_at": "Saved", "updated_at": "Updated"})
        st.dataframe(show, hide_index=True, width="stretch", height=320)
        if "encoded_by" in data:
            counts = data["encoded_by"].fillna("—").value_counts()
            st.caption("Encoded by: " + ", ".join(f"{k} ({v})" for k, v in counts.items()))

        st.markdown("### Edit or delete a response")
        pick_no = st.selectbox("Questionnaire no.", data["q_no"].dropna().astype(int).tolist(), index=None,
                               placeholder="Choose a number", key="edit_pick")
        if pick_no is not None:
            row = data[data["q_no"] == pick_no].iloc[0].to_dict()
            rec, errors = response_form(f"edit{row['id']}", row, "Save changes")
            if rec is not None:
                editor = row.get("encoded_by")
                if editor in (None, "", "—") or pd.isna(editor):
                    editor = st.session_state.get("encoder")
                if not editor:
                    errors.insert(0, "Select your name (encoder) in the Encode tab first.")
                if errors:
                    st.error("Not saved yet:\n\n- " + "\n- ".join(errors))
                else:
                    rec.update(encoded_by=editor,
                               updated_at=now_iso())
                    try:
                        store.update(row["id"], rec)
                        st.session_state["flash"] = f"Updated questionnaire no. {rec['q_no']}."
                        st.rerun()
                    except DuplicateNumber:
                        st.error(f"Questionnaire no. {rec['q_no']} is already used by another response.")
                    except Exception as e:
                        st.error(f"Not saved: {e}. Your changes are still on the form; try Save again.")
            confirm = st.checkbox(f"I want to delete questionnaire no. {pick_no}", key=f"del_ok_{row['id']}")
            if st.button("Delete this response", disabled=not confirm, key=f"del_{row['id']}"):
                try:
                    store.delete(row["id"])
                    st.session_state["flash"] = f"Deleted questionnaire no. {pick_no}. A backup was kept."
                    st.rerun()
                except Exception as e:
                    st.error(f"Not deleted: {e}. Try again.")

    st.markdown("### Import responses")
    st.caption("Upload the Google Forms response sheet (File → Download → .csv or .xlsx) or a CSV from the earlier HTML tool. "
               "Answers written as words (Strongly Agree … Strongly Disagree) become 5 … 1. Names are never imported.")
    up = st.file_uploader("Responses file", type=["csv", "xlsx"], key="uploader")
    if up is not None:
        try:
            raw = pd.read_excel(up) if up.name.lower().endswith(".xlsx") else pd.read_csv(up, encoding_errors="replace")
        except Exception as e:
            st.error(f"That file couldn't be read: {e}")
            raw = None
        if raw is not None:
            used = set(data["q_no"].dropna().astype(int))
            start = next(i for i in range(1, 10_000) if i not in used)
            recs, mapping, skipped, problems = build_import(raw, start, set(used), st.session_state.get("encoder", ""))
            st.write(f"Found **{len(recs)}** new responses. Matched columns:")
            st.dataframe(pd.DataFrame({"Column in file": list(mapping), "Saved as": list(mapping.values())}),
                         hide_index=True, width="stretch")
            missing = [q for q in ["age", "gender", "grade_section", "course"] + Q_COLS if q not in mapping.values()]
            if missing:
                st.warning("No column in the file matched: " + ", ".join(missing) + ". Those will be blank.")
            if skipped:
                st.warning(f"Skipped {len(skipped)} rows whose questionnaire no. is already saved: {skipped[:15]}")
            if problems:
                st.warning(f"{problems} Likert answers weren't 1–5 or a scale word, so they were left blank.")
            if recs and not st.session_state.get("encoder"):
                st.warning("Select your name (encoder) in the Encode tab before importing.")
            elif recs and st.button(f"Import {len(recs)} responses", type="primary", width="stretch"):
                try:
                    store.insert_many(recs)
                    st.session_state["flash"] = f"Imported {len(recs)} responses."
                    st.rerun()
                except DuplicateNumber:
                    st.error("Some questionnaire numbers were saved by someone else meanwhile. Upload the file again.")
                except Exception as e:
                    st.error(f"Nothing was imported: {e}. Try again.")

    st.markdown("### Backups")
    export = data.rename(columns={"q_no": "Questionnaire no.", "age": "Age", "gender": "Gender",
                                  "grade_section": "Grade and Section", "course": "Intended Course"})
    st.download_button("Download all responses (.csv, opens in Excel)", export.to_csv(index=False).encode("utf-8-sig"),
                       f"responses_{dt.date.today()}.csv", "text/csv", on_click="ignore", width="stretch")
    xlsx = io.BytesIO()
    export.to_excel(xlsx, index=False, sheet_name="Responses")
    st.download_button("Download all responses (Excel .xlsx)", xlsx.getvalue(), f"responses_{dt.date.today()}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click="ignore", width="stretch")
    if isinstance(store, SQLiteStore):
        st.download_button("Download database file (research.db)", store.db_bytes, f"research_{dt.date.today()}.db",
                           "application/octet-stream", on_click="ignore", width="stretch")
        n_bk = len(list(BACKUP_DIR.glob("responses_*.csv"))) if BACKUP_DIR.exists() else 0
        st.caption(f"An automatic CSV backup is written to the backups folder after every change ({n_bk} kept).")

    with st.expander("Danger zone: delete every response"):
        st.caption("Use this only to clear test entries before real encoding. A backup is written first.")
        typed = st.text_input("Type DELETE to confirm", key="del_all_txt")
        if st.button("Delete all responses", disabled=typed != "DELETE"):
            try:
                store.delete_all()
                st.session_state["flash"] = "All responses deleted. A backup was saved first."
                st.rerun()
            except Exception as e:
                st.error(f"Not deleted: {e}.")

# ---------------- Help tab ----------------
with tab_help:
    st.header("How this app answers each SOP")
    st.markdown(f"""
| SOP | Data | Statistical tool |
|---|---|---|
| 1. Profile (1.1 Age, 1.2 Gender, 1.3 Grade & Section, 1.4 Intended Course) | Part I | Frequency and percentage |
| 2. Factors (2.1 Financial, 2.2 Career) | Parts II (1–5), III (1–5) | Weighted mean, IV scale |
| 3. Influence on the decision | Parts IV (1–5), V (1–5) | Weighted mean, DV scale |
| 4. Significant relationship | Part II × IV, Part III × V | Pearson r, two-tailed, α = .05 |

**Hₐ:** {H_A}

**Scale:** 4.21–5.00 Strongly Agree · 3.41–4.20 Agree · 2.61–3.40 Neutral · 1.81–2.60 Disagree · 1.00–1.80 Strongly Disagree.
""")
    st.header("Group workflow")
    st.markdown(("1. Open the app's link from any phone with internet, and enter the group passcode.\n"
                 if USE_SHEETS else
                 "1. The laptop runs the app and shares its hotspot. Groupmates join the hotspot and open the **Network URL**.\n")
                + """2. Write a number on each paper questionnaire, then encode it in **Encode** using that number.
3. Open **Chapter 4** any time; tables update as responses are saved. Tap **Refresh** in Responses to see others' latest entries.
4. Download tables as .docx (opens in the Google Docs app) and figures as 300-dpi PNG.
""")
    st.header("Storage")
    st.markdown(f"Currently using **{store.kind}**. "
                + ("Responses live in the group's Google Sheet, so the app sleeping or restarting never loses them; "
                   "File → Version history in the sheet restores any earlier state. "
                   if USE_SHEETS else
                   "Responses survive closing the browser and restarting the laptop. ")
                + "Names are not collected (Data Privacy Act of 2012).")
