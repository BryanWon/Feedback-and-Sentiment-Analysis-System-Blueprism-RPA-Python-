"""
=============================================================
 COPILOT AI LITERACY — CAPSTONE MASTER REPORT
=============================================================
 Produces a single Excel workbook covering:
   • Copilot usage statistics (AI adoption & activity trends)
   • Post-course evaluation NLP analysis (AI literacy outcomes)
   • Executive summary & conclusions for capstone presentation

 HOW TO RUN (no arguments needed):
   python Copilot_Master_Report.py

 The script auto-detects its own folder and finds:
   • All monthly usage files  (YYYYMM__*.xlsx)
   • Survey file              (containing "Post-Course" or "Evaluation" in name)
   • Saves output as          Copilot_AI_Literacy_Report.xlsx in same folder

 For Blue Prism (optional explicit args):
   python Copilot_Master_Report.py <folder> <survey_path> <output_path>
=============================================================
"""

import sys, os, glob, re, subprocess

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

print(f"Python interpreter: {sys.executable}")
print(f"Python version: {sys.version.split()[0]}")


# ── Auto-install missing packages ───────────────────────────────────────
def _install(pkg):
    print(f"Installing {pkg}...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", pkg, "--quiet"])

for _mod, _pkg in [("openpyxl","openpyxl"),("pandas","pandas"),
                   ("sklearn","scikit-learn"),("numpy","numpy"),("scipy","scipy")]:
    try: __import__(_mod)
    except ImportError: _install(_pkg)

import pandas as pd
import numpy as np
from scipy import stats as scipy_stats
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.cluster import KMeans
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint

# ── Sentiment libraries (optional — TextBlob only if VADER unavailable) ──
for _mod, _pkg in [("textblob","textblob"),("vaderSentiment","vaderSentiment")]:
    try: __import__(_mod)
    except ImportError: _install(_pkg)

_VADER_AVAILABLE = False
try:
    from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
    _VADER_AVAILABLE = True
except ImportError:
    pass

_TEXTBLOB_AVAILABLE = False
try:
    from textblob import TextBlob
    import nltk
    for _corpus in ["punkt", "punkt_tab", "averaged_perceptron_tagger",
                    "averaged_perceptron_tagger_eng", "brown"]:
        try:
            nltk.download(_corpus, quiet=True)
        except Exception:
            pass
    # Smoke-test with a clearly positive phrase — should return polarity > 0
    _tb_test = TextBlob("I love this excellent amazing product")
    _tb_score = _tb_test.sentiment.polarity
    if _tb_score > 0:
        _TEXTBLOB_AVAILABLE = True
        print(f"  TextBlob OK (smoke-test polarity={_tb_score:.4f})")
    else:
        print(f"  TextBlob WARNING: smoke-test returned polarity={_tb_score} — corpus may be missing")
        _TEXTBLOB_AVAILABLE = True  # still attempt it; zeros better than blanks
except Exception as _tb_err:
    print(f"  TextBlob UNAVAILABLE: {_tb_err}")
    _TEXTBLOB_AVAILABLE = False

# ── Path resolution ──────────────────────────────────────────────────────
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

if len(sys.argv) == 4:
    folder_path = sys.argv[1]
    survey_path = sys.argv[2]
    output_path = sys.argv[3]
elif len(sys.argv) == 1:
    folder_path = SCRIPT_DIR
    # Auto-find survey file
    candidates = glob.glob(os.path.join(SCRIPT_DIR, "*.xlsx"))
    survey_path = next(
        (f for f in candidates if any(k in os.path.basename(f).lower()
         for k in ["evaluation","post-course","survey","post_course"])),
        None
    )
    if not survey_path:
        print("ERROR: Could not find survey/evaluation .xlsx file in script folder.")
        print("Place 'Copilot Training Post-Course Evaluation.xlsx' in the same folder.")
        sys.exit(1)
    output_path = os.path.join(SCRIPT_DIR, "Copilot_AI_Literacy_Report.xlsx")
else:
    print("Usage: python Copilot_Master_Report.py [folder] [survey_path] [output_path]")
    sys.exit(1)

print("=" * 60)
print("  COPILOT AI LITERACY — CAPSTONE MASTER REPORT")
print("=" * 60)
print(f"  Folder : {folder_path}")
print(f"  Survey : {os.path.basename(survey_path)}")
print(f"  Output : {os.path.basename(output_path)}")
print()

try:
    # ════════════════════════════════════════════════════════════
    # SECTION 1 — CONSTANTS & STYLE HELPERS
    # ════════════════════════════════════════════════════════════
    C_NAVY   = "1F3864"; C_BLUE   = "2E75B6"; C_LBLUE  = "BDD7EE"
    C_ORANGE = "ED7D31"; C_GREEN  = "70AD47"; C_YELLOW = "FFD966"
    C_WHITE  = "FFFFFF"; C_GREY   = "F2F2F2"; C_BORD   = "BFBFBF"
    C_PURPLE = "7030A0"; C_RED    = "C00000"; C_TEAL   = "00B0F0"
    C_DKGREY = "595959"

    MONTH_ORDER = ["January","February","March","April","May","June",
                   "July","August","September","October","November","December"]

    # App groupings for AI literacy scoring
    ADVANCED_APPS = {"OfficeCopilotNotebook","OneNoteCopilotNotebook","Loop",
                     "Create","Designer","OfficeCopilotSearchAnswer","Stream"}
    CORE_APPS     = {"Word","Excel","PowerPoint","Outlook","Teams",
                     "OutlookSidepane","Office"}
    EXPLORER_APPS = {"Edge","SharePoint","OneNote","Whiteboard"}

    _FC, _FLC, _AC = {}, {}, {}
    _THIN = Border(left=Side(style="thin",color=C_BORD), right=Side(style="thin",color=C_BORD),
                   top=Side(style="thin",color=C_BORD),  bottom=Side(style="thin",color=C_BORD))

    def _f(bold=False, sz=10, color="000000"):
        k=(bold,sz,color)
        if k not in _FC: _FC[k]=Font(name="Arial",bold=bold,size=sz,color=color)
        return _FC[k]
    def _fl(c):
        if c not in _FLC: _FLC[c]=PatternFill("solid",fgColor=c)
        return _FLC[c]
    def _a(h="center",wrap=False):
        k=(h,wrap)
        if k not in _AC: _AC[k]=Alignment(horizontal=h,vertical="center",wrap_text=wrap)
        return _AC[k]

    def hdr(ws,r,c,v,bg=C_NAVY,fg=C_WHITE,bold=True,sz=11,align="center"):
        cell=ws.cell(row=r,column=c,value=v)
        cell.font=_f(bold,sz,fg); cell.fill=_fl(bg); cell.alignment=_a(align); cell.border=_THIN
        return cell

    def dcell(ws,r,c,v,bold=False,align="center",fmt=None,bg=None,sz=10,color="000000",wrap=False):
        cell=ws.cell(row=r,column=c,value=v)
        cell.font=_f(bold,sz,color); cell.alignment=_a(align,wrap); cell.border=_THIN
        if fmt: cell.number_format=fmt
        if bg:  cell.fill=_fl(bg)
        return cell

    def sec(ws,r,c,title,span=8,bg=C_LBLUE,sz=12,color=C_NAVY):
        ws.merge_cells(start_row=r,start_column=c,end_row=r,end_column=c+span-1)
        cell=ws.cell(row=r,column=c,value=title)
        cell.font=_f(True,sz,color); cell.fill=_fl(bg); cell.alignment=_a("left")
        ws.row_dimensions[r].height=22; return cell

    _BAR_PALETTE = [C_BLUE, C_ORANGE, C_GREEN, C_PURPLE, C_RED, C_TEAL,
                    C_NAVY, C_YELLOW, C_DKGREY, C_LBLUE]

    def _color_bars(series, palette=None):
        """Assign a distinct fill color to each bar in a series."""
        pal = palette or _BAR_PALETTE
        for i in range(20):
            pt = DataPoint(idx=i, invertIfNegative=False)
            pt.graphicalProperties.solidFill = pal[i % len(pal)]
            series.dPt.append(pt)

    def _show_axes(chart):
        """Ensure both axes are visible (not deleted)."""
        chart.x_axis.delete = False
        chart.y_axis.delete = False

    def tile(ws, r, c, label, value, colour, span_r=3, span_c=2):
        """Draw a KPI tile: label on top row, value merged below."""
        for rr in range(r, r+span_r+1):
            for cc in range(c, c+span_c):
                ws.cell(row=rr,column=cc).fill=_fl(colour)
        ws.merge_cells(start_row=r,start_column=c,end_row=r,end_column=c+span_c-1)
        ws.merge_cells(start_row=r+1,start_column=c,end_row=r+span_r-1,end_column=c+span_c-1)
        lbl=ws.cell(row=r,column=c,value=label)
        lbl.font=_f(False,9,C_WHITE); lbl.alignment=_a(); lbl.fill=_fl(colour)
        val=ws.cell(row=r+1,column=c,value=value)
        val.font=_f(True,16,C_WHITE); val.alignment=_a(); val.fill=_fl(colour)


    # ════════════════════════════════════════════════════════════
    # SECTION 2 — DATA LOADING
    # ════════════════════════════════════════════════════════════

    # ── 2a. Usage files ─────────────────────────────────────────
    print("Loading usage data...")
    survey_base = os.path.basename(survey_path).lower()
    output_base = os.path.basename(output_path).lower()
    all_xlsx = sorted(glob.glob(os.path.join(folder_path, "*.xlsx")))
    usage_files = [
        f for f in all_xlsx
        if os.path.basename(f).lower() not in [survey_base, output_base]
        and not any(x in os.path.basename(f).lower()
                    for x in ["master_report","ai_literacy_report","survey_nlp","copilot_report"])
    ]

    util_frames = []
    for p in usage_files:
        try:
            xl = pd.ExcelFile(p)
            if "Copilot Utilisation" not in xl.sheet_names:
                print(f"  Skipping {os.path.basename(p)}: no 'Copilot Utilisation' sheet")
                continue
            df = pd.read_excel(xl, sheet_name="Copilot Utilisation")
            df["CreationDate"] = pd.to_datetime(df["CreationDate"], errors="coerce")
            df["UserId"] = df["UserId"].str.lower().str.strip()
            util_frames.append(df)
            print(f"  Loaded: {os.path.basename(p)} ({len(df):,} rows)")
        except Exception as e:
            print(f"  Skipping {os.path.basename(p)}: {e}")

    if not util_frames:
        raise ValueError("No valid usage files found.")
    util = pd.concat(util_frames, ignore_index=True)
    print(f"  Total: {len(util):,} rows | {util['UserId'].nunique()} unique users\n")

    # ── 2b. People list (department lookup) ─────────────────────
    print("Loading people list (department lookup)...")
    _people_candidates = glob.glob(os.path.join(SCRIPT_DIR, "*people*list*.xlsx"),) + \
                         glob.glob(os.path.join(SCRIPT_DIR, "*People*List*.xlsx"))
    if not _people_candidates:
        _people_candidates = [f for f in all_xlsx
                              if any(k in os.path.basename(f).lower()
                                     for k in ["people_list","people list","peoplelist"])]
    _people_path = _people_candidates[0] if _people_candidates else None
    dept_lookup = {}   # normalised_email -> Department
    if _people_path:
        try:
            _ppl = pd.read_excel(_people_path)
            _ppl["_email_norm"] = _ppl["Work Email"].astype(str).str.lower().str.strip()
            _ppl["Department"] = _ppl["Department"].astype(str).str.strip()
            dept_lookup = dict(zip(_ppl["_email_norm"], _ppl["Department"]))
            print(f"  Loaded: {os.path.basename(_people_path)} "
                  f"({len(_ppl):,} people, {_ppl['Department'].nunique()} departments)")
        except Exception as e:
            print(f"  Warning: could not load people list — {e}")
    else:
        print("  People_List.xlsx not found — department lookup skipped")

    # ── 2c. Survey file ─────────────────────────────────────────
    print("Loading survey data...")
    survey_df = pd.read_excel(survey_path)

    # Normalise column names
    col_map = {}
    for col in survey_df.columns:
        cl = col.strip().lower()
        if "response id" in cl:     col_map[col] = "Response ID"
        elif "timestamp" in cl:     col_map[col] = "Timestamp"
        elif "email" in cl:         col_map[col] = "Email"
        elif "question 1" in cl:    col_map[col] = "Q1_Rating"
        elif "question 2" in cl:    col_map[col] = "Q2_Rating"
        elif "question 3" in cl:    col_map[col] = "Q3_Rating"
        elif "question 4" in cl:    col_map[col] = "Q4_Rating"
        elif "question 5" in cl:    col_map[col] = "Q5_Open"
        elif "question 6" in cl:    col_map[col] = "Q6_Open"
    survey_df = survey_df.rename(columns=col_map)

    Q_LABELS = {
        "Q1_Rating": "Session effectiveness for Copilot use",
        "Q2_Rating": "Engagement & interactivity of activities",
        "Q3_Rating": "Understanding of Copilot boundaries (MAS/WOG)",
        "Q4_Rating": "Awareness of support & help resources",
    }
    RATING_COLS = ["Q1_Rating","Q2_Rating","Q3_Rating","Q4_Rating"]
    print(f"  {len(survey_df)} responses | "
          f"Q5: {survey_df['Q5_Open'].notna().sum()} open | "
          f"Q6: {survey_df['Q6_Open'].notna().sum()} open\n")


    # ════════════════════════════════════════════════════════════
    # SECTION 3 — ANALYTICS
    # ════════════════════════════════════════════════════════════

    def month_key(my):
        parts = my.split()
        if len(parts)==2 and parts[0] in MONTH_ORDER:
            return int(parts[1])*100 + MONTH_ORDER.index(parts[0])
        return 99999

    # ── Usage analytics ─────────────────────────────────────────
    util["MonthYear"] = util["Month"].astype(str) + " " + util["Year"].astype(str)
    util["WeekStart"] = util["CreationDate"].dt.to_period("W").apply(
        lambda p: p.start_time if pd.notna(p) else pd.NaT)
    util["AppTier"] = util["AppHost"].apply(
        lambda a: "Advanced" if a in ADVANCED_APPS
        else ("Core" if a in CORE_APPS else "Explorer"))

    months_sorted = sorted(util["MonthYear"].unique(), key=month_key)
    # Include any survey response months not already in usage months
    _survey_ts_months = (pd.to_datetime(survey_df["Timestamp"], errors="coerce")
                           .dt.to_period("M")
                           .dropna()
                           .apply(lambda p: f"{p.strftime('%B')} {p.year}"))
    _all_months = sorted(set(months_sorted) | set(_survey_ts_months.unique()), key=month_key)
    month_idx_map = {m: i+1 for i,m in enumerate(_all_months)}

    # Monthly KPIs
    m_active   = util.groupby("MonthYear")["UserId"].nunique().reset_index(name="ActiveUsers")
    m_sessions = util.groupby("MonthYear").size().reset_index(name="TotalSessions")
    m_advanced = (util[util["AppTier"]=="Advanced"]
                  .groupby("MonthYear")["UserId"].nunique().reset_index(name="AdvancedUsers"))
    m_apps_used= util.groupby(["MonthYear","UserId"])["AppHost"].nunique().groupby(
                    level="MonthYear").mean().reset_index(name="AvgAppsPerUser")

    monthly = (m_active.merge(m_sessions, on="MonthYear")
                       .merge(m_advanced, on="MonthYear", how="left")
                       .merge(m_apps_used, on="MonthYear", how="left"))
    monthly["AvgSessionsPerUser"] = (monthly["TotalSessions"]/monthly["ActiveUsers"]).round(1)
    monthly["AdvancedUsagePct"]   = (monthly["AdvancedUsers"]/monthly["ActiveUsers"]*100).round(1)
    monthly["AvgAppsPerUser"]     = monthly["AvgAppsPerUser"].round(1)
    monthly["_sort"] = monthly["MonthYear"].map(month_key)
    monthly = monthly.sort_values("_sort").drop(columns="_sort").reset_index(drop=True)
    monthly["MoM_ActiveUsers"]  = monthly["ActiveUsers"].pct_change().mul(100).round(1)
    monthly["MoM_Sessions"]     = monthly["TotalSessions"].pct_change().mul(100).round(1)
    monthly["MoM_AdvancedPct"]  = monthly["AdvancedUsagePct"].diff().round(1)

    # App breakdown
    app_monthly = util.groupby(["MonthYear","AppHost","AppTier"]).size().reset_index(name="Sessions")
    app_pivot = app_monthly.pivot_table(
        index=["AppHost","AppTier"], columns="MonthYear",
        values="Sessions", aggfunc="sum", fill_value=0).reset_index()
    app_pivot.columns.name = None
    mcols = [c for c in months_sorted if c in app_pivot.columns]
    app_pivot["Total"] = app_pivot[mcols].sum(axis=1)
    app_pivot = app_pivot.sort_values("Total", ascending=False).reset_index(drop=True)

    # User pivot
    user_monthly = util.groupby(["UserId","MonthYear"]).size().reset_index(name="Sessions")
    user_pivot = user_monthly.pivot_table(
        index="UserId", columns="MonthYear",
        values="Sessions", aggfunc="sum", fill_value=0).reset_index()
    user_pivot.columns.name = None
    ucols = [c for c in months_sorted if c in user_pivot.columns]
    user_pivot["Total"] = user_pivot[ucols].sum(axis=1)
    user_pivot["MonthsActive"] = (user_pivot[ucols] > 0).sum(axis=1)
    user_pivot = user_pivot.sort_values("Total", ascending=False).reset_index(drop=True)

    # Weekly
    weekly = (util.groupby(["WeekStart","MonthYear"])
                  .agg(Sessions=("UserId","count"), ActiveUsers=("UserId","nunique"))
                  .reset_index())
    weekly = weekly.dropna(subset=["WeekStart"]).sort_values("WeekStart").reset_index(drop=True)
    weekly["WeekStart"] = weekly["WeekStart"].dt.strftime("%d-%b-%Y")

    # AI Literacy score per user (composite: breadth × depth × advanced)
    user_stats = util.groupby("UserId").agg(
        TotalSessions=("AppHost","count"),
        UniqueApps=("AppHost","nunique"),
        MonthsActive=("MonthYear","nunique"),
        AdvancedSessions=("AppTier", lambda x: (x=="Advanced").sum())
    ).reset_index()
    user_stats["LiteracyScore"] = (
        (user_stats["UniqueApps"]/util["AppHost"].nunique()*40) +
        (user_stats["MonthsActive"]/len(months_sorted)*30) +
        (user_stats["AdvancedSessions"]/user_stats["TotalSessions"].clip(1)*30)
    ).clip(0,100).round(1)
    user_stats["Department"] = user_stats["UserId"].map(dept_lookup).fillna("Unknown")
    score_dist = pd.cut(user_stats["LiteracyScore"],
                        bins=[0,25,50,75,100],
                        labels=["Beginner (0-25)","Developing (25-50)",
                                "Proficient (50-75)","Advanced (75-100)"])
    literacy_dist = score_dist.value_counts().sort_index()

    # ── Survey analytics ────────────────────────────────────────
    NOISE = {'-','--','na','n/a','nil','none','no','nope','.','..','...',
             'good','great','n.a','ok','okay','nothing','everything','yes',
             'no comment','practise','noted','thanks','thank you','not sure',
             'no suggestion','no suggestions','no further comments','no comments',
             '-nil-','nil.','na.','n/a.','good!','yes!','tbc'}

    def clean(text):
        if not isinstance(text, str): return ''
        t = text.strip()
        if t.lower() in NOISE or len(t) < 6: return ''
        if re.match(r'^[\-\.\,\!]+$', t): return ''
        return t

    survey_df["Q5_clean"] = survey_df["Q5_Open"].apply(clean)
    survey_df["Q6_clean"] = survey_df["Q6_Open"].apply(clean)

    # Rating stats
    rating_stats = {}
    for col in RATING_COLS:
        vals = pd.to_numeric(survey_df[col], errors="coerce").dropna()
        rating_stats[col] = {
            "mean": round(vals.mean(), 2),
            "pct_pos": round((vals >= 4).sum()/len(vals)*100, 1),
            "dist": {s: int((vals==s).sum()) for s in [5,4,3,2,1]},
            "n": len(vals)
        }
    overall_mean = round(np.mean([v["mean"] for v in rating_stats.values()]), 2)

    # ── AILS Sub-Dimension Scoring (Table 4.2 mapping) ──────────────────
    AILS_MAP = {
        "Q1_Rating": ("AI Usage",      "Number of distinct Copilot-enabled apps used per month"),
        "Q2_Rating": ("AI Awareness",  "Session frequency and recency of active Copilot usage"),
        "Q3_Rating": ("AI Evaluation", "Diversity of Copilot features/functions used within a session"),
        "Q4_Rating": ("AI Ethics",     "No direct behavioural proxy — corroborated via Q6 themes"),
    }

    ails_scores = {}
    for q_col, (dimension, proxy_note) in AILS_MAP.items():
        st = rating_stats[q_col]
        ails_scores[dimension] = {
            "mean_5pt":     st["mean"],
            "index_pct":    round(st["mean"] / 5 * 100, 1),
            "pct_positive": st["pct_pos"],
            "n":            st["n"],
            "proxy_note":   proxy_note,
            "has_proxy":    dimension != "AI Ethics",
        }

    overall_ails_index = round(np.mean([v["index_pct"] for v in ails_scores.values()]), 1)
    print(f"  AILS Index computed: {overall_ails_index}% overall")
    for k, v in ails_scores.items():
        print(f"    {k}: {v['index_pct']}%")

    # ── Exploratory Data Analysis (EDA) ──────────────────────────
    print("Running exploratory data analysis...")

    _survey_ts = pd.to_datetime(survey_df["Timestamp"], errors="coerce")
    eda_participants = {
        "usage_period":  f"{months_sorted[0]} - {months_sorted[-1]} ({len(months_sorted)} months)",
        "usage_rows":    len(util),
        "unique_users":  int(util["UserId"].nunique()),
        "survey_n":      len(survey_df),
        "survey_period": (f"{_survey_ts.min():%d %b %Y} - {_survey_ts.max():%d %b %Y}"
                           if _survey_ts.notna().any() else "N/A"),
        "agencies":      (", ".join(sorted(util["Agency"].dropna().unique()))
                           if "Agency" in util.columns else "N/A"),
    }

    eda_adoption = {
        "active_users_mean": round(monthly["ActiveUsers"].mean(), 1),
        "active_users_sd":   round(monthly["ActiveUsers"].std(), 1),
        "sessions_mean":     round(monthly["TotalSessions"].mean(), 1),
        "sessions_sd":       round(monthly["TotalSessions"].std(), 1),
        "adv_pct_mean":      round(monthly["AdvancedUsagePct"].mean(), 1),
        "adv_pct_sd":        round(monthly["AdvancedUsagePct"].std(), 1),
        "top_apps":          app_pivot.nlargest(3, "Total")[["AppHost", "Total"]].values.tolist(),
    }

    eda_survey_rows = []
    for _col, _lbl in Q_LABELS.items():
        _vals = pd.to_numeric(survey_df[_col], errors="coerce").dropna()
        eda_survey_rows.append({
            "label": _lbl, "n": len(_vals),
            "mean": round(_vals.mean(), 2), "median": round(_vals.median(), 2),
            "sd": round(_vals.std(), 2), "min": int(_vals.min()), "max": int(_vals.max()),
        })
    eda_open_response = {
        "q5_pct": round(survey_df["Q5_Open"].notna().sum() / len(survey_df) * 100, 1),
        "q6_pct": round(survey_df["Q6_Open"].notna().sum() / len(survey_df) * 100, 1),
    }
    print(f"  EDA: {eda_participants['unique_users']} usage users, {eda_participants['survey_n']} survey responses, "
          f"top app = {eda_adoption['top_apps'][0][0]}")

    # ── Statistical Testing (Pearson correlation, t-test, ANOVA) ────────
    print("Running statistical tests...")

    survey_df["_Email_norm"] = survey_df["Email"].astype(str).str.lower().str.strip()
    survey_df["Department"] = survey_df["_Email_norm"].map(dept_lookup).fillna("Unknown")
    survey_df["AvgRating"] = survey_df[RATING_COLS].apply(pd.to_numeric, errors="coerce").mean(axis=1)

    _usage_cols = ["TotalSessions","UniqueApps","MonthsActive","AdvancedSessions","LiteracyScore"]
    joined = survey_df.merge(
        user_stats[["UserId"] + _usage_cols],
        left_on="_Email_norm", right_on="UserId", how="inner")
    joined["UsedAdvanced"] = joined["AdvancedSessions"] > 0
    print(f"  Matched {len(joined)}/{len(survey_df)} survey respondents to usage records "
          f"({len(joined)/len(survey_df)*100:.1f}%)")

    def _pearson(x, y):
        sub = pd.DataFrame({"x": pd.to_numeric(x, errors="coerce"),
                             "y": pd.to_numeric(y, errors="coerce")}).dropna()
        if len(sub) < 3 or sub["x"].std() == 0 or sub["y"].std() == 0:
            return {"n": len(sub), "r": None, "p": None}
        r, p = scipy_stats.pearsonr(sub["x"], sub["y"])
        return {"n": len(sub), "r": round(r, 3), "p": round(p, 4)}

    # Pairs follow the Table 4.2 AILS -> objective-usage-indicator mapping
    CORR_PAIRS = [
        ("AI Usage (Q1) vs. Distinct Apps Used/Month",       "Q1_Rating", "UniqueApps"),
        ("AI Awareness (Q2) vs. Months Active",              "Q2_Rating", "MonthsActive"),
        ("AI Evaluation (Q3) vs. Advanced-Feature Sessions", "Q3_Rating", "AdvancedSessions"),
        ("Overall Satisfaction vs. AI Literacy Score",       "AvgRating", "LiteracyScore"),
    ]
    correlation_results = []
    for label, q_col, usage_col in CORR_PAIRS:
        res = _pearson(joined[q_col], joined[usage_col])
        res["label"] = label
        correlation_results.append(res)
        sig = "significant" if (res["p"] is not None and res["p"] < 0.05) else "not significant"
        print(f"    {label}: r={res['r']}, p={res['p']} (n={res['n']}, {sig})")

    # Survey data rows for the _SurveyData hidden sheet (used by interactive executive summary)
    def _period_to_label(p_str):
        try:
            p = pd.Period(p_str, freq="M")
            return f"{p.strftime('%B')} {p.year}"
        except Exception:
            return None
    survey_df["_RespMonthLabel"] = (pd.to_datetime(survey_df["Timestamp"], errors="coerce")
                                      .dt.to_period("M").astype(str)
                                      .apply(_period_to_label))
    survey_df["_RespMonthIdx"] = survey_df["_RespMonthLabel"].map(month_idx_map)
    survey_data_rows = []
    for _, sv_row in survey_df.iterrows():
        mi = sv_row["_RespMonthIdx"]
        if pd.isna(mi): continue
        survey_data_rows.append((
            int(mi),
            sv_row["AvgRating"]   if pd.notna(sv_row["AvgRating"])   else None,
            sv_row["Q1_Rating"]   if pd.notna(sv_row["Q1_Rating"])   else None,
            sv_row["Q2_Rating"]   if pd.notna(sv_row["Q2_Rating"])   else None,
            sv_row["Q3_Rating"]   if pd.notna(sv_row["Q3_Rating"])   else None,
            sv_row["Q4_Rating"]   if pd.notna(sv_row["Q4_Rating"])   else None,
        ))

    # One-way ANOVA — overall satisfaction across survey-response month (training-cohort proxy)
    survey_df["_RespMonth"] = pd.to_datetime(survey_df["Timestamp"], errors="coerce").dt.to_period("M").astype(str)
    _anova_groups = [g["AvgRating"].dropna().values
                      for _, g in survey_df.groupby("_RespMonth") if g["AvgRating"].notna().sum() >= 2]
    _anova_labels = [k for k, g in survey_df.groupby("_RespMonth") if g["AvgRating"].notna().sum() >= 2]
    if len(_anova_groups) >= 2:
        anova_f, anova_p = scipy_stats.f_oneway(*_anova_groups)
        _grand_mean = survey_df["AvgRating"].mean()
        _ss_between = sum(len(g) * (g.mean() - _grand_mean) ** 2 for g in _anova_groups)
        _ss_total = ((survey_df["AvgRating"].dropna() - _grand_mean) ** 2).sum()
        anova_eta_sq = round(_ss_between / _ss_total, 4) if _ss_total > 0 else 0.0
        anova_f, anova_p = round(anova_f, 3), round(anova_p, 4)
    else:
        anova_f = anova_p = anova_eta_sq = None
    anova_group_stats = [
        {"label": lbl, "n": len(g), "mean": round(g.mean(), 2), "sd": round(g.std(), 2)}
        for lbl, g in zip(_anova_labels, _anova_groups)
    ]
    print(f"  ANOVA (satisfaction across {len(_anova_groups)} response-month cohorts): "
          f"F={anova_f}, p={anova_p}, eta2={anova_eta_sq}")

    # Independent-samples t-test — satisfaction: Advanced-feature users vs. non-users
    _grp_adv = pd.to_numeric(joined.loc[joined["UsedAdvanced"], "AvgRating"], errors="coerce").dropna()
    _grp_non = pd.to_numeric(joined.loc[~joined["UsedAdvanced"], "AvgRating"], errors="coerce").dropna()
    if len(_grp_adv) >= 2 and len(_grp_non) >= 2:
        ttest_t, ttest_p = scipy_stats.ttest_ind(_grp_adv, _grp_non, equal_var=False)
        _pooled_sd = np.sqrt(((len(_grp_adv)-1)*_grp_adv.std()**2 + (len(_grp_non)-1)*_grp_non.std()**2)
                              / (len(_grp_adv)+len(_grp_non)-2))
        cohens_d = round((_grp_adv.mean() - _grp_non.mean()) / _pooled_sd, 3) if _pooled_sd > 0 else 0.0
        ttest_t, ttest_p = round(ttest_t, 3), round(ttest_p, 4)
    else:
        ttest_t = ttest_p = cohens_d = None
    ttest_groups = {
        "advanced":     {"n": len(_grp_adv), "mean": round(_grp_adv.mean(), 2) if len(_grp_adv) else None,
                          "sd": round(_grp_adv.std(), 2) if len(_grp_adv) else None},
        "non_advanced": {"n": len(_grp_non), "mean": round(_grp_non.mean(), 2) if len(_grp_non) else None,
                          "sd": round(_grp_non.std(), 2) if len(_grp_non) else None},
    }
    print(f"  t-test (Advanced-feature users vs. non-users, satisfaction): "
          f"t={ttest_t}, p={ttest_p}, d={cohens_d}")

    # One-way ANOVA — overall satisfaction across departments
    _dept_anova_groups = [g["AvgRating"].dropna().values
                          for _, g in survey_df.groupby("Department")
                          if g["AvgRating"].notna().sum() >= 2 and _ != "Unknown"]
    _dept_anova_labels = [k for k, g in survey_df.groupby("Department")
                          if g["AvgRating"].notna().sum() >= 2 and k != "Unknown"]
    if len(_dept_anova_groups) >= 2:
        dept_anova_f, dept_anova_p = scipy_stats.f_oneway(*_dept_anova_groups)
        _dept_ss_between = sum(len(g) * (g.mean() - _grand_mean) ** 2 for g in _dept_anova_groups)
        dept_anova_eta_sq = round(_dept_ss_between / _ss_total, 4) if _ss_total > 0 else 0.0
        dept_anova_f, dept_anova_p = round(dept_anova_f, 3), round(dept_anova_p, 4)
    else:
        dept_anova_f = dept_anova_p = dept_anova_eta_sq = None
    dept_anova_group_stats = [
        {"label": lbl, "n": len(g), "mean": round(g.mean(), 2), "sd": round(g.std(), 2)}
        for lbl, g in zip(_dept_anova_labels, _dept_anova_groups)
    ]
    print(f"  Dept ANOVA (satisfaction across {len(_dept_anova_groups)} departments): "
          f"F={dept_anova_f}, p={dept_anova_p}, eta2={dept_anova_eta_sq}")

    # Independent-samples t-test — satisfaction by department type (IT/Tech vs. others)
    _tech_keywords = ["information technology", "data", "technology", "it ", "digital"]
    def _is_tech_dept(dept):
        d = str(dept).lower()
        return any(k in d for k in _tech_keywords)
    survey_df["_IsTechDept"] = survey_df["Department"].apply(_is_tech_dept)
    _grp_tech   = pd.to_numeric(survey_df.loc[survey_df["_IsTechDept"], "AvgRating"], errors="coerce").dropna()
    _grp_nontech= pd.to_numeric(survey_df.loc[~survey_df["_IsTechDept"] & (survey_df["Department"] != "Unknown"), "AvgRating"], errors="coerce").dropna()
    if len(_grp_tech) >= 2 and len(_grp_nontech) >= 2:
        dept_ttest_t, dept_ttest_p = scipy_stats.ttest_ind(_grp_tech, _grp_nontech, equal_var=False)
        _dept_pooled_sd = np.sqrt(
            ((len(_grp_tech)-1)*_grp_tech.std()**2 + (len(_grp_nontech)-1)*_grp_nontech.std()**2)
            / (len(_grp_tech)+len(_grp_nontech)-2))
        dept_cohens_d = round((_grp_tech.mean() - _grp_nontech.mean()) / _dept_pooled_sd, 3) if _dept_pooled_sd > 0 else 0.0
        dept_ttest_t, dept_ttest_p = round(dept_ttest_t, 3), round(dept_ttest_p, 4)
    else:
        dept_ttest_t = dept_ttest_p = dept_cohens_d = None
    dept_ttest_groups = {
        "tech":     {"n": len(_grp_tech),    "mean": round(_grp_tech.mean(), 2)    if len(_grp_tech)    else None,
                     "sd": round(_grp_tech.std(), 2)    if len(_grp_tech)    else None},
        "non_tech": {"n": len(_grp_nontech), "mean": round(_grp_nontech.mean(), 2) if len(_grp_nontech) else None,
                     "sd": round(_grp_nontech.std(), 2) if len(_grp_nontech) else None},
    }
    tech_dept_list = sorted(survey_df.loc[survey_df["_IsTechDept"], "Department"].unique().tolist())
    print(f"  Dept t-test (Tech depts {tech_dept_list} vs. others): "
          f"t={dept_ttest_t}, p={dept_ttest_p}, d={dept_cohens_d}")

    # One-way ANOVA — AI Literacy Score across departments (usage data)
    _usage_anova_groups = [g["LiteracyScore"].values
                           for _, g in user_stats[user_stats["Department"] != "Unknown"].groupby("Department")
                           if len(g) >= 3]
    _usage_anova_labels = [k
                           for k, g in user_stats[user_stats["Department"] != "Unknown"].groupby("Department")
                           if len(g) >= 3]
    if len(_usage_anova_groups) >= 2:
        usage_anova_f, usage_anova_p = scipy_stats.f_oneway(*_usage_anova_groups)
        _usage_grand_mean = user_stats["LiteracyScore"].mean()
        _usage_ss_between = sum(len(g) * (g.mean() - _usage_grand_mean) ** 2 for g in _usage_anova_groups)
        _usage_ss_total   = ((user_stats["LiteracyScore"] - _usage_grand_mean) ** 2).sum()
        usage_anova_eta_sq = round(_usage_ss_between / _usage_ss_total, 4) if _usage_ss_total > 0 else 0.0
        usage_anova_f, usage_anova_p = round(usage_anova_f, 3), round(usage_anova_p, 4)
    else:
        usage_anova_f = usage_anova_p = usage_anova_eta_sq = None
    usage_anova_group_stats = [
        {"label": lbl, "n": len(g), "mean": round(g.mean(), 2), "sd": round(g.std(), 2)}
        for lbl, g in zip(_usage_anova_labels, _usage_anova_groups)
    ]
    print(f"  Usage ANOVA (literacy score across {len(_usage_anova_groups)} departments): "
          f"F={usage_anova_f}, p={usage_anova_p}, eta2={usage_anova_eta_sq}")
    print()

    # NLP clustering
    def top_kw(series, n=15):
        docs = [s for s in series if s]
        if len(docs) < 5: return []
        stop = ['copilot','use','using','help','can','would','more','work','will',
                'also','like','need','want','get','just','make','know','good','one',
                'time','better','way','really','much','see','new','take','used','try',
                'great','nice','could','should','today']
        try:
            vec = TfidfVectorizer(stop_words=stop, ngram_range=(1,2),
                                  max_features=200, min_df=2)
            X = vec.fit_transform(docs)
            scores = X.sum(axis=0).A1
            terms = vec.get_feature_names_out()
            top = sorted(zip(terms,scores), key=lambda x:-x[1])
            return [(t,round(s,2)) for t,s in top if len(t)>3][:n]
        except: return []

    Q5_THEMES = {
        0: "Effective Prompting Techniques",
        1: "Email & Document Drafting",
        2: "Content Creation (Slides/Infographics)",
        3: "Feature Discovery & App Integration",
        4: "Productivity & Workflow Automation",
        5: "Broader AI Understanding & Adoption",
    }
    Q6_THEMES = {
        0: "More Hands-On Practice",
        1: "Real-World Use Cases & Examples",
        2: "Advanced Features & Agentic Copilot",
        3: "Prompt Templates & Sharing",
        4: "Training Format & Pacing",
    }

    def cluster(series, n, theme_map):
        docs = [(i,s) for i,s in enumerate(series) if s]
        if not docs: return pd.Series(["No Response"]*len(series)), {}
        idx, texts = zip(*docs)
        try:
            vec = TfidfVectorizer(stop_words='english', ngram_range=(1,2),
                                  max_features=250, min_df=2)
            X = vec.fit_transform(texts)
            km = KMeans(n_clusters=n, random_state=42, n_init=15)
            km.fit(X)
            terms = vec.get_feature_names_out()
            info = {}
            for ci in range(n):
                mask = km.labels_==ci
                top_t = [terms[i] for i in km.cluster_centers_[ci].argsort()[::-1][:8]]
                samps = [texts[j] for j in range(len(texts)) if km.labels_[j]==ci]
                info[ci] = {"label": theme_map.get(ci,f"Theme {ci+1}"),
                            "count": int(mask.sum()), "terms": top_t,
                            "samples": sorted([s for s in samps if len(s)>15],key=len)[:3]}
            labels = pd.Series([""] * len(series), index=series.index, dtype=str)
            for j, i in enumerate(idx):
                labels.iloc[i] = theme_map.get(km.labels_[j], f"Theme {km.labels_[j]+1}")
            labels[labels==""] = "No Response"
            return labels, info
        except Exception as e:
            return pd.Series(["Uncategorised"]*len(series)), {}

    print("Running NLP clustering...")
    q5_labels, q5_info = cluster(survey_df["Q5_clean"].reset_index(drop=True), 6, Q5_THEMES)
    q6_labels, q6_info = cluster(survey_df["Q6_clean"].reset_index(drop=True), 5, Q6_THEMES)
    survey_df["Q5_Theme"] = q5_labels.values
    survey_df["Q6_Theme"] = q6_labels.values

    kw_q5 = top_kw(survey_df["Q5_clean"], 20)
    kw_q6 = top_kw(survey_df["Q6_clean"], 20)

    # ── Sentiment analysis (VADER + TextBlob) ───────────────────
    _sentiment_available = _VADER_AVAILABLE or _TEXTBLOB_AVAILABLE
    if _VADER_AVAILABLE:
        print("Running sentiment analysis (VADER + TextBlob)...")
        _vader = SentimentIntensityAnalyzer()
    elif _TEXTBLOB_AVAILABLE:
        print("Running sentiment analysis (TextBlob only)...")
        _vader = None
    else:
        print("Skipping sentiment analysis (no sentiment libraries available)...")
        _vader = None

    def vader_scores(text):
        if not text or not _VADER_AVAILABLE:
            return {"compound": None, "pos": None, "neu": None, "neg": None}
        s = _vader.polarity_scores(text)
        return {"compound": round(s["compound"], 4),
                "pos": round(s["pos"], 4),
                "neu": round(s["neu"], 4),
                "neg": round(s["neg"], 4)}

    def textblob_scores(text):
        if not text or not _TEXTBLOB_AVAILABLE:
            return {"polarity": None, "subjectivity": None}
        try:
            b = TextBlob(str(text))
            pol = b.sentiment.polarity
            sub = b.sentiment.subjectivity
            return {"polarity": round(pol, 4), "subjectivity": round(sub, 4)}
        except Exception as _tbe:
            print(f"  TextBlob score error on '{text[:40]}': {_tbe}")
            return {"polarity": 0.0, "subjectivity": 0.0}

    def sentiment_label(compound, tb_polarity=None):
        # Use VADER compound when available, fall back to TextBlob polarity
        score = compound if compound is not None else tb_polarity
        if score is None: return "No Response"
        if score >= 0.05:  return "Positive"
        if score <= -0.05: return "Negative"
        return "Neutral"

    print(f"  DEBUG: _TEXTBLOB_AVAILABLE={_TEXTBLOB_AVAILABLE}, "
          f"Q5 non-empty rows={survey_df['Q5_clean'].astype(bool).sum()}")
    # Test one call directly before the loop
    _test_text = survey_df["Q5_clean"][survey_df["Q5_clean"].astype(bool)].iloc[0]
    print(f"  DEBUG: first non-empty Q5_clean text = '{_test_text[:60]}'")
    print(f"  DEBUG: textblob_scores result = {textblob_scores(_test_text)}")

    for q in ["Q5", "Q6"]:
        col = f"{q}_clean"
        vader_rows = survey_df[col].apply(vader_scores)
        tb_rows    = survey_df[col].apply(textblob_scores)
        survey_df[f"{q}_VADER_Compound"]    = vader_rows.apply(lambda x: x["compound"])
        survey_df[f"{q}_VADER_Pos"]         = vader_rows.apply(lambda x: x["pos"])
        survey_df[f"{q}_VADER_Neu"]         = vader_rows.apply(lambda x: x["neu"])
        survey_df[f"{q}_VADER_Neg"]         = vader_rows.apply(lambda x: x["neg"])
        survey_df[f"{q}_TB_Polarity"]       = tb_rows.apply(lambda x: x["polarity"])
        survey_df[f"{q}_TB_Subjectivity"]   = tb_rows.apply(lambda x: x["subjectivity"])
        survey_df[f"{q}_Sentiment"]         = survey_df.apply(
            lambda r: sentiment_label(r[f"{q}_VADER_Compound"], r[f"{q}_TB_Polarity"]), axis=1)

    # Diagnostic: show first 5 non-null TB polarity values
    _tb_sample = survey_df["Q5_TB_Polarity"].dropna()
    print(f"  TB Polarity sample (Q5, first 5 non-null): {_tb_sample.head().tolist()}")

    def _sent_agg(q):
        col = f"{q}_Sentiment"
        valid = survey_df[survey_df[col] != "No Response"]
        n = len(valid)
        if n == 0:
            return {"pos_pct": 0, "neu_pct": 0, "neg_pct": 0,
                    "avg_compound": 0, "avg_polarity": 0, "n": 0}
        _avg_compound = valid[f"{q}_VADER_Compound"].mean()
        _avg_polarity = valid[f"{q}_TB_Polarity"].mean()
        return {
            "pos_pct":      round((valid[col] == "Positive").sum() / n * 100, 1),
            "neu_pct":      round((valid[col] == "Neutral").sum()  / n * 100, 1),
            "neg_pct":      round((valid[col] == "Negative").sum() / n * 100, 1),
            "avg_compound": round(_avg_compound, 4) if pd.notna(_avg_compound) else 0,
            "avg_polarity": round(_avg_polarity, 4) if pd.notna(_avg_polarity) else 0,
            "n": n,
        }

    sent_agg_q5 = _sent_agg("Q5")
    sent_agg_q6 = _sent_agg("Q6")
    print()

    # ── Conclusions prep (NLP theme labels, used by static conclusions in sheet_executive) ──
    top_theme_q5 = max(q5_info.values(), key=lambda x: x["count"])["label"] if q5_info else "N/A"
    top_theme_q6 = max(q6_info.values(), key=lambda x: x["count"])["label"] if q6_info else "N/A"

    THEME_C_Q5 = [C_BLUE,C_ORANGE,C_GREEN,C_PURPLE,C_RED,C_TEAL]
    THEME_C_Q6 = [C_BLUE,C_ORANGE,C_GREEN,C_PURPLE,C_RED]


    # ════════════════════════════════════════════════════════════
    # SECTION 4 — WORKBOOK SHEETS
    # ════════════════════════════════════════════════════════════
    print("Writing report...")
    wb = Workbook(); wb.remove(wb.active)

    # ─────────────────────────────────────────────────────────
    # SHEET 1: EXECUTIVE SUMMARY & CONCLUSIONS
    # ─────────────────────────────────────────────────────────
    def sheet_executive(wb):
        ws = wb.create_sheet("📋 Executive Summary")
        ws.sheet_view.showGridLines = False

        # ── Filter row (From / To month dropdowns) ───────────
        ws.row_dimensions[1].height = 24
        ws.cell(row=1,column=2,value="From Month:").font=_f(True,10)
        ws.cell(row=1,column=3,value=months_sorted[0]).fill=_fl(C_YELLOW)
        ws.cell(row=1,column=3).font=_f(True,11); ws.cell(row=1,column=3).alignment=_a()
        ws.cell(row=1,column=3).border=_THIN
        ws.cell(row=1,column=5,value="To Month:").font=_f(True,10)
        ws.cell(row=1,column=6,value=months_sorted[-1]).fill=_fl(C_YELLOW)
        ws.cell(row=1,column=6).font=_f(True,11); ws.cell(row=1,column=6).alignment=_a()
        ws.cell(row=1,column=6).border=_THIN
        dv_from=DataValidation(type="list",formula1=f"={m_list}",allow_blank=False)
        dv_to  =DataValidation(type="list",formula1=f"={m_list}",allow_blank=False)
        ws.add_data_validation(dv_from); dv_from.add(ws.cell(row=1,column=3))
        ws.add_data_validation(dv_to);   dv_to.add(ws.cell(row=1,column=6))

        # Criteria helpers (hidden row 2) — resolve month labels → indices + bitmask
        ws.row_dimensions[2].height = 0   # visually collapse
        ws["C2"] = f"=VLOOKUP($C$1,{m_lookup},2,FALSE)"   # from-idx
        ws["F2"] = f"=VLOOKUP($F$1,{m_lookup},2,FALSE)"   # to-idx
        ws["N2"] = "=2^$F$2-2^($C$2-1)"                   # bitmask
        for cell in [ws["C2"],ws["F2"],ws["N2"]]:
            cell.font=_f(False,8,"AAAAAA"); cell.alignment=_a()

        # ── Banner (rows 3–10) ─────────────────────────────────
        for r in range(3,11):
            for c in range(1,13): ws.cell(row=r,column=c).fill=_fl(C_NAVY)
            ws.row_dimensions[r].height = 16
        ws.merge_cells("B4:L6")
        t=ws["B4"]; t.value="Copilot AI Literacy Programme — Executive Report"
        t.font=_f(True,22,C_WHITE); t.fill=_fl(C_NAVY); t.alignment=_a("left")
        ws.row_dimensions[4].height=32
        ws.merge_cells("B7:L8")
        s=ws["B7"]
        s.value=(f"  Period: {months_sorted[0]}  →  {months_sorted[-1]}   |   "
                 f"Total Sessions: {int(monthly['TotalSessions'].sum()):,}   |   "
                 f"Survey Responses: {len(survey_df)}")
        s.font=_f(False,12,C_LBLUE); s.fill=_fl(C_NAVY); s.alignment=_a("left")

        # ── KPI tiles row 1: usage (formula-driven) ───────────
        ws.row_dimensions[12].height=8
        sec(ws,13,2,"📊  Usage & Adoption Metrics  (filtered by date range above)",span=11,bg=C_LBLUE)

        # Compute formula strings — tile value cells will be at row 15 col 2,4,6,8,10
        _f_sess    = f'=SUMIFS({agg_sess},{agg_midx},">="&$C$2,{agg_midx},"<="&$F$2)'
        _f_users   = f'=SUMPRODUCT(--(_xlfn.BITAND({uam_mask},$N$2)>0))'
        _f_avg_s   =  '=IFERROR(B15/D15,0)'
        _f_lit     = (f'=IFERROR(SUMPRODUCT((_xlfn.BITAND({ul_mask},$N$2)>0)*{ul_score})'
                      f'/IFERROR(SUMPRODUCT(--(_xlfn.BITAND({ul_mask},$N$2)>0)),1),0)')
        _f_adv_pct = (f'=IFERROR(SUMIFS({agg_sess},{agg_midx},">="&$C$2,'
                      f'{agg_midx},"<="&$F$2,{agg_tier},"Advanced")/'
                      f'SUMIFS({agg_sess},{agg_midx},">="&$C$2,{agg_midx},"<="&$F$2)*100,0)')

        usage_tiles = [
            ("Active Users\n(selected range)",  _f_users,   "#,##0",       C_BLUE),
            ("Total Sessions\n(selected range)", _f_sess,   "#,##0",       C_BLUE),
            ("Avg Sessions\nper User",           _f_avg_s,  "0.0",         C_GREEN),
            ("Avg AI Literacy\nScore",           _f_lit,    "0.0",         C_ORANGE),
            ("Advanced Feature\nSessions %",     _f_adv_pct,"0.0\"%\"",   C_PURPLE),
        ]
        for idx,(lbl,formula,fmt,colour) in enumerate(usage_tiles):
            c=2+idx*2
            tile(ws,14,c,lbl,formula,colour)
            val_cell=ws.cell(row=15,column=c)
            val_cell.number_format=fmt
        for rr in range(14,18): ws.row_dimensions[rr].height=18

        # ── KPI tiles row 2: survey ratings (formula-driven) ──
        ws.row_dimensions[19].height=8
        sec(ws,20,2,"📝  Post-Course Evaluation Highlights  (filtered by submission month)",span=11,bg=C_LBLUE)
        sv_cols = [sv_q1, sv_q2, sv_q3, sv_q4]
        for idx,(col,lbl) in enumerate(Q_LABELS.items()):
            sv_col = sv_cols[idx]
            f_mean = (f'=IFERROR(AVERAGEIFS({sv_col},{sv_midx},">="&$C$2,'
                      f'{sv_midx},"<="&$F$2),"-")')
            c=2+idx*3
            tile(ws,21,c,lbl[:28],f_mean,[C_BLUE,C_GREEN,C_ORANGE,C_NAVY][idx],span_r=3,span_c=3)
            ws.cell(row=22,column=c).number_format="0.00"
        for rr in range(21,25): ws.row_dimensions[rr].height=18

        # ── KPI tiles row 3: AILS index (formula-driven) ──────
        ws.row_dimensions[25].height=8
        sec(ws,26,2,"🧭  AI Literacy Index by AILS Sub-Dimension (Wang et al., 2023)",span=11,bg=C_LBLUE)
        ails_dims   = list(ails_scores.keys())
        ails_colours= [C_BLUE,C_GREEN,C_ORANGE,C_PURPLE]
        ails_sv_cols= [sv_q1,sv_q2,sv_q3,sv_q4]
        # AILS tile value cells will land at row 28 col 2,4,6,8
        ails_tile_cells = []
        for idx,dim in enumerate(ails_dims):
            sv_col = ails_sv_cols[idx]
            note = "" if ails_scores[dim]["has_proxy"] else "  (self-report only)"
            f_idx = (f'=IFERROR(AVERAGEIFS({sv_col},{sv_midx},">="&$C$2,'
                     f'{sv_midx},"<="&$F$2)/5*100,0)')
            c=2+idx*2
            tile(ws,27,c,dim+note,f_idx,ails_colours[idx%len(ails_colours)],span_r=3,span_c=2)
            ws.cell(row=28,column=c).number_format='0.0"%"'
            ails_tile_cells.append(get_column_letter(c)+"28")
        # Overall AILS = average of the 4 tile cells
        f_overall = "=IFERROR(AVERAGE("+",".join(ails_tile_cells)+')/100*100,0)'
        tile(ws,27,10,"Overall AILS\nIndex",f_overall,C_NAVY,span_r=3,span_c=2)
        ws.cell(row=28,column=10).number_format='0.0"%"'
        for rr in range(27,31): ws.row_dimensions[rr].height=18

        # ── Conclusions & Recommendations (hybrid static / formula-driven) ─────
        ws.row_dimensions[32].height=8
        sec(ws,33,2,"🎓  Conclusions & Recommendations",span=11,bg=C_LBLUE)
        ws.row_dimensions[33].height=22

        # Month-label INDEX/MATCH fragments (used in formula strings below)
        _ml  = f"_Lists!$D$2:$D${1+_n_months_total}"
        _mle = f"_Lists!$E$2:$E${1+_n_months_total}"

        # Dynamic conclusions — CONCATENATE formulas that respond to the date filter
        _f_c1 = (
            '="In the selected range ("'
            f'&INDEX({_ml},MATCH($C$2,{_mle},0))'
            '&" to "'
            f'&INDEX({_ml},MATCH($F$2,{_mle},0))'
            f'&"), "&TEXT(SUMPRODUCT(--(_xlfn.BITAND({uam_mask},$N$2)>0)),"#,##0")'
            '&" active users generated "'
            f'&TEXT(SUMIFS({agg_sess},{agg_midx},">="&$C$2,{agg_midx},"<="&$F$2),"#,##0")'
            '&" sessions."'
        )
        _f_c2 = (
            '="Average AI Literacy Score across active users in range: "'
            f'&TEXT(IFERROR(SUMPRODUCT((_xlfn.BITAND({ul_mask},$N$2)>0)*{ul_score})'
            f'/IFERROR(SUMPRODUCT(--(_xlfn.BITAND({ul_mask},$N$2)>0)),1),0),"0.0")'
            '&"/100. (Score reflects lifetime engagement breadth, depth & advanced usage.)"'
        )
        _f_c4 = (
            '="Post-course evaluation (filtered range): "'
            f'&TEXT(IFERROR(AVERAGEIFS({sv_avg},{sv_midx},">="&$C$2,{sv_midx},"<="&$F$2),0),"0.00")'
            '&"/5 average rating. "'
            f'&TEXT(IFERROR(COUNTIFS({sv_midx},">="&$C$2,{sv_midx},"<="&$F$2,{sv_avg},">="&4)'
            f'/COUNTIFS({sv_midx},">="&$C$2,{sv_midx},"<="&$F$2)*100,0),"0.0")'
            '&"% rated 4-5 stars."'
        )
        _f_c7 = (
            '="Advanced feature sessions in range: "'
            f'&TEXT(IFERROR(SUMIFS({agg_sess},{agg_midx},">="&$C$2,{agg_midx},"<="&$F$2,{agg_tier},"Advanced")'
            f'/SUMIFS({agg_sess},{agg_midx},">="&$C$2,{agg_midx},"<="&$F$2)*100,0),"0.0")'
            '&"% of all sessions. Focus areas: scale advanced use cases, share prompt libraries,'
            ' build peer-learning communities."'
        )

        conclusions_spec = [
            ("📈 Adoption Trend",      _f_c1,  True),
            ("🤖 AI Literacy Level",   _f_c2,  True),
            ("🛠️ Feature Breadth",
             f"      On average, users engage with {round(float(monthly['AvgAppsPerUser'].mean()),1)} "
             f"Copilot apps per month. Most-used: {app_pivot['AppHost'].iloc[0]}, "
             f"{app_pivot['AppHost'].iloc[1]}, {app_pivot['AppHost'].iloc[2]}.", False),
            ("⭐ Training Effectiveness", _f_c4, True),
            ("💡 Key Learning Outcome",
             f"      Most common Q5 takeaway: '{top_theme_q5}'. Participants are building "
             f"practical prompting and productivity skills.", False),
            ("🔧 Priority Improvement",
             f"      Top Q6 suggestion: '{top_theme_q6}'. Addressing this will further "
             f"accelerate AI adoption and literacy.", False),
            ("🚀 Recommendation",       _f_c7,  True),
        ]

        r = 34
        for icon_title, body, is_formula in conclusions_spec:
            ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=12)
            ct=ws.cell(row=r,column=2,value=f"  {icon_title}")
            ct.font=_f(True,11,C_NAVY); ct.fill=_fl(C_GREY); ct.alignment=_a("left")
            ws.row_dimensions[r].height=20; r+=1
            ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=12)
            cb=ws.cell(row=r,column=2,value=body)
            cb.font=_f(False,10,C_DKGREY); cb.alignment=_a("left",True); cb.border=_THIN
            ws.row_dimensions[r].height=36; r+=1
        ws.row_dimensions[r].height=10

        # Column widths
        ws.column_dimensions["A"].width=2
        ws.column_dimensions["B"].width=24
        for c in range(3,13): ws.column_dimensions[get_column_letter(c)].width=12

    # ─────────────────────────────────────────────────────────
    # PRE-STEP: Write hidden data sheets (used by both Executive
    #           Summary and AI Literacy Dashboard)
    # ─────────────────────────────────────────────────────────
    _agg_src = util.copy()
    _agg_src["MonthIndex"] = _agg_src["MonthYear"].map(month_idx_map)
    _agg_src = _agg_src.merge(user_stats[["UserId","Department"]], on="UserId", how="left")
    _agg_src["Department"] = _agg_src["Department"].fillna("Unknown")
    _agg = (_agg_src.groupby(["UserId","MonthYear","MonthIndex","AppHost","AppTier","Department"])
                    .size().reset_index(name="Sessions"))
    _apps_sorted = sorted(util["AppHost"].dropna().unique().tolist())
    _tiers = ["(All)","Advanced","Core","Explorer"]
    _n_months_total = len(_all_months)

    # _Lists
    ws_l = wb.create_sheet("_Lists"); ws_l.sheet_state="hidden"
    ws_l["A1"]="Month"; ws_l["B1"]="App"; ws_l["C1"]="Tier"
    ws_l["D1"]="MonthLabel"; ws_l["E1"]="MonthIndex"
    for i,m in enumerate(["(All)"]+months_sorted,2): ws_l.cell(row=i,column=1,value=m)
    for i,a in enumerate(["(All)"]+_apps_sorted,2):  ws_l.cell(row=i,column=2,value=a)
    for i,t in enumerate(_tiers,2):                  ws_l.cell(row=i,column=3,value=t)
    for i,(m,idx) in enumerate(month_idx_map.items(),2):
        ws_l.cell(row=i,column=4,value=m); ws_l.cell(row=i,column=5,value=idx)

    # _AggData
    ws_a = wb.create_sheet("_AggData"); ws_a.sheet_state="hidden"
    for ci,h in enumerate(["UserId","MonthYear","MonthIndex","AppHost","AppTier","Department","Sessions"],1):
        ws_a.cell(row=1,column=ci,value=h).font=Font(bold=True)
    for ri,(uid,my,mi,app,tier,dept,sess) in enumerate(
            _agg[["UserId","MonthYear","MonthIndex","AppHost","AppTier","Department","Sessions"]]
               .itertuples(index=False,name=None),start=2):
        ws_a.cell(row=ri,column=1,value=uid); ws_a.cell(row=ri,column=2,value=my)
        ws_a.cell(row=ri,column=3,value=int(mi)); ws_a.cell(row=ri,column=4,value=app)
        ws_a.cell(row=ri,column=5,value=tier); ws_a.cell(row=ri,column=6,value=dept)
        ws_a.cell(row=ri,column=7,value=int(sess))
    _n_agg=len(_agg)

    # _UserMask (bitmask per user for active-user counting)
    _um = (_agg[["UserId","MonthIndex"]].drop_duplicates()
             .groupby("UserId")["MonthIndex"]
             .apply(lambda s: sum(2**(int(x)-1) for x in s))
             .reset_index(name="MonthMask"))
    ws_um = wb.create_sheet("_UserMask"); ws_um.sheet_state="hidden"
    ws_um.cell(row=1,column=1,value="UserId").font=Font(bold=True)
    ws_um.cell(row=1,column=2,value="MonthMask").font=Font(bold=True)
    for ri,(uid,mask) in enumerate(
            _um[["UserId","MonthMask"]].itertuples(index=False,name=None),start=2):
        ws_um.cell(row=ri,column=1,value=uid); ws_um.cell(row=ri,column=2,value=int(mask))
    _n_um=len(_um)

    # _SurveyData (one row per respondent, for AVERAGEIFS in executive summary)
    ws_sv = wb.create_sheet("_SurveyData"); ws_sv.sheet_state="hidden"
    for ci,h in enumerate(["MonthIndex","AvgRating","Q1","Q2","Q3","Q4"],1):
        ws_sv.cell(row=1,column=ci,value=h).font=Font(bold=True)
    for ri,sv_row in enumerate(survey_data_rows, start=2):
        for ci,v in enumerate(sv_row,1):
            ws_sv.cell(row=ri,column=ci,value=v)
    _n_sv = len(survey_data_rows)

    # _UserLiteracy (BITAND-filtered literacy average for executive summary tile + Conclusion 2)
    _ul = _um.merge(user_stats[["UserId","LiteracyScore"]], on="UserId", how="inner")
    ws_ul = wb.create_sheet("_UserLiteracy"); ws_ul.sheet_state = "hidden"
    ws_ul.cell(row=1,column=1,value="UserId").font     = Font(bold=True)
    ws_ul.cell(row=1,column=2,value="MonthMask").font  = Font(bold=True)
    ws_ul.cell(row=1,column=3,value="LiteracyScore").font = Font(bold=True)
    for ri,(uid,mask,score) in enumerate(
            _ul[["UserId","MonthMask","LiteracyScore"]].itertuples(index=False,name=None), start=2):
        ws_ul.cell(row=ri,column=1,value=uid)
        ws_ul.cell(row=ri,column=2,value=int(mask))
        ws_ul.cell(row=ri,column=3,value=float(score))
    _n_ul = len(_ul)

    # _UserDept (BITAND-filtered dept-level user count + avg literacy for Dept Breakdown)
    _ud = _ul.merge(user_stats[["UserId","Department"]], on="UserId", how="inner")
    _ud = _ud[_ud["Department"] != "Unknown"].reset_index(drop=True)
    ws_ud = wb.create_sheet("_UserDept"); ws_ud.sheet_state = "hidden"
    for ci, h in enumerate(["UserId","Department","MonthMask","LiteracyScore"], 1):
        ws_ud.cell(row=1,column=ci,value=h).font = Font(bold=True)
    for ri, (uid, mask, score, dept) in enumerate(
            _ud[["UserId","MonthMask","LiteracyScore","Department"]].itertuples(index=False,name=None), start=2):
        ws_ud.cell(row=ri,column=1,value=uid)
        ws_ud.cell(row=ri,column=2,value=dept)
        ws_ud.cell(row=ri,column=3,value=int(mask))
        ws_ud.cell(row=ri,column=4,value=float(score))
    _n_ud = len(_ud)

    # Shared range variable strings (used by executive summary + dashboard + dept breakdown)
    agg_sess =f"_AggData!$G$2:$G${_n_agg+1}"
    agg_midx =f"_AggData!$C$2:$C${_n_agg+1}"
    agg_app  =f"_AggData!$D$2:$D${_n_agg+1}"
    agg_tier =f"_AggData!$E$2:$E${_n_agg+1}"
    agg_dept =f"_AggData!$F$2:$F${_n_agg+1}"
    uam_mask =f"_UserMask!$B$2:$B${_n_um+1}"
    m_lookup =f"_Lists!$D$2:$E${1+_n_months_total}"
    m_list   =f"_Lists!$A$2:$A${1+len(months_sorted)+1}"
    a_list   =f"_Lists!$B$2:$B${1+len(_apps_sorted)+1}"
    t_list   =f"_Lists!$C$2:$C${1+len(_tiers)+1}"
    sv_midx  =f"_SurveyData!$A$2:$A${_n_sv+1}"
    sv_avg   =f"_SurveyData!$B$2:$B${_n_sv+1}"
    sv_q1    =f"_SurveyData!$C$2:$C${_n_sv+1}"
    sv_q2    =f"_SurveyData!$D$2:$D${_n_sv+1}"
    sv_q3    =f"_SurveyData!$E$2:$E${_n_sv+1}"
    sv_q4    =f"_SurveyData!$F$2:$F${_n_sv+1}"
    ul_mask  =f"_UserLiteracy!$B$2:$B${_n_ul+1}"
    ul_score =f"_UserLiteracy!$C$2:$C${_n_ul+1}"
    ud_dept  =f"_UserDept!$B$2:$B${_n_ud+1}"
    ud_mask  =f"_UserDept!$C$2:$C${_n_ud+1}"
    ud_score =f"_UserDept!$D$2:$D${_n_ud+1}"

    sheet_executive(wb)
    print("  ✓ Executive Summary")

    # ─────────────────────────────────────────────────────────
    # SHEET 2: AI LITERACY DASHBOARD (interactive)
    # ─────────────────────────────────────────────────────────
    def sheet_dashboard(wb):
        n_months_total = _n_months_total
        agg = _agg

        ws = wb.create_sheet("🎛️ AI Literacy Dashboard")
        ws.sheet_view.showGridLines=False

        sec(ws,1,1,"AI Literacy Interactive Dashboard — Filter by Month Range, App & Feature Tier",span=10)
        ws.row_dimensions[2].height=6

        # Dropdowns
        labels_defaults = [
            ("A4","From Month:",  "B4", months_sorted[0],  m_list),
            ("D4","To Month:",    "E4", months_sorted[-1], m_list),
            ("G4","App Filter:",  "H4", "(All)",           a_list),
            ("J4","Tier Filter:", "K4", "(All)",           t_list),
        ]
        for lref,ltxt,dref,dval,drange in labels_defaults:
            ws[lref]=ltxt; ws[lref].font=_f(True,10)
            ws[dref]=dval; ws[dref].fill=_fl(C_YELLOW)
            ws[dref].font=_f(True,11); ws[dref].alignment=_a(); ws[dref].border=_THIN
            dv=DataValidation(type="list",formula1=f"={drange}",allow_blank=False)
            ws.add_data_validation(dv); dv.add(ws[dref])

        ws.row_dimensions[5].height=6
        # Criteria helpers
        ws["A6"]="Auto criteria:"; ws["A6"].font=_f(False,9,"808080")
        ws["B6"]=f"=VLOOKUP($B$4,{m_lookup},2,FALSE)"
        ws["E6"]=f"=VLOOKUP($E$4,{m_lookup},2,FALSE)"
        ws["H6"]='=IF($H$4="(All)","*",$H$4)'
        ws["K6"]='=IF($K$4="(All)","*",$K$4)'
        ws["N6"]='=2^$E$6-2^($B$6-1)'
        for c in ["B6","E6","H6","K6","N6"]:
            ws[c].font=_f(False,9,"808080"); ws[c].alignment=_a()

        # KPI tiles
        sec(ws,8,1,"Filtered KPIs",span=10)
        kpis_def = [
            ("Sessions\n(filtered)",
             f'=SUMIFS({agg_sess},{agg_midx},">="&$B$6,{agg_midx},"<="&$E$6,{agg_app},$H$6,{agg_tier},$K$6)',
             "#,##0", C_BLUE),
            ("Active Users\n(in range)",
             f'=SUMPRODUCT(--(_xlfn.BITAND({uam_mask},$N$6)>0))',
             "#,##0", C_GREEN),
            ("Avg Sessions\nper User",
             "=IF(D11=0,0,A11/D11)",
             "0.0", C_ORANGE),
            ("Advanced\nSessions %",
             f'=IFERROR(SUMIFS({agg_sess},{agg_midx},">="&$B$6,{agg_midx},"<="&$E$6,{agg_tier},"Advanced")/'
             f'SUMIFS({agg_sess},{agg_midx},">="&$B$6,{agg_midx},"<="&$E$6)*100,0)',
             "0.0\"%\"", C_PURPLE),
        ]
        for idx,(lbl,formula,fmt,colour) in enumerate(kpis_def):
            c=1+idx*3
            for rr in range(9,14):
                ws.cell(row=rr,column=c).fill=_fl(colour)
                if c+1<=12: ws.cell(row=rr,column=c+1).fill=_fl(colour)
            ws.merge_cells(start_row=9,start_column=c,end_row=10,end_column=c+1)
            ws.merge_cells(start_row=11,start_column=c,end_row=13,end_column=c+1)
            lb=ws.cell(row=9,column=c,value=lbl)
            lb.font=_f(False,9,C_WHITE); lb.alignment=_a(); lb.fill=_fl(colour)
            vl=ws.cell(row=11,column=c,value=formula)
            vl.font=_f(True,16,C_WHITE); vl.alignment=_a(); vl.fill=_fl(colour)
            if fmt: vl.number_format=fmt
        for rr in range(9,14): ws.row_dimensions[rr].height=18

        # Sessions by month table + chart
        sec(ws,15,1,"Sessions by Month (filtered)",span=4)
        hdr(ws,16,1,"Month",bg=C_BLUE,align="left"); hdr(ws,16,2,"Sessions",bg=C_BLUE)
        hdr(ws,16,3,"Active Users",bg=C_BLUE); hdr(ws,16,4,"Adv. Sessions %",bg=C_PURPLE)
        for i,m in enumerate(months_sorted):
            r=17+i; mi=month_idx_map[m]
            dcell(ws,r,1,m,align="left")
            dcell(ws,r,2,f'=IF(AND({mi}>=$B$6,{mi}<=$E$6),SUMIFS({agg_sess},{agg_midx},{mi},{agg_app},$H$6,{agg_tier},$K$6),0)',fmt="#,##0")
            dcell(ws,r,3,f'=IF(AND({mi}>=$B$6,{mi}<=$E$6),COUNTIFS({agg_midx},{mi},{agg_app},$H$6,{agg_tier},$K$6,{agg_app},{agg_app})/IFERROR(COUNTIF({agg_app},{agg_app}),1),0)',fmt="#,##0")
            dcell(ws,r,4,f'=IFERROR(IF(AND({mi}>=$B$6,{mi}<=$E$6),SUMIFS({agg_sess},{agg_midx},{mi},{agg_tier},"Advanced")/SUMIFS({agg_sess},{agg_midx},{mi})*100,0),0)',fmt="0.0\"%\"")

        n_m=len(months_sorted)
        chart=BarChart(); chart.type="col"; chart.title="Sessions by Month"
        chart.style=10; chart.height=10; chart.width=18
        chart.add_data(Reference(ws,min_col=2,min_row=16,max_row=16+n_m),titles_from_data=True)
        chart.set_categories(Reference(ws,min_col=1,min_row=17,max_row=16+n_m))
        _color_bars(chart.series[0])
        chart.x_axis.title="Month"; chart.y_axis.title="Sessions"
        _show_axes(chart)
        # Rotate x-axis labels 45° so month strings don't overlap
        from openpyxl.chart.text import RichText as _RichText
        from openpyxl.drawing.text import RichTextProperties as _RTP, Paragraph as _Para, ListStyle as _LS
        chart.x_axis.txPr = _RichText(
            bodyPr=_RTP(rot=-2700000), lstStyle=_LS(), p=[_Para()])
        ws.add_chart(chart,"F16")

        # Sessions by tier table
        tier_start=17+n_m+2
        sec(ws,tier_start,1,"Sessions by Feature Tier (filtered)",span=4)
        hdr(ws,tier_start+1,1,"Tier",bg=C_BLUE,align="left")
        hdr(ws,tier_start+1,2,"Sessions",bg=C_BLUE)
        tier_colours={"Advanced":C_PURPLE,"Core":C_BLUE,"Explorer":C_GREEN}
        for ti,t_name in enumerate(["Advanced","Core","Explorer"]):
            r=tier_start+2+ti
            c1=dcell(ws,r,1,t_name,align="left",bold=True)
            c1.fill=_fl(tier_colours[t_name]); c1.font=_f(True,10,C_WHITE)
            dcell(ws,r,2,
                f'=SUMIFS({agg_sess},{agg_midx},">="&$B$6,{agg_midx},"<="&$E$6,'
                f'{agg_tier},"{t_name}",{agg_app},$H$6)',fmt="#,##0")

        for col,w in [("A",18),("B",14),("C",14),("D",16),("E",14),("F",4),
                      ("G",4),("H",16),("I",4),("J",14),("K",16)]:
            ws.column_dimensions[col].width=w

    sheet_dashboard(wb)
    print("  ✓ AI Literacy Dashboard")

    # ─────────────────────────────────────────────────────────
    # SHEET 3: MONTHLY KPIS
    # ─────────────────────────────────────────────────────────
    def sheet_monthly_kpis(wb):
        ws=wb.create_sheet("📈 Monthly KPIs")
        ws.sheet_view.showGridLines=False; ws.freeze_panes="A4"
        sec(ws,1,1,"Monthly KPI Trends — AI Adoption & Literacy Indicators",span=10)
        ws.row_dimensions[2].height=6
        hdrs=["Month","Active Users","Total Sessions","Avg Sessions/User",
              "Advanced Users","Adv. Usage %","Avg Apps/User","MoM Users Δ%","MoM Sessions Δ%","MoM Adv. Δpp"]
        for c,h in enumerate(hdrs,1): hdr(ws,3,c,h,bg=C_BLUE)
        ws.row_dimensions[3].height=30
        for ri,row in monthly.iterrows():
            r=ri+4; bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,r,1,row["MonthYear"],align="left",bg=bg)
            dcell(ws,r,2,int(row["ActiveUsers"]),bg=bg)
            dcell(ws,r,3,int(row["TotalSessions"]),fmt="#,##0",bg=bg)
            dcell(ws,r,4,row["AvgSessionsPerUser"],fmt="0.0",bg=bg)
            adv=row["AdvancedUsers"] if pd.notna(row["AdvancedUsers"]) else 0
            dcell(ws,r,5,int(adv),bg=bg)
            dcell(ws,r,6,row["AdvancedUsagePct"] if pd.notna(row["AdvancedUsagePct"]) else 0,fmt="0.0\"%\"",bg=bg)
            dcell(ws,r,7,row["AvgAppsPerUser"] if pd.notna(row["AvgAppsPerUser"]) else 0,fmt="0.0",bg=bg)
            for ci,key in [(8,"MoM_ActiveUsers"),(9,"MoM_Sessions"),(10,"MoM_AdvancedPct")]:
                val=row[key]; fmt="+0.0%;-0.0%;-" if ci<10 else "+0.0;-0.0;-"
                c2=dcell(ws,r,ci,val/100 if (ci<10 and pd.notna(val)) else (val if pd.notna(val) else None),fmt=fmt,bg=bg)
                if pd.notna(val):
                    c2.font=_f(False,10,C_GREEN if val>=0 else C_RED)
        for c,w in enumerate([18,13,14,16,14,13,13,15,15,13],1):
            ws.column_dimensions[get_column_letter(c)].width=w
        n=len(monthly)
        # Chart: active users + sessions
        chart=BarChart(); chart.type="col"
        chart.title="Active Users by Month"; chart.style=10; chart.height=11; chart.width=22
        chart.add_data(Reference(ws,min_col=2,min_row=3,max_row=3+n),titles_from_data=True)
        chart.set_categories(Reference(ws,min_col=1,min_row=4,max_row=3+n))
        _color_bars(chart.series[0])
        chart.x_axis.title="Month"; chart.y_axis.title="Active Users"
        _show_axes(chart)
        ws.add_chart(chart,f"A{4+n+3}")
        # Line chart: advanced usage %
        lc=LineChart(); lc.title="Advanced Feature Usage % by Month"
        lc.style=10; lc.height=11; lc.width=22
        lc.add_data(Reference(ws,min_col=6,min_row=3,max_row=3+n),titles_from_data=True)
        lc.set_categories(Reference(ws,min_col=1,min_row=4,max_row=3+n))
        lc.series[0].graphicalProperties.line.solidFill=C_PURPLE
        lc.series[0].graphicalProperties.line.width=25000
        lc.x_axis.title="Month"; lc.y_axis.title="Advanced Usage %"
        _show_axes(lc)
        ws.add_chart(lc,f"L{4+n+3}")

    sheet_monthly_kpis(wb)
    print("  ✓ Monthly KPIs")

    # ─────────────────────────────────────────────────────────
    # SHEET 4: AI LITERACY SCORES
    # ─────────────────────────────────────────────────────────
    def sheet_literacy_scores(wb):
        ws=wb.create_sheet("🧠 AI Literacy Scores")
        ws.sheet_view.showGridLines=False; ws.freeze_panes="A4"
        sec(ws,1,1,"AI Literacy Score — Composite Index per User",span=8)
        ws.row_dimensions[2].height=6
        # Score methodology note
        ws.merge_cells("A3:I3")
        note=ws.cell(row=3,column=1,
            value="Score = App Breadth (40%) + Months Active (30%) + Advanced Feature Usage (30%). "
                  "Scale: 0–100. Beginner<25, Developing 25–50, Proficient 50–75, Advanced 75–100.")
        note.font=_f(False,9,C_DKGREY); note.alignment=_a("left")
        ws.row_dimensions[3].height=16
        hdrs=["User ID","Department","Total Sessions","Unique Apps","Months Active","Advanced Sessions","Literacy Score","Level"]
        for c,h in enumerate(hdrs,1): hdr(ws,4,c,h,bg=C_NAVY)
        ws.row_dimensions[4].height=26
        level_colours={"Beginner (0-25)":C_RED,"Developing (25-50)":C_ORANGE,
                       "Proficient (50-75)":C_GREEN,"Advanced (75-100)":C_BLUE}
        def get_level(s):
            if s<25: return "Beginner (0-25)"
            elif s<50: return "Developing (25-50)"
            elif s<75: return "Proficient (50-75)"
            else: return "Advanced (75-100)"
        for ri,row in user_stats.iterrows():
            r=ri+5; bg=C_GREY if ri%2==0 else C_WHITE; lvl=get_level(row["LiteracyScore"])
            dcell(ws,r,1,row["UserId"],align="left",bg=bg)
            dcell(ws,r,2,row["Department"],align="left",bg=bg)
            dcell(ws,r,3,int(row["TotalSessions"]),fmt="#,##0",bg=bg)
            dcell(ws,r,4,int(row["UniqueApps"]),bg=bg)
            dcell(ws,r,5,int(row["MonthsActive"]),bg=bg)
            dcell(ws,r,6,int(row["AdvancedSessions"]),bg=bg)
            sc=dcell(ws,r,7,row["LiteracyScore"],fmt="0.0",bold=True,bg=bg)
            sc.font=_f(True,10,level_colours.get(lvl,"000000"))
            lv=dcell(ws,r,8,lvl,bg=bg)
            lv.font=_f(False,10,level_colours.get(lvl,"000000"))
        for c,w in enumerate([34,22,14,12,13,16,14,22],1):
            ws.column_dimensions[get_column_letter(c)].width=w

        # Distribution summary
        dist_start=len(user_stats)+8
        sec(ws,dist_start,1,"Literacy Level Distribution",span=4)
        hdr(ws,dist_start+1,1,"Level",bg=C_NAVY,align="left")
        hdr(ws,dist_start+1,2,"Users",bg=C_NAVY)
        hdr(ws,dist_start+1,3,"% of Total",bg=C_NAVY)
        for ri,(lvl,cnt) in enumerate(literacy_dist.items()):
            r=dist_start+2+ri; colour=level_colours.get(str(lvl),C_BLUE)
            c1=dcell(ws,r,1,str(lvl),align="left",bold=True)
            c1.fill=_fl(colour); c1.font=_f(True,10,C_WHITE)
            dcell(ws,r,2,int(cnt))
            dcell(ws,r,3,int(cnt)/len(user_stats),fmt="0.0%")

        # Pie chart
        n_levels=len(literacy_dist)
        pc=PieChart(); pc.title="AI Literacy Level Distribution"
        pc.style=10; pc.height=12; pc.width=16
        pc.add_data(Reference(ws,min_col=2,min_row=dist_start+1,max_row=dist_start+1+n_levels),titles_from_data=True)
        pc.set_categories(Reference(ws,min_col=1,min_row=dist_start+2,max_row=dist_start+1+n_levels))
        ws.add_chart(pc,f"E{dist_start}")

    sheet_literacy_scores(wb)
    print("  ✓ AI Literacy Scores")

    # ─────────────────────────────────────────────────────────
    # SHEET 5: APP USAGE
    # ─────────────────────────────────────────────────────────
    def sheet_app_usage(wb):
        ws=wb.create_sheet("📱 App Usage")
        ws.sheet_view.showGridLines=False; ws.freeze_panes="C4"
        sec(ws,1,1,"Copilot App Usage by Month — Feature Adoption Breadth",span=10)
        ws.row_dimensions[2].height=6
        m_cols=[c for c in months_sorted if c in app_pivot.columns]

        # ── Month selector dropdown (row 2) ──────────────────────────────
        sel_label = ws.cell(row=2, column=1, value="Select Month:")
        sel_label.font = _f(True, 10)
        sel_cell = ws.cell(row=2, column=2, value=m_cols[-1] if m_cols else "")
        sel_cell.fill = _fl(C_YELLOW); sel_cell.font = _f(True, 11)
        sel_cell.alignment = _a(); sel_cell.border = _THIN
        dv_month = DataValidation(type="list", formula1=f"={m_list}", allow_blank=False)
        ws.add_data_validation(dv_month); dv_month.add(sel_cell)
        note_cell = ws.cell(row=2, column=3,
            value="← Change month to update the chart below")
        note_cell.font = _f(False, 9, C_DKGREY); note_cell.alignment = _a("left")
        ws.row_dimensions[2].height = 20

        hdr(ws,3,1,"App",bg=C_NAVY,align="left"); hdr(ws,3,2,"Tier",bg=C_NAVY)
        for ci,mc in enumerate(m_cols,3): hdr(ws,3,ci,mc,bg=C_BLUE)
        hdr(ws,3,len(m_cols)+3,"Total",bg=C_NAVY)
        hdr(ws,3,len(m_cols)+4,"MoM Δ",bg=C_ORANGE)
        ws.row_dimensions[3].height=28
        tier_colours_map={"Advanced":C_PURPLE,"Core":C_BLUE,"Explorer":C_GREEN}
        for ri,row in app_pivot.iterrows():
            r=ri+4; bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,r,1,row["AppHost"],align="left",bold=True,bg=bg)
            tc=dcell(ws,r,2,row["AppTier"],bg=bg)
            tc.fill=_fl(tier_colours_map.get(row["AppTier"],C_BLUE))
            tc.font=_f(True,9,C_WHITE)
            vals=[]
            for ci,mc in enumerate(m_cols,3):
                v=int(row[mc]) if pd.notna(row[mc]) else 0
                dcell(ws,r,ci,v,fmt="#,##0",bg=bg); vals.append(v)
            dcell(ws,r,len(m_cols)+3,int(row["Total"]),fmt="#,##0",bold=True,bg=bg)
            if len(vals)>=2 and vals[-2]>0:
                mp=(vals[-1]-vals[-2])/vals[-2]
                cc=dcell(ws,r,len(m_cols)+4,mp,fmt="+0.0%;-0.0%;-",bg=bg)
                cc.font=_f(False,10,C_GREEN if mp>=0 else C_RED)
        ws.column_dimensions["A"].width=26; ws.column_dimensions["B"].width=12
        for c in range(3,len(m_cols)+5): ws.column_dimensions[get_column_letter(c)].width=16

        # ── Interactive chart: helper column driven by $B$2 dropdown ─────
        if m_cols:
            n_apps = min(10, len(app_pivot))
            n_rows = len(app_pivot)

            # Helper column sits two columns after the last data column
            helper_col = len(m_cols) + 6
            helper_col_letter = get_column_letter(helper_col)

            # Header for helper column — shows which month is selected
            helper_hdr = ws.cell(row=3, column=helper_col, value="Selected Month")
            helper_hdr.font  = _f(True, 10, C_WHITE)
            helper_hdr.fill  = _fl(C_ORANGE)
            helper_hdr.alignment = _a()
            helper_hdr.border = _THIN
            ws.column_dimensions[helper_col_letter].width = 18

            # For each app row: INDEX across month columns using MATCH on $B$2
            # Month headers are in row 3, columns 3..(2+len(m_cols))
            first_m_col_letter = get_column_letter(3)
            last_m_col_letter  = get_column_letter(2 + len(m_cols))
            for ri in range(n_rows):
                data_row = ri + 4
                # MATCH finds which column the selected month is in (within the header row)
                formula = (
                    f"=IFERROR(INDEX("
                    f"{get_column_letter(3)}{data_row}:{get_column_letter(2+len(m_cols))}{data_row},"
                    f"MATCH($B$2,{first_m_col_letter}$3:{last_m_col_letter}$3,0)),0)"
                )
                c = dcell(ws, data_row, helper_col, formula, fmt="#,##0")
                c.fill = _fl(C_GREY if ri % 2 == 0 else C_WHITE)

            # Chart anchored to the helper column (always top-10 apps by total)
            chart_row = 4 + n_rows + 3
            chart = BarChart(); chart.type = "bar"
            chart.title = "Top Apps — Selected Month"
            chart.style = 10; chart.height = 14; chart.width = 22
            chart.add_data(
                Reference(ws, min_col=helper_col, min_row=3, max_row=3+n_apps),
                titles_from_data=True)
            chart.set_categories(
                Reference(ws, min_col=1, min_row=4, max_row=3+n_apps))
            _color_bars(chart.series[0])
            chart.x_axis.title = "Sessions"; chart.y_axis.title = "App"
            _show_axes(chart)
            ws.add_chart(chart, f"A{chart_row}")

    sheet_app_usage(wb)
    print("  ✓ App Usage")

    # ─────────────────────────────────────────────────────────
    # SHEET 6: SURVEY RATINGS
    # ─────────────────────────────────────────────────────────
    def sheet_survey_ratings(wb):
        ws=wb.create_sheet("⭐ Survey Ratings")
        ws.sheet_view.showGridLines=False; ws.freeze_panes="A4"
        sec(ws,1,1,"Post-Course Evaluation — Rating Analysis",span=10)
        ws.row_dimensions[2].height=6
        hdr(ws,3,1,"Question",bg=C_NAVY,align="left")
        for si,s in enumerate([5,4,3,2,1],2): hdr(ws,3,si,f"{'★'*s}",bg=C_BLUE)
        hdr(ws,3,7,"Mean",bg=C_NAVY); hdr(ws,3,8,"% 4-5★",bg=C_GREEN); hdr(ws,3,9,"Responses",bg=C_NAVY)
        ws.row_dimensions[3].height=26
        for ri,(col,lbl) in enumerate(Q_LABELS.items()):
            r=ri+4; st=rating_stats[col]; bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,r,1,lbl,align="left",bold=True,bg=bg)
            for ci,star in enumerate([5,4,3,2,1],2):
                cnt=st["dist"][star]; bar="█"*int(cnt/st["n"]*18)
                c2=dcell(ws,r,ci,f"{cnt}  {bar}",bg=bg,sz=9)
                c2.font=_f(False,9,"375623" if star>=4 else ("7F6000" if star==3 else C_RED))
            dcell(ws,r,7,st["mean"],fmt="0.00",bold=True,bg=bg)
            cp=dcell(ws,r,8,st["pct_pos"]/100,fmt="0.0%",bold=True,bg=bg)
            cp.font=_f(True,10,"375623" if st["pct_pos"]>=80 else "7F6000")
            dcell(ws,r,9,st["n"],bg=bg)
            ws.row_dimensions[r].height=22
        ws.column_dimensions["A"].width=40
        for c in range(2,7): ws.column_dimensions[get_column_letter(c)].width=20
        for c in range(7,10): ws.column_dimensions[get_column_letter(c)].width=12

        # Mean score summary + chart
        sec(ws,10,1,"Mean Scores",span=4,bg="E2EFDA")
        hdr(ws,11,1,"Question",bg=C_BLUE,align="left"); hdr(ws,11,2,"Mean",bg=C_BLUE)
        for ri,(col,lbl) in enumerate(Q_LABELS.items()):
            r=ri+12; bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,r,1,lbl,align="left",bg=bg)
            dcell(ws,r,2,rating_stats[col]["mean"],fmt="0.00",bg=bg)
        chart=BarChart(); chart.type="bar"; chart.title="Mean Score per Question"
        chart.style=10; chart.height=10; chart.width=20
        chart.add_data(Reference(ws,min_col=2,min_row=11,max_row=15),titles_from_data=True)
        chart.set_categories(Reference(ws,min_col=1,min_row=12,max_row=15))
        _color_bars(chart.series[0])
        chart.x_axis.title="Mean Score (out of 5)"; chart.y_axis.title="Question"
        _show_axes(chart)
        ws.add_chart(chart,"D10")

        # Overall note
        ws.row_dimensions[18].height=6
        sec(ws,19,1,"Overall Satisfaction Summary",span=6)
        ws.merge_cells("A20:F21")
        ov=ws.cell(row=20,column=1,
            value=f"Overall average: {overall_mean}/5  |  "
                  f"{round(np.mean([v['pct_pos'] for v in rating_stats.values()]),1)}% of all responses rated 4–5★  |  "
                  f"Total survey responses: {len(survey_df)}")
        ov.font=_f(True,12,C_NAVY); ov.alignment=_a("left"); ov.fill=_fl(C_LBLUE)

        # ── AILS Sub-Dimension Breakdown (Table 4.2 mapping) ────────
        ws.row_dimensions[32].height=6
        sec(ws,33,1,"AI Literacy Index by AILS Sub-Dimension (Wang et al., 2023)",span=6,bg="E2EFDA")
        hdr(ws,34,1,"AILS Dimension",bg=C_NAVY,align="left")
        hdr(ws,34,2,"Mapped Question",bg=C_NAVY,align="left")
        hdr(ws,34,3,"Mean /5",bg=C_NAVY)
        hdr(ws,34,4,"Index %",bg=C_NAVY)
        hdr(ws,34,5,"% Positive",bg=C_NAVY)
        hdr(ws,34,6,"Basis",bg=C_NAVY,align="left")

        for ri,(q_col,(dimension,proxy_note)) in enumerate(AILS_MAP.items()):
            r=35+ri; sc=ails_scores[dimension]; bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,r,1,dimension,align="left",bold=True,bg=bg)
            dcell(ws,r,2,f"{q_col.replace('_Rating','')}: {Q_LABELS[q_col]}",align="left",sz=9,bg=bg)
            dcell(ws,r,3,sc["mean_5pt"],fmt="0.00",bg=bg)
            idx_cell=dcell(ws,r,4,sc["index_pct"]/100,fmt="0.0%",bold=True,bg=bg)
            idx_cell.font=_f(True,10,"375623" if sc["index_pct"]>=70 else ("7F6000" if sc["index_pct"]>=50 else C_RED))
            dcell(ws,r,5,sc["pct_positive"]/100,fmt="0.0%",bg=bg)
            dcell(ws,r,6,"Self-report + usage proxy" if sc["has_proxy"] else "Self-report only (see Q6 themes)",
                  align="left",sz=9,bg=bg)

        r_overall=35+len(AILS_MAP)
        ws.merge_cells(start_row=r_overall,start_column=1,end_row=r_overall,end_column=5)
        ov2=ws.cell(row=r_overall,column=1,value=f"Overall AILS Index: {overall_ails_index}%  (average across all four sub-dimensions)")
        ov2.font=_f(True,11,C_NAVY); ov2.fill=_fl(C_LBLUE); ov2.alignment=_a("left")

        ails_chart=BarChart(); ails_chart.type="col"
        ails_chart.title="AI Literacy Index by AILS Sub-Dimension"
        ails_chart.style=10; ails_chart.height=10; ails_chart.width=18
        ails_chart.add_data(Reference(ws,min_col=4,min_row=34,max_row=34+len(AILS_MAP)),titles_from_data=True)
        ails_chart.set_categories(Reference(ws,min_col=1,min_row=35,max_row=34+len(AILS_MAP)))
        _color_bars(ails_chart.series[0], palette=[C_BLUE, C_GREEN, C_ORANGE, C_PURPLE])
        ails_chart.x_axis.title="AILS Dimension"; ails_chart.y_axis.title="Index %"
        _show_axes(ails_chart)
        ws.add_chart(ails_chart,"H33")

    sheet_survey_ratings(wb)
    print("  ✓ Survey Ratings")

    # ─────────────────────────────────────────────────────────
    # SHEET 6B: EDA & STATISTICS (EDA, correlation, ANOVA, t-test)
    # ─────────────────────────────────────────────────────────
    def sheet_statistics(wb):
        ws = wb.create_sheet("📊 EDA & Statistics")
        ws.sheet_view.showGridLines = False
        sec(ws,1,1,"Exploratory Data Analysis & Statistical Testing",span=8,bg=C_NAVY,color=C_WHITE)
        ws.merge_cells("A2:H3")
        _dept_matched = (survey_df["Department"] != "Unknown").sum()
        _usage_dept_matched = (user_stats["Department"] != "Unknown").sum()
        note = ws.cell(row=2,column=1,
            value=("Per Section 5.1.2 of the report: EDA summarises participant, adoption and survey data below, "
                   "followed by Pearson correlation, three one-way ANOVAs and two independent t-tests. "
                   "Department is sourced from People_List.xlsx, matched via email: "
                   f"{_dept_matched}/{len(survey_df)} survey respondents and "
                   f"{_usage_dept_matched}/{len(user_stats)} usage users matched to a department. "
                   "ANOVA 1 uses survey-response month as a training-cohort/batch proxy (satisfaction); "
                   "ANOVA 2 uses Department as grouping variable for satisfaction (≥2 respondents/dept); "
                   "ANOVA 3 uses Department as grouping variable for AI Literacy Score from usage data (≥3 users/dept). "
                   "t-test 1 compares Advanced-feature users vs. non-users (satisfaction); "
                   "t-test 2 compares IT/Technology departments vs. all others (satisfaction). "
                   "Correlation pairs follow the Table 4.2 AILS-to-usage-indicator mapping, matched via respondent email "
                   f"against usage data ({len(joined)}/{len(survey_df)} respondents matched, "
                   f"{len(joined)/len(survey_df)*100:.1f}%)."))
        note.font=_f(False,9,C_DKGREY); note.alignment=_a("left",True)
        ws.row_dimensions[2].height=56

        def _r_interp(r):
            if r is None: return "N/A"
            ar=abs(r)
            strength = "negligible" if ar<0.1 else "weak" if ar<0.3 else "moderate" if ar<0.5 else "strong"
            direction = "positive" if r>=0 else "negative"
            return f"{strength} {direction}"

        row = 5

        # ── EDA 1: Participant & Data Overview ────────────────
        ws.row_dimensions[row-1].height=6
        sec(ws,row,1,"EDA 1 — Participant & Data Overview",span=8,bg=C_LBLUE); row+=1
        hdr(ws,row,1,"Metric",bg=C_BLUE,align="left"); hdr(ws,row,2,"Value",bg=C_BLUE,align="left")
        ws.row_dimensions[row].height=20; row+=1
        eda1_rows = [
            ("Usage data period",           eda_participants["usage_period"]),
            ("Total usage sessions logged", f"{eda_participants['usage_rows']:,}"),
            ("Unique active users (usage)", f"{eda_participants['unique_users']:,}"),
            ("Survey responses",            f"{eda_participants['survey_n']:,}"),
            ("Survey response period",      eda_participants["survey_period"]),
            ("Agency/agencies represented", eda_participants["agencies"]),
        ]
        for ri,(k,v) in enumerate(eda1_rows):
            bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,row,1,k,align="left",bg=bg); dcell(ws,row,2,v,align="left",bg=bg)
            row+=1
        row+=1

        # ── EDA 2: Copilot Adoption — Descriptive Statistics ──
        ws.row_dimensions[row-1].height=6
        sec(ws,row,1,"EDA 2 — Copilot Adoption: Descriptive Statistics (Monthly)",span=8,bg=C_LBLUE); row+=1
        hdr(ws,row,1,"Metric",bg=C_BLUE,align="left"); hdr(ws,row,2,"Mean",bg=C_BLUE); hdr(ws,row,3,"SD",bg=C_BLUE)
        ws.row_dimensions[row].height=20; row+=1
        eda2_rows = [
            ("Active users / month",     eda_adoption["active_users_mean"], eda_adoption["active_users_sd"]),
            ("Total sessions / month",   eda_adoption["sessions_mean"],     eda_adoption["sessions_sd"]),
            ("Advanced-feature usage %", eda_adoption["adv_pct_mean"],      eda_adoption["adv_pct_sd"]),
        ]
        for ri,(k,m,s) in enumerate(eda2_rows):
            bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,row,1,k,align="left",bg=bg); dcell(ws,row,2,m,fmt="0.0",bg=bg); dcell(ws,row,3,s,fmt="0.0",bg=bg)
            row+=1
        row+=1
        hdr(ws,row,1,"Top App (by Total Sessions)",bg=C_NAVY,align="left"); hdr(ws,row,2,"Total Sessions",bg=C_NAVY)
        ws.row_dimensions[row].height=20; row+=1
        for ri,(app,total) in enumerate(eda_adoption["top_apps"]):
            bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,row,1,app,align="left",bg=bg); dcell(ws,row,2,int(total),fmt="#,##0",bg=bg)
            row+=1
        row+=1

        # ── EDA 3: Survey Response — Descriptive Statistics ───
        ws.row_dimensions[row-1].height=6
        sec(ws,row,1,"EDA 3 — Survey Response: Descriptive Statistics",span=8,bg=C_LBLUE); row+=1
        hdr(ws,row,1,"Question",bg=C_BLUE,align="left")
        for ci,h in enumerate(["n","Mean","Median","SD","Min","Max"],2): hdr(ws,row,ci,h,bg=C_BLUE)
        ws.row_dimensions[row].height=20; row+=1
        for ri,s in enumerate(eda_survey_rows):
            bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,row,1,s["label"],align="left",bg=bg)
            dcell(ws,row,2,s["n"],bg=bg); dcell(ws,row,3,s["mean"],fmt="0.00",bg=bg)
            dcell(ws,row,4,s["median"],fmt="0.00",bg=bg); dcell(ws,row,5,s["sd"],fmt="0.00",bg=bg)
            dcell(ws,row,6,s["min"],bg=bg); dcell(ws,row,7,s["max"],bg=bg)
            row+=1
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=8)
        oc=ws.cell(row=row,column=1,
            value=(f"Open-ended response rate — Q5: {eda_open_response['q5_pct']}% answered  |  "
                   f"Q6: {eda_open_response['q6_pct']}% answered"))
        oc.font=_f(False,10,C_DKGREY); oc.fill=_fl(C_GREY); oc.alignment=_a("left")
        row+=2

        # ── Pearson correlation ──────────────────────────────
        ws.row_dimensions[row-1].height=6
        sec(ws,row,1,"Pearson Correlation — Self-Reported Rating vs. Objective Usage Indicator",span=8,bg=C_LBLUE); row+=1
        hdrs=["Comparison","n","r","p-value","Significant?","Interpretation"]
        for c,h in enumerate(hdrs,1): hdr(ws,row,c,h,bg=C_BLUE,align="left" if c in (1,6) else "center")
        ws.row_dimensions[row].height=24; row+=1
        for ri,res in enumerate(correlation_results):
            bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,row,1,res["label"],align="left",bg=bg)
            dcell(ws,row,2,res["n"],bg=bg)
            dcell(ws,row,3,res["r"] if res["r"] is not None else "N/A",fmt="0.000" if res["r"] is not None else None,bg=bg)
            dcell(ws,row,4,res["p"] if res["p"] is not None else "N/A",fmt="0.0000" if res["p"] is not None else None,bg=bg)
            sig = res["p"] is not None and res["p"]<0.05
            sc=dcell(ws,row,5,"Yes (p<0.05)" if sig else "No",bold=sig,bg=bg)
            sc.font=_f(sig,10,"375623" if sig else C_DKGREY)
            dcell(ws,row,6,_r_interp(res["r"]),align="left",bg=bg)
            row+=1
        row+=1

        # ── ANOVA ─────────────────────────────────────────────
        ws.row_dimensions[row-1].height=6
        sec(ws,row,1,"One-Way ANOVA — Overall Satisfaction Across Survey-Response-Month Cohorts",span=8,bg=C_LBLUE); row+=1
        hdr(ws,row,1,"Cohort (Response Month)",bg=C_BLUE,align="left")
        hdr(ws,row,2,"n",bg=C_BLUE); hdr(ws,row,3,"Mean",bg=C_BLUE); hdr(ws,row,4,"SD",bg=C_BLUE)
        ws.row_dimensions[row].height=20; row+=1
        for ri,g in enumerate(anova_group_stats):
            bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,row,1,g["label"],align="left",bg=bg)
            dcell(ws,row,2,g["n"],bg=bg); dcell(ws,row,3,g["mean"],fmt="0.00",bg=bg); dcell(ws,row,4,g["sd"],fmt="0.00",bg=bg)
            row+=1
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=8)
        sig_a = anova_p is not None and anova_p<0.05
        summ = ws.cell(row=row,column=1,
            value=(f"F({len(anova_group_stats)-1}, {sum(g['n'] for g in anova_group_stats)-len(anova_group_stats)}) = "
                   f"{anova_f}, p = {anova_p}, η² = {anova_eta_sq}  —  "
                   + ("statistically significant difference between cohorts (p<0.05)." if sig_a
                      else "no statistically significant difference between cohorts (p≥0.05).")))
        summ.font=_f(True,11,C_NAVY if sig_a else C_DKGREY); summ.fill=_fl(C_LBLUE); summ.alignment=_a("left")
        row+=2

        # ── t-test ────────────────────────────────────────────
        ws.row_dimensions[row-1].height=6
        sec(ws,row,1,"Independent-Samples t-Test — Satisfaction: Advanced-Feature Users vs. Non-Users",span=8,bg=C_LBLUE); row+=1
        hdr(ws,row,1,"Group",bg=C_BLUE,align="left")
        hdr(ws,row,2,"n",bg=C_BLUE); hdr(ws,row,3,"Mean",bg=C_BLUE); hdr(ws,row,4,"SD",bg=C_BLUE)
        ws.row_dimensions[row].height=20; row+=1
        for ri,(key,lbl) in enumerate([("advanced","Used ≥1 Advanced-tier App"),("non_advanced","No Advanced-tier Usage")]):
            bg=C_GREY if ri%2==0 else C_WHITE; g=ttest_groups[key]
            dcell(ws,row,1,lbl,align="left",bg=bg)
            dcell(ws,row,2,g["n"],bg=bg)
            dcell(ws,row,3,g["mean"] if g["mean"] is not None else "N/A",fmt="0.00" if g["mean"] is not None else None,bg=bg)
            dcell(ws,row,4,g["sd"] if g["sd"] is not None else "N/A",fmt="0.00" if g["sd"] is not None else None,bg=bg)
            row+=1
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=8)
        sig_t = ttest_p is not None and ttest_p<0.05
        summt = ws.cell(row=row,column=1,
            value=(f"t = {ttest_t}, p = {ttest_p}, Cohen's d = {cohens_d}  —  "
                   + ("statistically significant difference in satisfaction (p<0.05)." if sig_t
                      else "no statistically significant difference in satisfaction (p≥0.05).")))
        summt.font=_f(True,11,C_NAVY if sig_t else C_DKGREY); summt.fill=_fl(C_LBLUE); summt.alignment=_a("left")
        row+=2

        # ── Dept ANOVA ────────────────────────────────────────
        ws.row_dimensions[row-1].height=6
        sec(ws,row,1,"One-Way ANOVA — Overall Satisfaction Across Departments",span=8,bg=C_LBLUE); row+=1
        hdr(ws,row,1,"Department",bg=C_BLUE,align="left")
        hdr(ws,row,2,"n",bg=C_BLUE); hdr(ws,row,3,"Mean",bg=C_BLUE); hdr(ws,row,4,"SD",bg=C_BLUE)
        ws.row_dimensions[row].height=20; row+=1
        for ri,g in enumerate(dept_anova_group_stats):
            bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,row,1,g["label"],align="left",bg=bg)
            dcell(ws,row,2,g["n"],bg=bg); dcell(ws,row,3,g["mean"],fmt="0.00",bg=bg); dcell(ws,row,4,g["sd"],fmt="0.00",bg=bg)
            row+=1
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=8)
        sig_da = dept_anova_p is not None and dept_anova_p<0.05
        summ_da = ws.cell(row=row,column=1,
            value=(f"F({len(dept_anova_group_stats)-1}, "
                   f"{sum(g['n'] for g in dept_anova_group_stats)-len(dept_anova_group_stats)}) = "
                   f"{dept_anova_f}, p = {dept_anova_p}, η² = {dept_anova_eta_sq}  —  "
                   + ("statistically significant difference across departments (p<0.05)." if sig_da
                      else "no statistically significant difference across departments (p≥0.05).")))
        summ_da.font=_f(True,11,C_NAVY if sig_da else C_DKGREY); summ_da.fill=_fl(C_LBLUE); summ_da.alignment=_a("left")
        row+=2

        # ── Dept t-test ───────────────────────────────────────
        ws.row_dimensions[row-1].height=6
        _tech_names_str = ", ".join(tech_dept_list) if tech_dept_list else "None matched"
        sec(ws,row,1,
            f"Independent-Samples t-Test — Satisfaction: IT/Technology Departments vs. Others",
            span=8,bg=C_LBLUE); row+=1
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=8)
        tech_note = ws.cell(row=row,column=1,
            value=f"IT/Technology group includes: {_tech_names_str}")
        tech_note.font=_f(False,9,C_DKGREY); tech_note.alignment=_a("left",True)
        ws.row_dimensions[row].height=14; row+=1
        hdr(ws,row,1,"Group",bg=C_BLUE,align="left")
        hdr(ws,row,2,"n",bg=C_BLUE); hdr(ws,row,3,"Mean",bg=C_BLUE); hdr(ws,row,4,"SD",bg=C_BLUE)
        ws.row_dimensions[row].height=20; row+=1
        for ri,(key,lbl) in enumerate([("tech","IT/Technology Departments"),("non_tech","All Other Departments")]):
            bg=C_GREY if ri%2==0 else C_WHITE; g=dept_ttest_groups[key]
            dcell(ws,row,1,lbl,align="left",bg=bg)
            dcell(ws,row,2,g["n"],bg=bg)
            dcell(ws,row,3,g["mean"] if g["mean"] is not None else "N/A",fmt="0.00" if g["mean"] is not None else None,bg=bg)
            dcell(ws,row,4,g["sd"]   if g["sd"]   is not None else "N/A",fmt="0.00" if g["sd"]   is not None else None,bg=bg)
            row+=1
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=8)
        sig_dt = dept_ttest_p is not None and dept_ttest_p<0.05
        summ_dt = ws.cell(row=row,column=1,
            value=(f"t = {dept_ttest_t}, p = {dept_ttest_p}, Cohen's d = {dept_cohens_d}  —  "
                   + ("statistically significant difference in satisfaction (p<0.05)." if sig_dt
                      else "no statistically significant difference in satisfaction (p≥0.05).")))
        summ_dt.font=_f(True,11,C_NAVY if sig_dt else C_DKGREY); summ_dt.fill=_fl(C_LBLUE); summ_dt.alignment=_a("left")
        row+=2

        # ── Usage ANOVA (literacy score by dept) ─────────────
        ws.row_dimensions[row-1].height=6
        sec(ws,row,1,"One-Way ANOVA — AI Literacy Score Across Departments (Usage Data)",span=8,bg=C_LBLUE); row+=1
        hdr(ws,row,1,"Department",bg=C_BLUE,align="left")
        hdr(ws,row,2,"n (users)",bg=C_BLUE); hdr(ws,row,3,"Mean Score",bg=C_BLUE); hdr(ws,row,4,"SD",bg=C_BLUE)
        ws.row_dimensions[row].height=20; row+=1
        for ri,g in enumerate(usage_anova_group_stats):
            bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,row,1,g["label"],align="left",bg=bg)
            dcell(ws,row,2,g["n"],bg=bg); dcell(ws,row,3,g["mean"],fmt="0.00",bg=bg); dcell(ws,row,4,g["sd"],fmt="0.00",bg=bg)
            row+=1
        ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=8)
        sig_ua = usage_anova_p is not None and usage_anova_p<0.05
        summ_ua = ws.cell(row=row,column=1,
            value=(f"F({len(usage_anova_group_stats)-1}, "
                   f"{sum(g['n'] for g in usage_anova_group_stats)-len(usage_anova_group_stats)}) = "
                   f"{usage_anova_f}, p = {usage_anova_p}, η² = {usage_anova_eta_sq}  —  "
                   + ("statistically significant difference in AI Literacy Score across departments (p<0.05)." if sig_ua
                      else "no statistically significant difference in AI Literacy Score across departments (p≥0.05).")))
        summ_ua.font=_f(True,11,C_NAVY if sig_ua else C_DKGREY); summ_ua.fill=_fl(C_LBLUE); summ_ua.alignment=_a("left")

        ws.column_dimensions["A"].width=44
        for c in range(2,7): ws.column_dimensions[get_column_letter(c)].width=14

    sheet_statistics(wb)
    print("  ✓ EDA & Statistics")

    # ─────────────────────────────────────────────────────────
    # SHEET 7: NLP THEMES Q5
    # ─────────────────────────────────────────────────────────
    def sheet_nlp_themes(wb, q_col, q_clean, q_info, theme_cols, title, sheet_name, q_num):
        ws=wb.create_sheet(sheet_name)
        ws.sheet_view.showGridLines=False; ws.freeze_panes="A5"
        sec(ws,1,1,f"{title} — NLP Theme Analysis",span=10)
        ws.row_dimensions[2].height=6
        n_resp=survey_df[q_clean].astype(bool).sum()
        ws.merge_cells("A3:J3")
        info_cell=ws.cell(row=3,column=1,
            value=f"Q{q_num} open responses analysed: {n_resp} meaningful responses clustered into {len(q_info)} themes using TF-IDF + K-Means NLP.")
        info_cell.font=_f(False,10,C_DKGREY); info_cell.alignment=_a("left"); ws.row_dimensions[3].height=16

        # Theme overview
        sec(ws,4,1,"Theme Overview",span=5,bg="E2EFDA")
        hdr(ws,5,1,"Theme",bg=C_NAVY,align="left"); hdr(ws,5,2,"Responses",bg=C_NAVY)
        hdr(ws,5,3,"Share",bg=C_NAVY); hdr(ws,5,4,"Top Keywords",bg=C_NAVY,align="left")
        ws.row_dimensions[5].height=24
        total=sum(v["count"] for v in q_info.values())
        sorted_themes=sorted(q_info.items(),key=lambda x:-x[1]["count"])
        for ri,(ci,info) in enumerate(sorted_themes):
            r=ri+6; colour=theme_cols[ci%len(theme_cols)]; bg=C_GREY if ri%2==0 else C_WHITE
            c1=dcell(ws,r,1,info["label"],align="left",bold=True)
            c1.fill=_fl(colour); c1.font=_f(True,10,C_WHITE)
            dcell(ws,r,2,info["count"],bg=bg)
            dcell(ws,r,3,info["count"]/total,fmt="0.0%",bg=bg)
            dcell(ws,r,4,", ".join(info["terms"][:5]),align="left",sz=9,bg=bg)
            ws.row_dimensions[r].height=20

        # Pie chart
        n_t=len(q_info)
        pc=PieChart(); pc.title="Theme Distribution"; pc.style=10; pc.height=12; pc.width=16
        pc.add_data(Reference(ws,min_col=2,min_row=5,max_row=5+n_t),titles_from_data=True)
        pc.set_categories(Reference(ws,min_col=1,min_row=6,max_row=5+n_t))
        ws.add_chart(pc,"F4")

        # Sample responses
        samp_start=6+n_t+2
        sec(ws,samp_start,1,"Sample Responses per Theme",span=10)
        ws.row_dimensions[samp_start].height=22
        r=samp_start+1
        for ci,info in sorted_themes:
            colour=theme_cols[ci%len(theme_cols)]
            ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=10)
            th=ws.cell(row=r,column=1,value=f"  {info['label']}  ({info['count']} responses)")
            th.font=_f(True,10,C_WHITE); th.fill=_fl(colour)
            th.alignment=_a("left"); ws.row_dimensions[r].height=20; r+=1
            mask=survey_df[q_col]==info["label"]
            samps=[s for s in survey_df.loc[mask,q_clean].dropna() if s][:6]
            for s in samps:
                ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=10)
                c2=ws.cell(row=r,column=1,value=f"  • {s.capitalize()}")
                c2.font=_f(False,9); c2.alignment=_a("left",True)
                c2.border=_THIN; c2.fill=_fl(C_GREY if r%2==0 else C_WHITE)
                ws.row_dimensions[r].height=26; r+=1
            r+=1
        ws.column_dimensions["A"].width=32
        for c in range(2,11): ws.column_dimensions[get_column_letter(c)].width=14

    sheet_nlp_themes(wb,"Q5_Theme","Q5_clean",q5_info,THEME_C_Q5,
                     "Q5: What Did You Learn?","📚 Q5 Themes (Learned)",5)
    print("  ✓ Q5 NLP Themes")
    sheet_nlp_themes(wb,"Q6_Theme","Q6_clean",q6_info,THEME_C_Q6,
                     "Q6: Learner Suggestions","💡 Q6 Themes (Suggestions)",6)
    print("  ✓ Q6 NLP Themes")

    # ─────────────────────────────────────────────────────────
    # SHEET 8: KEYWORDS
    # ─────────────────────────────────────────────────────────
    def sheet_keywords(wb):
        ws=wb.create_sheet("🔑 Keywords")
        ws.sheet_view.showGridLines=False
        for qi,(kws,title,bg_col) in enumerate([
            (kw_q5,"Q5: What Did You Learn? — Top Keywords",C_BLUE),
            (kw_q6,"Q6: Suggestions — Top Keywords",C_ORANGE)
        ]):
            start=1 if qi==0 else 38
            sec(ws,start,1,title,span=4,bg=C_LBLUE)
            hdr(ws,start+1,1,"Keyword / Phrase",bg=C_NAVY,align="left")
            hdr(ws,start+1,2,"TF-IDF",bg=C_NAVY)
            hdr(ws,start+1,3,"Mentions",bg=C_NAVY)
            hdr(ws,start+1,4,"Relevance",bg=C_NAVY,align="left")
            docs=[s for s in (survey_df["Q5_clean"] if qi==0 else survey_df["Q6_clean"]) if s]
            max_s=kws[0][1] if kws else 1
            for ri,(kw,score) in enumerate(kws):
                r=start+2+ri; bg=C_GREY if ri%2==0 else C_WHITE
                mentions=sum(1 for d in docs if kw in d)
                bar="█"*int(score/max_s*25)
                dcell(ws,r,1,kw,align="left",bold=True,bg=bg)
                dcell(ws,r,2,round(score,2),bg=bg)
                dcell(ws,r,3,mentions,bg=bg)
                intensity=int(score/max_s*200)
                hex_c=(f"{255-intensity:02X}{255-intensity:02X}FF" if qi==0
                       else f"FF{255-intensity:02X}{255-intensity:02X}")
                dcell(ws,r,4,bar,align="left",sz=9,bg=hex_c)
        for c,w in zip([1,2,3,4],[30,12,12,30]):
            ws.column_dimensions[get_column_letter(c)].width=w

    sheet_keywords(wb)
    print("  ✓ Keywords")

    # ─────────────────────────────────────────────────────────
    # SHEET 9: USER UTILISATION
    # ─────────────────────────────────────────────────────────
    def sheet_user_util(wb):
        ws=wb.create_sheet("👥 User Utilisation")
        ws.sheet_view.showGridLines=False; ws.freeze_panes="A4"
        sec(ws,1,1,"Individual User Utilisation — Sessions per Month",span=10)
        ws.row_dimensions[2].height=6
        uid_dept = dict(zip(user_stats["UserId"], user_stats["Department"]))
        present=[m for m in months_sorted if m in user_pivot.columns]
        hdrs=["User ID","Department"]+present+["Total","Months Active"]
        for c,h in enumerate(hdrs,1):
            bg=C_NAVY if h in ["Total","Months Active","Department"] else C_BLUE
            hdr(ws,3,c,h,bg=bg)
        ws.row_dimensions[3].height=28
        active_fill=_fl(C_LBLUE)
        cols_iter=["UserId"]+present+["Total","MonthsActive"]
        for ri,vals in enumerate(user_pivot[cols_iter].itertuples(index=False,name=None)):
            r=ri+4; bg=C_GREY if ri%2==0 else C_WHITE
            uid=vals[0]; mv=vals[1:1+len(present)]; tot=vals[-2]; ma=vals[-1]
            dcell(ws,r,1,uid,align="left",bg=bg)
            dcell(ws,r,2,uid_dept.get(uid,"Unknown"),align="left",bg=bg)
            for ci,v in enumerate(mv,3):
                v=int(v) if pd.notna(v) else 0
                c2=dcell(ws,r,ci,v if v>0 else None,fmt="#,##0",bg=bg)
                if v>0: c2.fill=active_fill
            dcell(ws,r,len(present)+3,int(tot),fmt="#,##0",bold=True,bg=C_LBLUE)
            dcell(ws,r,len(present)+4,int(ma),bg=bg)
        ws.column_dimensions["A"].width=34
        ws.column_dimensions["B"].width=28
        for c in range(3,len(present)+5): ws.column_dimensions[get_column_letter(c)].width=14

    sheet_user_util(wb)
    print("  ✓ User Utilisation")

    # ─────────────────────────────────────────────────────────
    # SHEET 10: DEPARTMENT USAGE BREAKDOWN
    # ─────────────────────────────────────────────────────────
    def sheet_dept_breakdown(wb):
        ws=wb.create_sheet("🏢 Department Breakdown")
        ws.sheet_view.showGridLines=False; ws.freeze_panes="A7"

        # ── Title ──────────────────────────────────────────────
        sec(ws,1,1,"Department Usage Breakdown — AI Literacy & Copilot Adoption by Department",span=8)
        ws.row_dimensions[2].height=6

        # ── From / To dropdowns (row 3) ─────────────────────────
        ws.row_dimensions[3].height=24
        ws.cell(row=3,column=2,value="From Month:").font=_f(True,10)
        ws.cell(row=3,column=3,value=months_sorted[0]).fill=_fl(C_YELLOW)
        ws.cell(row=3,column=3).font=_f(True,11); ws.cell(row=3,column=3).alignment=_a()
        ws.cell(row=3,column=3).border=_THIN
        ws.cell(row=3,column=5,value="To Month:").font=_f(True,10)
        ws.cell(row=3,column=6,value=months_sorted[-1]).fill=_fl(C_YELLOW)
        ws.cell(row=3,column=6).font=_f(True,11); ws.cell(row=3,column=6).alignment=_a()
        ws.cell(row=3,column=6).border=_THIN
        dv_from=DataValidation(type="list",formula1=f"={m_list}",allow_blank=False)
        dv_to  =DataValidation(type="list",formula1=f"={m_list}",allow_blank=False)
        ws.add_data_validation(dv_from); dv_from.add(ws.cell(row=3,column=3))
        ws.add_data_validation(dv_to);   dv_to.add(ws.cell(row=3,column=6))

        # ── Criteria helpers (row 4, hidden) ────────────────────
        ws.row_dimensions[4].height=0
        ws["C4"]=f"=VLOOKUP($C$3,{m_lookup},2,FALSE)"
        ws["F4"]=f"=VLOOKUP($F$3,{m_lookup},2,FALSE)"
        ws["N4"]="=2^$F$4-2^($C$4-1)"
        for cell in [ws["C4"],ws["F4"],ws["N4"]]:
            cell.font=_f(False,8,"AAAAAA"); cell.alignment=_a()

        ws.row_dimensions[5].height=6

        # ── Column headers (row 6) ───────────────────────────────
        hdrs=["Department","Users","Total Sessions","Avg Sessions/User","Avg Literacy Score","Adv. Usage %"]
        for c,h in enumerate(hdrs,1): hdr(ws,6,c,h,bg=C_NAVY)
        ws.row_dimensions[6].height=26

        # ── Determine dept row order from Python (all-time sessions, desc) ──
        known = user_stats[user_stats["Department"] != "Unknown"].copy()
        dept_order = (known.groupby("Department")["TotalSessions"]
                          .sum().sort_values(ascending=False).index.tolist())
        n_d = len(dept_order)

        # ── Formula rows (one per department, starting at row 7) ─
        for di, dept_name in enumerate(dept_order):
            r = 7 + di
            bg = C_GREY if di % 2 == 0 else C_WHITE

            # Department name — static string (anchors the formulas)
            dc = ws.cell(row=r, column=1, value=dept_name)
            dc.font=_f(True,10,C_NAVY); dc.fill=_fl(bg)
            dc.alignment=_a("left"); dc.border=_THIN

            # Users (BITAND-filtered active users in dept for selected range)
            f_users = (f'=SUMPRODUCT((_xlfn.BITAND({ud_mask},$N$4)>0)'
                       f'*({ud_dept}=$A${r}))')
            cu = ws.cell(row=r, column=2, value=f_users)
            cu.font=_f(False,10); cu.fill=_fl(bg); cu.alignment=_a(); cu.border=_THIN
            cu.number_format="#,##0"

            # Total Sessions (SUMIFS by dept + month range)
            f_sess = (f'=IFERROR(SUMIFS({agg_sess},{agg_dept},$A${r},'
                      f'{agg_midx},">="&$C$4,{agg_midx},"<="&$F$4),0)')
            cs = ws.cell(row=r, column=3, value=f_sess)
            cs.font=_f(False,10); cs.fill=_fl(bg); cs.alignment=_a(); cs.border=_THIN
            cs.number_format="#,##0"

            # Avg Sessions/User
            f_avg_sess = f'=IFERROR($C${r}/$B${r},0)'
            ca = ws.cell(row=r, column=4, value=f_avg_sess)
            ca.font=_f(False,10); ca.fill=_fl(bg); ca.alignment=_a(); ca.border=_THIN
            ca.number_format="0.0"

            # Avg Literacy Score (BITAND-filtered weighted average)
            f_lit = (f'=IFERROR(SUMPRODUCT((_xlfn.BITAND({ud_mask},$N$4)>0)'
                     f'*({ud_dept}=$A${r})*{ud_score})'
                     f'/SUMPRODUCT((_xlfn.BITAND({ud_mask},$N$4)>0)'
                     f'*({ud_dept}=$A${r})),0)')
            cl = ws.cell(row=r, column=5, value=f_lit)
            cl.font=_f(True,10); cl.fill=_fl(bg); cl.alignment=_a(); cl.border=_THIN
            cl.number_format="0.0"

            # Adv. Usage % (Advanced sessions / total sessions in dept+range)
            f_adv = (f'=IFERROR(SUMIFS({agg_sess},{agg_dept},$A${r},'
                     f'{agg_midx},">="&$C$4,{agg_midx},"<="&$F$4,'
                     f'{agg_tier},"Advanced")/$C${r},0)')
            cv = ws.cell(row=r, column=6, value=f_adv)
            cv.font=_f(False,10); cv.fill=_fl(bg); cv.alignment=_a(); cv.border=_THIN
            cv.number_format="0.0%"

        for c,w in enumerate([34,10,14,16,18,14],1):
            ws.column_dimensions[get_column_letter(c)].width=w

        # ── Bar chart: Avg Literacy Score by Department ──────────
        # Chart references the formula cells in col E (rows 7..7+n_d-1), so it
        # reflects the currently selected date range after recalc.
        data_row_start = 7
        data_row_end   = 7 + n_d - 1
        bc=BarChart(); bc.type="bar"
        bc.title="Avg AI Literacy Score by Department"; bc.style=10
        bc.height=max(14, n_d*0.5); bc.width=24
        bc.add_data(Reference(ws,min_col=5,min_row=data_row_start-1,max_row=data_row_end),
                    titles_from_data=True)
        bc.set_categories(Reference(ws,min_col=1,min_row=data_row_start,max_row=data_row_end))
        _color_bars(bc.series[0])
        bc.x_axis.title="Avg Literacy Score (0–100)"; bc.y_axis.title="Department"
        _show_axes(bc)
        ws.add_chart(bc,"H7")

    sheet_dept_breakdown(wb)
    print("  ✓ Department Breakdown")

    # ─────────────────────────────────────────────────────────
    # SHEET 12: WEEKLY TREND
    # ─────────────────────────────────────────────────────────
    def sheet_weekly(wb):
        ws=wb.create_sheet("📅 Weekly Trend")
        ws.sheet_view.showGridLines=False; ws.freeze_panes="A4"
        sec(ws,1,1,"Weekly Activity Trend",span=5)
        ws.row_dimensions[2].height=6
        for ci,h in enumerate(["Week Start","Month","Sessions","Active Users"],1):
            hdr(ws,3,ci,h,bg=C_BLUE)
        ws.row_dimensions[3].height=24
        for ri,row in weekly.iterrows():
            r=ri+4; bg=C_GREY if ri%2==0 else C_WHITE
            dcell(ws,r,1,row["WeekStart"],align="left",bg=bg)
            dcell(ws,r,2,row["MonthYear"],bg=bg)
            dcell(ws,r,3,int(row["Sessions"]),fmt="#,##0",bg=bg)
            dcell(ws,r,4,int(row["ActiveUsers"]),fmt="#,##0",bg=bg)
        for c,w in enumerate([16,16,14,14],1): ws.column_dimensions[get_column_letter(c)].width=w
        n=len(weekly)
        lc=LineChart(); lc.title="Weekly Sessions & Active Users"; lc.style=10
        lc.height=14; lc.width=24
        lc.add_data(Reference(ws,min_col=3,min_row=3,max_row=3+n),titles_from_data=True)
        lc.add_data(Reference(ws,min_col=4,min_row=3,max_row=3+n),titles_from_data=True)
        lc.set_categories(Reference(ws,min_col=1,min_row=4,max_row=3+n))
        lc.series[0].graphicalProperties.line.solidFill=C_BLUE; lc.series[0].graphicalProperties.line.width=25000
        lc.series[1].graphicalProperties.line.solidFill=C_ORANGE; lc.series[1].graphicalProperties.line.width=25000
        lc.x_axis.title="Week"; lc.y_axis.title="Count"
        _show_axes(lc)
        ws.add_chart(lc,"F4")

    sheet_weekly(wb)
    print("  ✓ Weekly Trend")

    # ─────────────────────────────────────────────────────────
    # SHEET 13: RAW DATA
    # ─────────────────────────────────────────────────────────
    def sheet_raw(wb):
        ws=wb.create_sheet("🗄️ Raw Usage Data")
        ws.sheet_view.showGridLines=False; ws.freeze_panes="A2"
        cols=["CreationDate","UserId","AppHost","AppTier","Agency","Month","Year"]
        df=util[cols].copy()
        df["CreationDate"]=df["CreationDate"].dt.strftime("%Y-%m-%d %H:%M:%S")
        for ci,h in enumerate(cols,1): hdr(ws,1,ci,h,bg=C_NAVY)
        ws.row_dimensions[1].height=22
        for ri,row in enumerate(df.itertuples(index=False,name=None),start=2):
            for ci,v in enumerate(row,1): ws.cell(row=ri,column=ci,value=v)
        widths={"CreationDate":20,"UserId":34,"AppHost":20,"AppTier":12,"Agency":10,"Month":12,"Year":8}
        for ci,col in enumerate(cols,1): ws.column_dimensions[get_column_letter(ci)].width=widths.get(col,14)
        last_col=get_column_letter(len(cols)); last_row=len(df)+1
        if last_row>1:
            tbl=Table(displayName="RawUsage",ref=f"A1:{last_col}{last_row}")
            tbl.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True)
            ws.add_table(tbl)

    sheet_raw(wb)
    print("  ✓ Raw Usage Data")

    # ─────────────────────────────────────────────────────────
    # SHEET 14: SENTIMENT ANALYSIS (VADER + TextBlob)
    # ─────────────────────────────────────────────────────────
    def sheet_sentiment(wb):
        ws = wb.create_sheet("💬 Sentiment Analysis")
        ws.sheet_view.showGridLines = False

        # ── Banner ───────────────────────────────────────────
        sec(ws, 1, 1,
            "Sentiment Analysis — VADER & TextBlob on Open-Ended Survey Responses",
            span=12, bg=C_NAVY, color=C_WHITE)
        ws.merge_cells("A2:L3")
        note = ws.cell(row=2, column=1,
            value=("VADER (Valence Aware Dictionary and sEntiment Reasoner) provides compound/pos/neu/neg scores. "
                   "TextBlob provides polarity (−1 to +1) and subjectivity (0=objective, 1=subjective). "
                   "Sentiment label: Positive ≥ 0.05 compound, Negative ≤ −0.05, otherwise Neutral."))
        note.font = _f(False, 9, C_DKGREY)
        note.alignment = _a("left", True)
        ws.row_dimensions[2].height = 28

        # ── Aggregate KPI tiles ───────────────────────────────
        ws.row_dimensions[4].height = 6
        sec(ws, 5, 1, "Aggregate Sentiment — Q5: What Did You Learn?", span=12, bg=C_LBLUE)
        agg5_tiles = [
            ("Responses\nAnalysed",   sent_agg_q5["n"],              "#,##0", C_BLUE),
            ("Positive\nResponses %", sent_agg_q5["pos_pct"],        "0.0\"%\"", C_GREEN),
            ("Neutral\nResponses %",  sent_agg_q5["neu_pct"],        "0.0\"%\"", C_ORANGE),
            ("Negative\nResponses %", sent_agg_q5["neg_pct"],        "0.0\"%\"", C_RED),
            ("Avg VADER\nCompound",   sent_agg_q5["avg_compound"],   "0.0000", C_PURPLE),
            ("Avg TextBlob\nPolarity",sent_agg_q5["avg_polarity"],   "0.0000", C_TEAL),
        ]
        for i, (lbl, val, fmt, col) in enumerate(agg5_tiles):
            c = 1 + i * 2
            tile(ws, 6, c, lbl, val, col, span_r=3, span_c=2)
            ws.cell(row=7, column=c).number_format = fmt
        for rr in range(6, 10): ws.row_dimensions[rr].height = 18

        ws.row_dimensions[10].height = 6
        sec(ws, 11, 1, "Aggregate Sentiment — Q6: Learner Suggestions", span=12, bg=C_LBLUE)
        agg6_tiles = [
            ("Responses\nAnalysed",   sent_agg_q6["n"],              "#,##0", C_BLUE),
            ("Positive\nResponses %", sent_agg_q6["pos_pct"],        "0.0\"%\"", C_GREEN),
            ("Neutral\nResponses %",  sent_agg_q6["neu_pct"],        "0.0\"%\"", C_ORANGE),
            ("Negative\nResponses %", sent_agg_q6["neg_pct"],        "0.0\"%\"", C_RED),
            ("Avg VADER\nCompound",   sent_agg_q6["avg_compound"],   "0.0000", C_PURPLE),
            ("Avg TextBlob\nPolarity",sent_agg_q6["avg_polarity"],   "0.0000", C_TEAL),
        ]
        for i, (lbl, val, fmt, col) in enumerate(agg6_tiles):
            c = 1 + i * 2
            tile(ws, 12, c, lbl, val, col, span_r=3, span_c=2)
            ws.cell(row=13, column=c).number_format = fmt
        for rr in range(12, 16): ws.row_dimensions[rr].height = 18

        # ── Sentiment breakdown bar charts ────────────────────
        ws.row_dimensions[16].height = 6
        sec(ws, 17, 1, "Sentiment Distribution Charts", span=12, bg=C_LBLUE)

        chart_data_row = 18
        # Write chart source data (hidden-style, small table at col 14+)
        for ci, lbl in enumerate(["Label", "Q5 Count", "Q6 Count"], 14):
            ws.cell(row=chart_data_row, column=ci, value=lbl).font = _f(True, 9)
        for ri, label in enumerate(["Positive", "Neutral", "Negative"], 1):
            q5_cnt = int((survey_df["Q5_Sentiment"] == label).sum())
            q6_cnt = int((survey_df["Q6_Sentiment"] == label).sum())
            ws.cell(row=chart_data_row + ri, column=14, value=label)
            ws.cell(row=chart_data_row + ri, column=15, value=q5_cnt)
            ws.cell(row=chart_data_row + ri, column=16, value=q6_cnt)

        chart_q5 = BarChart()
        chart_q5.type = "col"
        chart_q5.title = "Q5 Sentiment Distribution"
        chart_q5.style = 10; chart_q5.height = 12; chart_q5.width = 16
        chart_q5.add_data(
            Reference(ws, min_col=15, max_col=15,
                      min_row=chart_data_row, max_row=chart_data_row + 3),
            titles_from_data=True)
        chart_q5.set_categories(
            Reference(ws, min_col=14,
                      min_row=chart_data_row + 1, max_row=chart_data_row + 3))
        _color_bars(chart_q5.series[0], palette=[C_GREEN, C_ORANGE, C_RED])
        chart_q5.x_axis.title = "Sentiment"; chart_q5.y_axis.title = "Response Count"
        _show_axes(chart_q5)
        ws.add_chart(chart_q5, "B18")

        chart_q6 = BarChart()
        chart_q6.type = "col"
        chart_q6.title = "Q6 Sentiment Distribution"
        chart_q6.style = 10; chart_q6.height = 12; chart_q6.width = 16
        chart_q6.add_data(
            Reference(ws, min_col=16, max_col=16,
                      min_row=chart_data_row, max_row=chart_data_row + 3),
            titles_from_data=True)
        chart_q6.set_categories(
            Reference(ws, min_col=14,
                      min_row=chart_data_row + 1, max_row=chart_data_row + 3))
        _color_bars(chart_q6.series[0], palette=[C_GREEN, C_ORANGE, C_RED])
        chart_q6.x_axis.title = "Sentiment"; chart_q6.y_axis.title = "Response Count"
        _show_axes(chart_q6)
        ws.add_chart(chart_q6, "F18")

        # ── Per-response detail table ─────────────────────────
        # Charts are ~24 rows tall (height=12 units); start at row 18 → end ~row 42.
        # Keep detail_start at 46 to ensure charts don't overlap the table.
        detail_start = 46
        ws.row_dimensions[detail_start - 1].height = 6
        sec(ws, detail_start, 1,
            "Per-Response Sentiment Detail (Q5 & Q6)", span=12, bg=C_LBLUE)

        SENT_COLOUR = {"Positive": C_GREEN, "Neutral": C_ORANGE,
                       "Negative": C_RED,   "No Response": C_DKGREY}

        hdrs_detail = [
            "Resp #", "Q5 Response (cleaned)",
            "Q5 VADER Compound", "Q5 TB Polarity", "Q5 TB Subjectivity", "Q5 Sentiment",
            "Q6 Response (cleaned)",
            "Q6 VADER Compound", "Q6 TB Polarity", "Q6 TB Subjectivity", "Q6 Sentiment",
        ]
        for ci, h in enumerate(hdrs_detail, 1):
            hdr(ws, detail_start + 1, ci, h, bg=C_NAVY)
        ws.row_dimensions[detail_start + 1].height = 28

        for ri, row in survey_df.iterrows():
            r = detail_start + 2 + ri
            bg = C_GREY if ri % 2 == 0 else C_WHITE

            dcell(ws, r, 1,  ri + 1, bg=bg)
            dcell(ws, r, 2,  row["Q5_clean"] or "—", align="left", bg=bg, wrap=True, sz=9)
            for ci, key in [(3, "Q5_VADER_Compound"), (4, "Q5_TB_Polarity"),
                            (5, "Q5_TB_Subjectivity")]:
                v = row[key]
                c2 = dcell(ws, r, ci, v, fmt="0.0000", bg=bg)
                if pd.notna(v):
                    c2.font = _f(False, 10,
                                 C_GREEN if v > 0 else (C_RED if v < 0 else "000000"))
            s5 = row["Q5_Sentiment"]
            sc5 = dcell(ws, r, 6, s5, bold=True, bg=SENT_COLOUR.get(s5, C_GREY))
            sc5.font = _f(True, 10, C_WHITE if s5 != "No Response" else C_DKGREY)

            dcell(ws, r, 7,  row["Q6_clean"] or "—", align="left", bg=bg, wrap=True, sz=9)
            for ci, key in [(8, "Q6_VADER_Compound"), (9, "Q6_TB_Polarity"),
                            (10, "Q6_TB_Subjectivity")]:
                v = row[key]
                c2 = dcell(ws, r, ci, v, fmt="0.0000", bg=bg)
                if pd.notna(v):
                    c2.font = _f(False, 10,
                                 C_GREEN if v > 0 else (C_RED if v < 0 else "000000"))
            s6 = row["Q6_Sentiment"]
            sc6 = dcell(ws, r, 11, s6, bold=True, bg=SENT_COLOUR.get(s6, C_GREY))
            sc6.font = _f(True, 10, C_WHITE if s6 != "No Response" else C_DKGREY)
            ws.row_dimensions[r].height = 30

        # Column widths
        widths = [6, 40, 18, 16, 18, 14, 40, 18, 16, 18, 14]
        for ci, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.freeze_panes = None

    sheet_sentiment(wb)
    print("  ✓ Sentiment Analysis")

    # ─────────────────────────────────────────────────────────
    # SHEET 15: SURVEY RAW DATA
    # ─────────────────────────────────────────────────────────
    def sheet_survey_raw(wb):
        ws=wb.create_sheet("🗄️ Survey Raw Data")
        ws.sheet_view.showGridLines=False; ws.freeze_panes="A2"
        out=pd.DataFrame({
            "Response ID":  survey_df.get("Response ID",""),
            "Timestamp":    survey_df.get("Timestamp",""),
            "Email":        survey_df.get("Email",""),
            "Q1 (Session)": survey_df.get("Q1_Rating",""),
            "Q2 (Engage)":  survey_df.get("Q2_Rating",""),
            "Q3 (Boundary)":survey_df.get("Q3_Rating",""),
            "Q4 (Support)": survey_df.get("Q4_Rating",""),
            "Avg Rating":   survey_df[RATING_COLS].apply(pd.to_numeric,errors="coerce").mean(axis=1).round(2),
            "Q5 Response":  survey_df["Q5_clean"],
            "Q5 Theme":     survey_df["Q5_Theme"],
            "Q6 Response":  survey_df["Q6_clean"],
            "Q6 Theme":     survey_df["Q6_Theme"],
        })
        cols=out.columns.tolist()
        bg_map={"Response ID":C_NAVY,"Timestamp":C_NAVY,"Email":C_NAVY,
                "Q1 (Session)":C_BLUE,"Q2 (Engage)":C_BLUE,"Q3 (Boundary)":C_BLUE,"Q4 (Support)":C_BLUE,
                "Avg Rating":C_GREEN,"Q5 Response":C_ORANGE,"Q5 Theme":C_ORANGE,
                "Q6 Response":C_PURPLE,"Q6 Theme":C_PURPLE}
        for ci,col in enumerate(cols,1): hdr(ws,1,ci,col,bg=bg_map.get(col,C_NAVY))
        ws.row_dimensions[1].height=26
        for ri,row in enumerate(out.itertuples(index=False,name=None),start=2):
            bg=C_GREY if ri%2==0 else C_WHITE
            for ci,v in enumerate(row,1):
                dcell(ws,ri,ci,v,bg=bg,align="left" if ci>3 else "center",wrap=(ci in [9,11]))
            avg=row[7]
            if pd.notna(avg):
                ws.cell(row=ri,column=8).font=_f(True,10,"375623" if avg>=4.5 else ("7F6000" if avg>=3.5 else C_RED))
            ws.row_dimensions[ri].height=15
        for ci,w in enumerate([24,20,28,12,12,16,14,12,36,26,36,26],1):
            ws.column_dimensions[get_column_letter(ci)].width=w
        last_col=get_column_letter(len(cols)); last_row=len(out)+1
        tbl=Table(displayName="SurveyRaw",ref=f"A1:{last_col}{last_row}")
        tbl.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True)
        ws.add_table(tbl)

    sheet_survey_raw(wb)
    print("  ✓ Survey Raw Data")

    # ── Save & done ──────────────────────────────────────────
    wb.save(output_path)
    print()
    print("=" * 60)
    print(f"  SUCCESS: Report saved →")
    print(f"  {output_path}")
    print("=" * 60)
    sys.exit(0)

except Exception as e:
    import traceback
    msg=f"ERROR: {str(e)}\n{traceback.format_exc()}"
    print(msg, file=sys.stderr)
    sys.exit(1)









