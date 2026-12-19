"""
xer_engine.py - deterministic XER parsing and schedule analytics.

Every number that ends up in the PowerPoint comes from this module.
The AI model never calculates or supplies schedule data.
"""
from __future__ import annotations

import re
from collections import Counter

import numpy as np
import pandas as pd

# --------------------------------------------------------------------------
# Metric registry (key -> label). Used by the PPT filler and the UI.
# --------------------------------------------------------------------------
METRICS = {
    "start": "Start (actual / forecast)",
    "finish": "Finish (actual / forecast)",
    "bl_start": "Baseline start",
    "bl_finish": "Baseline finish",
    "late_finish": "Late finish",
    "finish_var": "Finish variance (days)",
    "start_var": "Start variance (days)",
    "late_finish_var": "Late finish variance (days)",
    "planned_pct": "Planned progress %",
    "progress_pct": "Physical / actual progress %",
    "spi": "SPI",
    "cpi": "CPI",
    "float_days": "Total float (days)",
    "status": "Status",
    "name": "Name / description",
    "bac": "Budget at completion",
    "pv": "Planned value",
    "ev": "Earned value",
    "ac": "Actual cost",
}
DATE_KEYS = {"start", "finish", "bl_start", "bl_finish", "late_finish"}
PCT_KEYS = {"planned_pct", "progress_pct"}
DAY_KEYS = {"finish_var", "start_var", "late_finish_var", "float_days"}
MONEY_KEYS = {"bac", "pv", "ev", "ac"}
RATIO_KEYS = {"spi", "cpi"}

DATE_COLS = [
    "target_start_date", "target_end_date", "early_start_date", "early_end_date",
    "late_start_date", "late_end_date", "act_start_date", "act_end_date",
]
_DATE_FMT = "%d-%b-%y"


def set_date_format(fmt: str) -> None:
    global _DATE_FMT
    _DATE_FMT = fmt


def fmt_metric(key: str, v) -> str:
    """Format a raw value for display. Missing data is always 'N/A', never guessed."""
    try:
        if v is None or pd.isna(v):
            return "N/A"
    except (TypeError, ValueError):
        pass
    if key in DATE_KEYS:
        return pd.Timestamp(v).strftime(_DATE_FMT)
    if key in PCT_KEYS:
        return f"{float(v):.1f}%"
    if key in DAY_KEYS:
        return f"{int(round(float(v)))}"
    if key in RATIO_KEYS:
        return f"{float(v):.2f}"
    if key in MONEY_KEYS:
        return f"{float(v):,.0f}"
    return str(v)


def norm(s) -> str:
    return re.sub(r"\s+", "", str(s)).upper()


# --------------------------------------------------------------------------
# XER parsing
# --------------------------------------------------------------------------
def parse_xer(raw: bytes) -> dict[str, pd.DataFrame]:
    text = None
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    tables: dict[str, pd.DataFrame] = {}
    name, cols, rows = None, None, []

    def flush():
        if name and cols is not None:
            tables[name] = pd.DataFrame(rows, columns=cols)

    for line in text.splitlines():
        if not line:
            continue
        tag, _, rest = line.partition("\t")
        if tag == "%T":
            flush()
            name, cols, rows = rest.strip(), None, []
        elif tag == "%F":
            cols = [c.strip() for c in rest.split("\t")]
        elif tag == "%R" and cols is not None:
            vals = rest.split("\t")
            n = len(cols)
            if len(vals) < n:
                vals += [""] * (n - len(vals))
            rows.append(vals[:n])
    flush()
    if "TASK" not in tables or "PROJECT" not in tables:
        raise ValueError("This file does not look like a Primavera P6 XER (PROJECT / TASK tables not found).")
    return tables


def _dt(s: pd.Series) -> pd.Series:
    return pd.to_datetime(s.replace("", np.nan), errors="coerce")


def _num(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s.replace("", np.nan), errors="coerce")


def _col(df: pd.DataFrame, name: str) -> pd.Series:
    return _num(df[name]) if name in df else pd.Series(np.nan, index=df.index)


def list_projects(t) -> pd.DataFrame:
    p = t["PROJECT"][["proj_id", "proj_short_name"]].copy()
    names = {}
    if "PROJWBS" in t and "proj_node_flag" in t["PROJWBS"]:
        root = t["PROJWBS"]
        root = root[root["proj_node_flag"] == "Y"]
        names = dict(zip(root["proj_id"], root["wbs_name"]))
    p["label"] = [f"{s} - {names[i]}" if i in names else s for i, s in zip(p.proj_id, p.proj_short_name)]
    return p


def get_data_date(t, pid):
    """Data date of the update = PROJECT.last_recalc_date (fallback: sum_data_date)."""
    p = t["PROJECT"]
    r = p[p["proj_id"] == pid]
    if r.empty:
        return pd.NaT
    r = r.iloc[0]
    for c in ("last_recalc_date", "sum_data_date"):
        if c in p.columns:
            d = pd.to_datetime(r[c], errors="coerce")
            if pd.notna(d):
                return d
    return pd.NaT


def project_name(t, pid) -> str:
    if "PROJWBS" in t and "proj_node_flag" in t["PROJWBS"]:
        w = t["PROJWBS"]
        w = w[(w["proj_id"] == pid) & (w["proj_node_flag"] == "Y")]
        if not w.empty:
            return str(w.iloc[0]["wbs_name"])
    p = t["PROJECT"]
    return str(p[p["proj_id"] == pid].iloc[0]["proj_short_name"])


# --------------------------------------------------------------------------
# WBS and task tables
# --------------------------------------------------------------------------
def _natural(code: str):
    return [int(x) if x.isdigit() else x.lower() for x in re.split(r"(\d+)", code)]


def build_wbs(t, pid) -> pd.DataFrame:
    w = t["PROJWBS"]
    w = w[w["proj_id"] == pid].copy()
    for c in ("wbs_short_name", "wbs_name", "parent_wbs_id", "proj_node_flag"):
        if c not in w:
            w[c] = ""
    w = w.set_index("wbs_id", drop=False)
    root = set(w.index[w["proj_node_flag"] == "Y"])
    rows = []
    for wid in w.index:
        if wid in root:
            continue
        chain, cur, seen = [], wid, set()
        while cur and cur in w.index and cur not in seen:
            seen.add(cur)
            if cur not in root:
                chain.append(cur)
            cur = w.at[cur, "parent_wbs_id"]
        chain = chain[::-1]
        rows.append(dict(
            wbs_id=wid, short=w.at[wid, "wbs_short_name"], name=w.at[wid, "wbs_name"],
            chain=chain, code=".".join(w.at[c, "wbs_short_name"] for c in chain), level=len(chain),
        ))
    df = pd.DataFrame(rows, columns=["wbs_id", "short", "name", "chain", "code", "level"])
    return df.iloc[sorted(range(len(df)), key=lambda i: _natural(df.at[df.index[i], "code"]))].reset_index(drop=True)


_TASK_NEEDED = ["task_id", "proj_id", "wbs_id", "task_code", "task_name", "status_code", "task_type",
                "complete_pct_type", "phys_complete_pct", "target_drtn_hr_cnt", "remain_drtn_hr_cnt"] + DATE_COLS


def build_tasks(t, pid) -> pd.DataFrame:
    tk = t["TASK"]
    tk = tk[tk["proj_id"] == pid].copy()
    for c in _TASK_NEEDED:
        if c not in tk:
            tk[c] = ""
    tk = tk[tk["task_type"] != "TT_WBS"]  # WBS-summary tasks would double count
    for c in DATE_COLS:
        tk[c] = _dt(tk[c])
    for c in ("phys_complete_pct", "target_drtn_hr_cnt", "remain_drtn_hr_cnt"):
        tk[c] = _num(tk[c])

    # ---- cost: resource assignments + project expenses ----
    parts = []
    if "TASKRSRC" in t:
        r = t["TASKRSRC"]
        if "proj_id" in r:
            r = r[r["proj_id"] == pid]
        parts.append(pd.DataFrame({
            "task_id": r["task_id"], "bac": _col(r, "target_cost"),
            "ac": _col(r, "act_reg_cost").fillna(0) + _col(r, "act_ot_cost").fillna(0),
            "remain": _col(r, "remain_cost"),
        }))
    if "PROJCOST" in t:
        r = t["PROJCOST"]
        if "proj_id" in r:
            r = r[r["proj_id"] == pid]
        parts.append(pd.DataFrame({
            "task_id": r["task_id"], "bac": _col(r, "target_cost"),
            "ac": _col(r, "act_cost"), "remain": _col(r, "remain_cost"),
        }))
    if parts:
        g = pd.concat(parts).fillna(0).groupby("task_id", as_index=False).sum()
        tk = tk.merge(g, on="task_id", how="left")
    for c in ("bac", "ac", "remain"):
        tk[c] = tk[c].fillna(0.0) if c in tk else 0.0

    # ---- performance % complete, honouring each activity's % complete type ----
    dur = (1 - tk["remain_drtn_hr_cnt"] / tk["target_drtn_hr_cnt"].replace(0, np.nan)) * 100
    units = tk["ac"] / (tk["ac"] + tk["remain"]).replace(0, np.nan) * 100
    typ = tk["complete_pct_type"]
    pct = pd.Series(np.where(typ == "CP_Phys", tk["phys_complete_pct"],
                             np.where(typ == "CP_Units", units, dur)), index=tk.index)
    pct = pct.fillna(0).clip(0, 100)
    pct[tk["status_code"] == "TK_Complete"] = 100.0
    pct[tk["status_code"] == "TK_NotStart"] = 0.0
    tk["progress_pct"] = pct

    tk["code"] = tk["task_code"]
    tk["name"] = tk["task_name"]
    tk["status"] = tk["status_code"].map(
        {"TK_NotStart": "Not Started", "TK_Active": "In Progress", "TK_Complete": "Completed"}
    ).fillna(tk["status_code"])
    tk["start"] = tk["act_start_date"].fillna(tk["early_start_date"])
    tk["finish"] = tk["act_end_date"].fillna(tk["early_end_date"])
    tk["late_finish"] = tk["late_end_date"]
    tk["is_complete"] = tk["status_code"] == "TK_Complete"
    return tk.reset_index(drop=True)


def _cost_basis(tk: pd.DataFrame, label: str, warnings: list) -> None:
    """If nothing is cost loaded, fall back to duration weighting (and say so)."""
    if tk["bac"].sum() <= 0:
        tk["bac"] = tk["target_drtn_hr_cnt"].fillna(0)
        warnings.append(f"{label}: no cost found in the XER (TASKRSRC/PROJCOST). "
                        "Curves and CPI/SPI fall back to duration weighting - load costs in P6 for cost-based tracking.")


# --------------------------------------------------------------------------
# Calculations
# --------------------------------------------------------------------------
def _days(a: pd.Series, b: pd.Series) -> pd.Series:
    return (pd.to_datetime(a).dt.normalize() - pd.to_datetime(b).dt.normalize()).dt.days


def planned_fraction(s: pd.Series, e: pd.Series, cut: pd.Timestamp) -> pd.Series:
    """Linear (calendar-day) planned fraction complete through `cut`."""
    s, e = pd.to_datetime(s).dt.normalize(), pd.to_datetime(e).dt.normalize()
    d = ((e - s).dt.days + 1).clip(lower=1)
    el = ((cut - s).dt.days + 1).clip(lower=0)
    return (np.minimum(el, d) / d).where(s.notna() & e.notna())


def derive(df: pd.DataFrame, sign: int) -> pd.DataFrame:
    df["finish_var"] = df["delay_days"] * sign
    df["start_var"] = _days(df["start"], df["bl_start"]) * sign
    df["late_finish_var"] = _days(df["late_finish"], df["bl_lf"]) * sign
    df["spi"] = df["ev"] / df["pv"].where(df["pv"] > 0)
    df["cpi"] = df["ev"] / df["ac"].where(df["ac"] > 0)
    return df


def _cumulative(s, e, amt, origin, n) -> np.ndarray:
    s, e = pd.to_datetime(s), pd.to_datetime(e)
    ok = s.notna() & e.notna() & (amt.fillna(0) != 0)
    if not ok.any():
        return np.zeros(n + 1)
    si = (s[ok].dt.normalize() - origin).dt.days.to_numpy()
    ei = (e[ok].dt.normalize() - origin).dt.days.to_numpy()
    ei = np.maximum(ei, si)
    si, ei = np.clip(si, 0, n), np.clip(ei, 0, n)
    a = amt[ok].to_numpy(float)
    d = ei - si + 1
    rate = np.zeros(n + 2)
    np.add.at(rate, si, a / d)
    np.add.at(rate, ei + 1, -a / d)
    return np.cumsum(np.cumsum(rate)[: n + 1])


def weekly_curves(upd, bl, dd, cut, week_end_wd=None) -> pd.DataFrame:
    starts = pd.concat([bl["bl_start"], upd["start"]]).dropna()
    origin = starts.min().normalize()
    end = max(bl["bl_finish"].max(), upd["finish"].max(), cut).normalize()
    n = (end - origin).days
    pv = _cumulative(bl["bl_start"], bl["bl_finish"], bl["bl_bac"], origin, n)
    total = pv[-1] if pv[-1] > 0 else np.nan

    active = (upd["ev"] > 0) | (upd["ac"] > 0)
    a_start = upd["act_start_date"].fillna(upd["early_start_date"])
    a_start = a_start.where(a_start <= cut, cut)
    a_end = upd["act_end_date"].fillna(cut)
    ev = _cumulative(a_start, a_end, upd["ev"].where(active, 0), origin, n)
    ac = _cumulative(a_start, a_end, upd["ac"].where(active, 0), origin, n)

    wd = dd.weekday() if week_end_wd is None else week_end_wd
    first = origin + pd.Timedelta(days=(wd - origin.weekday()) % 7)
    dates = list(pd.date_range(first, end + pd.Timedelta(days=6), freq="7D"))
    idx_cut = int(np.clip((cut - origin).days, 0, n))
    ddn = dd.normalize()
    rows = [dict(week_ending=origin - pd.Timedelta(days=1), planned_pct=0.0, earned_pct=0.0, cost_pct=0.0)]
    for d in dates:
        i = int(np.clip((d - origin).days, 0, n))
        past = d < ddn
        rows.append(dict(week_ending=d, planned_pct=pv[i] / total * 100,
                         earned_pct=ev[i] / total * 100 if past else np.nan,
                         cost_pct=ac[i] / total * 100 if past else np.nan))
    rows.append(dict(week_ending=ddn, planned_pct=pv[idx_cut] / total * 100,
                     earned_pct=ev[idx_cut] / total * 100, cost_pct=ac[idx_cut] / total * 100))
    cv = pd.DataFrame(rows).drop_duplicates("week_ending", keep="last").sort_values("week_ending")
    cv["week_no"] = ((cv["week_ending"] - origin).dt.days // 7 + 1).clip(lower=0)
    return cv.reset_index(drop=True)


# --------------------------------------------------------------------------
# Analysis object
# --------------------------------------------------------------------------
class Analysis:
    def __init__(self, **kw):
        self.__dict__.update(kw)
        self._build_indexes()

    # ---- code lookup: exact matches only, never fuzzy ----
    def _build_indexes(self):
        self.tasks_by_code = self.tasks.drop_duplicates("code").set_index("code", drop=False)
        self.task_idx = {norm(c): c for c in self.tasks_by_code.index}
        w, wa = self.wbs, self.wbs_all
        self.wbs_code_idx = {norm(c): i for i, c in zip(w.index, w["code"]) if c}
        sc = Counter(norm(s) for s in wa["short"])
        self.wbs_short_idx = {norm(s): i for i, s in zip(w.index, w["short"]) if s and sc[norm(s)] == 1}
        self.ambiguous = {}
        for s, c in zip(wa["short"], wa["code"]):
            if s and sc[norm(s)] > 1:
                self.ambiguous.setdefault(norm(s), []).append(c)
        nc = Counter(norm(s) for s in wa["name"])
        self.wbs_name_idx = {norm(s): i for i, s in zip(w.index, w["name"]) if s and nc[norm(s)] == 1}

    @staticmethod
    def candidates(text: str) -> list[str]:
        t = str(text).strip()
        if not t:
            return []
        out = [t]
        seg = re.split(r"\s+[-\u2013\u2014:|]\s+|\s{2,}|\n", t)[0].strip()
        out.append(seg)
        tok = t.split()[0].strip(".,;:()")
        if any(ch.isdigit() for ch in tok):
            out.append(tok)
        return list(dict.fromkeys(c.strip(".,;:") for c in out if c))

    def lookup(self, text: str, prefer: str = "wbs"):
        """Returns (kind, record, how). kind in task / wbs / ambiguous / None."""
        amb = None
        for cand in self.candidates(text):
            k = norm(cand)
            order = ("task", "wbs") if prefer == "task" else ("wbs", "task")
            for kind in order:
                if kind == "task" and k in self.task_idx:
                    return "task", self.tasks_by_code.loc[self.task_idx[k]], "activity ID"
                if kind == "wbs":
                    if k in self.wbs_code_idx:
                        return "wbs", self.wbs.loc[self.wbs_code_idx[k]], "WBS code"
                    if k in self.wbs_short_idx:
                        return "wbs", self.wbs.loc[self.wbs_short_idx[k]], "WBS short code"
                    if k in self.ambiguous:
                        amb = (cand, self.ambiguous[k])
            if k in self.wbs_name_idx:
                return "wbs", self.wbs.loc[self.wbs_name_idx[k]], "exact WBS name"
        if amb:
            ex = ", ".join(amb[1][:3])
            return "ambiguous", None, f"'{amb[0]}' exists {len(amb[1])}x in the WBS ({ex}...). Use the full WBS code."
        return None, None, "not found in the XER"

    def global_tokens(self) -> dict[str, str]:
        k = self.kpis
        f = xe_fmt
        return {
            "DATA_DATE": f("finish", self.data_date.normalize()),
            "PROJECT": self.project_name,
            "CPI": f("cpi", k["cpi"]), "SPI": f("spi", k["spi"]),
            "PLANNED_PCT": f("planned_pct", k["planned_pct"]), "ACTUAL_PCT": f("progress_pct", k["actual_pct"]),
            "SV": f("ac", k["sv"]), "CV": f("ac", k["cv"]), "EAC": f("ac", k["eac"]),
            "BAC": f("bac", k["bac_cur"]), "EV": f("ev", k["ev"]), "PV": f("pv", k["pv"]), "AC": f("ac", k["ac"]),
            "FORECAST_FINISH": f("finish", k["finish"]), "BASELINE_FINISH": f("finish", k["bl_finish"]),
            "FINISH_VARIANCE": f("finish_var", k["finish_var"]),
        }


def xe_fmt(key, v):
    return fmt_metric(key, v)


def analyse(upd_t, upd_pid, bl_t=None, bl_pid=None, dd_override=None, sign=1, week_end_wd=None) -> Analysis:
    warnings: list[str] = []
    upd = build_tasks(upd_t, upd_pid)
    wbs = build_wbs(upd_t, upd_pid)
    if upd.empty:
        raise ValueError("The selected project has no activities.")

    if dd_override is not None:
        dd = pd.Timestamp(dd_override) + pd.Timedelta(hours=17)
        warnings.append("Data date manually overridden - planned values use the override date.")
    else:
        dd = get_data_date(upd_t, upd_pid)
        if pd.isna(dd):
            dd = pd.concat([upd["act_start_date"], upd["act_end_date"]]).max()
            warnings.append("No data date in the XER; using the latest actual date instead.")
    dd = pd.Timestamp(dd)
    # P6 data dates sit at the start of a day (e.g. 08:00): work is counted up to the day before.
    cut = dd.normalize() - pd.Timedelta(days=1) if dd.hour < 12 else dd.normalize()

    if bl_t is not None:
        b = build_tasks(bl_t, bl_pid)
    else:
        b = upd.copy()
        warnings.append("No baseline uploaded: the update file's own planned (target) dates and budgets are used as baseline.")
    _cost_basis(upd, "Update", warnings)
    _cost_basis(b, "Baseline", warnings)
    bl = pd.DataFrame({
        "code": b["code"], "bl_start": b["target_start_date"].fillna(b["early_start_date"]),
        "bl_finish": b["target_end_date"].fillna(b["early_end_date"]),
        "bl_lf": b["late_end_date"], "bl_bac": b["bac"],
    }).drop_duplicates("code")

    upd = upd.merge(bl, on="code", how="left")
    miss = int(upd["bl_start"].isna().sum())
    if miss:
        warnings.append(f"{miss} activities are not in the baseline (new scope) - no planned/variance values for them.")
    gone = len(set(bl["code"]) - set(upd["code"]))
    if gone:
        warnings.append(f"{gone} baseline activities no longer exist in the update (they still count in planned value).")
    upd["bl_bac"] = upd["bl_bac"].fillna(0)

    frac = planned_fraction(upd["bl_start"], upd["bl_finish"], cut)
    upd["planned_pct"] = frac * 100
    upd["pv"] = upd["bl_bac"] * frac.fillna(0)
    upd["ev"] = upd["bac"] * upd["progress_pct"] / 100
    upd["delay_days"] = _days(upd["finish"], upd["bl_finish"])
    upd["delayed"] = upd["delay_days"] > 0
    upd["float_days"] = _days(upd["late_finish"], upd["early_end_date"])
    upd = derive(upd, sign)
    cmap = dict(zip(wbs["wbs_id"], wbs["code"]))
    upd["wbs_code"] = upd["wbs_id"].map(cmap)

    # ---- WBS roll-up (every WBS node includes all of its descendants) ----
    chain = dict(zip(wbs["wbs_id"], wbs["chain"]))
    cols = ["code", "start", "finish", "bl_start", "bl_finish", "late_finish", "bl_lf", "bac", "bl_bac", "pv", "ev",
            "ac", "is_complete", "delayed", "float_days", "planned_pct", "progress_pct"]
    tmp = upd[cols].copy()
    tmp["anc"] = upd["wbs_id"].map(chain)
    tmp = tmp.explode("anc").dropna(subset=["anc"])
    g = tmp.groupby("anc").agg(
        start=("start", "min"), finish=("finish", "max"), bl_start=("bl_start", "min"), bl_finish=("bl_finish", "max"),
        late_finish=("late_finish", "max"), bl_lf=("bl_lf", "max"), bac=("bac", "sum"), bl_bac=("bl_bac", "sum"),
        pv=("pv", "sum"), ev=("ev", "sum"), ac=("ac", "sum"), n_acts=("code", "count"),
        n_complete=("is_complete", "sum"), n_delayed=("delayed", "sum"), float_days=("float_days", "min"),
        planned_mean=("planned_pct", "mean"), progress_mean=("progress_pct", "mean"),
    )
    g["planned_pct"] = np.where(g["bl_bac"] > 0, g["pv"] / g["bl_bac"].where(g["bl_bac"] > 0) * 100, g["planned_mean"])
    g["progress_pct"] = np.where(g["bac"] > 0, g["ev"] / g["bac"].where(g["bac"] > 0) * 100, g["progress_mean"])
    g["delay_days"] = _days(g["finish"], g["bl_finish"])
    g["status"] = np.select([g["n_complete"] == g["n_acts"], g["progress_pct"] > 0], ["Completed", "In Progress"], "Not Started")
    g = derive(g, sign)
    g = g.join(wbs.set_index("wbs_id")[["code", "short", "name", "level"]])
    g.index.name = "wbs_id"
    order = [i for i in wbs["wbs_id"] if i in g.index]
    g = g.loc[order]

    # ---- project KPIs ----
    pv, ev, ac = upd["pv"].sum(), upd["ev"].sum(), upd["ac"].sum()
    bl_total = bl["bl_bac"].sum()
    # planned value of baseline activities, including ones deleted from the update
    pv_all = (bl["bl_bac"] * planned_fraction(bl["bl_start"], bl["bl_finish"], cut).fillna(0)).sum()
    bac_cur = upd["bac"].sum()
    if bl_total > 0 and abs(bac_cur - bl_total) / bl_total > 0.01:
        warnings.append(f"Current budget ({bac_cur:,.0f}) differs from baseline budget ({bl_total:,.0f}); "
                        "% values are expressed against the baseline budget.")
    cpi = ev / ac if ac > 0 else np.nan
    spi = ev / pv_all if pv_all > 0 else np.nan
    finish, bl_finish = upd["finish"].max(), bl["bl_finish"].max()
    kpis = dict(
        bac_bl=bl_total, bac_cur=bac_cur, pv=pv_all, ev=ev, ac=ac,
        planned_pct=pv_all / bl_total * 100 if bl_total > 0 else np.nan,
        actual_pct=ev / bl_total * 100 if bl_total > 0 else np.nan,
        spi=spi, cpi=cpi, sv=ev - pv_all, cv=ev - ac,
        eac=bac_cur / cpi if cpi and cpi > 0 else np.nan,
        finish=finish, bl_finish=bl_finish,
        delay_days=(finish.normalize() - bl_finish.normalize()).days if pd.notna(finish) and pd.notna(bl_finish) else np.nan,
        n_tasks=len(upd), n_complete=int(upd["is_complete"].sum()),
        n_active=int((upd["status_code"] == "TK_Active").sum()), n_delayed=int(upd["delayed"].sum()),
    )
    kpis["finish_var"] = kpis["delay_days"] * sign if pd.notna(kpis["delay_days"]) else np.nan

    curves = weekly_curves(upd, bl, dd, cut, week_end_wd)
    return Analysis(project_name=project_name(upd_t, upd_pid), data_date=dd, cut=cut, kpis=kpis,
                    tasks=upd, wbs=g, wbs_all=wbs, curves=curves, warnings=warnings, sign=sign)
