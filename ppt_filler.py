"""
ppt_filler.py - fills a client PowerPoint template from an Analysis object.

Two mechanisms, both deterministic (no AI involved in matching or numbers):
  1. TABLES: a row whose key cell holds a WBS code / activity ID that exists in the XER is
     filled column-by-column, using the column headers to decide which metric goes where.
  2. PLACEHOLDERS: {{CODE|metric}}, {{CPI}}, {{DATA_DATE}}, {{SCURVE}}, {{AI_SUMMARY}} ...

Anything that cannot be matched exactly is left untouched and reported in the log.
"""
from __future__ import annotations

import copy
import io
import re

import pandas as pd
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.shapes.group import GroupShape
from pptx.text.text import _Paragraph
from pptx.util import Emu

import xer_engine as xe

PH = re.compile(r"\{\{\s*([^{}]+?)\s*\}\}")
PLACEHOLDER_VALUES = {"", "-", "\u2013", "\u2014", "tbd", "xx", "xxx", "n/a", "na", "?", "...", "0", "0%", "0.0%"}
NARRATIVE_TOKENS = {"AI_SUMMARY": "summary", "AI_DELAYS": "delays", "AI_RECOMMENDATIONS": "recommendations"}
FIG_W, FIG_H = 10, 4.8

# (normalised header fragment, metric). ORDER MATTERS: the first fragment found in a header wins.
ALIASES = [
    ("variancelatefinish", "late_finish_var"), ("latefinishvariance", "late_finish_var"),
    ("lfvariance", "late_finish_var"), ("variancelf", "late_finish_var"),
    ("latefinish", "late_finish"),
    ("plannedstart", "bl_start"), ("baselinestart", "bl_start"), ("blstart", "bl_start"), ("targetstart", "bl_start"),
    ("plannedfinish", "bl_finish"), ("baselinefinish", "bl_finish"), ("blfinish", "bl_finish"),
    ("targetfinish", "bl_finish"), ("plannedend", "bl_finish"),
    ("plannedvalue", "pv"), ("earnedvalue", "ev"), ("actualcost", "ac"),
    ("plannedprogress", "planned_pct"), ("planned%", "planned_pct"), ("plan%", "planned_pct"),
    ("baseline%", "planned_pct"), ("planned", "planned_pct"),
    ("physical", "progress_pct"), ("actualprogress", "progress_pct"), ("actual%", "progress_pct"),
    ("progress", "progress_pct"), ("%complete", "progress_pct"), ("complete%", "progress_pct"),
    ("percentcomplete", "progress_pct"),
    ("startvariance", "start_var"),
    ("variance", "finish_var"), ("delay", "finish_var"), ("slippage", "finish_var"),
    ("actualstart", "start"), ("start", "start"),
    ("actualfinish", "finish"), ("forecastfinish", "finish"), ("finish", "finish"), ("enddate", "finish"),
    ("spi", "spi"), ("cpi", "cpi"), ("float", "float_days"), ("status", "status"),
    ("activityname", "name"), ("description", "name"), ("wbsname", "name"), ("name", "name"),
    ("budget", "bac"), ("bac", "bac"),
]


def norm_header(s: str) -> str:
    return re.sub(r"[^a-z0-9%]", "", str(s).lower())


def header_to_metric(text: str, extra=()):
    h = norm_header(text)
    if not h:
        return None
    for frag, key in list(extra) + ALIASES:
        if frag in h:
            return key
    return None


def parse_extra_aliases(text: str, log: list) -> list:
    out = []
    for line in (text or "").splitlines():
        if "=" not in line:
            continue
        left, right = line.rsplit("=", 1)
        key = right.strip().lower()
        if key in xe.METRICS:
            out.append((norm_header(left), key))
        else:
            log.append(dict(slide="-", where="settings", item=line.strip(), code="", matched="",
                            status="warn", detail=f"Unknown metric '{right.strip()}'. Valid: {', '.join(xe.METRICS)}"))
    return out


# --------------------------------------------------------------------------
# helpers to walk the presentation
# --------------------------------------------------------------------------
def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if isinstance(sh, GroupShape):
            yield from iter_shapes(sh.shapes)


def iter_text_frames(slide):
    for sh in iter_shapes(slide.shapes):
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            yield sh.text_frame
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    yield cell.text_frame


def _set_par_text(par, text: str):
    runs = par.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        return
    end = par._p.find(qn("a:endParaRPr"))
    run = par.add_run()
    run.text = text
    if end is not None:  # keep the font size/colour the empty cell was formatted with
        rpr = copy.deepcopy(end)
        rpr.tag = qn("a:rPr")
        old = run._r.find(qn("a:rPr"))
        if old is not None:
            run._r.remove(old)
        run._r.insert(0, rpr)


def set_cell_text(cell, text: str):
    paras = cell.text_frame.paragraphs
    for p in paras[1:]:
        p._p.getparent().remove(p._p)
    _set_par_text(paras[0], text)


def set_multiline(tf, lines: list[str]):
    p0 = tf.paragraphs[0]
    template = copy.deepcopy(p0._p)
    for p in tf.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    _set_par_text(p0, lines[0])
    prev = p0._p
    for line in lines[1:]:
        new = copy.deepcopy(template)
        prev.addnext(new)
        _set_par_text(_Paragraph(new, p0._parent), line)
        prev = new


# --------------------------------------------------------------------------
# 1. tables
# --------------------------------------------------------------------------
def _fill_tables(slide, si, an, overwrite, extra, log):
    for shape in iter_shapes(slide.shapes):
        if not (getattr(shape, "has_table", False) and shape.has_table):
            continue
        rows = list(shape.table.rows)
        best = (0, 0, {})
        for ri in range(min(3, len(rows))):
            mp = {}
            for ci, c in enumerate(rows[ri].cells):
                if c.is_spanned:
                    continue
                key = header_to_metric(c.text, extra)
                if key:
                    mp[ci] = key
            if len(mp) > best[0]:
                best = (len(mp), ri, mp)
        if best[0] == 0:
            continue
        _, hri, mp = best
        hdr = [c.text for c in rows[hri].cells]
        for ri in range(hri + 1, len(rows)):
            cells = list(rows[ri].cells)
            texts = [c.text.strip() for c in cells]
            if not any(texts[:4]):
                continue
            rec, key_ci, kind, how = None, None, None, "not found in the XER"
            for ci in range(min(4, len(cells))):
                if mp.get(ci, "name") != "name" or not texts[ci] or cells[ci].is_spanned:
                    continue
                hl = hdr[ci].lower() if ci < len(hdr) else ""
                prefer = "task" if ("activity" in hl or "task" in hl) else "wbs"
                kind, r, how = an.lookup(texts[ci], prefer)
                if r is not None:
                    rec, key_ci = r, ci
                    break
            first = next((t for t in texts[:4] if t), "")
            if rec is None:
                log.append(dict(slide=si, where="table", item=first, code="", matched="", status="warn",
                                detail=f"Row left unchanged - {how}"))
                continue
            filled = []
            for ci, key in mp.items():
                if ci == key_ci or ci >= len(cells) or cells[ci].is_spanned:
                    continue
                cur = texts[ci]
                if key == "name":
                    if cur:
                        continue
                elif cur and not overwrite and cur.lower() not in PLACEHOLDER_VALUES:
                    continue
                val = xe.fmt_metric(key, rec.get(key))
                set_cell_text(cells[ci], val)
                filled.append(f"{xe.METRICS[key]} = {val}")
            log.append(dict(slide=si, where="table", item=texts[key_ci], code=rec["code"],
                            matched=f"{kind.upper()} via {how}", status="ok" if filled else "skip",
                            detail="; ".join(filled) if filled else "Nothing to fill (cells already hold values)"))


# --------------------------------------------------------------------------
# 2. placeholders
# --------------------------------------------------------------------------
def _resolve(token: str, an, gtok, narr):
    """Returns (value|None, note, code)."""
    t = token.strip()
    if "|" in t:
        code, metric = [x.strip() for x in t.split("|", 1)]
        key = metric.lower() if metric.lower() in xe.METRICS else header_to_metric(metric)
        if not key:
            return None, f"unknown metric '{metric}'", code
        kind, rec, how = an.lookup(code, "wbs")
        if rec is None:
            return None, how, code
        return xe.fmt_metric(key, rec.get(key)), f"{kind.upper()} via {how}", rec["code"]
    u = t.upper()
    if u in gtok:
        return gtok[u], "project value", ""
    if u in NARRATIVE_TOKENS:
        txt = (narr or {}).get(NARRATIVE_TOKENS[u], "").strip()
        return (" ".join(txt.splitlines()) if txt else None), ("AI narrative" if txt else "narrative not generated"), ""
    return None, "unknown placeholder", ""


def _fill_placeholders(slide, si, an, gtok, narr, log):
    for tf in iter_text_frames(slide):
        full = tf.text.strip()
        m = PH.fullmatch(full)
        if m and m.group(1).strip().upper() in NARRATIVE_TOKENS:
            txt = (narr or {}).get(NARRATIVE_TOKENS[m.group(1).strip().upper()], "").strip()
            if txt:
                set_multiline(tf, [ln for ln in txt.splitlines() if ln.strip()])
                log.append(dict(slide=si, where="placeholder", item=full, code="", matched="AI narrative",
                                status="ok", detail="Filled from the reviewed narrative"))
            else:
                log.append(dict(slide=si, where="placeholder", item=full, code="", matched="", status="warn",
                                detail="Narrative not generated - placeholder left in place"))
            continue
        for p in tf.paragraphs:
            runs = p.runs
            txt = "".join(r.text for r in runs)
            if "{{" not in txt or not runs:
                continue

            def repl(mm):
                token = mm.group(1)
                if token.strip().upper() == "SCURVE":
                    return mm.group(0)
                val, note, code = _resolve(token, an, gtok, narr)
                if val is None:
                    log.append(dict(slide=si, where="placeholder", item=mm.group(0), code=code, matched="",
                                    status="warn", detail=f"Left unchanged - {note}"))
                    return mm.group(0)
                log.append(dict(slide=si, where="placeholder", item=mm.group(0), code=code, matched=note,
                                status="ok", detail=f"= {val}" if len(val) < 80 else "Filled"))
                return val

            new = PH.sub(repl, txt)
            if new != txt:
                runs[0].text = new
                for r in runs[1:]:
                    r._r.getparent().remove(r._r)


# --------------------------------------------------------------------------
# 3. S-curve picture
# --------------------------------------------------------------------------
def scurve_png(curves: pd.DataFrame, dd: pd.Timestamp, title: str) -> bytes:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.dates as mdates
    import matplotlib.pyplot as plt

    fig, ax = plt.subplots(figsize=(FIG_W, FIG_H), dpi=200)
    ax.plot(curves["week_ending"], curves["planned_pct"], color="#1F4E79", lw=2.6, label="Baseline S-curve (planned)")
    ax.plot(curves["week_ending"], curves["earned_pct"], color="#E8590C", lw=2.6, label="Actual S-curve (earned)")
    ax.plot(curves["week_ending"], curves["cost_pct"], color="#64748B", lw=1.6, ls=":", label="Actual cost")
    ax.axvline(dd.normalize(), color="#0F2A43", ls="--", lw=1.2)
    ax.annotate(f"Data date {dd:%d-%b-%y}", (dd.normalize(), 102), ha="right", va="bottom", fontsize=8, color="#0F2A43")
    ax.set_ylim(0, 108)
    ax.set_ylabel("Cumulative % of baseline budget")
    ax.yaxis.set_major_formatter(lambda v, _: f"{v:.0f}%")
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b-%y"))
    ax.grid(alpha=0.25)
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.set_title(title, fontsize=11, loc="left", color="#0F2A43")
    ax.legend(loc="upper left", frameon=False, fontsize=8)
    buf = io.BytesIO()
    fig.tight_layout()
    fig.savefig(buf, format="png")
    plt.close(fig)
    return buf.getvalue()


def _insert_chart(slide, si, png, log):
    targets = [sh for sh in slide.shapes
               if getattr(sh, "has_text_frame", False) and sh.has_text_frame
               and "{{SCURVE}}" in re.sub(r"\s", "", sh.text_frame.text).upper()]
    for sh in targets:
        if png is None:
            continue
        left, top, w, h = sh.left, sh.top, sh.width, sh.height
        ratio = FIG_W / FIG_H
        nw, nh = (int(h * ratio), h) if w / h > ratio else (w, int(w / ratio))
        slide.shapes.add_picture(io.BytesIO(png), Emu(left + (w - nw) // 2), Emu(top + (h - nh) // 2), Emu(nw), Emu(nh))
        sh._element.getparent().remove(sh._element)
        log.append(dict(slide=si, where="chart", item="{{SCURVE}}", code="", matched="Baseline vs actual S-curve",
                        status="ok", detail="Weekly cost-based S-curve inserted"))


# --------------------------------------------------------------------------
def fill_presentation(pptx_bytes: bytes, an, narrative=None, overwrite=False, extra_aliases="", png=None):
    prs = Presentation(io.BytesIO(pptx_bytes))
    log: list[dict] = []
    extra = parse_extra_aliases(extra_aliases, log)
    gtok = an.global_tokens()
    for si, slide in enumerate(prs.slides, 1):
        _insert_chart(slide, si, png, log)
        _fill_tables(slide, si, an, overwrite, extra, log)
        _fill_placeholders(slide, si, an, gtok, narrative, log)
    out = io.BytesIO()
    prs.save(out)
    return out.getvalue(), log
