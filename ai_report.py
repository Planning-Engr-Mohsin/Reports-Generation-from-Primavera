"""
ai_report.py - narrative text via Groq (free tier).

The model only WRITES words around facts that xer_engine already computed.
It never reads the XER and never supplies a number. Every figure in its answer is
checked against the facts it was given, and anything that does not match is flagged.
"""
from __future__ import annotations

import json
import re

import pandas as pd

import xer_engine as xe

MODELS = {
    "Llama 3.3 70B - best quality": "llama-3.3-70b-versatile",
    "Llama 3.1 8B - fastest, highest free limits": "llama-3.1-8b-instant",
    "GPT-OSS 20B": "openai/gpt-oss-20b",
}

SYSTEM = """You are a senior planning engineer writing the commentary for a weekly construction progress report.

STRICT RULES
1. Use ONLY the numbers, dates, codes and names in FACTS. Never calculate, estimate, round differently, or invent any figure.
2. Never invent causes of delay. Reasons may only come from PROJECT CONTEXT, and must be attributed to it ("per the project team").
   If no reason is given, describe the delay factually and say the cause was not provided.
3. Quote WBS codes and activity IDs exactly as given.
4. Recommendations must be practical schedule-recovery actions tied to the delayed items in FACTS. They must not contain new numbers.
5. Positive delay_days means late. SPI/CPI below 1.00 is behind schedule / over cost.
6. Be concise and professional, in the style of a monthly progress report.

Return ONLY a JSON object with exactly these keys, each a list of short bullet strings:
{"executive_summary": [3-5 bullets], "delay_analysis": [3-6 bullets], "recommendations": [3-5 bullets]}"""


def build_facts(an, focus_codes=(), top_n=10) -> dict:
    f = xe.fmt_metric
    k = an.kpis
    facts = {
        "project": an.project_name,
        "data_date": f("finish", an.data_date.normalize()),
        "kpis": {
            "planned_progress_pct": f("planned_pct", k["planned_pct"]), "actual_progress_pct": f("progress_pct", k["actual_pct"]),
            "SPI": f("spi", k["spi"]), "CPI": f("cpi", k["cpi"]),
            "planned_value": f("pv", k["pv"]), "earned_value": f("ev", k["ev"]), "actual_cost": f("ac", k["ac"]),
            "budget_at_completion": f("bac", k["bac_cur"]), "estimate_at_completion": f("bac", k["eac"]),
            "baseline_finish": f("finish", k["bl_finish"]), "forecast_finish": f("finish", k["finish"]),
            "project_delay_days": f("finish_var", k["delay_days"]),
            "activities_total": k["n_tasks"], "activities_completed": k["n_complete"],
            "activities_in_progress": k["n_active"], "activities_finishing_late": k["n_delayed"],
        },
    }

    def row(r, is_task):
        d = {"code": r["code"], "name": str(r["name"])[:60], "baseline_finish": f("finish", r["bl_finish"]),
             "forecast_finish": f("finish", r["finish"]), "delay_days": f("finish_var", r["delay_days"]),
             "planned_pct": f("planned_pct", r["planned_pct"]), "progress_pct": f("progress_pct", r["progress_pct"]),
             "SPI": f("spi", r["spi"]), "CPI": f("cpi", r["cpi"])}
        if is_task:
            d["total_float_days"] = f("float_days", r["float_days"])
        return d

    t = an.tasks[an.tasks["delay_days"] > 0].sort_values("delay_days", ascending=False).head(top_n)
    facts["most_delayed_activities"] = [row(r, True) for _, r in t.iterrows()]
    w = an.wbs[(an.wbs["level"] <= 2) & (an.wbs["delay_days"] > 0)].sort_values("delay_days", ascending=False).head(12)
    facts["most_delayed_wbs"] = [row(r, False) for _, r in w.iterrows()]
    focus = []
    for c in list(dict.fromkeys(focus_codes))[:15]:
        kind, rec, _ = an.lookup(c, "wbs")
        if rec is not None:
            focus.append(row(rec, kind == "task"))
    facts["items_requested_in_template"] = focus
    return facts


def generate(api_key: str, model: str, facts: dict, context: str) -> dict:
    from groq import Groq

    client = Groq(api_key=api_key)
    msgs = [{"role": "system", "content": SYSTEM},
            {"role": "user", "content": f"PROJECT CONTEXT (from the planner):\n{context or '(none provided)'}\n\n"
                                        f"FACTS (JSON):\n{json.dumps(facts, ensure_ascii=False)}"}]
    kw = dict(model=model, messages=msgs, temperature=0.1, max_tokens=1400)
    try:
        resp = client.chat.completions.create(response_format={"type": "json_object"}, **kw)
    except Exception as e:  # some models reject JSON mode
        if "response_format" in str(e).lower() or "json" in str(e).lower():
            resp = client.chat.completions.create(**kw)
        else:
            raise
    raw = resp.choices[0].message.content or ""
    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", raw, re.S)
        data = json.loads(m.group(0)) if m else {}

    def lines(key):
        v = data.get(key, [])
        v = v if isinstance(v, list) else [str(v)]
        return "\n".join("\u2022 " + str(x).lstrip("-\u2022* ").strip() for x in v if str(x).strip())

    return {"summary": lines("executive_summary"), "delays": lines("delay_analysis"),
            "recommendations": lines("recommendations")}


_DATE_RE = re.compile(r"\b\d{1,2}[-/ ](?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[-/ ,]*\d{2,4}\b|\b\d{1,2}/\d{1,2}/\d{2,4}\b|\b\d{4}-\d{2}-\d{2}\b", re.I)
_NUM_RE = re.compile(r"\d[\d,]*\.?\d*")


def _numbers(s: str) -> list[float]:
    out = []
    for m in _NUM_RE.findall(_DATE_RE.sub(" ", s)):
        try:
            out.append(float(m.replace(",", "").rstrip(".")))
        except ValueError:
            pass
    return out


def check_figures(narrative: dict, facts: dict, context: str) -> list[str]:
    """Returns figures in the narrative that appear nowhere in the facts or the planner's context."""
    allowed = set(_numbers(json.dumps(facts) + " " + (context or "")))
    codes = re.findall(r"[A-Za-z0-9][A-Za-z0-9.\-_]*", " ".join(
        str(v) for d in facts.get("most_delayed_activities", []) + facts.get("most_delayed_wbs", [])
        + facts.get("items_requested_in_template", []) for v in (d["code"],)))
    bad = []
    for text in narrative.values():
        t = text
        for c in sorted(set(codes), key=len, reverse=True):
            t = re.sub(r"(?<![\w.])" + re.escape(c) + r"(?![\w]|\.\d)", " ", t)
        t = re.sub(r"^\s*\u2022", "", t, flags=re.M)
        for n in _numbers(t):
            if not any(n in (a, round(a, 1), round(a, 2), float(round(a))) for a in allowed):
                bad.append(f"{n:g}")
    return sorted(set(bad))
