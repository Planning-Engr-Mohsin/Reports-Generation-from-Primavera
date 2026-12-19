# P6 Progress Reporter

Streamlit app that reads your weekly Primavera P6 **XER update** and **baseline XER**, then fills the client's **PowerPoint template** with exact schedule data. Stack: Streamlit + Groq (free tier) + GitHub + Streamlit Community Cloud. Nothing else.

## Deploy (about 10 minutes)
1. **GitHub**: create a new repository, then *Add file > Upload files* and drag in everything from this folder, including the `.streamlit` folder (`app.py`, `xer_engine.py`, `ppt_filler.py`, `ai_report.py`, `requirements.txt`, `.streamlit/config.toml`).
2. **Groq key**: create a free key at console.groq.com.
3. **Streamlit Cloud**: go to share.streamlit.io, sign in with GitHub, click *Create app*, pick the repo, main file `app.py`, then *Advanced settings > Secrets* and add:
   ```
   GROQ_API_KEY = "gsk_your_key_here"
   ```
4. Deploy. Every later change you push to GitHub redeploys automatically.

Run locally: `pip install -r requirements.txt` then `streamlit run app.py`.

## Weekly workflow
1. Update P6, export the XER (File > Export > XER). Upload it with the baseline XER.
2. Upload the client's PPT template.
3. (Optional) Open **Edit project context** and add background, known delay reasons and anything the report must cover.
4. *AI narrative* tab: generate, read, edit the text.
5. *PPT report* tab: fill, check the log, download.

## How data is matched (no guessing)
- **Data date** = `PROJECT.last_recalc_date` in the XER. All planned values are calculated as of that date. Because P6 data dates normally sit at 08:00, work is counted through the previous day.
- **Matching** is exact only: activity ID (`task_code`), WBS code (`wbs_short_name`), full WBS path (e.g. `1.2.3`) or a unique exact WBS name. If a short code exists more than once in the WBS, the app refuses to guess and asks for the full path.
- **Not found = not filled.** The cell stays as it is and appears in the fill log as "Not filled". Missing data shows `N/A`.
- Baseline is matched to the update by activity ID.
- The AI never touches numbers. It writes commentary from a fact sheet the engine builds, and every figure in its text is re-checked against that sheet.

## Preparing the template
**Tables**: put the WBS code or activity ID in one of the first four columns and use headers such as *Start, Finish, Planned Start, Planned Finish, Late Finish, Variance (Late Finish), Planned %, Physical %, SPI, CPI, Float, Status, Description*. Empty cells (or `-`, `TBD`, `XX`) are filled. Non-standard header? Add it under *Custom column names* in the sidebar, e.g. `Rev. Finish = finish`.

**Placeholders** (anywhere in text boxes or cells):
`{{1.2.3|finish}}`, `{{A1010|progress_pct}}`, `{{CPI}}`, `{{SPI}}`, `{{DATA_DATE}}`, `{{PROJECT}}`, `{{PLANNED_PCT}}`, `{{ACTUAL_PCT}}`, `{{FORECAST_FINISH}}`, `{{BASELINE_FINISH}}`, `{{FINISH_VARIANCE}}`, `{{SCURVE}}` (replaced by the chart, sized to the text box), `{{AI_SUMMARY}}`, `{{AI_DELAYS}}`, `{{AI_RECOMMENDATIONS}}`.
Metric names: `start, finish, bl_start, bl_finish, late_finish, finish_var, start_var, late_finish_var, planned_pct, progress_pct, spi, cpi, float_days, status, name, bac, pv, ev, ac`.

## Definitions (state these to your client if asked)
- **Progress %** follows each activity's own *% complete type* (physical, duration or units). WBS values are cost-weighted roll-ups.
- **EV** = budget x progress %. **PV** = baseline cost spread evenly over baseline dates. **SPI** = EV/PV, **CPI** = EV/AC, **EAC** = BAC/CPI.
- **Finish variance** = current finish - baseline finish (days). **Late finish variance** = current late finish - baseline late finish. Flip the sign in the sidebar if the client uses P6's convention.
- **Weekly S-curves**: planned and actual are spread in a straight line over calendar days. An XER holds only the current progress, not past weeks, so actual history is interpolated from each activity's actual start to the data date; the latest point (the data date) is exact. For exact history, keep each week's XER.

## Limits
- Free Groq models have per-minute token limits. If a request fails, wait a minute or switch to the 8B model.
- Two-level (merged) table headers are not read; put the full header in each column or use placeholders.
