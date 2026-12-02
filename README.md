# Tech Pulse — Demo (Dark Shift)

The live Tech Pulse app, running on bundled fictional example data instead of the
live Service Pulse workbook. Built to show prospective customers what the
reporting looks like, without touching any real shop data.

## What changed vs the live app

- Data source: `demo_data/efficiency.csv` and `demo_data/mpvi_video.csv`
  (same table shapes as the live workbook tabs) instead of the Google Sheets
  export. No sheet IDs, no live links anywhere in the code.
- Shop Videos tab: empty state (no sample videos bundled).
- Attendance card: two sample notes ("Marcus Bell — PTO", "Sam Ortiz — Day off").
- Title/caption and the How It Works tab say plainly this is a demo with
  invented data. Everything else — layout, dark theme, goals, math — is the
  live app untouched.

## The example data

Fictional dealership: **Anytown USA Auto Group**. Eight invented technicians
(Marcus Bell, Tyler Reed, Jordan Hayes, Sam Ortiz, Kyle Brennan,
Devon Pierce, Aaron Cole, Miguel Ramos). November 2026 month, pay week
ending 12.02.2026. Shop efficiency 99% MTD, video 93% / MPVI 95% MTD.
No real names, hours, ROs or dollars anywhere in the files.

## Deploy (free — Streamlit Community Cloud)

1. Push this folder to a new public GitHub repo, e.g. `CaptDudeC2/tech-pulse-demo`.
2. In Streamlit Community Cloud: New app → pick that repo → main file
   `streamlit_app.py` → Deploy. No secrets needed.
3. Share the `*.streamlit.app` link. Public apps are unlimited and free;
   the app sleeps after 12 hours idle and wakes on first visit (~30–60s).

## Files

- `streamlit_app.py` — the app (forked from `tech-pulse-gaffney`, demo edits only)
- `demo_data/efficiency.csv`, `demo_data/mpvi_video.csv` — the example data
- `requirements.txt`, `.streamlit/config.toml` — same as the live app

## Next demos in the same pattern

Advisor Pulse, Dispatch board, Attendance — each gets its own `-demo` repo
with example data, linked from the Dark Shift site.
