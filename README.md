# Interview Intelligence — shareable dashboard

A single self-contained HTML dashboard of Scaler placement interview-experience data,
per program (Academy / DSML / DevOps / AIML): what topics get asked, how well learners
clear them, how that's shifting by quarter, where in the funnel candidates get filtered,
and the real questions behind every bucket.

## Files
- `interview-intelligence.html` — the dashboard (also copied to `index.html`). **Open this** or upload it anywhere static.
- `index.html` — identical copy; the natural entry point for static hosts.
- `build_dashboard_data.py` — regenerates the data and rebuilds the HTML from the source files.
- `template.html` — the HTML/JS shell that the build script injects data into.
- `dashboard_data.json` — the precomputed data (intermediate, inlined into the HTML).

## Hosting (any of these)
The HTML is fully self-contained except Chart.js, which loads from a CDN — so it needs internet but no server.
- **Netlify Drop:** drag the folder onto https://app.netlify.com/drop
- **GitHub Pages:** commit the folder, enable Pages
- **S3 / any static host:** upload `index.html`
- **Local:** just double-click `interview-intelligence.html`

## Refreshing with new data
1. Update the three source files in `~/Downloads/` (same names), or edit the paths at the top of `build_dashboard_data.py`.
2. Run:
   ```
   python3 build_dashboard_data.py
   ```
   It prints a self-check block (totals, partition, exact-failed, unclassified %) and rewrites the HTML.

## What the numbers mean (read before presenting)
- **Full-time roles only**, scored interviews only (round outcome known).
- **Clear-rate = per-question**: share of questions on a topic answered in rounds the learner cleared.
  The per-interview rate runs ~5pts higher (e.g. Academy 37% → 43%).
- **Bubble size = failed attempts** (volume × miss-rate) — total learners tripped up.
- **Focus zone** = high volume *and* clear-rate < 40% (shaded bottom-right).
- Buckets are derived deterministically from question text (~92% classified). Low-sample buckets
  (< 30 questions or < 8 distinct interviews) are greyed "directional only".
- **2026 Q2 is partial** (through 16 Jun). DevOps spans 2 quarters; AIML is too new to trend (1 employer).
- **Experience:** learner years-of-experience is not yet in the source data. Senior-role interviews
  clear ~15pts higher, so all-levels figures blend experience bands. To add a proper split, provide a
  CO export with `user_id` + tech YoE and re-run.
