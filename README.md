# Uninstall Control & Actions — Streamlit Dashboard

Performance marketing dashboard for **Seekho + TTMK** with adset-level drill-down, auto-action tagging, and weekly/daily comparison.

## What's inside

```
streamlit_app/
├── streamlit_app.py          ← The app
├── requirements.txt          ← Python dependencies
├── .streamlit/config.toml    ← Theme config (light editorial)
├── data/
│   └── data.parquet          ← Pre-processed dataset (37 days, ~500 KB)
└── README.md                 ← This file
```

## Run locally (one-time, takes 2 minutes)

```bash
# 1. Make sure you have Python 3.9 or higher
python3 --version

# 2. Install dependencies
pip install -r requirements.txt

# 3. Run the app
streamlit run streamlit_app.py
```

It opens automatically at `http://localhost:8501`.

## Deploy to Streamlit Community Cloud (free, gives you a public URL)

1. **Create a GitHub repo** with these files. Name it anything (e.g. `seekho-perf-dashboard`).
2. **Push** the entire `streamlit_app/` folder contents to the repo root.
3. Go to **<https://share.streamlit.io>** and sign in with GitHub.
4. Click **New app** → select your repo → main file path: `streamlit_app.py`.
5. Click **Deploy**. In ~90 seconds you get a permanent URL like `https://your-name-seekho-dashboard.streamlit.app/`.
6. Bookmark it. Send the link to your team.

Every time you push a new commit to the repo, the app auto-redeploys.

## Updating data weekly

Two options:

### Option A — Manual upload (zero infra)
The app has a "📂 Data source" expander in the sidebar. Drop your latest `unin__control_and_actions.xlsx` there. The app parses the `raw file` and `raw-file L30D` sheets, joins them, and shows fresh data.

The upload only lasts for that browser session. For others to see new data, do Option B.

### Option B — Commit fresh data to repo (recommended)
1. Each week, locally run:
   ```python
   # Quick script to regenerate data.parquet from the latest Excel
   import pandas as pd
   df_raw = pd.read_excel('latest.xlsx', sheet_name='raw file')
   df_30 = pd.read_excel('latest.xlsx', sheet_name='raw-file L30D')
   # ... (use the same preprocessing as in streamlit_app.py parse_excel)
   combined.to_parquet('data/data.parquet')
   ```
2. `git push` the new parquet. Streamlit Cloud redeploys automatically. Everyone sees new data.

### Option C — Truly automatic (when you're ready)
Hook the app up to **Redash** or **BigQuery** directly. Replace `load_default()` with a function that queries your warehouse. Add `@st.cache_data(ttl=3600)` for hourly refresh. I can help wire this up — you have Redash and BigQuery connectors set up already.

## How to use the dashboard

**Weekly mode (default)**: pick a week-ending date in the sidebar. KPIs compare last 7 days vs the prior 7 days. Deltas are color-aware — CAC going down is green (good), uninstall % going up is red (bad).

**Daily mode**: pick any single day. Compares to the day before.

**Filters**: limit by App / Source / Campaign Type. Affects every section.

**Action rules** (sidebar, collapsed by default): edit thresholds for Pause / Watch / Scale. The adset table re-tags instantly when you change them.

**Three tabs**
- **📋 Adset table** — every adset, sortable, searchable, with action tags. One-click CSV export.
- **🏗 Hierarchy** — drill App → Source → Campaign → Adset via dropdowns. See aggregate metrics at each level.
- **🚨 Top movers** — adsets with biggest spend increases, CAC deterioration, subs-CAC improvement, and uninstall % spikes vs prior period. The "what changed this week" view.

## Metric definitions

| Metric | Formula |
|---|---|
| Cost | `SUM(total_cost)` |
| Orders | `SUM(D0_paid_users)` |
| CAC | `cost / orders` |
| t2p % | `paid_subs / orders × 100` |
| Subs-CAC | `cost / paid_subs` — the real cost per paying subscriber |
| Unin % | `uninstalls / orders × 100` |
| Cancel % | `cancellations / orders × 100` |
| CTR | `clicks / impressions × 100` |
| CPM | `cost / impressions × 1000` |
| CPI | `cost / installs` |
| Install→Order | `orders / installs × 100` |

## Action rule logic

| Tag | Condition |
|---|---|
| **⏸ Pause** | Subs-CAC > ₹3000 AND cost > ₹50k · OR · Unin > 25% · OR · Canc > 35% |
| **▲ Scale** | Subs-CAC < ₹1200 AND cost > ₹50k AND Unin < 12% AND Canc < 22% |
| **◐ Watch** | Unin > 18% · OR · Canc > 28% · OR · CAC > ₹700 · OR · Subs-CAC > ₹2000 |
| **● Stable** | passes none of the above triggers |
| **— Untagged** | cost < ₹10k OR orders < 20 (too small to be a reliable signal) |

All thresholds are editable in the sidebar — they're your team's playbook, not mine.

## Next steps

1. Run it locally first → confirm look & feel
2. Push to GitHub + deploy on Streamlit Cloud → get the public URL
3. Hook to Redash for automatic daily refresh (~30 min of work)
