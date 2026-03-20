# 🎓 Wharton EMBA Elective Planner

Interactive course planning tool for WEMBA Cohort 51 — Year 2 electives.

## Run Locally (1 min)

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. Run the app
streamlit run app.py
```
The app opens at **http://localhost:8501** — the Excel file in `data/electives.xlsx` loads automatically.

---

## Share with Classmates (Free, 5 min)

### Option A — Streamlit Community Cloud (Recommended)

1. Create a free account at https://share.streamlit.io
2. Push this folder to a **GitHub repo** (can be private)
3. In Streamlit Cloud → **New app** → point to your repo → `app.py`
4. Copy the public URL and share with the class

> The Excel file (`data/electives.xlsx`) must be committed to the repo.
> Each classmate uses the app independently — selections are **per-session** and not shared.

### Option B — Run on any computer

Share this folder (zip it up). Anyone with Python can run:
```bash
pip install -r requirements.txt
streamlit run app.py
```

---

## Features

| Tab | What you can do |
|-----|----------------|
| **📋 All Courses** | Browse all 58+ electives, filter by campus/term/dept, see eval scores, check ✓ to select |
| **🎯 Major Planner** | Pick 1 or 2 majors, track credit progress, see double-major overlap |
| **📅 My Schedule** | View selected courses by campus & term, eval comparison chart |
| **✈️ Modular Courses** | Browse Block Weeks, IBWs, GMCs for 2025-26 and 2026-27 |

## Major Requirements (Wharton EMBA)

- Each major requires **4 credit units** of eligible electives
- Double major: courses that count for both = maximum efficiency (look for 🟢 **2× Major** badge)
- Concentrations (Business Analytics, Healthcare Management) require **3 cu**

## Data Source

`data/electives.xlsx` — *Year 2 Course Planning Info - Electives and Majors* workbook
Maintained by: Koichiro Honda, kohonda@wharton.upenn.edu
