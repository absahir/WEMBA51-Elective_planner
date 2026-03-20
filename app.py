"""
Wharton EMBA Elective Planner
Year 2 Course Selection Tool — WEMBA Cohort 51
"""
import os
import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go

# ── Page Config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Wharton EMBA Elective Planner",
    layout="wide",
    page_icon="🎓",
    initial_sidebar_state="expanded",
)

# ── Wharton Brand ─────────────────────────────────────────────────────────────
BLUE  = "#011F5B"
RED   = "#990000"
GOLD  = "#C89211"
LIGHT = "#F4F6FA"

st.markdown(f"""
<style>
  .stApp {{ background-color: {LIGHT}; }}
  .hero {{
    background: linear-gradient(120deg, {BLUE} 55%, {RED} 100%);
    padding: 22px 28px; border-radius: 12px; margin-bottom: 18px; color: white;
  }}
  .kpi-row {{ display:flex; gap:16px; margin-bottom:18px; flex-wrap:wrap; }}
  .kpi-card {{
    background:white; border-radius:10px; padding:14px 20px;
    border-left:4px solid {BLUE}; box-shadow:0 2px 8px rgba(0,0,0,.07);
    min-width:150px; flex:1;
  }}
  .kpi-card.done  {{ border-left-color:#2e7d32; }}
  .kpi-card.warn  {{ border-left-color:#e65100; }}
  .kpi-num  {{ font-size:26px; font-weight:700; color:{BLUE}; }}
  .kpi-lbl  {{ font-size:12px; color:#555; margin-top:2px; }}
  .badge {{
    display:inline-block; background:{RED}; color:white;
    padding:2px 7px; border-radius:10px; font-size:11px; margin:1px;
  }}
  .badge-green {{
    display:inline-block; background:#2e7d32; color:white;
    padding:2px 7px; border-radius:10px; font-size:11px; margin:1px;
  }}
  [data-testid="stSidebar"] {{ background:{BLUE}; }}
  [data-testid="stSidebar"] * {{ color:white !important; }}
  [data-testid="stSidebar"] .stSelectbox > div > div {{ background:rgba(255,255,255,.12) !important; }}
  [data-testid="stSidebar"] .stCheckbox span {{ background:transparent !important; }}
  hr {{ margin:12px 0; border-color:#ddd; }}
</style>
""", unsafe_allow_html=True)

# ── Constants ─────────────────────────────────────────────────────────────────
MAJOR_OPTIONS = {
    "— No Major —":                    None,
    "💰 Finance":                       "major_Fin",
    "🤖 AI in Business":               "major_AI",
    "🚀 Entrepreneurship & Innovation": "major_EI",
    "📊 Marketing & Operations Mgmt":  "major_MO",
    "👥 Management":                   "major_Mgt",
    "♟️ Strategic Management":         "major_StratMgt",
}
MAJOR_CU = 4          # credit units needed per major
CAMPUS   = {"GL": "🌍 Global", "PH": "🏛️ Philadelphia", "SF": "🌉 San Francisco"}
EVAL_COLS = [           # positional indices in the raw sheet → friendly names
    (13, "eval_instructor",  "⭐ Instructor"),
    (14, "eval_course",      "📚 Course Quality"),
    (15, "eval_communicate", "🗣️ Communicates"),
    (16, "eval_stimulate",   "💡 Stimulating"),
    (17, "eval_accessible",  "🤝 Accessible"),
    (18, "eval_readings",    "📖 Readings"),
    (19, "eval_learned",     "🧠 Learned"),
    (20, "eval_difficulty",  "🔥 Difficulty"),
    (21, "eval_workload",    "⏰ Workload"),
    (22, "eval_rec_major",   "👍 Rec (Major)"),
    (23, "eval_rec_nonmajor","👌 Rec (Non-Major)"),
]
EVAL_SHORT = {e[1]: e[2] for e in EVAL_COLS}

DEFAULT_PATH = os.path.join(os.path.dirname(__file__), "data", "electives.xlsx")

# ── Data Loading ──────────────────────────────────────────────────────────────
@st.cache_data(show_spinner="Loading elective data…")
def load_electives(src):
    raw = pd.read_excel(src, sheet_name="WEMBA51 Year 2 Electives Polled", header=None)
    cols_row = raw.iloc[1].tolist()
    df = raw.iloc[2:].reset_index(drop=True).copy()
    df.columns = cols_row

    # positional rename (safe regardless of header text)
    rn = {
        cols_row[0]:  "course_number",
        cols_row[1]:  "course_name",
        cols_row[2]:  "professors",
        cols_row[3]:  "credits",
        cols_row[4]:  "term_GL",
        cols_row[5]:  "term_PH",
        cols_row[6]:  "term_SF",
        cols_row[7]:  "major_Fin",
        cols_row[8]:  "major_AI",
        cols_row[9]:  "major_EI",
        cols_row[10]: "major_MO",
        cols_row[11]: "major_Mgt",
        cols_row[12]: "major_StratMgt",
    }
    for idx, short, _ in EVAL_COLS:
        if idx < len(cols_row):
            rn[cols_row[idx]] = short
    df = df.rename(columns=rn)

    # coerce types
    for c in ["credits", "term_GL", "term_PH", "term_SF"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    for mc in ["major_Fin","major_AI","major_EI","major_MO","major_Mgt","major_StratMgt"]:
        if mc in df.columns:
            df[mc] = df[mc].apply(lambda x: x is True or str(x).strip().lower() == "true")
    for _, short, _ in EVAL_COLS:
        if short in df.columns:
            df[short] = pd.to_numeric(df[short], errors="coerce")

    # keep only valid course rows
    df = df[df["course_number"].apply(lambda x: isinstance(x, str) and " " in x and len(x) > 4)]
    df = df.reset_index(drop=True)

    # derived
    df["department"] = df["course_number"].str.split().str[0]
    if "eval_instructor" in df and "eval_course" in df:
        df["eval_overall"] = df[["eval_instructor","eval_course"]].mean(axis=1)

    def offered_at(row):
        parts = [f"{c} T{int(row[f'term_{c}'])}" for c in ["GL","PH","SF"]
                 if pd.notna(row.get(f"term_{c}"))]
        return "  ·  ".join(parts) or "—"

    def major_tags(row):
        tag = {"major_Fin":"Fin","major_AI":"AI","major_EI":"E&I",
               "major_MO":"M&O","major_Mgt":"Mgt","major_StratMgt":"Strat"}
        return ", ".join(v for k,v in tag.items() if row.get(k))

    df["offered_at"] = df.apply(offered_at, axis=1)
    df["majors"]     = df.apply(major_tags,  axis=1)
    return df


@st.cache_data(show_spinner=False)
def load_modular(src, sheet):
    try:
        raw  = pd.read_excel(src, sheet_name=sheet, header=None)
        cols = raw.iloc[2].tolist()
        df   = raw.iloc[3:].reset_index(drop=True).copy()
        df.columns = cols
        df   = df.dropna(how="all")
        df   = df[df.iloc[:, 1].notna()]
        return df
    except Exception:
        return None


# ── Session state ─────────────────────────────────────────────────────────────
if "sel" not in st.session_state:
    st.session_state.sel = set()   # set of selected course_number strings


# ── Sidebar ───────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🎓 Wharton EMBA")
    st.markdown("### Elective Planner · WEMBA51")
    st.markdown("---")

    st.markdown("#### 📂 Data File")
    uploaded = st.file_uploader("Upload electives Excel", type=["xlsx"],
        help="Upload the 'Year 2 Course Planning Info' Excel workbook")
    st.caption("Or place electives.xlsx in the data/ folder.")

    st.markdown("---")
    st.markdown("#### 🎯 Majors")
    m1_lbl = st.selectbox("Primary Major",  list(MAJOR_OPTIONS.keys()), index=0)
    m2_lbl = st.selectbox("Second Major",   list(MAJOR_OPTIONS.keys()), index=0,
        help="Optional — for double-major planning")
    m1_col = MAJOR_OPTIONS[m1_lbl]
    m2_col = MAJOR_OPTIONS[m2_lbl] if m2_lbl != m1_lbl else None
    sel_majors = [c for c in [m1_col, m2_col] if c]

    st.markdown("---")
    st.markdown("#### 📍 Your Campus")
    show_campus = {c: st.checkbox(CAMPUS[c], value=True) for c in ["GL","PH","SF"]}

    st.markdown("---")
    st.markdown("#### 📅 Term")
    show_term = {t: st.checkbox(f"Term {t}", value=True) for t in [4, 5, 6]}

    st.markdown("---")
    n_sel   = len(st.session_state.sel)
    sel_sub = [r for _, r in (pd.DataFrame() if n_sel == 0 else
               pd.DataFrame()).iterrows()]   # placeholder
    st.markdown(f"**Selected:** {n_sel} course{'s' if n_sel != 1 else ''}")
    if n_sel and st.button("🗑️ Clear All Selections"):
        st.session_state.sel.clear()
        st.rerun()


# ── Load data ─────────────────────────────────────────────────────────────────
src = uploaded if uploaded else (DEFAULT_PATH if os.path.exists(DEFAULT_PATH) else None)

if src is None:
    st.markdown(f"""
    <div class="hero">
      <h1 style="margin:0;font-size:28px">🎓 Wharton EMBA Elective Planner</h1>
      <p style="margin:6px 0 0;opacity:.85">Year 2 Course Selection · WEMBA Cohort 51</p>
    </div>""", unsafe_allow_html=True)
    st.warning("⬅️ Please upload the **Year 2 Course Planning Info** Excel file in the sidebar.")
    st.stop()

df     = load_electives(src)
df_m26 = load_modular(src, "2026-27 Modular Courses")
df_m25 = load_modular(src, "2025-26 Modular Courses")


# ── KPI helpers ───────────────────────────────────────────────────────────────
def sel_df():
    return df[df["course_number"].isin(st.session_state.sel)]

def major_credits(mc):
    s = sel_df()
    if mc not in s.columns or len(s) == 0:
        return 0.0
    return float(s[s[mc] == True]["credits"].sum())


# ── Hero header ───────────────────────────────────────────────────────────────
tot_cu = sel_df()["credits"].sum() if st.session_state.sel else 0.0
st.markdown(f"""
<div class="hero">
  <h1 style="margin:0;font-size:26px">🎓 Wharton EMBA Elective Planner</h1>
  <p style="margin:6px 0 0;opacity:.85;font-size:13px">
    Year 2 · WEMBA Cohort 51 &nbsp;|&nbsp;
    {len(df)} courses available &nbsp;|&nbsp;
    {len(st.session_state.sel)} selected &nbsp;({tot_cu:.1f} cu)
  </p>
</div>""", unsafe_allow_html=True)

# ── Credit KPI row ────────────────────────────────────────────────────────────
kpi_html = '<div class="kpi-row">'
kpi_html += f'<div class="kpi-card"><div class="kpi-num">{tot_cu:.1f}</div><div class="kpi-lbl">Total Credit Units Selected</div></div>'
for mc in sel_majors:
    lbl  = [k for k,v in MAJOR_OPTIONS.items() if v == mc][0]
    cu   = major_credits(mc)
    done = cu >= MAJOR_CU
    cls  = "kpi-card done" if done else ("kpi-card warn" if cu > 0 else "kpi-card")
    note = "✅ Complete" if done else f"{MAJOR_CU - cu:.1f} cu remaining"
    kpi_html += f'<div class="{cls}"><div class="kpi-num">{cu:.1f}/{MAJOR_CU}</div><div class="kpi-lbl">{lbl}<br><small>{note}</small></div></div>'
kpi_html += "</div>"
st.markdown(kpi_html, unsafe_allow_html=True)

# Progress bars for majors
for mc in sel_majors:
    lbl = [k for k,v in MAJOR_OPTIONS.items() if v == mc][0]
    cu  = major_credits(mc)
    st.progress(min(cu / MAJOR_CU, 1.0), text=f"{lbl}:  {cu:.1f} / {MAJOR_CU} cu")

st.markdown("---")


# ── Filter helper ─────────────────────────────────────────────────────────────
def apply_campus_term_filter(data):
    mask = pd.Series([False] * len(data), index=data.index)
    active_terms = [t for t, on in show_term.items() if on]
    for c, on in show_campus.items():
        if on:
            mask |= data[f"term_{c}"].isin(active_terms)
    return data[mask].copy()


# ── TABS ──────────────────────────────────────────────────────────────────────
tab1, tab2, tab3, tab4 = st.tabs(
    ["📋 All Courses", "🎯 Major Planner", "📅 My Schedule", "✈️ Modular Courses"]
)


# ════════════════════════════════════════════════════════════════════════════════
# TAB 1 — ALL COURSES
# ════════════════════════════════════════════════════════════════════════════════
with tab1:
    st.markdown("### 📋 Browse & Select Courses")
    st.caption("Check the ✓ column to add a course to your plan. Use the sidebar to filter by campus & term.")

    filtered = apply_campus_term_filter(df)

    # Sub-filters row
    f1, f2, f3, f4 = st.columns([2, 1.2, 1.2, 1.6])
    with f1:
        depts = sorted(df["department"].dropna().unique())
        sel_d = st.multiselect("Department", depts, default=depts, key="dept_f")
    with f2:
        min_eval = st.slider("Min Eval Score", 0.0, 4.0, 0.0, 0.1,
                             help="Filter by combined instructor + course quality score")
    with f3:
        sort_by = st.selectbox("Sort by", ["Course #", "⭐ Instructor", "📚 Course Quality",
                                           "🧠 Learned", "🔥 Difficulty", "Credits"])
    with f4:
        major_view = st.radio("Show", ["All"] +
            [f"✓ {m1_lbl}" if m1_col else ""] +
            ([f"✓ {m2_lbl}"] if m2_col else []) +
            (["🔀 Overlap"] if len(sel_majors) == 2 else []),
            horizontal=True, key="tab1_mv")

    # Apply sub-filters
    if sel_d:
        filtered = filtered[filtered["department"].isin(sel_d)]
    if min_eval > 0 and "eval_overall" in filtered.columns:
        filtered = filtered[filtered["eval_overall"].isna() | (filtered["eval_overall"] >= min_eval)]
    if major_view != "All" and m1_col and f"✓ {m1_lbl}" == major_view:
        filtered = filtered[filtered[m1_col] == True]
    elif major_view != "All" and m2_col and f"✓ {m2_lbl}" == major_view:
        filtered = filtered[filtered[m2_col] == True]
    elif major_view == "🔀 Overlap" and len(sel_majors) == 2:
        filtered = filtered[(filtered[sel_majors[0]] == True) & (filtered[sel_majors[1]] == True)]

    # Sort
    sort_map = {"Course #": "course_number", "⭐ Instructor": "eval_instructor",
                "📚 Course Quality": "eval_course", "🧠 Learned": "eval_learned",
                "🔥 Difficulty": "eval_difficulty", "Credits": "credits"}
    sc = sort_map.get(sort_by, "course_number")
    if sc in filtered.columns:
        filtered = filtered.sort_values(sc, ascending=(sc == "course_number"), na_position="last")

    st.caption(f"**{len(filtered)}** courses shown  ·  {len(st.session_state.sel)} selected")

    if len(filtered) == 0:
        st.info("No courses match the current filters.")
    else:
        # Build display dataframe
        rows = []
        for _, r in filtered.iterrows():
            row = {
                "✓":          r["course_number"] in st.session_state.sel,
                "Course #":   r["course_number"],
                "Course Name":r["course_name"],
                "Professor":  r["professors"],
                "cu":         r["credits"],
                "When / Where": r["offered_at"],
                "Majors":     r["majors"],
            }
            for _, short, lbl in EVAL_COLS[:7]:   # show key eval cols
                row[lbl] = round(r[short], 2) if pd.notna(r.get(short)) else None
            rows.append(row)

        tbl = pd.DataFrame(rows)
        eval_lbl_cols = [e[2] for e in EVAL_COLS[:7]]

        col_cfg = {
            "✓":   st.column_config.CheckboxColumn("✓", width=40),
            "cu":  st.column_config.NumberColumn("cu", format="%.1f", width=60),
        }
        for _, _, lbl in EVAL_COLS[:7]:
            col_cfg[lbl] = st.column_config.ProgressColumn(
                lbl, min_value=0, max_value=4, format="%.2f")

        # unique key so table resets correctly when filters change
        tbl_key = f"tbl_{hash((tuple(sorted(sel_d or [])), show_campus['GL'], show_campus['PH'], show_campus['SF'], show_term[4], show_term[5], show_term[6], major_view, sort_by, round(min_eval,1)))}"

        edited = st.data_editor(
            tbl, use_container_width=True, hide_index=True,
            column_config=col_cfg, height=600, key=tbl_key,
        )

        # Sync checkbox changes back to session state
        for i, row in edited.iterrows():
            cn = row["Course #"]
            if row["✓"]:
                st.session_state.sel.add(cn)
            else:
                st.session_state.sel.discard(cn)


# ════════════════════════════════════════════════════════════════════════════════
# TAB 2 — MAJOR PLANNER
# ════════════════════════════════════════════════════════════════════════════════
with tab2:
    st.markdown("### 🎯 Major Planner")

    if not sel_majors:
        st.info("👈 Select a major from the sidebar to see eligible courses and credit tracking.")

        # Overview chart
        st.markdown("#### Overview: Eligible Courses per Major")
        summ = []
        for lbl, col in MAJOR_OPTIONS.items():
            if col:
                n = int(df[col].sum()) if col in df.columns else 0
                cu_av = float(df[df[col] == True]["credits"].sum()) if col in df.columns else 0
                summ.append({"Major": lbl.replace("—",""), "Courses": n, "Available cu": round(cu_av,1)})
        if summ:
            msdf = pd.DataFrame(summ)
            fig  = px.bar(msdf, x="Major", y="Courses",
                          color="Available cu", text="Courses",
                          color_continuous_scale=[[0,BLUE],[1,RED]],
                          title="Available courses by major")
            fig.update_layout(plot_bgcolor="white", height=360, xaxis_tickangle=-20)
            st.plotly_chart(fig, use_container_width=True)
    else:
        for mc in sel_majors:
            m_lbl    = [k for k,v in MAJOR_OPTIONS.items() if v == mc][0]
            m_all    = df[df[mc] == True].copy() if mc in df.columns else pd.DataFrame()
            m_sel    = m_all[m_all["course_number"].isin(st.session_state.sel)]
            m_cu     = float(m_sel["credits"].sum()) if len(m_sel) else 0.0
            m_remain = max(0, MAJOR_CU - m_cu)

            st.markdown(f"#### {m_lbl}")
            pc1, pc2, pc3 = st.columns([5, 1, 1])
            with pc1:
                st.progress(min(m_cu / MAJOR_CU, 1.0),
                            text=f"  {m_cu:.1f} of {MAJOR_CU} cu selected for this major")
            with pc2:
                st.metric("Available", f"{len(m_all)} courses")
            with pc3:
                if m_remain == 0:
                    st.success("✅ Done!")
                else:
                    st.warning(f"⚠️ {m_remain:.1f} cu left")

            # Courses by department
            for dept in sorted(m_all["department"].unique()):
                dc  = m_all[m_all["department"] == dept]
                n_s = sum(1 for cn in dc["course_number"] if cn in st.session_state.sel)
                with st.expander(f"**{dept}** — {len(dc)} course{'s' if len(dc)!=1 else ''}  "
                                 f"{'  ✓ ' + str(n_s) + ' selected' if n_s else ''}"):
                    for _, r in dc.iterrows():
                        is_s = r["course_number"] in st.session_state.sel
                        # badge if this course also counts for the OTHER major
                        other_mc = [c for c in sel_majors if c != mc]
                        double = other_mc and r.get(other_mc[0]) == True

                        c1,c2,c3,c4,c5 = st.columns([0.5,3.5,2,0.8,1.2])
                        with c1:
                            chk = st.checkbox("", value=is_s,
                                key=f"mp_{mc}_{r['course_number']}", label_visibility="collapsed")
                            if chk: st.session_state.sel.add(r["course_number"])
                            else:   st.session_state.sel.discard(r["course_number"])
                        with c2:
                            badge = ' <span class="badge-green">2× Major</span>' if double else ""
                            st.markdown(f"**{r['course_number']}** &nbsp; {r['course_name']}{badge}",
                                        unsafe_allow_html=True)
                            st.caption(f"👤 {r['professors']}")
                        with c3:
                            st.caption(f"📍 {r['offered_at']}")
                        with c4:
                            st.caption(f"**{r['credits']} cu**")
                        with c5:
                            if pd.notna(r.get("eval_overall")):
                                st.caption(f"⭐ {r['eval_overall']:.2f}/4")
                    st.markdown("")
            st.markdown("---")

        # ── Double-major overlap summary ──────────────────────────────────────
        if len(sel_majors) == 2:
            ma, mb   = sel_majors
            la = [k for k,v in MAJOR_OPTIONS.items() if v == ma][0]
            lb = [k for k,v in MAJOR_OPTIONS.items() if v == mb][0]
            only_a = df[(df[ma]==True) & (df[mb]==False)]
            only_b = df[(df[ma]==False) & (df[mb]==True)]
            both   = df[(df[ma]==True) & (df[mb]==True)]

            st.markdown(f"#### 🔀 Double Major Overlap: {la} × {lb}")
            oc1, oc2, oc3 = st.columns(3)
            with oc1:
                st.metric(f"Only {la.split()[-1]}", f"{len(only_a)} courses ({only_a['credits'].sum():.1f} cu)")
            with oc2:
                st.metric("Counts for BOTH 🎉", f"{len(both)} courses ({both['credits'].sum():.1f} cu)")
            with oc3:
                st.metric(f"Only {lb.split()[-1]}", f"{len(only_b)} courses ({only_b['credits'].sum():.1f} cu)")

            if len(both):
                st.success(f"💡 **{len(both)} courses satisfy both majors.** "
                           f"Prioritize these — every cu counts double!")
                bt = both[["course_number","course_name","professors","credits","offered_at","eval_overall"]].copy()
                bt.columns = ["Course #","Course Name","Professor","cu","When/Where","⭐ Overall"]
                bt["⭐ Overall"] = bt["⭐ Overall"].round(2)
                st.dataframe(bt, use_container_width=True, hide_index=True)

            # Venn-style bar
            fig2 = go.Figure(go.Bar(
                x=[f"Only {la.split()[-1]}", "Both Majors", f"Only {lb.split()[-1]}"],
                y=[len(only_a), len(both), len(only_b)],
                marker_color=[BLUE, GOLD, RED],
                text=[len(only_a), len(both), len(only_b)],
                textposition="outside",
            ))
            fig2.update_layout(title="Course Distribution Across Your Two Majors",
                               plot_bgcolor="white", height=320, showlegend=False,
                               yaxis_title="# of Courses")
            st.plotly_chart(fig2, use_container_width=True)


# ════════════════════════════════════════════════════════════════════════════════
# TAB 3 — MY SCHEDULE
# ════════════════════════════════════════════════════════════════════════════════
with tab3:
    st.markdown("### 📅 My Selected Courses")
    sd = sel_df()

    if len(sd) == 0:
        st.info("📋 No courses selected yet.  Go to **All Courses** or **Major Planner** to build your schedule.")
    else:
        tot = float(sd["credits"].sum())
        s1,s2,s3,s4 = st.columns(4)
        with s1: st.metric("Total Credits", f"{tot:.1f} cu")
        with s2: st.metric("Courses Chosen", len(sd))
        if sel_majors:
            with s3:
                cu1 = major_credits(sel_majors[0])
                lbl1 = [k for k,v in MAJOR_OPTIONS.items() if v==sel_majors[0]][0]
                st.metric(f"{lbl1.split()[-1]} Credits", f"{cu1:.1f}/{MAJOR_CU} cu")
            if len(sel_majors) > 1:
                with s4:
                    cu2 = major_credits(sel_majors[1])
                    lbl2 = [k for k,v in MAJOR_OPTIONS.items() if v==sel_majors[1]][0]
                    st.metric(f"{lbl2.split()[-1]} Credits", f"{cu2:.1f}/{MAJOR_CU} cu")
        st.markdown("---")

        # ── Schedule by Campus > Term ─────────────────────────────────────────
        for campus_code in ["GL", "PH", "SF"]:
            tc = f"term_{campus_code}"
            campus_rows = sd[sd[tc].notna()].sort_values(tc)
            if len(campus_rows) == 0:
                continue
            st.markdown(f"#### {CAMPUS[campus_code]}")
            for term_val in sorted(campus_rows[tc].unique()):
                tcrs = campus_rows[campus_rows[tc] == term_val]
                st.markdown(f"**Term {int(term_val)}** &nbsp; — &nbsp; "
                            f"{len(tcrs)} course{'s' if len(tcrs)!=1 else ''}, "
                            f"{tcrs['credits'].sum():.1f} cu")
                for _, r in tcrs.iterrows():
                    rc1,rc2,rc3,rc4 = st.columns([3.5, 2, 0.7, 0.8])
                    with rc1:
                        st.markdown(f"📚 **{r['course_number']}** — {r['course_name']}")
                        st.caption(f"👤 {r['professors']}")
                    with rc2:
                        parts = []
                        if pd.notna(r.get("eval_overall")):  parts.append(f"⭐ {r['eval_overall']:.2f}")
                        if pd.notna(r.get("eval_difficulty")): parts.append(f"🔥 {r['eval_difficulty']:.2f}")
                        if pd.notna(r.get("eval_workload")):  parts.append(f"⏰ {r['eval_workload']:.2f}")
                        st.caption("  ·  ".join(parts))
                    with rc3:
                        st.caption(f"{r['credits']} cu")
                    with rc4:
                        if st.button("✕ Remove", key=f"rm_{campus_code}_{r['course_number']}",
                                     use_container_width=True):
                            st.session_state.sel.discard(r["course_number"])
                            st.rerun()
                st.markdown("")
            st.markdown("---")

        # ── Eval comparison chart ─────────────────────────────────────────────
        show_evals = ["eval_instructor","eval_course","eval_learned","eval_difficulty","eval_workload"]
        show_evals = [c for c in show_evals if c in sd.columns and sd[c].notna().any()]
        if show_evals:
            st.markdown("#### 📊 Evaluation Scores for Selected Courses")
            chart_df = sd[["course_name"] + show_evals].copy()
            chart_df["course_name"] = chart_df["course_name"].apply(
                lambda x: (x[:30]+"…") if len(str(x))>30 else x)
            chart_df = chart_df.melt(id_vars="course_name", var_name="Metric", value_name="Score")
            chart_df["Metric"] = chart_df["Metric"].map(EVAL_SHORT)
            fig3 = px.bar(chart_df, x="course_name", y="Score", color="Metric",
                          barmode="group",
                          color_discrete_sequence=[BLUE,RED,GOLD,"#4CAF50","#9C27B0"],
                          range_y=[0,4.3], height=400,
                          labels={"course_name":"Course","Score":"Score (0–4)"})
            fig3.update_layout(plot_bgcolor="white", xaxis_tickangle=-20,
                               legend=dict(orientation="h",yanchor="bottom",y=1.02,x=1,xanchor="right"))
            st.plotly_chart(fig3, use_container_width=True)

        # ── Full selected-course table ─────────────────────────────────────────
        st.markdown("#### 📄 Full Selected Course List")
        disp = sd[["course_number","course_name","professors","credits",
                   "offered_at","majors","eval_overall"]].copy()
        disp.columns = ["Course #","Course Name","Professor","cu",
                        "When/Where","Majors","⭐ Overall"]
        disp["⭐ Overall"] = disp["⭐ Overall"].round(2)
        st.dataframe(disp, use_container_width=True, hide_index=True)

        st.markdown("---")
        if st.button("🗑️ Clear All Selections", type="secondary"):
            st.session_state.sel.clear()
            st.rerun()


# ════════════════════════════════════════════════════════════════════════════════
# TAB 4 — MODULAR COURSES
# ════════════════════════════════════════════════════════════════════════════════
with tab4:
    st.markdown("### ✈️ Modular Courses — Block Weeks, IBW & GMC")
    st.caption("These are 3–5 day intensive courses (some international). "
               "They count toward major requirements and are great for networking.")

    subtab_a, subtab_b = st.tabs(["📅 2026–27 (Upcoming)", "📚 2025–26 (Reference)"])

    def show_modular(df_mod, key_prefix):
        if df_mod is None or len(df_mod) == 0:
            st.info("Modular course data not available.")
            return

        # Major filter if majors selected
        if sel_majors:
            major_short = {"major_Fin":"Fin","major_AI":"AI","major_EI":"E&I",
                           "major_MO":"M&O","major_Mgt":"Mgt","major_StratMgt":"Strat Mgt"}
            filter_opts = ["All"] + [f"✓ {major_short.get(mc,mc)}" for mc in sel_majors]
            mf = st.radio("Filter", filter_opts, horizontal=True, key=f"{key_prefix}_mf")

            if mf != "All":
                for mc in sel_majors:
                    if f"✓ {major_short.get(mc,mc)}" == mf:
                        # find the column in df_mod by matching header text
                        for col in df_mod.columns:
                            if pd.notna(col) and str(major_short.get(mc,"")).lower() in str(col).lower():
                                try:
                                    df_mod = df_mod[df_mod[col] == True]
                                except Exception:
                                    pass
                                break

        # Type filter (BW / IBW / GMC / GIP)
        type_col = next((c for c in df_mod.columns if pd.notna(c) and
                         any(t in str(c).upper() for t in ["TYPE","MC TYPE"])), None)
        if type_col:
            types = sorted(df_mod[type_col].dropna().unique().tolist())
            if types:
                sel_types = st.multiselect("Course Type", types, default=types, key=f"{key_prefix}_t")
                df_mod = df_mod[df_mod[type_col].isin(sel_types)]

        st.caption(f"Showing {len(df_mod)} modular courses")
        st.dataframe(df_mod, use_container_width=True, hide_index=True, height=500)

    with subtab_a:
        show_modular(df_m26, "m26")
    with subtab_b:
        show_modular(df_m25, "m25")


# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown(
    '<p style="text-align:center;color:#999;font-size:12px">'
    "Wharton EMBA Elective Planner &nbsp;·&nbsp; WEMBA Cohort 51 &nbsp;·&nbsp; "
    "Data: Wharton Year 2 Course Planning Workbook</p>",
    unsafe_allow_html=True,
)
