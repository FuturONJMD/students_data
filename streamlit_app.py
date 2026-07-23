import os
import pandas as pd
import streamlit as st
import altair as alt
from openpyxl import load_workbook
from pathlib import Path
from datetime import datetime

st.set_page_config(
    page_title="FuturON Preschool - Student Dashboard",
    page_icon=":material/school:",
    layout="wide",
    initial_sidebar_state="expanded",
)

DATA_FILE = Path(__file__).parent / "data.xlsx"
DAYS_ORDER = ["MONDAY", "TUESDAY", "WEDNESDAY", "THURSDAY", "FRIDAY", "SATURDAY"]

# =============================================================================
# Custom CSS to match reference dashboard
# =============================================================================

st.markdown("""
<style>
    /* Main background */
    .stApp {
        background-color: #0a0e1a;
    }
    
    /* Sidebar styling */
    section[data-testid="stSidebar"] {
        background-color: #0d1117;
        border-right: 1px solid #1a1f2e;
    }
    
    section[data-testid="stSidebar"] .stMarkdown h1,
    section[data-testid="stSidebar"] .stMarkdown h2,
    section[data-testid="stSidebar"] .stMarkdown h3 {
        color: #ffffff;
    }
    
    /* Card styling */
    div[data-testid="stVerticalBlock"] > div[data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #111827;
        border: 1px solid #1f2937;
        border-radius: 12px;
    }
    
    /* Metric styling */
    div[data-testid="stMetric"] {
        background-color: transparent;
        padding: 0;
    }
    
    div[data-testid="stMetric"] label {
        color: #9ca3af;
        font-size: 0.75rem;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }
    
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] {
        color: #ffffff;
        font-size: 1.5rem;
        font-weight: 700;
    }
    
    /* Headers */
    .main h1 {
        color: #ffffff;
        font-weight: 700;
    }
    
    .main h2, .main h3 {
        color: #e5e7eb;
    }
    
    /* Section headers */
    .section-header {
        color: #9ca3af;
        font-size: 0.7rem;
        text-transform: uppercase;
        letter-spacing: 0.1em;
        margin-bottom: 0.5rem;
        font-weight: 600;
    }
    
    /* KPI Card */
    .kpi-card {
        background: linear-gradient(135deg, #111827 0%, #1a1f3a 100%);
        border: 1px solid #1f2937;
        border-radius: 12px;
        padding: 1.2rem;
        text-align: center;
    }
    
    .kpi-value {
        font-size: 2rem;
        font-weight: 700;
        margin: 0.3rem 0;
    }
    
    .kpi-label {
        font-size: 0.75rem;
        color: #9ca3af;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }
    
    .kpi-sublabel {
        font-size: 0.7rem;
        color: #6b7280;
        margin-top: 0.3rem;
    }
    
    /* Color accents */
    .accent-purple { color: #8b5cf6; }
    .accent-green { color: #10b981; }
    .accent-blue { color: #3b82f6; }
    .accent-orange { color: #f59e0b; }
    .accent-pink { color: #ec4899; }
    .accent-cyan { color: #06b6d4; }
    
    .border-purple { border-bottom: 3px solid #8b5cf6; }
    .border-green { border-bottom: 3px solid #10b981; }
    .border-blue { border-bottom: 3px solid #3b82f6; }
    .border-orange { border-bottom: 3px solid #f59e0b; }
    .border-pink { border-bottom: 3px solid #ec4899; }
    .border-cyan { border-bottom: 3px solid #06b6d4; }
    
    /* Greeting card */
    .greeting-card {
        background: linear-gradient(135deg, #111827 0%, #1a1040 100%);
        border: 1px solid #2d1b69;
        border-radius: 16px;
        padding: 1.5rem 2rem;
        margin-bottom: 1rem;
    }
    
    .greeting-title {
        font-size: 1.4rem;
        font-weight: 600;
        color: #ffffff;
        margin: 0;
    }
    
    .greeting-subtitle {
        font-size: 0.9rem;
        color: #9ca3af;
        margin-top: 0.3rem;
    }
    
    /* Day card */
    .day-card {
        background: #111827;
        border: 1px solid #1f2937;
        border-radius: 12px;
        padding: 1rem 1.2rem;
        margin-bottom: 0.5rem;
    }
    
    .day-name {
        font-size: 0.85rem;
        font-weight: 600;
        color: #8b5cf6;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }
    
    .day-time {
        font-size: 0.75rem;
        color: #6b7280;
    }
    
    .day-detail {
        font-size: 0.8rem;
        color: #d1d5db;
        margin: 0.2rem 0;
    }
    
    .day-detail-label {
        color: #6b7280;
        font-size: 0.7rem;
    }
    
    /* Badge */
    .badge {
        display: inline-block;
        padding: 0.15rem 0.5rem;
        border-radius: 4px;
        font-size: 0.65rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }
    
    .badge-green { background: #064e3b; color: #6ee7b7; }
    .badge-yellow { background: #78350f; color: #fcd34d; }
    .badge-red { background: #7f1d1d; color: #fca5a5; }
    .badge-purple { background: #3b0764; color: #c4b5fd; }
    .badge-live { background: #064e3b; color: #34d399; border: 1px solid #10b981; }
    
    /* Navigation items */
    .nav-category {
        font-size: 0.65rem;
        color: #6b7280;
        text-transform: uppercase;
        letter-spacing: 0.1em;
        margin-top: 1.2rem;
        margin-bottom: 0.4rem;
        font-weight: 600;
    }
    
    /* Quick action grid */
    .quick-action {
        background: #111827;
        border: 1px solid #1f2937;
        border-radius: 12px;
        padding: 1rem;
        text-align: center;
        cursor: pointer;
    }
    
    .quick-action:hover {
        border-color: #374151;
        background: #1a2035;
    }
    
    .quick-action-icon {
        font-size: 1.5rem;
        margin-bottom: 0.3rem;
    }
    
    .quick-action-label {
        font-size: 0.8rem;
        color: #d1d5db;
    }
    
    /* Hide streamlit branding */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    
    /* Progress bar custom */
    .progress-bar {
        height: 4px;
        border-radius: 2px;
        margin-top: 0.3rem;
    }
    
    /* Table styling */
    .stDataFrame {
        border-radius: 8px;
    }
</style>
""", unsafe_allow_html=True)


# =============================================================================
# Data Loading
# =============================================================================


@st.cache_data
def load_all_students():
    wb = load_workbook(DATA_FILE, data_only=True)
    students_data = {}

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        weeks = []
        current_week = None
        headers = None

        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=True):
            row_list = list(row)

            if row_list[1] == "JULY" and any("WEEK" in str(c) for c in row_list if c):
                week_label = next(str(c) for c in row_list if c and "WEEK" in str(c))
                current_week = {"label": f"July {week_label}", "days": []}
                weeks.append(current_week)
                headers = None
                continue

            if any(str(c).strip() == "ARRIVAL TIME" for c in row_list if c):
                date_range = str(row_list[0]) if row_list[0] else ""
                if current_week:
                    current_week["date_range"] = date_range
                headers = True
                continue

            if headers and current_week and row_list[0] in DAYS_ORDER:
                day_data = {
                    "day": row_list[0],
                    "arrival_time": row_list[1],
                    "snacks": row_list[2],
                    "snack_completion": row_list[3],
                    "interested_in": row_list[4],
                    "lunch_completion": row_list[5],
                    "lunch": row_list[6],
                    "water_completion": row_list[7],
                    "bottle_refill": row_list[8],
                    "uniform": row_list[9],
                }
                current_week["days"].append(day_data)

        students_data[sheet_name] = weeks

    return students_data


def safe_pct(val):
    try:
        if val and val != "N/A":
            return float(val) * 100
    except (ValueError, TypeError):
        pass
    return 0


def format_time(val):
    if val is None or val == "N/A":
        return "N/A"
    if hasattr(val, "strftime"):
        return val.strftime("%I:%M %p")
    return str(val)


# =============================================================================
# Sidebar
# =============================================================================

students_data = load_all_students()

with st.sidebar:
    st.markdown("""
    <div style="display:flex; align-items:center; gap:12px; padding:0.5rem 0 1rem 0;">
        <div style="width:36px; height:36px; background:#6C63FF; border-radius:50%; display:flex; align-items:center; justify-content:center; font-weight:bold; color:white; font-size:0.9rem;">F</div>
        <div>
            <div style="color:#ffffff; font-weight:600; font-size:0.9rem;">FuturON Preschool</div>
            <div style="color:#6b7280; font-size:0.7rem;">Student Dashboard</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="nav-category">STUDENTS</div>', unsafe_allow_html=True)
    student_names = list(students_data.keys())
    selected_student = st.radio(
        "Select Student",
        student_names,
        index=0,
        label_visibility="collapsed",
    )

    st.markdown('<div class="nav-category">TIME PERIOD</div>', unsafe_allow_html=True)
    weeks = students_data.get(selected_student, [])
    week_labels = [w["label"] for w in weeks]
    selected_week_label = st.radio(
        "Select Week",
        week_labels,
        index=0 if week_labels else None,
        label_visibility="collapsed",
    )

    st.markdown('<div class="nav-category">VIEW</div>', unsafe_allow_html=True)
    page_view = st.radio(
        "Page",
        ["Overview", "Daily Details", "Analytics"],
        index=0,
        label_visibility="collapsed",
    )

    st.markdown("---")
    st.markdown("""
    <div style="text-align:center; padding:0.5rem;">
        <div style="font-size:0.7rem; color:#6b7280;">UKG Class | July 2026</div>
    </div>
    """, unsafe_allow_html=True)


# =============================================================================
# Get selected week data
# =============================================================================

selected_week = None
for w in weeks:
    if w["label"] == selected_week_label:
        selected_week = w
        break

if not selected_week:
    st.warning("No data available for this selection.")
    st.stop()

week_days = [d for d in selected_week["days"] if d["day"] != "SATURDAY" or d.get("snacks")]


# =============================================================================
# Header
# =============================================================================

header_cols = st.columns([4, 1])
with header_cols[0]:
    hour = datetime.now().hour
    greeting = "Good morning" if hour < 12 else "Good afternoon" if hour < 17 else "Good evening"
    st.markdown(f"""
    <div class="greeting-card">
        <div class="greeting-title">{greeting}, {selected_student.title()}</div>
        <div class="greeting-subtitle">Week report: {selected_week.get('date_range', '')} | {selected_week_label}</div>
        <div style="margin-top:0.8rem;">
            <div class="progress-bar" style="background: linear-gradient(90deg, #8b5cf6 0%, #6C63FF 60%, #1f2937 60%); width:200px;"></div>
        </div>
    </div>
    """, unsafe_allow_html=True)

with header_cols[1]:
    days_present = len([d for d in week_days if d.get("arrival_time") and d["arrival_time"] != "N/A"])
    total_days = len(week_days)
    attendance_pct = int((days_present / total_days * 100)) if total_days else 0
    badge_class = "badge-green" if attendance_pct >= 80 else "badge-yellow" if attendance_pct >= 60 else "badge-red"
    st.markdown(f"""
    <div style="text-align:center; padding-top:1rem;">
        <div style="font-size:2.5rem; font-weight:700; color:#10b981;">{attendance_pct}</div>
        <div style="font-size:0.7rem; color:#9ca3af; text-transform:uppercase;">Attendance %</div>
        <div style="margin-top:0.3rem;"><span class="badge {badge_class}">{'EXCELLENT' if attendance_pct >= 80 else 'GOOD' if attendance_pct >= 60 else 'NEEDS ATTENTION'}</span></div>
    </div>
    """, unsafe_allow_html=True)


# =============================================================================
# Overview Page
# =============================================================================

if page_view == "Overview":

    # KPI Cards Row
    st.markdown('<p class="section-header">WEEKLY PERFORMANCE OVERVIEW</p>', unsafe_allow_html=True)

    kpi_cols = st.columns(4)

    snack_avg = sum(safe_pct(d.get("snack_completion")) for d in week_days) / max(len(week_days), 1)
    lunch_avg = sum(safe_pct(d.get("lunch_completion")) for d in week_days) / max(len(week_days), 1)
    water_avg = sum(safe_pct(d.get("water_completion")) for d in week_days) / max(len(week_days), 1)
    bottle_total = sum(float(d.get("bottle_refill", 0) or 0) for d in week_days if d.get("bottle_refill") and d["bottle_refill"] != "N/A" and not hasattr(d["bottle_refill"], "year"))

    with kpi_cols[0]:
        st.markdown(f"""
        <div class="kpi-card border-purple">
            <div class="kpi-label">Snack Completion</div>
            <div class="kpi-value accent-purple">{snack_avg:.0f}%</div>
            <div class="kpi-sublabel">Average across week</div>
        </div>
        """, unsafe_allow_html=True)

    with kpi_cols[1]:
        st.markdown(f"""
        <div class="kpi-card border-green">
            <div class="kpi-label">Lunch Completion</div>
            <div class="kpi-value accent-green">{lunch_avg:.0f}%</div>
            <div class="kpi-sublabel">Average across week</div>
        </div>
        """, unsafe_allow_html=True)

    with kpi_cols[2]:
        st.markdown(f"""
        <div class="kpi-card border-blue">
            <div class="kpi-label">Water Intake</div>
            <div class="kpi-value accent-blue">{water_avg:.0f}%</div>
            <div class="kpi-sublabel">Hydration score</div>
        </div>
        """, unsafe_allow_html=True)

    with kpi_cols[3]:
        st.markdown(f"""
        <div class="kpi-card border-orange">
            <div class="kpi-label">Bottles Refilled</div>
            <div class="kpi-value accent-orange">{bottle_total:.0f}</div>
            <div class="kpi-sublabel">Total for the week</div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("")

    # =========================================================================
    # All Students - Completion Progress Bars
    # =========================================================================
    st.markdown('<p class="section-header">ALL STUDENTS - COMPLETION PROGRESS BARS</p>', unsafe_allow_html=True)

    with st.container(border=True):
        for sname, sweeks in students_data.items():
            for w in sweeks:
                if w["label"] == selected_week_label:
                    s_days = [d for d in w["days"] if d["day"] != "SATURDAY" or d.get("snacks")]
                    if s_days:
                        s_snack = sum(safe_pct(d.get("snack_completion")) for d in s_days) / len(s_days)
                        s_lunch = sum(safe_pct(d.get("lunch_completion")) for d in s_days) / len(s_days)
                        s_water = sum(safe_pct(d.get("water_completion")) for d in s_days) / len(s_days)
                        overall = (s_snack + s_lunch + s_water) / 3

                        is_selected = "border-left: 3px solid #8b5cf6; padding-left:8px;" if sname == selected_student else ""
                        name_color = "#ffffff" if sname == selected_student else "#d1d5db"

                        st.markdown(f"""
                        <div style="margin-bottom:1rem; {is_selected}">
                            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:0.3rem;">
                                <span style="color:{name_color}; font-weight:600; font-size:0.85rem;">{sname.title()}</span>
                                <span style="color:#9ca3af; font-size:0.75rem;">{overall:.0f}% overall</span>
                            </div>
                            <div style="display:flex; gap:6px; align-items:center;">
                                <div style="flex:1;">
                                    <div style="display:flex; justify-content:space-between; margin-bottom:2px;">
                                        <span style="font-size:0.6rem; color:#8b5cf6;">Snacks {s_snack:.0f}%</span>
                                    </div>
                                    <div style="height:6px; border-radius:3px; background:#1f2937; overflow:hidden;">
                                        <div style="height:100%; width:{s_snack}%; background:linear-gradient(90deg, #8b5cf6, #a78bfa); border-radius:3px;"></div>
                                    </div>
                                </div>
                                <div style="flex:1;">
                                    <div style="display:flex; justify-content:space-between; margin-bottom:2px;">
                                        <span style="font-size:0.6rem; color:#10b981;">Lunch {s_lunch:.0f}%</span>
                                    </div>
                                    <div style="height:6px; border-radius:3px; background:#1f2937; overflow:hidden;">
                                        <div style="height:100%; width:{s_lunch}%; background:linear-gradient(90deg, #10b981, #34d399); border-radius:3px;"></div>
                                    </div>
                                </div>
                                <div style="flex:1;">
                                    <div style="display:flex; justify-content:space-between; margin-bottom:2px;">
                                        <span style="font-size:0.6rem; color:#3b82f6;">Water {s_water:.0f}%</span>
                                    </div>
                                    <div style="height:6px; border-radius:3px; background:#1f2937; overflow:hidden;">
                                        <div style="height:100%; width:{s_water}%; background:linear-gradient(90deg, #3b82f6, #60a5fa); border-radius:3px;"></div>
                                    </div>
                                </div>
                            </div>
                        </div>
                        """, unsafe_allow_html=True)
                    break

    st.markdown("")

    # =========================================================================
    # Day-wise Percentage for Each Component
    # =========================================================================
    st.markdown('<p class="section-header">DAY-WISE COMPLETION PERCENTAGE</p>', unsafe_allow_html=True)

    with st.container(border=True):
        # Header row
        st.markdown("""
        <div style="display:grid; grid-template-columns: 1.2fr 1fr 1fr 1fr; gap:8px; padding:0.5rem 0; border-bottom:1px solid #1f2937; margin-bottom:0.5rem;">
            <div style="font-size:0.7rem; color:#6b7280; font-weight:600; text-transform:uppercase;">Day</div>
            <div style="font-size:0.7rem; color:#8b5cf6; font-weight:600; text-transform:uppercase;">Snacks %</div>
            <div style="font-size:0.7rem; color:#10b981; font-weight:600; text-transform:uppercase;">Lunch %</div>
            <div style="font-size:0.7rem; color:#3b82f6; font-weight:600; text-transform:uppercase;">Water %</div>
        </div>
        """, unsafe_allow_html=True)

        for day_data in week_days:
            day_name = day_data["day"]
            snack_pct = safe_pct(day_data.get("snack_completion"))
            lunch_pct = safe_pct(day_data.get("lunch_completion"))
            water_pct = safe_pct(day_data.get("water_completion"))

            st.markdown(f"""
            <div style="display:grid; grid-template-columns: 1.2fr 1fr 1fr 1fr; gap:8px; padding:0.6rem 0; border-bottom:1px solid #111827;">
                <div>
                    <div style="color:#ffffff; font-weight:600; font-size:0.85rem;">{day_name.title()}</div>
                    <div style="color:#6b7280; font-size:0.7rem;">{format_time(day_data.get('arrival_time'))}</div>
                </div>
                <div>
                    <div style="color:#ffffff; font-size:1.1rem; font-weight:700;">{snack_pct:.0f}%</div>
                    <div style="height:5px; border-radius:3px; background:#1f2937; margin-top:4px; overflow:hidden;">
                        <div style="height:100%; width:{snack_pct}%; background:#8b5cf6; border-radius:3px;"></div>
                    </div>
                </div>
                <div>
                    <div style="color:#ffffff; font-size:1.1rem; font-weight:700;">{lunch_pct:.0f}%</div>
                    <div style="height:5px; border-radius:3px; background:#1f2937; margin-top:4px; overflow:hidden;">
                        <div style="height:100%; width:{lunch_pct}%; background:#10b981; border-radius:3px;"></div>
                    </div>
                </div>
                <div>
                    <div style="color:#ffffff; font-size:1.1rem; font-weight:700;">{water_pct:.0f}%</div>
                    <div style="height:5px; border-radius:3px; background:#1f2937; margin-top:4px; overflow:hidden;">
                        <div style="height:100%; width:{water_pct}%; background:#3b82f6; border-radius:3px;"></div>
                    </div>
                </div>
            </div>
            """, unsafe_allow_html=True)

    st.markdown("")

    # Quick summary cards
    st.markdown('<p class="section-header">DAILY SNAPSHOT</p>', unsafe_allow_html=True)

    for day_data in week_days:
        day_name = day_data["day"]
        arrival = format_time(day_data.get("arrival_time"))
        snacks = day_data.get("snacks") or "N/A"
        lunch = day_data.get("lunch") or "N/A"
        interested = day_data.get("interested_in") or "N/A"
        uniform = day_data.get("uniform") or "N/A"
        snack_pct = safe_pct(day_data.get("snack_completion"))
        lunch_pct = safe_pct(day_data.get("lunch_completion"))
        water_pct = safe_pct(day_data.get("water_completion"))
        bottle = day_data.get("bottle_refill", "N/A")

        uniform_badge = ""
        if uniform == "YES":
            uniform_badge = '<span class="badge badge-green">Uniform</span>'
        elif "COLOUR" in str(uniform).upper():
            uniform_badge = '<span class="badge badge-purple">Color Day</span>'
        else:
            uniform_badge = f'<span class="badge badge-yellow">{uniform}</span>'

        cols = st.columns([1.2, 2, 2, 2, 1.5])
        with cols[0]:
            st.markdown(f"""
            <div style="padding:0.5rem 0;">
                <div class="day-name">{day_name}</div>
                <div class="day-time">Arrival: {arrival}</div>
            </div>
            """, unsafe_allow_html=True)
        with cols[1]:
            st.markdown(f"""
            <div style="padding:0.5rem 0;">
                <div class="day-detail-label">SNACKS ({snack_pct:.0f}%)</div>
                <div class="day-detail">{snacks}</div>
                <div style="height:5px; border-radius:3px; background:#1f2937; margin-top:4px; overflow:hidden;">
                    <div style="height:100%; width:{snack_pct}%; background:linear-gradient(90deg, #8b5cf6, #a78bfa); border-radius:3px;"></div>
                </div>
            </div>
            """, unsafe_allow_html=True)
        with cols[2]:
            st.markdown(f"""
            <div style="padding:0.5rem 0;">
                <div class="day-detail-label">LUNCH ({lunch_pct:.0f}%)</div>
                <div class="day-detail">{lunch}</div>
                <div style="height:5px; border-radius:3px; background:#1f2937; margin-top:4px; overflow:hidden;">
                    <div style="height:100%; width:{lunch_pct}%; background:linear-gradient(90deg, #10b981, #34d399); border-radius:3px;"></div>
                </div>
            </div>
            """, unsafe_allow_html=True)
        with cols[3]:
            st.markdown(f"""
            <div style="padding:0.5rem 0;">
                <div class="day-detail-label">INTERESTED IN</div>
                <div class="day-detail">{interested}</div>
                <div class="day-detail-label" style="margin-top:0.2rem;">Water: {water_pct:.0f}% | Bottles: {bottle}</div>
            </div>
            """, unsafe_allow_html=True)
        with cols[4]:
            st.markdown(f"""
            <div style="padding:0.8rem 0;">
                {uniform_badge}
            </div>
            """, unsafe_allow_html=True)

        st.markdown('<hr style="border:none; border-top:1px solid #1f2937; margin:0;">', unsafe_allow_html=True)


# =============================================================================
# Daily Details Page
# =============================================================================

elif page_view == "Daily Details":

    st.markdown('<p class="section-header">DETAILED DAILY REPORT</p>', unsafe_allow_html=True)

    for day_data in week_days:
        day_name = day_data["day"]
        arrival = format_time(day_data.get("arrival_time"))
        snacks = day_data.get("snacks") or "N/A"
        lunch = day_data.get("lunch") or "N/A"
        interested = day_data.get("interested_in") or "N/A"
        uniform = day_data.get("uniform") or "N/A"
        snack_pct = safe_pct(day_data.get("snack_completion"))
        lunch_pct = safe_pct(day_data.get("lunch_completion"))
        water_pct = safe_pct(day_data.get("water_completion"))
        bottle = day_data.get("bottle_refill", "N/A")

        with st.container(border=True):
            st.markdown(f"""
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:0.5rem;">
                <div class="day-name" style="font-size:1rem;">{day_name}</div>
                <div class="day-time">Arrival: {arrival}</div>
            </div>
            """, unsafe_allow_html=True)

            detail_cols = st.columns(5)

            with detail_cols[0]:
                st.markdown(f"""
                <div>
                    <div class="day-detail-label">SNACKS</div>
                    <div style="color:#ffffff; font-weight:600; font-size:0.9rem;">{snacks}</div>
                    <div style="color:#8b5cf6; font-size:0.8rem; font-weight:600;">{snack_pct:.0f}%</div>
                </div>
                """, unsafe_allow_html=True)

            with detail_cols[1]:
                st.markdown(f"""
                <div>
                    <div class="day-detail-label">LUNCH</div>
                    <div style="color:#ffffff; font-weight:600; font-size:0.9rem;">{lunch}</div>
                    <div style="color:#10b981; font-size:0.8rem; font-weight:600;">{lunch_pct:.0f}%</div>
                </div>
                """, unsafe_allow_html=True)

            with detail_cols[2]:
                st.markdown(f"""
                <div>
                    <div class="day-detail-label">INTERESTED IN</div>
                    <div style="color:#ffffff; font-weight:600; font-size:0.9rem;">{interested}</div>
                </div>
                """, unsafe_allow_html=True)

            with detail_cols[3]:
                st.markdown(f"""
                <div>
                    <div class="day-detail-label">WATER INTAKE</div>
                    <div style="color:#3b82f6; font-weight:600; font-size:0.9rem;">{water_pct:.0f}%</div>
                    <div style="color:#6b7280; font-size:0.75rem;">Bottles: {bottle}</div>
                </div>
                """, unsafe_allow_html=True)

            with detail_cols[4]:
                st.markdown(f"""
                <div>
                    <div class="day-detail-label">UNIFORM</div>
                    <div style="color:#ffffff; font-weight:600; font-size:0.9rem;">{uniform}</div>
                </div>
                """, unsafe_allow_html=True)


# =============================================================================
# Analytics Page
# =============================================================================

elif page_view == "Analytics":

    st.markdown('<p class="section-header">WEEKLY ANALYTICS</p>', unsafe_allow_html=True)

    # Completion chart
    chart_data = []
    for d in week_days:
        day = d["day"]
        chart_data.append({"Day": day.title(), "Category": "Snacks", "Completion": safe_pct(d.get("snack_completion"))})
        chart_data.append({"Day": day.title(), "Category": "Lunch", "Completion": safe_pct(d.get("lunch_completion"))})
        chart_data.append({"Day": day.title(), "Category": "Water", "Completion": safe_pct(d.get("water_completion"))})

    df_chart = pd.DataFrame(chart_data)

    col1, col2 = st.columns(2)

    with col1:
        with st.container(border=True):
            st.markdown("**Daily Completion Rates**")
            chart = (
                alt.Chart(df_chart)
                .mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4, opacity=0.85)
                .encode(
                    x=alt.X("Day:N", sort=["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"], title=None),
                    y=alt.Y("Completion:Q", title=None, scale=alt.Scale(domain=[0, 100])),
                    color=alt.Color(
                        "Category:N",
                        scale=alt.Scale(
                            domain=["Snacks", "Lunch", "Water"],
                            range=["#8b5cf6", "#10b981", "#3b82f6"],
                        ),
                        legend=alt.Legend(orient="bottom"),
                    ),
                    xOffset="Category:N",
                    tooltip=["Day:N", "Category:N", alt.Tooltip("Completion:Q", format=".0f")],
                )
                .properties(height=250)
                .configure_axis(gridColor="#1f2937", labelColor="#9ca3af", titleColor="#9ca3af")
                .configure_view(strokeWidth=0)
            )
            st.altair_chart(chart, use_container_width=True)

    with col2:
        with st.container(border=True):
            st.markdown("**Bottle Refills by Day**")
            bottle_data = []
            for d in week_days:
                bottle_val = d.get("bottle_refill", 0)
                try:
                    if bottle_val and bottle_val != "N/A" and not hasattr(bottle_val, "year"):
                        bottle_data.append({"Day": d["day"].title(), "Bottles": float(bottle_val)})
                    else:
                        bottle_data.append({"Day": d["day"].title(), "Bottles": 0})
                except (ValueError, TypeError):
                    bottle_data.append({"Day": d["day"].title(), "Bottles": 0})

            df_bottles = pd.DataFrame(bottle_data)
            bottle_chart = (
                alt.Chart(df_bottles)
                .mark_bar(cornerRadiusTopLeft=6, cornerRadiusTopRight=6, color="#f59e0b")
                .encode(
                    x=alt.X("Day:N", sort=["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"], title=None),
                    y=alt.Y("Bottles:Q", title=None),
                    tooltip=["Day:N", "Bottles:Q"],
                )
                .properties(height=250)
                .configure_axis(gridColor="#1f2937", labelColor="#9ca3af")
                .configure_view(strokeWidth=0)
            )
            st.altair_chart(bottle_chart, use_container_width=True)

    # Snacks and lunch details table
    st.markdown("")
    st.markdown('<p class="section-header">COMPLETE WEEKLY DATA</p>', unsafe_allow_html=True)

    with st.container(border=True):
        table_rows = []
        for d in week_days:
            table_rows.append({
                "Day": d["day"].title(),
                "Arrival Time": format_time(d.get("arrival_time")),
                "Snacks": d.get("snacks") or "N/A",
                "Snack %": f"{safe_pct(d.get('snack_completion')):.0f}%",
                "Interested In": d.get("interested_in") or "N/A",
                "Lunch": d.get("lunch") or "N/A",
                "Lunch %": f"{safe_pct(d.get('lunch_completion')):.0f}%",
                "Water %": f"{safe_pct(d.get('water_completion')):.0f}%",
                "Bottles": d.get("bottle_refill", "N/A"),
                "Uniform": d.get("uniform") or "N/A",
            })
        st.dataframe(pd.DataFrame(table_rows), use_container_width=True, hide_index=True)

    # Cross-student comparison
    st.markdown("")
    st.markdown('<p class="section-header">STUDENT COMPARISON (THIS WEEK)</p>', unsafe_allow_html=True)

    with st.container(border=True):
        compare_data = []
        for sname, sweeks in students_data.items():
            for w in sweeks:
                if w["label"] == selected_week_label:
                    s_days = [d for d in w["days"] if d["day"] != "SATURDAY" or d.get("snacks")]
                    if s_days:
                        s_snack = sum(safe_pct(d.get("snack_completion")) for d in s_days) / len(s_days)
                        s_lunch = sum(safe_pct(d.get("lunch_completion")) for d in s_days) / len(s_days)
                        s_water = sum(safe_pct(d.get("water_completion")) for d in s_days) / len(s_days)
                        compare_data.append({"Student": sname.title(), "Snack %": s_snack, "Lunch %": s_lunch, "Water %": s_water})

        if compare_data:
            df_compare = pd.DataFrame(compare_data)
            melted = df_compare.melt(id_vars=["Student"], var_name="Category", value_name="Completion")

            compare_chart = (
                alt.Chart(melted)
                .mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4, opacity=0.85)
                .encode(
                    x=alt.X("Student:N", title=None),
                    y=alt.Y("Completion:Q", title="Completion %", scale=alt.Scale(domain=[0, 100])),
                    color=alt.Color(
                        "Category:N",
                        scale=alt.Scale(
                            domain=["Snack %", "Lunch %", "Water %"],
                            range=["#8b5cf6", "#10b981", "#3b82f6"],
                        ),
                        legend=alt.Legend(orient="bottom"),
                    ),
                    xOffset="Category:N",
                    tooltip=["Student:N", "Category:N", alt.Tooltip("Completion:Q", format=".0f")],
                )
                .properties(height=280)
                .configure_axis(gridColor="#1f2937", labelColor="#9ca3af", titleColor="#9ca3af")
                .configure_view(strokeWidth=0)
            )
            st.altair_chart(compare_chart, use_container_width=True)


# =============================================================================
# Footer
# =============================================================================

st.markdown("")
st.markdown("""
<div style="text-align:center; padding:2rem 0 1rem 0; border-top:1px solid #1f2937; margin-top:2rem;">
    <div style="color:#6b7280; font-size:0.75rem;">FuturON Preschool - Jamma La Madugu</div>
    <div style="color:#4b5563; font-size:0.65rem; margin-top:0.2rem;">Student Daily Updates Dashboard | UKG Class | July 2026</div>
</div>
""", unsafe_allow_html=True)
