import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import date
import os

st.set_page_config(
    page_title="EduPro – School Management",
    page_icon="🏫",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"] { font-family: 'Inter', sans-serif !important; }
.block-container { padding-top: 3.5rem !important; padding-bottom: 2rem !important; max-width: 1380px; }
[data-testid="stSidebar"] { background: #0f172a !important; }
[data-testid="stSidebar"] > div { background: #0f172a !important; }
[data-testid="stSidebar"] * { color: #94a3b8 !important; }
[data-testid="stSidebar"] .stRadio > label { display: none; }
[data-testid="stSidebar"] .stRadio label[data-baseweb="radio"] {
    background: transparent; border-radius: 8px; padding: 10px 14px !important;
    margin: 2px 0 !important; cursor: pointer; transition: all 0.15s; border: 1px solid transparent;
}
[data-testid="stSidebar"] .stRadio label[data-baseweb="radio"]:hover { background: #1e293b !important; }
[data-testid="stSidebar"] .stRadio label[data-baseweb="radio"][aria-checked="true"] {
    background: linear-gradient(135deg,#059669,#10b981) !important; border-color:#34d399 !important;
}
[data-testid="stSidebar"] .stRadio label[data-baseweb="radio"][aria-checked="true"] * { color:white !important; }
[data-testid="stSidebar"] .stRadio [data-testid="stMarkdownContainer"] p { font-size:0.88rem !important; font-weight:500; }
.page-title { font-size:1.7rem; font-weight:800; color:#0f172a; line-height:1.2; margin-bottom:2px; }
.page-sub   { font-size:0.84rem; color:#64748b; margin-bottom:1.4rem; }
[data-testid="stMetric"] {
    background:white !important; border-radius:14px !important;
    padding:18px 20px !important; border:1px solid #e2e8f0 !important;
    box-shadow:0 1px 4px rgba(15,23,42,0.06) !important;
}
[data-testid="stMetricValue"] { font-size:1.6rem !important; font-weight:800 !important; color:#0f172a !important; }
[data-testid="stMetricLabel"] { font-size:0.75rem !important; font-weight:600 !important; color:#64748b !important; text-transform:uppercase; letter-spacing:0.04em; }
.stTabs [data-baseweb="tab-list"] { background:#f1f5f9; border-radius:10px; padding:4px; gap:2px; margin-bottom:1.2rem; border:none !important; }
.stTabs [data-baseweb="tab"] { border-radius:8px !important; color:#64748b !important; font-weight:500 !important; font-size:0.85rem !important; padding:8px 20px !important; background:transparent !important; }
.stTabs [aria-selected="true"] { background:white !important; color:#0f172a !important; box-shadow:0 1px 4px rgba(0,0,0,0.08) !important; font-weight:600 !important; }
.stButton > button {
    background:linear-gradient(135deg,#059669,#10b981) !important; color:white !important;
    border:none !important; border-radius:8px !important; font-weight:600 !important;
    font-size:0.88rem !important; transition:all 0.2s !important;
    box-shadow:0 2px 8px rgba(16,185,129,0.3) !important;
}
.stButton > button:hover { transform:translateY(-1px) !important; }
div[data-testid="stDataFrame"] { border-radius:12px !important; overflow:hidden !important; border:1px solid #e2e8f0 !important; }
.info-box   { background:#f0fdf4; border-left:4px solid #10b981; border-radius:0 8px 8px 0; padding:12px 16px; margin:10px 0; font-size:0.84rem; color:#065f46; }
.warn-box   { background:#fff7ed; border-left:4px solid #f59e0b; border-radius:0 8px 8px 0; padding:12px 16px; margin:10px 0; font-size:0.84rem; color:#92400e; }
.danger-box { background:#fef2f2; border-left:4px solid #ef4444; border-radius:0 8px 8px 0; padding:12px 16px; margin:10px 0; font-size:0.84rem; color:#991b1b; }
.badge { display:inline-block; padding:3px 10px; border-radius:20px; font-size:0.75rem; font-weight:600; }
.bg { background:#d1fae5; color:#065f46; }
.br { background:#fee2e2; color:#991b1b; }
.bb { background:#dbeafe; color:#1e40af; }
.ba { background:#fef3c7; color:#92400e; }
.top-card { background:white; border-radius:12px; padding:20px; border:1px solid #e2e8f0; text-align:center; }
hr.light { border:none; border-top:1px solid #f1f5f9; margin:14px 0; }
</style>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# DATA LAYER — Excel primary storage
# ══════════════════════════════════════════════════════════════════════════════
DB_PATH = os.path.join(os.path.dirname(__file__), "school_data_v2.xlsx")

@st.cache_data(ttl=10)
def load(sheet): return pd.read_excel(DB_PATH, sheet_name=sheet)

def save(df, sheet):
    with pd.ExcelWriter(DB_PATH, engine="openpyxl", mode="a", if_sheet_exists="replace") as w:
        df.to_excel(w, sheet_name=sheet, index=False)
    st.cache_data.clear()

def next_id(df):
    if df.empty or "id" not in df.columns: return 1
    return int(pd.to_numeric(df["id"], errors="coerce").max()) + 1

def get_students():   return load("students")
def get_payments():   return load("payments")
def get_attendance(): return load("attendance")
def get_expenses():   return load("expenses")
def get_debts():      return load("debts")
def get_users():      return load("users")
def get_tests():
    try:    return load("tests")
    except: return pd.DataFrame(columns=["id","student_id","student_name","class","test_type","subject","date","marks","total_marks","note"])

def fmt_id(i): return f"STU-{int(i):03d}"

# ── Type-safe merge helper — fixes the int64/object ValueError ───────────────
def safe_merge(left, right, left_on, right_on, how="left"):
    """Merge two DataFrames ensuring join key types match (both cast to str)."""
    left  = left.copy();  left[left_on]   = left[left_on].astype(str)
    right = right.copy(); right[right_on] = right[right_on].astype(str)
    return left.merge(right, left_on=left_on, right_on=right_on, how=how)

# ── fee_summary uses each student's own monthly_fee field ────────────────────
def fee_summary(students_df, payments_df, months=3):
    p = payments_df.copy()
    p["amount"]     = pd.to_numeric(p["amount"],     errors="coerce").fillna(0)
    p["student_id"] = p["student_id"].astype(str)   # always string for merge
    pay_sum = p.groupby("student_id")["amount"].sum().reset_index()
    pay_sum.columns = ["id_str","total_paid"]

    df = students_df.copy()
    df["id"]    = pd.to_numeric(df["id"], errors="coerce")
    df["id_str"]= df["id"].astype(str)

    # per-student monthly_fee (default 2000 if column missing)
    if "monthly_fee" not in df.columns:
        df["monthly_fee"] = 2000
    df["monthly_fee"] = pd.to_numeric(df["monthly_fee"], errors="coerce").fillna(2000)
    df["total_fee"]   = df["monthly_fee"] * months

    df = df.merge(pay_sum, on="id_str", how="left")
    df["total_paid"] = df["total_paid"].fillna(0)
    df["remaining"]  = (df["total_fee"] - df["total_paid"]).clip(lower=0)
    df["fee_status"] = df.apply(
        lambda r: "Paid" if r["remaining"]<=0 else ("Partial" if r["total_paid"]>0 else "Unpaid"), axis=1)
    return df

def chart_style(fig, h=300):
    fig.update_layout(
        paper_bgcolor="white", plot_bgcolor="white", height=h,
        margin=dict(t=48,b=24,l=16,r=16),
        font=dict(family="Inter",size=12,color="#475569"),
        title_font=dict(size=14,color="#0f172a",family="Inter"),
        legend=dict(bgcolor="rgba(0,0,0,0)",font=dict(size=11)),
    )
    fig.update_xaxes(showgrid=False, linecolor="#f1f5f9", tickfont=dict(size=11))
    fig.update_yaxes(gridcolor="#f8fafc", linecolor="rgba(0,0,0,0)", tickfont=dict(size=11))
    return fig

def ph(title, sub):
    st.markdown(f'<div class="page-title">{title}</div><div class="page-sub">{sub}</div>', unsafe_allow_html=True)

def make_tabs(tab_labels, state_key):
    if state_key not in st.session_state: st.session_state[state_key] = 0
    cols = st.columns(len(tab_labels))
    for i,(col,label) in enumerate(zip(cols,tab_labels)):
        with col:
            if st.button(label, key=f"{state_key}_btn_{i}", use_container_width=True,
                         type="primary" if st.session_state[state_key]==i else "secondary"):
                st.session_state[state_key]=i; st.rerun()
    st.markdown("<hr class='light'>", unsafe_allow_html=True)
    return st.session_state[state_key]

# ══════════════════════════════════════════════════════════════════════════════
# GOOGLE SHEETS BACKUP FUNCTION
# ══════════════════════════════════════════════════════════════════════════════
GSHEETS_ENABLED = False   # Set True and fill in details below to enable backup
SPREADSHEET_NAME = "EduPro"
CREDS_FILE       = "credentials.json"   # path to your service account JSON
SHEET_NAMES      = ["students","payments","attendance","expenses","debts","tests","users"]

def backup_to_gsheets():
    """Push all Excel sheets to Google Sheets in one go."""
    try:
        import gspread
        from google.oauth2.service_account import Credentials
        scope = ["https://www.googleapis.com/auth/spreadsheets",
                 "https://www.googleapis.com/auth/drive"]
        creds  = Credentials.from_service_account_file(CREDS_FILE, scopes=scope)
        client = gspread.authorize(creds)
        ss     = client.open(SPREADSHEET_NAME)

        pushed = []
        for sname in SHEET_NAMES:
            try:
                df = load(sname)
            except Exception:
                continue
            try:
                ws = ss.worksheet(sname)
            except Exception:
                ws = ss.add_worksheet(title=sname, rows=1000, cols=30)
            df_str = df.fillna("").astype(str)
            values = [df_str.columns.tolist()] + df_str.values.tolist()
            ws.clear()
            if values: ws.update(values, "A1")
            pushed.append(sname)

        return True, f"✅ Backed up: {', '.join(pushed)}"
    except ImportError:
        return False, "❌ gspread not installed. Run: pip install gspread google-auth"
    except FileNotFoundError:
        return False, f"❌ credentials.json not found. Place your service account file as '{CREDS_FILE}'"
    except Exception as e:
        return False, f"❌ Backup failed: {str(e)}"

# ══════════════════════════════════════════════════════════════════════════════
# AUTH
# ══════════════════════════════════════════════════════════════════════════════
if "logged_in" not in st.session_state:
    st.session_state.update(logged_in=False, role=None, username=None, display_name=None)

def login_page():
    st.markdown("""
    <style>
    .main,.stApp { background:#f8fafc !important; }
    .block-container { max-width:460px !important; padding-top:6vh !important; }
    .stTextInput div[data-baseweb="input"] ~ div { display:none !important; }
    .stTextInput [class*="instruction"] { display:none !important; }
    p[data-testid="InputInstructions"] { display:none !important; }
    small { display:none !important; }
    </style>""", unsafe_allow_html=True)
    st.markdown("""
    <div style='text-align:center;margin-bottom:2.5rem;'>
      <div style='width:76px;height:76px;background:linear-gradient(135deg,#059669,#10b981);
                  border-radius:22px;display:inline-flex;align-items:center;justify-content:center;
                  font-size:2.2rem;margin-bottom:16px;box-shadow:0 8px 28px rgba(16,185,129,0.35);'>🏫</div>
      <div style='font-size:2.1rem;font-weight:800;color:#0f172a;'>EduPro</div>
      <div style='color:#94a3b8;font-size:0.8rem;margin-top:5px;letter-spacing:0.12em;font-weight:600;'>SCHOOL MANAGEMENT SYSTEM</div>
    </div>
    <div style='background:white;border:1.5px solid #e2e8f0;border-radius:18px;padding:32px 36px;
                box-shadow:0 4px 28px rgba(15,23,42,0.09);'>
    """, unsafe_allow_html=True)
    with st.form("login_form", clear_on_submit=False):
        u = st.text_input("Username", placeholder="Enter your username")
        st.markdown("<div style='height:8px'></div>", unsafe_allow_html=True)
        p = st.text_input("Password", type="password", placeholder="Enter your password")
        st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
        if st.form_submit_button("Sign In  →", use_container_width=True):
            users = get_users()
            m = users[(users["username"]==u) & (users["password"]==p)]
            if not m.empty:
                st.session_state.update(logged_in=True, role=str(m.iloc[0]["role"]),
                                        username=u, display_name=str(m.iloc[0]["name"]))
                st.rerun()
            else:
                st.error("❌ Invalid username or password")
    st.markdown("</div>", unsafe_allow_html=True)
    st.markdown("<div style='text-align:center;color:#94a3b8;font-size:0.76rem;margin-top:14px;'>admin / admin123 &nbsp;·&nbsp; teacher1 / teach123</div>", unsafe_allow_html=True)

if not st.session_state.logged_in:
    login_page(); st.stop()

# ══════════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown(f"""
    <div style='padding:20px 12px 14px;border-bottom:1px solid #1e293b;margin-bottom:14px;'>
      <div style='font-size:1.4rem;font-weight:800;color:#f1f5f9;'>🏫 EduPro</div>
      <div style='font-size:0.66rem;color:#334155;letter-spacing:0.08em;'>SCHOOL MANAGEMENT</div>
    </div>
    <div style='background:#1e293b;border-radius:10px;padding:12px 14px;margin:0 4px 20px;'>
      <div style='font-size:0.68rem;color:#475569;text-transform:uppercase;letter-spacing:0.06em;margin-bottom:3px;'>Logged in as</div>
      <div style='font-weight:600;color:#f1f5f9;font-size:0.88rem;'>{st.session_state.display_name}</div>
      <div style='margin-top:6px;'>
        <span style='background:#059669;color:white;border-radius:20px;padding:2px 10px;font-size:0.68rem;font-weight:700;'>
          {st.session_state.role.upper()}
        </span>
      </div>
    </div>""", unsafe_allow_html=True)

    all_pages     = ["📊  Dashboard","🎓  Students","💰  Payments","✅  Attendance","📝  Tests","💸  Expenses","💳  Debts"]
    teacher_pages = ["📊  Dashboard","✅  Attendance","📝  Tests"]
    pages = all_pages if st.session_state.role=="admin" else teacher_pages
    page  = st.radio("nav", pages, label_visibility="collapsed")

    st.markdown("<div style='margin-top:20px;'></div>", unsafe_allow_html=True)
    if st.button("🚪  Logout", use_container_width=True):
        st.session_state.logged_in=False; st.rerun()

    st.markdown("""
    <div style='margin-top:32px;padding:12px 14px;border-top:1px solid #1e293b;'>
      <div style='font-size:0.66rem;color:#334155;text-transform:uppercase;letter-spacing:0.08em;margin-bottom:6px;'>Developed by</div>
      <div style='font-weight:700;color:#10b981;font-size:0.85rem;'>M. Ilyas Arain</div>
      <div style='font-size:0.75rem;color:#475569;margin-top:3px;'>📞 +92197750911</div>
    </div>""", unsafe_allow_html=True)

if "current_page" not in st.session_state or st.session_state.current_page != page:
    for k in ["students_tab","payments_tab","attendance_tab","tests_tab","expenses_tab","debts_tab"]:
        st.session_state[k] = 0
    st.session_state.current_page = page

# ══════════════════════════════════════════════════════════════════════════════
# DASHBOARD
# ══════════════════════════════════════════════════════════════════════════════
if "Dashboard" in page:
    # ── Backup button ─────────────────────────────────────────────────────────
    top_left, top_right = st.columns([6,1])
    with top_right:
        if st.button("☁️  Backup to Google Sheets"):
            with st.spinner("Backing up all data..."):
                ok, msg = backup_to_gsheets()
            if ok: st.success(msg)
            else:  st.error(msg)

    ph("📊 Dashboard", f"Welcome back, {st.session_state.display_name}")

    students   = get_students()
    payments   = get_payments()
    attendance = get_attendance()
    expenses   = get_expenses()
    debts      = get_debts()

    payments["amount"] = pd.to_numeric(payments["amount"],errors="coerce").fillna(0)
    expenses["amount"] = pd.to_numeric(expenses["amount"],errors="coerce").fillna(0)
    debts["amount"]    = pd.to_numeric(debts["amount"],   errors="coerce").fillna(0)

    fs      = fee_summary(students, payments)
    att_pct = round(len(attendance[attendance["status"]=="Present"]) / max(len(attendance),1)*100,1)

    r1c1,r1c2,r1c3 = st.columns(3)
    r1c1.metric("🎓 Total Students", len(students))
    r1c2.metric("✅ Attendance Rate", f"{att_pct}%")
    r1c3.metric("💰 Fees Collected",  f"Rs {fs['total_paid'].sum():,.0f}")
    st.markdown("<div style='margin-top:12px;'></div>", unsafe_allow_html=True)
    r2c1,r2c2,r2c3 = st.columns(3)
    r2c1.metric("⚠️ Outstanding",     f"Rs {fs['remaining'].sum():,.0f}")
    r2c2.metric("✅ Fully Paid",       len(fs[fs["fee_status"]=="Paid"]))
    r2c3.metric("❌ Fee Pending",      len(fs[fs["fee_status"]!="Paid"]))
    st.markdown("<div style='margin-top:24px;'></div>", unsafe_allow_html=True)

    c1,c2 = st.columns(2)
    with c1:
        fig = px.bar(fs, x="name", y=["total_paid","remaining"], barmode="stack",
                     title="Fee Status per Student",
                     color_discrete_map={"total_paid":"#10b981","remaining":"#fca5a5"},
                     labels={"value":"Rs","name":"","variable":""})
        fig.for_each_trace(lambda t: t.update(name={"total_paid":"Paid","remaining":"Remaining"}[t.name]))
        fig.update_layout(legend=dict(orientation="h",y=-0.25,x=0))
        st.plotly_chart(chart_style(fig), use_container_width=True)
    with c2:
        att_c = attendance["status"].value_counts().reset_index()
        att_c.columns = ["status","count"]
        fig2 = px.pie(att_c, names="status", values="count", title="Attendance Split", hole=0.52,
                      color="status", color_discrete_map={"Present":"#10b981","Absent":"#ef4444"})
        fig2.update_traces(textposition="inside", textinfo="percent+label")
        fig2.update_layout(legend=dict(orientation="h",y=-0.15))
        st.plotly_chart(chart_style(fig2), use_container_width=True)
    c3,c4 = st.columns(2)
    with c3:
        eg = expenses.groupby("type")["amount"].sum().reset_index()
        fig3 = px.pie(eg, names="type", values="amount", title="Expenses Breakdown", hole=0.45,
                      color_discrete_map={"Food":"#f59e0b","Academy":"#6366f1","Other":"#94a3b8"})
        fig3.update_traces(textposition="inside", textinfo="percent+label")
        st.plotly_chart(chart_style(fig3), use_container_width=True)
    with c4:
        mt = payments["method"].value_counts().reset_index(); mt.columns=["method","count"]
        fig4 = px.bar(mt, x="method", y="count", title="Payment Methods",
                      color_discrete_sequence=["#6366f1","#10b981","#f59e0b"])
        st.plotly_chart(chart_style(fig4), use_container_width=True)

    pending = fs[fs["fee_status"]!="Paid"][["name","class","phone","total_paid","remaining","fee_status"]]
    if not pending.empty:
        st.markdown("### ⚠️ Students with Pending Fees")
        st.dataframe(pending.rename(columns={"name":"Name","class":"Class","phone":"Phone",
            "total_paid":"Paid (Rs)","remaining":"Remaining (Rs)","fee_status":"Status"}),
            use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════════════════════
# STUDENTS
# ══════════════════════════════════════════════════════════════════════════════
elif "Students" in page:
    ph("🎓 Students", "Manage student registrations and records")
    students = get_students()
    payments = get_payments()

    active_tab = make_tabs(["📋 All Students","➕ Register New","👤 Profile","🗑️ Remove"], "students_tab")

    # ── All Students ──────────────────────────────────────────────────────────
    if active_tab == 0:
        fc1,fc2,fc3,fc4,fc5 = st.columns([3,1,1,1,1])
        with fc1: search  = st.text_input("🔍 Search", placeholder="Name, ID, father, phone...", label_visibility="collapsed")
        with fc2: cls_f   = st.selectbox("Class",  ["All"]+sorted(students["class"].astype(str).unique().tolist()), label_visibility="collapsed")
        with fc3: shift_f = st.selectbox("Shift",  ["All","Morning","Evening"], label_visibility="collapsed")
        with fc4: gen_f   = st.selectbox("Gender", ["All","Male","Female"], label_visibility="collapsed")
        with fc5: fee_f   = st.selectbox("Fee",    ["All","Paid","Partial","Unpaid"], label_visibility="collapsed")

        fs = fee_summary(students, payments)
        df = fs.copy()
        if search:
            mask = (df["name"].astype(str).str.contains(search,case=False,na=False) |
                    df["id"].astype(str).str.contains(search,case=False,na=False) |
                    df["father_name"].astype(str).str.contains(search,case=False,na=False) |
                    df["phone"].astype(str).str.contains(search,case=False,na=False))
            df = df[mask]
        if cls_f   != "All": df = df[df["class"].astype(str)==cls_f]
        if shift_f != "All": df = df[df["shift"]==shift_f]
        if gen_f   != "All": df = df[df["gender"]==gen_f]
        if fee_f   != "All": df = df[df["fee_status"]==fee_f]

        display = df[["id","name","father_name","age","class","shift","phone","gender","monthly_fee","total_paid","remaining","fee_status"]].copy()
        display["id"]         = display["id"].apply(fmt_id)
        display["monthly_fee"]= display["monthly_fee"].apply(lambda x: f"Rs {float(x):,.0f}")
        display["total_paid"] = display["total_paid"].apply(lambda x: f"Rs {x:,.0f}")
        display["remaining"]  = display["remaining"].apply(lambda x: f"Rs {x:,.0f}")
        display.columns = ["ID","Name","Father","Age","Class","Shift","Phone","Gender","Monthly Fee","Paid","Remaining","Fee Status"]
        st.markdown(f"<div style='font-size:0.82rem;color:#64748b;margin-bottom:8px;'>{len(display)} student(s)</div>", unsafe_allow_html=True)
        st.dataframe(display, use_container_width=True, hide_index=True)
        st.download_button("⬇️ Export CSV", display.to_csv(index=False), "students.csv", "text/csv")

    # ── Register ──────────────────────────────────────────────────────────────
    elif active_tab == 1:
        new_id = next_id(students)
        st.markdown(f'<div class="info-box">🆔 Next ID: <strong>{fmt_id(new_id)}</strong> — auto-assigned</div>', unsafe_allow_html=True)
        with st.form("reg_student", clear_on_submit=True):
            st.markdown("#### 🎓 New Student Registration")
            c1,c2 = st.columns(2)
            with c1:
                st.text_input("Student ID", value=fmt_id(new_id), disabled=True)
                s_name  = st.text_input("Full Name *")
                s_fname = st.text_input("Father's Name *")
                s_age   = st.number_input("Age", min_value=4, max_value=35, value=14)
                s_gen   = st.selectbox("Gender", ["Male","Female","Other"])
            with c2:
                s_cls    = st.selectbox("Class", ["6","7","8","9","10","O-Level","A-Level","11","12"])
                s_course = st.text_input("Course / Subject", placeholder="e.g. Computer Science")
                s_phone  = st.text_input("Phone *", placeholder="03XX-XXXXXXX")
                s_shift  = st.selectbox("Shift", ["Morning","Evening"])
                s_fee    = st.number_input("Monthly Fee (Rs) *", min_value=0, value=2000)
                s_date   = st.date_input("Admission Date", value=date.today(), max_value=date.today())
            if st.form_submit_button("✅  Register Student", use_container_width=True):
                if s_name.strip() and s_fname.strip() and s_phone.strip():
                    # Ensure column order matches existing students sheet
                    cols = students.columns.tolist()
                    if "monthly_fee" not in cols:
                        cols = cols + ["monthly_fee"]
                    row_data = {
                        "id": new_id, "name": s_name, "father_name": s_fname,
                        "age": s_age, "class": s_cls, "course_detail": s_course,
                        "phone": s_phone, "gender": s_gen, "shift": s_shift,
                        "admission_date": str(s_date), "monthly_fee": s_fee
                    }
                    new_row = pd.DataFrame([row_data])
                    updated = pd.concat([students, new_row], ignore_index=True)
                    # Make sure monthly_fee column exists on old records too
                    if "monthly_fee" not in students.columns:
                        updated["monthly_fee"] = updated["monthly_fee"].fillna(2000)
                    save(updated, "students")
                    st.success(f"✅ **{s_name}** registered as **{fmt_id(new_id)}**")
                    st.rerun()
                else:
                    st.error("Name, Father's Name and Phone are required.")

    # ── Profile ───────────────────────────────────────────────────────────────
    elif active_tab == 2:
        st.markdown("#### 👤 Student Profile")
        class_list = ["All Classes"] + sorted(students["class"].astype(str).unique().tolist())
        pf_cls = st.selectbox("Filter by Class", class_list, key="profile_cls_filter")
        filtered_stus = students.copy()
        if pf_cls != "All Classes":
            filtered_stus = filtered_stus[filtered_stus["class"].astype(str)==pf_cls]
        stu_opts = filtered_stus.apply(lambda r: f"{fmt_id(r['id'])} — {r['name']} (Class {r['class']})", axis=1).tolist()

        if not stu_opts:
            st.warning("No students in this class.")
        else:
            sel = st.selectbox("Select Student", stu_opts, key="profile_stu_sel")
            if sel:
                raw_id   = int(sel.split("—")[0].replace("STU-","").strip())
                stu      = students[pd.to_numeric(students["id"],errors="coerce")==raw_id].iloc[0]
                pay      = get_payments()
                pay["amount"]     = pd.to_numeric(pay["amount"],errors="coerce").fillna(0)
                pay["student_id"] = pd.to_numeric(pay["student_id"],errors="coerce")
                stu_pays = pay[pay["student_id"]==raw_id]
                total_paid_stu = stu_pays["amount"].sum()
                mfee = float(stu.get("monthly_fee", 2000)) if pd.notna(stu.get("monthly_fee", 2000)) else 2000

                att = get_attendance()
                att["student_id"] = pd.to_numeric(att["student_id"],errors="coerce")
                stu_att  = att[att["student_id"]==raw_id]
                present  = len(stu_att[stu_att["status"]=="Present"])
                absent   = len(stu_att[stu_att["status"]=="Absent"])
                att_rate = round(present/max(len(stu_att),1)*100,1)

                pc1,pc2 = st.columns([1,2])
                with pc1:
                    st.markdown(f"""
                    <div style='background:white;border-radius:14px;padding:24px;border:1px solid #e2e8f0;'>
                      <div style='font-size:1.2rem;font-weight:800;color:#0f172a;'>{stu['name']}</div>
                      <div style='margin:6px 0 14px;'>
                        <span class='badge bb'>{fmt_id(stu['id'])}</span>&nbsp;
                        <span class='badge bg'>{stu['shift']}</span>
                      </div>
                      <hr class='light'>
                      <div style='display:grid;gap:10px;font-size:0.85rem;'>
                        <div><span style='color:#94a3b8;font-size:0.7rem;text-transform:uppercase;'>Father</span><br><b>{stu['father_name']}</b></div>
                        <div><span style='color:#94a3b8;font-size:0.7rem;text-transform:uppercase;'>Class</span><br><b>Class {stu['class']}</b> — {stu['course_detail']}</div>
                        <div><span style='color:#94a3b8;font-size:0.7rem;text-transform:uppercase;'>Phone</span><br><b>{stu['phone']}</b></div>
                        <div><span style='color:#94a3b8;font-size:0.7rem;text-transform:uppercase;'>Gender / Age</span><br><b>{stu['gender']}</b>, {stu['age']} yrs</div>
                        <div><span style='color:#94a3b8;font-size:0.7rem;text-transform:uppercase;'>Monthly Fee</span><br><b>Rs {mfee:,.0f}</b></div>
                        <div><span style='color:#94a3b8;font-size:0.7rem;text-transform:uppercase;'>Admitted</span><br><b>{stu['admission_date']}</b></div>
                      </div>
                    </div>""", unsafe_allow_html=True)
                with pc2:
                    m1,m2,m3,m4 = st.columns(4)
                    m1.metric("Paid",       f"Rs {total_paid_stu:,.0f}")
                    m2.metric("Remaining",  f"Rs {max(0, mfee*3 - total_paid_stu):,.0f}")
                    m3.metric("Present",    present)
                    m4.metric("Attendance", f"{att_rate}%")
                    st.markdown("#### 💰 Payment History")
                    if stu_pays.empty:
                        st.markdown('<div class="warn-box">No payments recorded yet.</div>', unsafe_allow_html=True)
                    else:
                        st.dataframe(stu_pays[["id","amount","date","method","note"]].rename(
                            columns={"id":"#","amount":"Amount","date":"Date","method":"Method","note":"Note"}),
                            use_container_width=True, hide_index=True)

    # ── Remove ────────────────────────────────────────────────────────────────
    elif active_tab == 3:
        st.markdown('<div class="danger-box">⚠️ <b>Warning:</b> Permanently removes the student record. Attendance and payment history is kept.</div>', unsafe_allow_html=True)
        del_opts = students.apply(lambda r: f"{fmt_id(r['id'])} — {r['name']} (Class {r['class']})", axis=1).tolist()
        del_sel  = st.selectbox("Select student to remove", del_opts, key="del_stu_sel")
        if del_sel:
            del_id  = int(del_sel.split("—")[0].replace("STU-","").strip())
            del_stu = students[pd.to_numeric(students["id"],errors="coerce")==del_id].iloc[0]
            st.markdown(f"""
            <div style='background:#fef2f2;border-radius:10px;padding:14px 18px;margin:12px 0;'>
              <div style='font-weight:700;color:#991b1b;'>Removing: <b>{del_stu['name']}</b> · {fmt_id(del_id)} · Class {del_stu['class']} · {del_stu['phone']}</div>
            </div>""", unsafe_allow_html=True)
            confirm = st.checkbox(f"Yes, I confirm removal of {del_stu['name']}", key="del_confirm")
            if st.button("🗑️  Remove Student", disabled=not confirm):
                updated = students[pd.to_numeric(students["id"],errors="coerce")!=del_id].reset_index(drop=True)
                save(updated,"students"); st.success(f"✅ {del_stu['name']} removed."); st.rerun()

# ══════════════════════════════════════════════════════════════════════════════
# PAYMENTS
# ══════════════════════════════════════════════════════════════════════════════
elif "Payments" in page:
    ph("💰 Payments", "Record and track all fee payments")
    students = get_students()
    payments = get_payments()
    # Ensure numeric types before any merge
    payments["amount"]     = pd.to_numeric(payments["amount"],errors="coerce").fillna(0)
    payments["student_id"] = pd.to_numeric(payments["student_id"],errors="coerce")
    students["id"]         = pd.to_numeric(students["id"],errors="coerce")

    fs = fee_summary(students, payments)

    r1,r2,r3 = st.columns(3)
    r1.metric("💰 Total Collected", f"Rs {fs['total_paid'].sum():,.0f}")
    r2.metric("⚠️ Outstanding",     f"Rs {fs['remaining'].sum():,.0f}")
    r3.metric("✅/❌ Paid/Pending",  f"{len(fs[fs['fee_status']=='Paid'])} / {len(fs[fs['fee_status']!='Paid'])}")
    st.markdown("<div style='margin-top:20px;'></div>", unsafe_allow_html=True)

    active_tab = make_tabs(["📊 Fee Summary","➕ Record Payment","📋 Transactions","👤 Student Account"], "payments_tab")

    # ── Fee Summary ───────────────────────────────────────────────────────────
    if active_tab == 0:
        sf = st.selectbox("Status filter", ["All","Paid","Partial","Unpaid"], key="pay_sum_filter")
        disp = fs.copy()
        if sf != "All": disp = disp[disp["fee_status"]==sf]
        disp["id"]         = disp["id"].apply(fmt_id)
        disp["monthly_fee"]= disp["monthly_fee"].apply(lambda x: f"Rs {float(x):,.0f}")
        disp["total_fee"]  = disp["total_fee"].apply(lambda x: f"Rs {x:,.0f}")
        disp["total_paid"] = disp["total_paid"].apply(lambda x: f"Rs {x:,.0f}")
        disp["remaining"]  = disp["remaining"].apply(lambda x: f"Rs {x:,.0f}")
        st.dataframe(disp[["id","name","class","shift","monthly_fee","total_fee","total_paid","remaining","fee_status"]].rename(
            columns={"id":"ID","name":"Name","class":"Class","shift":"Shift","monthly_fee":"Monthly Fee",
                     "total_fee":"Total Fee","total_paid":"Paid","remaining":"Remaining","fee_status":"Status"}),
            use_container_width=True, hide_index=True)

    # ── Record Payment ────────────────────────────────────────────────────────
    elif active_tab == 1:
        st.markdown('<div class="info-box">💡 Remaining fee is calculated live from all past payments.</div>', unsafe_allow_html=True)
        fs["sel_label"] = fs.apply(lambda r: f"{fmt_id(r['id'])}  {r['name']}  —  Remaining: Rs {r['remaining']:,.0f}", axis=1)
        sel_label = st.selectbox("Select Student *", fs["sel_label"].tolist(), key="pay_record_stu")
        sel_row   = fs[fs["sel_label"]==sel_label].iloc[0]

        sc = "#d1fae5" if sel_row["fee_status"]=="Paid" else ("#fff7ed" if sel_row["fee_status"]=="Partial" else "#fef2f2")
        tc = "#065f46" if sel_row["fee_status"]=="Paid" else ("#92400e" if sel_row["fee_status"]=="Partial" else "#991b1b")
        st.markdown(f"""
        <div style='background:{sc};border-radius:10px;padding:14px 20px;margin:10px 0 18px;
                    display:grid;grid-template-columns:1fr 1fr 1fr;gap:20px;'>
          <div><div style='font-size:0.68rem;font-weight:700;text-transform:uppercase;color:{tc};opacity:.7;'>Total Fee</div>
               <div style='font-size:1.3rem;font-weight:800;color:{tc};'>Rs {sel_row['total_fee']:,.0f}</div></div>
          <div><div style='font-size:0.68rem;font-weight:700;text-transform:uppercase;color:{tc};opacity:.7;'>Already Paid</div>
               <div style='font-size:1.3rem;font-weight:800;color:{tc};'>Rs {sel_row['total_paid']:,.0f}</div></div>
          <div><div style='font-size:0.68rem;font-weight:700;text-transform:uppercase;color:{tc};opacity:.7;'>Remaining</div>
               <div style='font-size:1.3rem;font-weight:800;color:{tc};'>Rs {sel_row['remaining']:,.0f}</div></div>
        </div>""", unsafe_allow_html=True)

        with st.form("add_payment", clear_on_submit=True):
            c1,c2 = st.columns(2)
            with c1:
                pay_amount = st.number_input("Amount (Rs) *", min_value=1,
                                             value=int(sel_row["remaining"]) if sel_row["remaining"]>0 else 2000)
                pay_method = st.selectbox("Payment Method *", ["Cash","Online Transfer","Cheque","Other"])
            with c2:
                pay_date = st.date_input("Payment Date *", value=date.today(), max_value=date.today())
                pay_note = st.text_input("Note / Month", placeholder="e.g. January fee")
            if st.form_submit_button("💾  Save Payment", use_container_width=True):
                nid   = next_id(payments)
                sid   = int(sel_row["id"])
                new_p = pd.DataFrame([[nid,sid,pay_amount,str(pay_date),pay_method,pay_note]],
                                     columns=payments.columns)
                save(pd.concat([payments,new_p],ignore_index=True),"payments")
                st.success(f"✅ Rs {pay_amount:,} recorded for **{sel_row['name']}**")
                st.rerun()

    # ── All Transactions ──────────────────────────────────────────────────────
    elif active_tab == 2:
        fc1,fc2,fc3,fc4 = st.columns([2,1,1,1])
        with fc1: psearch    = st.text_input("🔍 Search student / note", key="pay_search")
        with fc2: pmeth      = st.selectbox("Method", ["All","Cash","Online Transfer","Cheque","Other"], key="pay_meth")
        with fc3: pdate_from = st.date_input("From", value=date(2024,1,1), max_value=date.today(), key="pay_from")
        with fc4: pdate_to   = st.date_input("To",   value=date.today(),   max_value=date.today(), key="pay_to")

        # safe_merge: both sides cast to str to avoid int64/object error
        stu_ref = students[["id","name"]].copy()
        stu_ref["id"] = stu_ref["id"].astype(str)
        pay_ref = payments.copy()
        pay_ref["student_id"] = pay_ref["student_id"].astype(str)
        df_p = pay_ref.merge(stu_ref.rename(columns={"id":"student_id","name":"Student"}),
                             on="student_id", how="left")

        df_p["date_str"] = df_p["date"].astype(str)
        df_p = df_p[(df_p["date_str"]>=str(pdate_from)) & (df_p["date_str"]<=str(pdate_to))]
        if psearch: df_p = df_p[
            df_p["Student"].astype(str).str.contains(psearch,case=False,na=False) |
            df_p["note"].astype(str).str.contains(psearch,case=False,na=False)]
        if pmeth != "All": df_p = df_p[df_p["method"]==pmeth]
        df_p = df_p.sort_values("date_str", ascending=False)

        st.markdown(f"<div style='font-size:0.82rem;color:#64748b;margin-bottom:8px;'>{len(df_p)} transaction(s)</div>", unsafe_allow_html=True)
        st.dataframe(df_p[["id","Student","amount","date","method","note"]].rename(
            columns={"id":"#","amount":"Amount (Rs)","date":"Date","method":"Method","note":"Note"}),
            use_container_width=True, hide_index=True)
        st.download_button("⬇️ Export CSV", df_p.to_csv(index=False), "payments.csv", "text/csv")

    # ── Student Account ───────────────────────────────────────────────────────
    elif active_tab == 3:
        st.markdown("#### 👤 Individual Student Payment Account")
        class_list_p = ["All Classes"] + sorted(students["class"].astype(str).unique().tolist())
        acc_cls = st.selectbox("Filter by Class", class_list_p, key="acc_cls_filter")
        acc_stus = students.copy()
        if acc_cls != "All Classes":
            acc_stus = acc_stus[acc_stus["class"].astype(str)==acc_cls]
        acc_opts = acc_stus.apply(lambda r: f"{fmt_id(r['id'])} — {r['name']} (Class {r['class']})", axis=1).tolist()

        if not acc_opts:
            st.warning("No students in this class.")
        else:
            acc_sel = st.selectbox("Select Student", acc_opts, key="acc_stu_sel")
            if acc_sel:
                acc_id  = int(acc_sel.split("—")[0].replace("STU-","").strip())
                acc_stu = students[pd.to_numeric(students["id"],errors="coerce")==acc_id].iloc[0]
                acc_pay = payments[payments["student_id"]==acc_id].copy()
                acc_pay["amount"] = pd.to_numeric(acc_pay["amount"],errors="coerce").fillna(0)
                mfee    = float(acc_stu.get("monthly_fee",2000)) if pd.notna(acc_stu.get("monthly_fee",2000)) else 2000
                total_fee_stu = mfee * 3
                total_paid_stu= acc_pay["amount"].sum()
                remaining_stu = max(0, total_fee_stu - total_paid_stu)

                # Status color
                if remaining_stu <= 0:
                    sc,tc,status_label = "#d1fae5","#065f46","✅ Fully Paid"
                elif total_paid_stu > 0:
                    sc,tc,status_label = "#fff7ed","#92400e","⚠️ Partial"
                else:
                    sc,tc,status_label = "#fef2f2","#991b1b","❌ Unpaid"

                st.markdown(f"""
                <div style='background:{sc};border-radius:12px;padding:18px 24px;margin-bottom:20px;'>
                  <div style='font-size:1.1rem;font-weight:800;color:{tc};margin-bottom:12px;'>
                    {acc_stu['name']} &nbsp;·&nbsp; {fmt_id(acc_id)} &nbsp;·&nbsp; {status_label}
                  </div>
                  <div style='display:grid;grid-template-columns:1fr 1fr 1fr 1fr;gap:16px;'>
                    <div><div style='font-size:0.68rem;font-weight:700;text-transform:uppercase;color:{tc};opacity:.7;'>Monthly Fee</div>
                         <div style='font-size:1.2rem;font-weight:800;color:{tc};'>Rs {mfee:,.0f}</div></div>
                    <div><div style='font-size:0.68rem;font-weight:700;text-transform:uppercase;color:{tc};opacity:.7;'>Total Due (3 mo)</div>
                         <div style='font-size:1.2rem;font-weight:800;color:{tc};'>Rs {total_fee_stu:,.0f}</div></div>
                    <div><div style='font-size:0.68rem;font-weight:700;text-transform:uppercase;color:{tc};opacity:.7;'>Total Paid</div>
                         <div style='font-size:1.2rem;font-weight:800;color:{tc};'>Rs {total_paid_stu:,.0f}</div></div>
                    <div><div style='font-size:0.68rem;font-weight:700;text-transform:uppercase;color:{tc};opacity:.7;'>Remaining</div>
                         <div style='font-size:1.2rem;font-weight:800;color:{tc};'>Rs {remaining_stu:,.0f}</div></div>
                  </div>
                </div>""", unsafe_allow_html=True)

                st.markdown("#### 📋 All Payments Made")
                if acc_pay.empty:
                    st.markdown('<div class="warn-box">No payments recorded for this student yet.</div>', unsafe_allow_html=True)
                else:
                    acc_pay_disp = acc_pay[["id","amount","date","method","note"]].copy()
                    acc_pay_disp["amount"] = acc_pay_disp["amount"].apply(lambda x: f"Rs {x:,.0f}")
                    acc_pay_disp.columns = ["#","Amount","Date","Method","Note / Month"]
                    st.dataframe(acc_pay_disp, use_container_width=True, hide_index=True)

                    # What was paid for (breakdown by note)
                    st.markdown("#### 📊 Payment Breakdown")
                    note_sum = acc_pay.groupby("note")["amount"].sum().reset_index()
                    note_sum.columns = ["Month / Note","Amount (Rs)"]
                    note_sum = note_sum.sort_values("Amount (Rs)", ascending=False)
                    fig_acc = px.bar(note_sum, x="Month / Note", y="Amount (Rs)",
                                     title=f"Payments by Month — {acc_stu['name']}",
                                     color_discrete_sequence=["#6366f1"])
                    st.plotly_chart(chart_style(fig_acc, h=260), use_container_width=True)

# ══════════════════════════════════════════════════════════════════════════════
# ATTENDANCE
# ══════════════════════════════════════════════════════════════════════════════
elif "Attendance" in page:
    ph("✅ Attendance", "Mark class-wise attendance and inspect individual records")
    students   = get_students()
    attendance = get_attendance()
    attendance["student_id"] = pd.to_numeric(attendance["student_id"],errors="coerce")

    active_tab = make_tabs(["✏️ Mark Attendance","👤 Student Inspection","📊 Analytics"], "attendance_tab")

    if active_tab == 0:
        fc1,fc2,fc3 = st.columns([1,1,2])
        with fc1: mark_date  = st.date_input("📅 Date", value=date.today(), max_value=date.today(), key="att_date")
        with fc2:
            class_list = sorted(students["class"].astype(str).unique().tolist())
            mark_class = st.selectbox("🏫 Class", class_list, key="att_class")
        with fc3: mark_shift = st.selectbox("🕐 Shift", ["All","Morning","Evening"], key="att_shift")

        class_stus = students[students["class"].astype(str)==mark_class].copy()
        if mark_shift != "All": class_stus = class_stus[class_stus["shift"]==mark_shift]
        class_stus = class_stus.reset_index(drop=True)
        already    = attendance[attendance["date"].astype(str)==str(mark_date)]

        if class_stus.empty:
            st.warning("No students found for this class / shift.")
        else:
            st.markdown(f"""
            <div class="info-box">
              📋 Class <b>{mark_class}</b> — <b>{mark_date.strftime('%A, %d %B %Y')}</b>
              &nbsp;·&nbsp; <b>{len(class_stus)}</b> students &nbsp;·&nbsp; ☑ = Present &nbsp;|&nbsp; ☐ = Absent
            </div>""", unsafe_allow_html=True)

            h1,h2,h3,h4 = st.columns([0.4,1.6,2.2,1])
            for col,lbl in zip([h1,h2,h3,h4],["✓","ID","Name","Status"]):
                col.markdown(f"<span style='font-size:0.75rem;font-weight:700;color:#94a3b8;text-transform:uppercase;'>{lbl}</span>", unsafe_allow_html=True)
            st.markdown("<hr class='light'>", unsafe_allow_html=True)

            check_states = {}
            for _, row in class_stus.iterrows():
                sid  = int(row["id"])
                prev = already[already["student_id"]==sid]["status"].values
                dflt = (prev.size==0 or prev[0]=="Present")
                ac1,ac2,ac3,ac4 = st.columns([0.4,1.6,2.2,1])
                with ac1: check_states[sid] = st.checkbox("", value=dflt, key=f"chk_{sid}_{mark_date}_{mark_class}", label_visibility="collapsed")
                with ac2:
                    col = "#065f46" if check_states[sid] else "#991b1b"
                    st.markdown(f"<p style='font-size:0.84rem;font-weight:600;color:{col};margin:6px 0;'>{fmt_id(sid)}</p>", unsafe_allow_html=True)
                with ac3:
                    st.markdown(f"<p style='font-size:0.85rem;margin:6px 0;'>{row['name']}</p>", unsafe_allow_html=True)
                with ac4:
                    b = "bg" if check_states[sid] else "br"
                    l = "Present" if check_states[sid] else "Absent"
                    st.markdown(f"<span class='badge {b}'>{l}</span>", unsafe_allow_html=True)

            pc = sum(1 for v in check_states.values() if v)
            ac2c = len(check_states) - pc
            st.markdown(f"""
            <div style='background:#f8fafc;border-radius:8px;padding:10px 16px;margin:12px 0;
                        display:flex;gap:24px;font-size:0.85rem;border:1px solid #e2e8f0;'>
              <span>Total: <b>{len(check_states)}</b></span>
              <span style='color:#065f46;'>✅ Present: <b>{pc}</b></span>
              <span style='color:#991b1b;'>❌ Absent: <b>{ac2c}</b></span>
            </div>""", unsafe_allow_html=True)

            if st.button("💾  Save Attendance", key="save_att_btn"):
                att_clean = attendance[
                    ~((attendance["date"].astype(str)==str(mark_date)) &
                      (attendance["student_id"].isin(class_stus["id"].astype(int))))]
                new_rows = []
                base_id  = next_id(att_clean)
                for j,(sid,is_present) in enumerate(check_states.items()):
                    new_rows.append([base_id+j, sid, str(mark_date), "Present" if is_present else "Absent"])
                new_df = pd.DataFrame(new_rows, columns=attendance.columns)
                save(pd.concat([att_clean,new_df],ignore_index=True),"attendance")
                st.success(f"✅ Saved — {pc} present, {ac2c} absent for Class {mark_class}")
                st.rerun()

    elif active_tab == 1:
        st.markdown("#### 👤 Individual Student Attendance Report")
        insp_cls_opts = ["All Classes"] + sorted(students["class"].astype(str).unique().tolist())
        insp_cls  = st.selectbox("Filter by Class", insp_cls_opts, key="insp_cls_filter")
        insp_stus = students.copy()
        if insp_cls != "All Classes":
            insp_stus = insp_stus[insp_stus["class"].astype(str)==insp_cls]
        stu_opts = insp_stus.apply(lambda r: f"{fmt_id(r['id'])} — {r['name']} (Class {r['class']})", axis=1).tolist()

        if not stu_opts:
            st.warning("No students in this class.")
        else:
            sel_stu = st.selectbox("Select Student", stu_opts, key="att_inspect_sel")
            if sel_stu:
                sid_i   = int(sel_stu.split("—")[0].replace("STU-","").strip())
                stu_i   = students[pd.to_numeric(students["id"],errors="coerce")==sid_i].iloc[0]
                sa      = attendance[attendance["student_id"]==sid_i].copy()
                sa["date"] = sa["date"].astype(str)
                pi = len(sa[sa["status"]=="Present"])
                ai = len(sa[sa["status"]=="Absent"])
                ti = len(sa)
                ri = round(pi/max(ti,1)*100,1)
                ic1,ic2,ic3,ic4 = st.columns(4)
                ic1.metric("📅 Total Days", ti)
                ic2.metric("✅ Present",    pi)
                ic3.metric("❌ Absent",     ai)
                ic4.metric("📊 Rate",       f"{ri}%")
                absent_days = sa[sa["status"]=="Absent"]["date"].sort_values().tolist()
                if absent_days:
                    st.markdown(f'<div class="warn-box"><b>📅 Absent on {len(absent_days)} day(s):</b><br>{" &nbsp;·&nbsp; ".join(absent_days)}</div>', unsafe_allow_html=True)
                else:
                    st.markdown('<div class="info-box">🎉 Perfect attendance — no absences!</div>', unsafe_allow_html=True)
                if not sa.empty:
                    sa_disp = sa[["date","status"]].copy(); sa_disp.columns=["Date","Status"]
                    st.dataframe(sa_disp.sort_values("Date",ascending=False), use_container_width=True, hide_index=True)
                    sa["month"] = pd.to_datetime(sa["date"],errors="coerce").dt.strftime("%b %Y")
                    monthly = sa.groupby(["month","status"]).size().unstack(fill_value=0).reset_index()
                    if "Present" not in monthly.columns: monthly["Present"]=0
                    if "Absent"  not in monthly.columns: monthly["Absent"]=0
                    fig = px.bar(monthly, x="month", y=["Present","Absent"],
                                 title=f"Monthly Attendance — {stu_i['name']}",
                                 color_discrete_map={"Present":"#10b981","Absent":"#ef4444"})
                    st.plotly_chart(chart_style(fig,h=260), use_container_width=True)

    elif active_tab == 2:
        af1,af2 = st.columns(2)
        with af1: a_cls = st.selectbox("Filter by Class", ["All"]+sorted(students["class"].astype(str).unique().tolist()), key="att_ana_cls")
        with af2:
            attendance["month_label"] = pd.to_datetime(attendance["date"],errors="coerce").dt.strftime("%b %Y")
            month_opts = ["All"] + sorted(attendance["month_label"].dropna().unique().tolist())
            a_month = st.selectbox("Filter by Month", month_opts, key="att_ana_month")
        att_mg = attendance.merge(
            students[["id","name","class"]].rename(columns={"id":"student_id","name":"Student","class":"Class"}),
            on="student_id", how="left")
        if a_cls   != "All": att_mg = att_mg[att_mg["Class"].astype(str)==a_cls]
        if a_month != "All": att_mg = att_mg[att_mg["month_label"]==a_month]
        summ = att_mg.groupby(["Student","status"]).size().unstack(fill_value=0).reset_index()
        if "Present" not in summ.columns: summ["Present"]=0
        if "Absent"  not in summ.columns: summ["Absent"]=0
        summ["Total"] = summ["Present"]+summ["Absent"]
        summ["Rate%"] = (summ["Present"]/summ["Total"].replace(0,1)*100).round(1)
        fig = px.bar(summ, x="Student", y="Rate%", title="Attendance Rate per Student",
                     color="Rate%", color_continuous_scale=["#ef4444","#f59e0b","#10b981"],
                     range_color=[0,100], text="Rate%")
        fig.update_traces(texttemplate="%{text}%", textposition="outside")
        fig.add_hline(y=75, line_dash="dash", line_color="#f59e0b",
                      annotation_text="75% minimum", annotation_position="right")
        st.plotly_chart(chart_style(fig,h=360), use_container_width=True)
        st.dataframe(summ[["Student","Present","Absent","Total","Rate%"]].sort_values("Rate%"),
                     use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════════════════════
# TESTS
# ══════════════════════════════════════════════════════════════════════════════
elif "Tests" in page:
    ph("📝 Tests", "Track weekly and monthly test records and student performance")
    students = get_students()
    tests    = get_tests()

    if not tests.empty:
        tests["marks"]       = pd.to_numeric(tests["marks"],       errors="coerce").fillna(0)
        tests["total_marks"] = pd.to_numeric(tests["total_marks"], errors="coerce").fillna(1)
        tests["student_id"]  = pd.to_numeric(tests["student_id"],  errors="coerce")
        tests["percentage"]  = (tests["marks"]/tests["total_marks"]*100).round(1)
        tests["grade"]       = tests["percentage"].apply(
            lambda x: "A+" if x>=90 else ("A" if x>=80 else ("B" if x>=70 else ("C" if x>=60 else "D"))))

    active_tab = make_tabs(["📋 Test Records","➕ Add Test","📊 Performance"], "tests_tab")

    if active_tab == 0:
        tf1,tf2,tf3,tf4 = st.columns([1,1,1,2])
        with tf1: t_cls  = st.selectbox("Class",     ["All"]+sorted(students["class"].astype(str).unique().tolist()), key="t_cls")
        with tf2: t_type = st.selectbox("Test Type", ["All","Weekly","Monthly"], key="t_type")
        with tf3: t_subj = st.selectbox("Subject",   ["All"]+sorted(tests["subject"].dropna().unique().tolist()) if not tests.empty else ["All"], key="t_subj")
        with tf4: t_srch = st.text_input("🔍 Search student", key="t_srch")
        df_t = tests.copy() if not tests.empty else pd.DataFrame()
        if not df_t.empty:
            if t_cls  != "All": df_t = df_t[df_t["class"].astype(str)==t_cls]
            if t_type != "All": df_t = df_t[df_t["test_type"]==t_type]
            if t_subj != "All": df_t = df_t[df_t["subject"]==t_subj]
            if t_srch: df_t = df_t[df_t["student_name"].astype(str).str.contains(t_srch,case=False,na=False)]
            st.markdown(f"<div style='font-size:0.82rem;color:#64748b;margin-bottom:8px;'>{len(df_t)} record(s)</div>", unsafe_allow_html=True)
            st.dataframe(df_t[["id","student_name","class","test_type","subject","date","marks","total_marks","percentage","grade","note"]].rename(
                columns={"id":"#","student_name":"Student","class":"Class","test_type":"Type",
                         "subject":"Subject","date":"Date","marks":"Marks","total_marks":"Total",
                         "percentage":"Score%","grade":"Grade","note":"Note"}),
                use_container_width=True, hide_index=True)
            st.download_button("⬇️ Export CSV", df_t.to_csv(index=False), "tests.csv", "text/csv")
        else:
            st.markdown('<div class="info-box">No test records yet. Add one in the ➕ tab.</div>', unsafe_allow_html=True)

    elif active_tab == 1:
        st.markdown("#### ➕ Add Test — Enter marks for all students in a class")
        fc1,fc2,fc3 = st.columns(3)
        with fc1: add_cls  = st.selectbox("Class *",     sorted(students["class"].astype(str).unique().tolist()), key="add_test_cls")
        with fc2: add_type = st.selectbox("Test Type *", ["Weekly","Monthly"], key="add_test_type")
        with fc3: add_subj = st.selectbox("Subject *",   ["Mathematics","English","Physics","Urdu","Computer","Chemistry","Biology","Other"], key="add_test_subj")
        col_d,col_t = st.columns(2)
        with col_d: add_date  = st.date_input("Test Date *",    value=date.today(), max_value=date.today(), key="add_test_date")
        with col_t: add_total = st.number_input("Total Marks *", min_value=1, value=20 if add_type=="Weekly" else 100, key="add_test_total")

        class_stus_t = students[students["class"].astype(str)==add_cls].reset_index(drop=True)
        if class_stus_t.empty:
            st.warning("No students in this class.")
        else:
            st.markdown(f'<div class="info-box">📝 Class <b>{add_cls}</b> — <b>{add_type}</b> — <b>{add_subj}</b> &nbsp;·&nbsp; <b>{len(class_stus_t)}</b> students &nbsp;·&nbsp; Total: <b>{add_total}</b></div>', unsafe_allow_html=True)
            hc1,hc2,hc3,hc4 = st.columns([1,2,1,1])
            for c,l in zip([hc1,hc2,hc3,hc4],["ID","Name","Marks","Score%"]):
                c.markdown(f"<span style='font-size:0.75rem;font-weight:700;color:#94a3b8;text-transform:uppercase;'>{l}</span>", unsafe_allow_html=True)
            st.markdown("<hr class='light'>", unsafe_allow_html=True)
            marks_input = {}
            for _, row in class_stus_t.iterrows():
                sid = int(row["id"])
                mc1,mc2,mc3,mc4 = st.columns([1,2,1,1])
                with mc1: st.markdown(f"<p style='font-size:0.84rem;font-weight:600;color:#6366f1;margin:8px 0;'>{fmt_id(sid)}</p>", unsafe_allow_html=True)
                with mc2: st.markdown(f"<p style='font-size:0.85rem;margin:8px 0;'>{row['name']}</p>", unsafe_allow_html=True)
                with mc3: marks_input[sid] = st.number_input("", min_value=0, max_value=int(add_total), value=0, key=f"marks_{sid}_{add_cls}_{add_type}", label_visibility="collapsed")
                with mc4:
                    pct = round(marks_input[sid]/add_total*100,1)
                    col = "#065f46" if pct>=60 else "#991b1b"
                    st.markdown(f"<p style='font-size:0.85rem;font-weight:600;color:{col};margin:8px 0;'>{pct}%</p>", unsafe_allow_html=True)
            if st.button("💾  Save All Test Marks", key="save_test_bulk"):
                nid = next_id(tests)
                new_rows = []
                for j,(sid,marks) in enumerate(marks_input.items()):
                    stu_row = class_stus_t[pd.to_numeric(class_stus_t["id"],errors="coerce")==sid].iloc[0]
                    new_rows.append([nid+j, sid, stu_row["name"], add_cls, add_type, add_subj, str(add_date), marks, add_total, ""])
                new_df = pd.DataFrame(new_rows, columns=["id","student_id","student_name","class","test_type","subject","date","marks","total_marks","note"])
                save(pd.concat([tests,new_df],ignore_index=True),"tests")
                st.success(f"✅ Marks saved for {len(marks_input)} students!")
                st.rerun()

    elif active_tab == 2:
        if tests.empty:
            st.info("No test data yet.")
        else:
            pf1,pf2,pf3 = st.columns(3)
            with pf1: p_cls  = st.selectbox("Class",     ["All"]+sorted(students["class"].astype(str).unique().tolist()), key="p_cls")
            with pf2: p_type = st.selectbox("Test Type", ["All","Weekly","Monthly"], key="p_type")
            with pf3: p_subj = st.selectbox("Subject",   ["All"]+sorted(tests["subject"].dropna().unique().tolist()), key="p_subj")
            df_perf = tests.copy()
            if p_cls  != "All": df_perf = df_perf[df_perf["class"].astype(str)==p_cls]
            if p_type != "All": df_perf = df_perf[df_perf["test_type"]==p_type]
            if p_subj != "All": df_perf = df_perf[df_perf["subject"]==p_subj]
            if df_perf.empty:
                st.warning("No data for selected filters.")
            else:
                st.markdown("### 🏆 Top 3 Students")
                top3 = df_perf.groupby("student_name")["percentage"].mean().reset_index()
                top3.columns = ["Student","Avg%"]
                top3 = top3.sort_values("Avg%",ascending=False).head(3).reset_index(drop=True)
                medals = ["🥇","🥈","🥉"]
                t3c1,t3c2,t3c3 = st.columns(3)
                for i,col in enumerate([t3c1,t3c2,t3c3]):
                    if i < len(top3):
                        with col:
                            st.markdown(f"""
                            <div class='top-card'>
                              <div style='font-size:2rem;'>{medals[i]}</div>
                              <div style='font-weight:700;color:#0f172a;margin:4px 0;'>{top3.iloc[i]['Student']}</div>
                              <div style='font-size:1.4rem;font-weight:800;color:#10b981;'>{top3.iloc[i]['Avg%']:.1f}%</div>
                            </div>""", unsafe_allow_html=True)
                st.markdown("<div style='margin-top:24px;'></div>", unsafe_allow_html=True)
                ch1,ch2 = st.columns(2)
                with ch1:
                    avg_stu = df_perf.groupby("student_name")["percentage"].mean().reset_index()
                    avg_stu.columns = ["Student","Avg%"]
                    fig_a = px.bar(avg_stu.sort_values("Avg%",ascending=False), x="Student", y="Avg%",
                                   title="Average Score per Student",
                                   color="Avg%", color_continuous_scale=["#ef4444","#f59e0b","#10b981"],
                                   range_color=[0,100], text="Avg%")
                    fig_a.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
                    st.plotly_chart(chart_style(fig_a,h=320), use_container_width=True)
                with ch2:
                    avg_subj = df_perf.groupby("subject")["percentage"].mean().reset_index()
                    avg_subj.columns = ["Subject","Avg%"]
                    fig_b = px.bar(avg_subj.sort_values("Avg%"), x="Avg%", y="Subject", orientation="h",
                                   title="Average Score by Subject",
                                   color="Avg%", color_continuous_scale=["#ef4444","#f59e0b","#10b981"],
                                   range_color=[0,100])
                    st.plotly_chart(chart_style(fig_b,h=320), use_container_width=True)
                grade_dist = df_perf["grade"].value_counts().reset_index()
                grade_dist.columns = ["Grade","Count"]
                grade_order = ["A+","A","B","C","D"]
                grade_dist["Grade"] = pd.Categorical(grade_dist["Grade"], categories=grade_order, ordered=True)
                grade_dist = grade_dist.sort_values("Grade")
                fig_g = px.pie(grade_dist, names="Grade", values="Count", title="Grade Distribution",
                               color_discrete_sequence=["#10b981","#34d399","#6366f1","#f59e0b","#ef4444"])
                st.plotly_chart(chart_style(fig_g,h=300), use_container_width=True)
                st.markdown("#### 📋 Student Performance Summary")
                perf_summ = df_perf.groupby("student_name").agg(
                    Tests=("id","count"), Avg=("percentage","mean"),
                    High=("percentage","max"), Low=("percentage","min")).reset_index()
                perf_summ.columns = ["Student","Tests","Avg%","Highest%","Lowest%"]
                for c in ["Avg%","Highest%","Lowest%"]: perf_summ[c] = perf_summ[c].round(1)
                st.dataframe(perf_summ.sort_values("Avg%",ascending=False), use_container_width=True, hide_index=True)

# ══════════════════════════════════════════════════════════════════════════════
# EXPENSES
# ══════════════════════════════════════════════════════════════════════════════
elif "Expenses" in page:
    ph("💸 Expenses", "Track academy and operational expenses")
    expenses = get_expenses()
    expenses["amount"] = pd.to_numeric(expenses["amount"],errors="coerce").fillna(0)
    r1,r2,r3 = st.columns(3)
    r1.metric("🍔 Food",    f"Rs {expenses[expenses['type']=='Food']['amount'].sum():,.0f}")
    r2.metric("🏫 Academy", f"Rs {expenses[expenses['type']=='Academy']['amount'].sum():,.0f}")
    r3.metric("📦 Total",   f"Rs {expenses['amount'].sum():,.0f}")
    st.markdown("<div style='margin-top:20px;'></div>", unsafe_allow_html=True)

    active_tab = make_tabs(["📋 All Expenses","➕ Add Expense"], "expenses_tab")

    if active_tab == 0:
        fc1,fc2,fc3,fc4 = st.columns([1,1,1,2])
        with fc1: type_f   = st.selectbox("Type",["All","Food","Academy","Other"], key="exp_type")
        with fc2: exp_from = st.date_input("From", value=date(2024,1,1), max_value=date.today(), key="exp_from")
        with fc3: exp_to   = st.date_input("To",   value=date.today(),   max_value=date.today(), key="exp_to")
        with fc4: exp_s    = st.text_input("🔍 Search description", key="exp_search")
        df_e = expenses.copy()
        df_e["date_str"] = df_e["date"].astype(str)
        df_e = df_e[(df_e["date_str"]>=str(exp_from)) & (df_e["date_str"]<=str(exp_to))]
        if type_f!="All": df_e=df_e[df_e["type"]==type_f]
        if exp_s: df_e=df_e[df_e["description"].astype(str).str.contains(exp_s,case=False,na=False)]
        st.dataframe(df_e.rename(columns={"id":"#","type":"Type","amount":"Amount (Rs)","date":"Date","description":"Description"}),
                     use_container_width=True, hide_index=True)
        st.download_button("⬇️ Export CSV", df_e.to_csv(index=False), "expenses.csv", "text/csv")
        if not df_e.empty:
            fig = px.bar(df_e.sort_values("date"), x="date", y="amount", color="type",
                         title="Expenses Timeline",
                         color_discrete_map={"Food":"#f59e0b","Academy":"#6366f1","Other":"#94a3b8"})
            st.plotly_chart(chart_style(fig,h=260), use_container_width=True)

    elif active_tab == 1:
        with st.form("add_expense", clear_on_submit=True):
            c1,c2 = st.columns(2)
            with c1:
                e_type = st.selectbox("Type *",["Food","Academy","Other"])
                e_amt  = st.number_input("Amount (Rs) *", min_value=1, value=500)
            with c2:
                e_date = st.date_input("Date *", value=date.today(), max_value=date.today())
                e_desc = st.text_input("Description *", placeholder="Staff lunch, Stationery...")
            if st.form_submit_button("💾  Save Expense", use_container_width=True):
                if e_desc.strip():
                    nid   = next_id(expenses)
                    new_e = pd.DataFrame([[nid,e_type,e_amt,str(e_date),e_desc]], columns=expenses.columns)
                    save(pd.concat([expenses,new_e],ignore_index=True),"expenses")
                    st.success(f"✅ Rs {e_amt:,} ({e_type}) saved!")
                    st.rerun()
                else:
                    st.error("Description is required.")

# ══════════════════════════════════════════════════════════════════════════════
# DEBTS
# ══════════════════════════════════════════════════════════════════════════════
elif "Debts" in page:
    ph("💳 Debts", "Track money given and received")
    debts = get_debts()
    debts["amount"] = pd.to_numeric(debts["amount"],errors="coerce").fillna(0)
    given    = debts[debts["type"]=="Given"]["amount"].sum()
    received = debts[debts["type"]=="Received"]["amount"].sum()
    net      = received - given
    r1,r2,r3 = st.columns(3)
    r1.metric("💸 Total Given",    f"Rs {given:,.0f}")
    r2.metric("💰 Total Received", f"Rs {received:,.0f}")
    r3.metric("📊 Net Balance",    f"Rs {net:,.0f}", delta="Credit" if net>=0 else "Debit")
    st.markdown("<div style='margin-top:20px;'></div>", unsafe_allow_html=True)

    active_tab = make_tabs(["📋 All Debts","➕ Add Record"], "debts_tab")

    if active_tab == 0:
        fc1,fc2,fc3,fc4 = st.columns([1,1,1,2])
        with fc1: type_d    = st.selectbox("Type",["All","Given","Received"], key="debt_type")
        with fc2: debt_from = st.date_input("From", value=date(2024,1,1), max_value=date.today(), key="debt_from")
        with fc3: debt_to   = st.date_input("To",   value=date.today(),   max_value=date.today(), key="debt_to")
        with fc4: debt_s    = st.text_input("🔍 Search person / note", key="debt_search")
        df_d = debts.copy()
        df_d["date_str"] = df_d["date"].astype(str)
        df_d = df_d[(df_d["date_str"]>=str(debt_from)) & (df_d["date_str"]<=str(debt_to))]
        if type_d!="All": df_d=df_d[df_d["type"]==type_d]
        if debt_s: df_d=df_d[
            df_d["person_name"].astype(str).str.contains(debt_s,case=False,na=False)|
            df_d["note"].astype(str).str.contains(debt_s,case=False,na=False)]
        st.dataframe(df_d.rename(columns={"id":"#","person_name":"Person","amount":"Amount (Rs)",
                                          "type":"Type","date":"Date","note":"Note"}),
                     use_container_width=True, hide_index=True)
        st.download_button("⬇️ Export CSV", df_d.to_csv(index=False), "debts.csv", "text/csv")

    elif active_tab == 1:
        with st.form("add_debt", clear_on_submit=True):
            c1,c2 = st.columns(2)
            with c1:
                d_person = st.text_input("Person Name *")
                d_amount = st.number_input("Amount (Rs) *", min_value=1, value=1000)
            with c2:
                d_type = st.selectbox("Type *",["Given","Received"])
                d_date = st.date_input("Date *", value=date.today(), max_value=date.today())
                d_note = st.text_input("Note", placeholder="Reason...")
            if st.form_submit_button("💾  Save", use_container_width=True):
                if d_person.strip():
                    nid   = next_id(debts)
                    new_d = pd.DataFrame([[nid,d_person,d_amount,d_type,str(d_date),d_note]], columns=debts.columns)
                    save(pd.concat([debts,new_d],ignore_index=True),"debts")
                    st.success(f"✅ Rs {d_amount:,} ({d_type} — {d_person}) saved!")
                    st.rerun()
                else:
                    st.error("Person name is required.")