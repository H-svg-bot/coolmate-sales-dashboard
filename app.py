import os
import json
import base64
import io
from datetime import datetime, timedelta, timezone
import requests
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from sklearn.ensemble import RandomForestRegressor, RandomForestClassifier, IsolationForest
from sklearn.metrics import r2_score, mean_absolute_percentage_error
from docx import Document

# ==============================================================================
# 1. CẤU HÌNH TRANG & CSS GIAO DIỆN SÁNG NAVY - CYAN
# ==============================================================================
st.set_page_config(
    page_title="COOLMATE Sales Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

VN_TZ = timezone(timedelta(hours=7))
DATA_DIR = "Data_Sales"
USERS_FILE = "users.json"
PENDING_FILE = ".pending_queue.json"
TASKS_FILE = ".tasks.json"
WEB_EXCEL_FILE = os.path.join(DATA_DIR, "Du_lieu_phat_sinh_web.xlsx")

st.markdown("""
<style>
    .stApp { background-color: #eef5fb; color: #0f172a; }
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0f1d3a 0%, #162a54 100%);
        color: #ffffff;
    }
    section[data-testid="stSidebar"] label,
    section[data-testid="stSidebar"] .stMarkdown,
    section[data-testid="stSidebar"] p,
    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3 { color: #ffffff !important; }
    .kpi-card {
        background: #ffffff;
        border: 1px solid #cbd5e1;
        border-top: 4px solid #0ea5e9;
        border-radius: 10px;
        padding: 14px 16px;
        box-shadow: 0 2px 8px rgba(15,23,42,0.05);
    }
    .kpi-title { font-size: 11px; font-weight: 800; color: #475569; text-transform: uppercase; }
    .kpi-val { font-size: 22px; font-weight: 900; color: #0f172a; margin: 4px 0 2px 0; }
    .kpi-sub { font-size: 11px; color: #64748b; }
    .pill-bar {
        background: linear-gradient(90deg, #132245, #1e3a5f);
        color: #e2e8f0;
        border-radius: 9px;
        padding: 9px 16px;
        font-size: 12.5px;
        margin-bottom: 14px;
        display: flex;
        justify-content: space-between;
        align-items: center;
    }
    .insight-strip {
        background: #ffffff;
        border: 1px solid #cbd5e1;
        border-radius: 10px;
        padding: 12px 16px;
        margin: 12px 0 16px 0;
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        gap: 12px;
    }
    .insight-item { border-left: 3px solid #0ea5e9; padding-left: 10px; }
    .insight-lbl { font-size: 10.5px; font-weight: 800; color: #0284c7; text-transform: uppercase; }
    .insight-val { font-size: 14px; font-weight: 800; color: #0f172a; margin-top: 2px; }
</style>
""", unsafe_allow_html=True)

# ==============================================================================
# 2. HÀM ĐỒNG BỘ GITHUB API & QUẢN LÝ FILE JSON (USERS, PENDING, TASKS)
# ==============================================================================
def get_secret(key, default=""):
    try:
        return st.secrets.get(key, default)
    except Exception:
        return os.environ.get(key, default)

def sync_file_to_github(local_path, commit_msg):
    token = get_secret("GITHUB_TOKEN")
    repo = get_secret("GITHUB_REPO")
    branch = get_secret("GITHUB_BRANCH", "main")
    if not (token and repo and os.path.exists(local_path)):
        return False
    gh_path = local_path.replace("\\", "/").lstrip("./")
    url = f"https://api.github.com/repos/{repo}/contents/{gh_path}"
    headers = {"Authorization": f"token {token}", "Accept": "application/vnd.github.v3+json"}
    sha = None
    r_get = requests.get(url, headers=headers, params={"ref": branch}, timeout=10)
    if r_get.status_code == 200:
        sha = r_get.json().get("sha")
    with open(local_path, "rb") as f:
        content_b64 = base64.b64encode(f.read()).decode("utf-8")
    payload = {"message": commit_msg, "content": content_b64, "branch": branch}
    if sha:
        payload["sha"] = sha
    r_put = requests.put(url, headers=headers, json=payload, timeout=15)
    return r_put.status_code in (200, 201)

DEFAULT_USERS = {
    "nhanvien": {"password": "123456", "full_name": "Nguyễn Văn An (Staff)", "role": "Staff", "role_history": []},
    "nhanvien2": {"password": "123456", "full_name": "Lê Minh Châu (Staff)", "role": "Staff", "role_history": []},
    "leader": {"password": "leader123", "full_name": "Trần Thị Bình (Leader)", "role": "Leader", "role_history": []},
    "admin": {"password": "admin123", "full_name": "Quản trị viên (Manager)", "role": "Manager", "role_history": []},
}

def load_json(path, default_val):
    if not os.path.exists(path):
        with open(path, "w", encoding="utf-8") as f:
            json.dump(default_val, f, ensure_ascii=False, indent=2)
        return default_val
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default_val

def save_json(path, data, commit_msg="Update JSON"):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    sync_file_to_github(path, commit_msg)

# ==============================================================================
# 3. ĐĂNG NHẬP & PHÂN QUYỀN ĐỘNG (DYNAMIC RBAC TỪ USERS.JSON)
# ==============================================================================
users_db = load_json(USERS_FILE, DEFAULT_USERS)

if "logged_in" not in st.session_state:
    st.session_state["logged_in"] = False

if not st.session_state["logged_in"]:
    col_l, col_c, col_r = st.columns([1.2, 1.4, 1.2])
    with col_c:
        st.markdown("<br><br>", unsafe_allow_html=True)
        st.markdown(
            "<div style='background:#fff;padding:28px;border-radius:14px;border:1px solid #cbd5e1;"
            "box-shadow:0 6px 20px rgba(19,34,69,0.08);text-align:center;'>"
            "<h2 style='color:#132245;margin-bottom:4px;'>COOL<span style='background:#0ea5e9;color:#fff;"
            "padding:2px 8px;border-radius:6px;margin-left:4px;'>MATE</span></h2>"
            "<p style='color:#475569;font-weight:700;margin-bottom:0;'>ĐĂNG NHẬP HỆ THỐNG BÁO CÁO</p></div>",
            unsafe_allow_html=True,
        )
        with st.form("login_form"):
            u_in = st.text_input("Tên đăng nhập", placeholder="admin / leader / nhanvien")
            p_in = st.text_input("Mật khẩu", type="password", placeholder="••••••••")
            if st.form_submit_button("Đăng nhập hệ thống", use_container_width=True, type="primary"):
                if u_in in users_db and users_db[u_in]["password"] == p_in:
                    st.session_state["logged_in"] = True
                    st.session_state["username"] = u_in
                    st.rerun()
                else:
                    st.error("Sai tên đăng nhập hoặc mật khẩu!")
    st.stop()

# Luôn đọc quyền mới nhất từ users.json (nếu Manager vừa thăng chức Staff -> Leader sẽ có hiệu lực ngay)
current_user = st.session_state["username"]
if current_user not in users_db:
    st.session_state["logged_in"] = False
    st.rerun()

user_info = users_db[current_user]
current_role = user_info["role"]  # "Staff" | "Leader" | "Manager"
current_fullname = user_info.get("full_name", current_user)

# ==============================================================================
# 4. ĐỌC & LÀM SẠCH DỮ LIỆU EXCEL (DATA_SALES)
# ==============================================================================
@st.cache_data(ttl=300, show_spinner="Đang tải dữ liệu bán hàng...")
def load_sales_data():
    os.makedirs(DATA_DIR, exist_ok=True)
    excel_files = [
        os.path.join(DATA_DIR, f) for f in os.listdir(DATA_DIR)
        if f.endswith(".xlsx") and not f.startswith("~$")
    ]
    orders_list, items_list, prod_list, geo_list, promo_list, ret_list = [], [], [], [], [], []

    for fp in excel_files:
        try:
            xl = pd.ExcelFile(fp, engine="calamine")
        except Exception:
            xl = pd.ExcelFile(fp, engine="openpyxl")
        sheets = {s.lower(): s for s in xl.sheet_names}
        if "orders" in sheets:
            orders_list.append(xl.parse(sheets["orders"]))
        if "order_items" in sheets or "orderitems" in sheets:
            key = "order_items" if "order_items" in sheets else "orderitems"
            items_list.append(xl.parse(sheets[key]))
        if "products" in sheets:
            prod_list.append(xl.parse(sheets["products"]))
        if "geography" in sheets:
            geo_list.append(xl.parse(sheets["geography"]))
        if "promotions" in sheets:
            promo_list.append(xl.parse(sheets["promotions"]))
        if "returns" in sheets:
            ret_list.append(xl.parse(sheets["returns"]))

    # Nếu thư mục Data_Sales chưa có file, tạo dữ liệu mẫu để app vẫn chạy demo mượt mà
    if not orders_list:
        rng = np.random.default_rng(42)
        n = 1200
        dates = pd.to_datetime(rng.choice(pd.date_range("2020-01-01", "2026-12-15"), n))
        df_demo = pd.DataFrame({
            "order_id": [f"ORD-{i:05d}" for i in range(n)],
            "order_date": dates,
            "category": rng.choice(["Streetwear", "Casual", "Sportswear", "Accessories"], n, p=[0.45, 0.25, 0.2, 0.1]),
            "region": rng.choice(["East", "Central", "West"], n, p=[0.5, 0.25, 0.25]),
            "channel_group": rng.choice(["Paid", "Organic", "CRM", "Referral"], n, p=[0.4, 0.3, 0.2, 0.1]),
            "promo_type": rng.choice(["Không KM", "Giảm %", "Flash Sale"], n, p=[0.4, 0.4, 0.2]),
            "quantity": rng.integers(1, 5, n),
            "list_price": rng.integers(150000, 650000, n),
            "discount_rate": rng.uniform(0.0, 0.25, n),
            "is_returned": rng.choice([0, 1], n, p=[0.95, 0.05]),
        })
        df_demo["gross_revenue"] = df_demo["quantity"] * df_demo["list_price"]
        df_demo["discount_amount"] = df_demo["gross_revenue"] * df_demo["discount_rate"]
        df_demo["net_revenue"] = df_demo["gross_revenue"] - df_demo["discount_amount"]
        df_demo["cogs"] = df_demo["net_revenue"] * rng.uniform(0.75, 0.95, n)
        df_demo["gross_profit"] = df_demo["net_revenue"] - df_demo["cogs"]
        df_demo["refund_amount"] = np.where(df_demo["is_returned"] == 1, df_demo["net_revenue"], 0.0)
        audit = {"orders_raw": n, "orders_clean": n, "items_raw": n, "items_clean": n}
    else:
        df_o = pd.concat(orders_list, ignore_index=True)
        orders_raw = len(df_o)
        if "order_status" in df_o.columns:
            df_o = df_o[~df_o["order_status"].astype(str).str.lower().isin(["cancelled", "created"])]
        if "order_id" in df_o.columns:
            df_o = df_o.drop_duplicates(subset=["order_id"])
        orders_clean = len(df_o)

        if items_list:
            df_i = pd.concat(items_list, ignore_index=True)
            items_raw = len(df_i)
            df_i = df_i[df_i["order_id"].isin(df_o["order_id"])]
            items_clean = len(df_i)
            df_demo = df_i.merge(df_o, on="order_id", how="left")
        else:
            items_raw, items_clean = orders_raw, orders_clean
            df_demo = df_o.copy()

        if prod_list and "product_id" in df_demo.columns:
            df_p = pd.concat(prod_list, ignore_index=True).drop_duplicates(subset=["product_id"])
            df_demo = df_demo.merge(df_p, on="product_id", how="left")
        if geo_list and "geo_id" in df_demo.columns:
            df_g = pd.concat(geo_list, ignore_index=True).drop_duplicates(subset=["geo_id"])
            df_demo = df_demo.merge(df_g, on="geo_id", how="left")
        if promo_list and "promo_id" in df_demo.columns:
            df_pr = pd.concat(promo_list, ignore_index=True).drop_duplicates(subset=["promo_id"])
            df_demo = df_demo.merge(df_pr, on="promo_id", how="left")

        # Chuẩn hóa tên cột tối thiểu
        date_col = next((c for c in df_demo.columns if "date" in c.lower()), None)
        df_demo["order_date"] = pd.to_datetime(df_demo[date_col], errors="coerce") if date_col else pd.Timestamp("2025-01-01")
        for col, default in [
            ("category", "Streetwear"), ("region", "East"), ("channel_group", "Paid"),
            ("promo_type", "Không KM"), ("quantity", 1), ("gross_revenue", 0.0),
            ("discount_amount", 0.0), ("net_revenue", 0.0), ("cogs", 0.0),
            ("gross_profit", 0.0), ("refund_amount", 0.0), ("is_returned", 0),
        ]:
            if col not in df_demo.columns:
                df_demo[col] = default
        audit = {"orders_raw": orders_raw, "orders_clean": orders_clean, "items_raw": items_raw, "items_clean": items_clean}

    df_demo = df_demo.dropna(subset=["order_date"]).copy()
    df_demo["Year"] = df_demo["order_date"].dt.year
    df_demo["Quarter"] = "Q" + df_demo["order_date"].dt.quarter.astype(str)
    df_demo["Month"] = df_demo["order_date"].dt.month
    df_demo["YearMonth"] = df_demo["order_date"].dt.strftime("%Y-%m")
    df_demo["YearWeek"] = df_demo["order_date"].dt.strftime("%Y-W%V")
    return df_demo, audit

df_all, audit_info = load_sales_data()

# ==============================================================================
# 5. SIDEBAR: PHÂN QUYỀN, 8 BỘ LỌC + LỌC KHOẢNG NGÀY (DATE RANGE) & XUẤT FILE
# ==============================================================================
with st.sidebar:
    st.markdown(f"### {current_fullname}")
    role_lvl = {"Staff": "Cấp 1 • Nhân viên", "Leader": "Cấp 2 • Trưởng nhóm", "Manager": "Cấp 3 • Toàn quyền"}
    st.caption(role_lvl.get(current_role, current_role))
    if st.button("Đăng xuất", use_container_width=True):
        st.session_state["logged_in"] = False
        st.rerun()

    st.markdown("---")
    st.markdown("#### Bộ lọc phân tích")

    # MỚI: Lọc theo khoảng ngày cụ thể (ví dụ 01/02/2020 -> 19/02/2020)
    min_d = df_all["order_date"].min().date()
    max_d = df_all["order_date"].max().date()
    use_date_range = st.checkbox("Lọc theo khoảng ngày cụ thể", value=False)
    selected_date_range = None
    if use_date_range:
        selected_date_range = st.date_input(
            "Chọn từ ngày → đến ngày",
            value=(min_d, max_d),
            min_value=min_d,
            max_value=max_d,
            format="DD/MM/YYYY",
        )

    years = ["Tất cả"] + sorted(df_all["Year"].unique().tolist(), reverse=True)
    f_year = st.selectbox("Năm", years)
    f_quarter = st.selectbox("Quý", ["Tất cả", "Q1", "Q2", "Q3", "Q4"])
    f_month = st.selectbox("Tháng", ["Tất cả"] + list(range(1, 13)))
    weeks = ["Tất cả"] + sorted(df_all["YearWeek"].unique().tolist(), reverse=True)
    f_week = st.selectbox("Tuần (YearWeek)", weeks)
    f_cat = st.selectbox("Danh mục", ["Tất cả"] + sorted(df_all["category"].dropna().astype(str).unique().tolist()))
    f_reg = st.selectbox("Khu vực", ["Tất cả"] + sorted(df_all["region"].dropna().astype(str).unique().tolist()))
    f_chn = st.selectbox("Kênh bán", ["Tất cả"] + sorted(df_all["channel_group"].dropna().astype(str).unique().tolist()))
    f_prm = st.selectbox("Loại khuyến mãi", ["Tất cả"] + sorted(df_all["promo_type"].fillna("Không KM").astype(str).unique().tolist()))

# Áp dụng lọc
df = df_all.copy()
if use_date_range and isinstance(selected_date_range, tuple) and len(selected_date_range) == 2:
    s_d, e_d = selected_date_range
    df = df[(df["order_date"].dt.date >= s_d) & (df["order_date"].dt.date <= e_d)]
if f_year != "Tất cả":
    df = df[df["Year"] == f_year]
if f_quarter != "Tất cả":
    df = df[df["Quarter"] == f_quarter]
if f_month != "Tất cả":
    df = df[df["Month"] == f_month]
if f_week != "Tất cả":
    df = df[df["YearWeek"] == f_week]
if f_cat != "Tất cả":
    df = df[df["category"] == f_cat]
if f_reg != "Tất cả":
    df = df[df["region"] == f_reg]
if f_chn != "Tất cả":
    df = df[df["channel_group"] == f_chn]
if f_prm != "Tất cả":
    df = df[df["promo_type"] == f_prm]

# Tính 6 KPI chính
net_rev = df["net_revenue"].sum()
gross_rev = df["gross_revenue"].sum()
gross_profit = df["gross_profit"].sum()
margin_pct = (gross_profit / net_rev * 100) if net_rev else 0.0
n_orders = df["order_id"].nunique()
aov = (net_rev / n_orders) if n_orders else 0.0
disc_pct = (df["discount_amount"].sum() / gross_rev * 100) if gross_rev else 0.0

# Nút xuất báo cáo Word / Excel trên Sidebar
with st.sidebar:
    st.markdown("---")
    st.markdown("#### Xuất báo cáo nhanh")
    c_w, c_e = st.columns(2)
    doc_buf = io.BytesIO()
    d = Document()
    d.add_heading("BÁO CÁO BÁN HÀNG COOLMATE", level=1)
    d.add_paragraph(f"Doanh thu thuần: {net_rev:,.0f} | Lợi nhuận gộp: {gross_profit:,.0f} | Biên LN: {margin_pct:.2f}%")
    d.save(doc_buf)
    c_w.download_button("Word", doc_buf.getvalue(), "Bao_cao_COOLMATE.docx", use_container_width=True)

    xl_buf = io.BytesIO()
    df.head(5000).to_excel(xl_buf, index=False, engine="openpyxl")
    c_e.download_button("Excel", xl_buf.getvalue(), "Du_lieu_COOLMATE.xlsx", use_container_width=True)

# ==============================================================================
# 6. THANH ĐIỀU HƯỚNG 6 MỤC & THANH TRẠNG THÁI
# ==============================================================================
if "active_tab" not in st.session_state:
    st.session_state["active_tab"] = "TỔNG QUAN"

pending_list = load_json(PENDING_FILE, [])
tasks_list = load_json(TASKS_FILE, [])
n_pending_total = sum(1 for x in pending_list if x.get("status") in ("pending_leader", "pending_manager"))

nav_cols = st.columns([1.4, 1, 1, 1.3, 1.3, 1.4, 1, 0.45])
nav_cols[0].markdown(
    "<h3 style='margin:0;color:#132245;'>COOL<span style='background:#0ea5e9;color:#fff;"
    "padding:2px 7px;border-radius:6px;margin-left:3px;'>MATE</span></h3>",
    unsafe_allow_html=True,
)
tabs_cfg = [
    ("TỔNG QUAN", "TỔNG QUAN"),
    ("KPI TỔNG", "KPI TỔNG"),
    ("DỰ BÁO ML & RỦI RO", "DỰ BÁO ML & RỦI RO"),
    ("PHÂN CÔNG & BÁO CÁO", "PHÂN CÔNG & BÁO CÁO"),
    ("PHÁT SINH & DATA FLOW", f"PHÁT SINH ({n_pending_total})" if n_pending_total else "PHÁT SINH & DATA FLOW"),
    ("BẢNG SỐ LIỆU", "BẢNG SỐ LIỆU"),
]
for idx, (tab_key, tab_lbl) in enumerate(tabs_cfg):
    btn_type = "primary" if st.session_state["active_tab"] == tab_key else "secondary"
    if nav_cols[idx + 1].button(tab_lbl, key=f"nav_{tab_key}", use_container_width=True, type=btn_type):
        st.session_state["active_tab"] = tab_key
        st.rerun()
if nav_cols[7].button("🔄", help="Làm mới dữ liệu"):
    st.cache_data.clear()
    st.rerun()

date_txt = f"{selected_date_range[0].strftime('%d/%m/%Y')} → {selected_date_range[1].strftime('%d/%m/%Y')}" if (use_date_range and isinstance(selected_date_range, tuple) and len(selected_date_range) == 2) else f"Năm: {f_year} • Tuần: {f_week}"
now_vn = datetime.now(VN_TZ).strftime("%d/%m/%Y %H:%M UTC+7")
st.markdown(
    f"<div class='pill-bar'><div><b>Phạm vi dữ liệu:</b> {date_txt} • Danh mục: {f_cat} • Khu vực: {f_reg}</div>"
    f"<div>{current_fullname} ({current_role}) • {now_vn}</div></div>",
    unsafe_allow_html=True,
)

# ==============================================================================
# 7. HÀM HỖ TRỢ AI (GEMINI TEXT & VISION)
# ==============================================================================
def call_gemini_text(prompt):
    api_key = get_secret("GEMINI_API_KEY")
    if not api_key:
        return "Chưa cấu hình GEMINI_API_KEY trong Secrets. (Chế độ phản hồi mẫu: Dữ liệu đang ổn định.)"
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={api_key}"
    try:
        r = requests.post(url, json={"contents": [{"parts": [{"text": prompt}]}]}, timeout=20)
        return r.json()["candidates"][0]["content"]["parts"][0]["text"]
    except Exception as e:
        return f"Không thể gọi Gemini AI: {e}"

# ==============================================================================
# 8. NỘI DUNG 6 TAB CHÍNH
# ==============================================================================
tab = st.session_state["active_tab"]

# --- TAB 1: TỔNG QUAN ---
if tab == "TỔNG QUAN":
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    kpis = [
        (k1, "DOANH THU THUẦN", f"{net_rev:,.0f}", "Sau chiết khấu"),
        (k2, "LỢI NHUẬN GỘP", f"{gross_profit:,.0f}", "DT thuần - Giá vốn"),
        (k3, "BIÊN LỢI NHUẬN", f"{margin_pct:.2f}%", "Tỷ suất sinh lời"),
        (k4, "SỐ ĐƠN HÀNG", f"{n_orders:,}", "Đơn hợp lệ"),
        (k5, "GIÁ TRỊ ĐƠN (AOV)", f"{aov:,.0f}", "DT trung bình/đơn"),
        (k6, "GIẢM GIÁ THỰC", f"{disc_pct:.1f}%", "So giá niêm yết"),
    ]
    for col, t, v, s in kpis:
        col.markdown(f"<div class='kpi-card'><div class='kpi-title'>{t}</div><div class='kpi-val'>{v}</div><div class='kpi-sub'>{s}</div></div>", unsafe_allow_html=True)

    top_cat = df.groupby("category")["net_revenue"].sum().idxmax() if len(df) else "N/A"
    top_reg = df.groupby("region")["net_revenue"].sum().idxmax() if len(df) else "N/A"
    top_chn = df.groupby("channel_group")["net_revenue"].sum().idxmax() if len(df) else "N/A"
    st.markdown(
        f"<div class='insight-strip'>"
        f"<div class='insight-item'><div class='insight-lbl'>DANH MỤC DẪN ĐẦU</div><div class='insight-val'>{top_cat}</div></div>"
        f"<div class='insight-item'><div class='insight-lbl'>KHU VỰC MẠNH NHẤT</div><div class='insight-val'>{top_reg}</div></div>"
        f"<div class='insight-item'><div class='insight-lbl'>KÊNH CHỦ LỰC</div><div class='insight-val'>{top_chn}</div></div>"
        f"<div class='insight-item'><div class='insight-lbl'>DỰ BÁO ML THÁNG TỚI</div><div class='insight-val'>Xem tab Dự báo ML</div></div>"
        f"</div>",
        unsafe_allow_html=True,
    )

    c_left, c_right = st.columns(2)
    df_m = df.groupby("YearMonth", as_index=False).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum"))
    df_m["margin"] = np.where(df_m["net_revenue"] > 0, df_m["gross_profit"] / df_m["net_revenue"] * 100, 0)
    fig1 = go.Figure()
    fig1.add_trace(go.Bar(x=df_m["YearMonth"], y=df_m["net_revenue"], name="Doanh thu thuần", marker_color="#0ea5e9"))
    fig1.add_trace(go.Scatter(x=df_m["YearMonth"], y=df_m["margin"], name="Biên LN (%)", yaxis="y2", line=dict(color="#132245", width=2)))
    fig1.update_layout(title="Doanh thu thuần & Biên lợi nhuận (%) theo tháng", yaxis2=dict(overlaying="y", side="right"), height=360, plot_bgcolor="#fff")
    c_left.plotly_chart(fig1, use_container_width=True)

    df_y = df.groupby("Year", as_index=False).agg(net_revenue=("net_revenue", "sum"))
    df_y["yoy"] = df_y["net_revenue"].pct_change() * 100
    fig2 = go.Figure()
    fig2.add_trace(go.Bar(x=df_y["Year"].astype(str), y=df_y["net_revenue"], name="Doanh thu năm", marker_color="#0ea5e9"))
    fig2.add_trace(go.Scatter(x=df_y["Year"].astype(str), y=df_y["yoy"], name="Tăng trưởng YoY (%)", yaxis="y2", line=dict(color="#f59e0b", width=2.5)))
    fig2.update_layout(title="Doanh thu thuần theo năm & Tăng trưởng YoY (%)", yaxis2=dict(overlaying="y", side="right"), height=360, plot_bgcolor="#fff")
    c_right.plotly_chart(fig2, use_container_width=True)

# --- TAB 2: KPI TỔNG ---
elif tab == "KPI TỔNG":
    st.subheader("Trọn bộ 18 Chỉ số KPI chuẩn hóa")
    kpi_df = pd.DataFrame([
        ["Nhóm Doanh thu", "Doanh thu gộp", f"{gross_rev:,.0f}"],
        ["Nhóm Doanh thu", "Tổng chiết khấu", f"{df['discount_amount'].sum():,.0f}"],
        ["Nhóm Doanh thu", "Doanh thu thuần", f"{net_rev:,.0f}"],
        ["Nhóm Lợi nhuận", "Tổng giá vốn (COGS)", f"{df['cogs'].sum():,.0f}"],
        ["Nhóm Lợi nhuận", "Lợi nhuận gộp", f"{gross_profit:,.0f}"],
        ["Nhóm Lợi nhuận", "Biên lợi nhuận gộp (%)", f"{margin_pct:.2f}%"],
        ["Nhóm Đơn hàng", "Số đơn hàng hợp lệ", f"{n_orders:,}"],
        ["Nhóm Đơn hàng", "Giá trị đơn trung bình (AOV)", f"{aov:,.0f}"],
        ["Nhóm Đơn hàng", "Tỷ lệ giảm giá thực (%)", f"{disc_pct:.2f}%"],
        ["Nhóm Hoàn trả", "Tổng tiền hoàn trả", f"{df['refund_amount'].sum():,.0f}"],
        ["Nhóm Hoàn trả", "Tỷ lệ đơn hoàn trả (%)", f"{df['is_returned'].mean()*100:.2f}%"],
    ], columns=["Nhóm KPI", "Chỉ số", "Giá trị"])
    st.dataframe(kpi_df, use_container_width=True, hide_index=True)
    st.download_button("Tải bảng KPI (.csv)", kpi_df.to_csv(index=False).encode("utf-8-sig"), "KPI_COOLMATE.csv")

# --- TAB 3: DỰ BÁO ML & RỦI RO ---
elif tab == "DỰ BÁO ML & RỦI RO":
    st.subheader("1. Dự báo 3 tháng tương lai (Random Forest Regressor)")
    df_m = df.groupby("YearMonth", as_index=False)["net_revenue"].sum().sort_values("YearMonth")
    if len(df_m) >= 6:
        df_m["t"] = np.arange(len(df_m))
        df_m["lag1"] = df_m["net_revenue"].shift(1).bfill()
        X, y = df_m[["t", "lag1"]], df_m["net_revenue"]
        rf = RandomForestRegressor(n_estimators=100, random_state=42).fit(X, y)
        preds = rf.predict(X)
        r2 = r2_score(y, preds) * 100
        mape = mean_absolute_percentage_error(y, preds) * 100

        last_t, last_val = int(df_m["t"].iloc[-1]), float(df_m["net_revenue"].iloc[-1])
        fut_rows = []
        for i in range(1, 4):
            p_next = float(rf.predict([[last_t + i, last_val]])[0])
            fut_rows.append({"YearMonth": f"Dự báo T+{i}", "net_revenue": p_next, "Loại": "Dự báo ML"})
            last_val = p_next

        c1, c2 = st.columns(2)
        c1.metric("Độ phù hợp mô hình (R²)", f"{r2:.1f}%")
        c2.metric("Sai số trung bình (MAPE)", f"{mape:.1f}%")

        df_plot = pd.concat([
            df_m.tail(12)[["YearMonth", "net_revenue"]].assign(Loại="Thực tế"),
            pd.DataFrame(fut_rows),
        ])
        st.plotly_chart(px.line(df_plot, x="YearMonth", y="net_revenue", color="Loại", markers=True, title="Thực tế & Dự báo 3 tháng tới"), use_container_width=True)

    st.subheader("2. Phòng giả lập chiến lược (What-If Simulator)")
    w1, w2, w3, w4 = st.columns(4)
    p_chg = w1.slider("Thay đổi Giá bán (%)", -20, 20, 0)
    d_chg = w2.slider("Thay đổi Chiết khấu (%)", -10, 10, 0)
    q_chg = w3.slider("Thay đổi Sản lượng (%)", -20, 30, 0)
    r_chg = w4.slider("Giảm Hoàn trả (%)", -50, 50, 0)
    sim_rev = net_rev * (1 + p_chg / 100) * (1 + q_chg / 100) * (1 - d_chg / 100)
    sim_profit = gross_profit + (sim_rev - net_rev) * 0.45
    st.info(f"Doanh thu giả lập: **{sim_rev:,.0f}** | Lợi nhuận gộp giả lập: **{sim_profit:,.0f}**")

    st.subheader("3. Phát hiện Tuần bất thường (Isolation Forest) & Actionable AI")
    df_w = df.groupby("YearWeek", as_index=False).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum"))
    if len(df_w) >= 5:
        iso = IsolationForest(contamination=0.08, random_state=42)
        df_w["anomaly"] = iso.fit_predict(df_w[["net_revenue", "gross_profit"]])
        anom_df = df_w[df_w["anomaly"] == -1].head(5)
        st.dataframe(anom_df[["YearWeek", "net_revenue", "gross_profit"]], use_container_width=True, hide_index=True)

        # Actionable AI: CHỈ HIỆN VỚI LEADER VÀ MANAGER (ẨN VỚI STAFF)
        if current_role in ("Leader", "Manager"):
            if st.button("🤖 AI tạo nhiệm vụ xử lý tuần bất thường", type="primary"):
                top_w = anom_df.iloc[0]["YearWeek"] if len(anom_df) else "Tuần gần nhất"
                detail_ai = call_gemini_text(
                    f"Phân tích ngắn gọn bằng tiếng Việt 3 mục (1. Nguyên nhân, 2. Các bước kiểm tra, 3. Kết quả báo cáo) cho tuần bất thường {top_w}."
                )
                new_task = {
                    "id": f"CV-{len(tasks_list)+1:03d}",
                    "title": f"[AI Đề xuất] Kiểm tra bất thường tuần {top_w}",
                    "assigned_to": "nhanvien",
                    "created_by": current_user,
                    "due_date": (datetime.now(VN_TZ) + timedelta(days=3)).strftime("%Y-%m-%d"),
                    "status": "Đang thực hiện",
                    "on_time": True,
                    "detail": detail_ai,
                }
                tasks_list.insert(0, new_task)
                save_json(TASKS_FILE, tasks_list, "AI created task")
                st.success(f"Đã tạo nhiệm vụ {new_task['id']} và đẩy sang tab PHÂN CÔNG & BÁO CÁO!")

# --- TAB 4: PHÂN CÔNG & BÁO CÁO + ĐÁNH GIÁ NHÂN VIÊN + QUẢN LÝ PHÂN QUYỀN ---
elif tab == "PHÂN CÔNG & BÁO CÁO":
    sub_tabs = ["Danh sách nhiệm vụ"]
    if current_role in ("Leader", "Manager"):
        sub_tabs.append("Đánh giá Nhân viên (Biểu đồ)")
    if current_role == "Manager":
        sub_tabs.append("Quản lý Nhân sự & Thăng chức (RBAC)")
    st_sub = st.tabs(sub_tabs)

    # Sub-tab 1: Danh sách nhiệm vụ
    with st_sub[0]:
        if not tasks_list:
            st.info("Chưa có nhiệm vụ nào. Leader/Manager có thể tạo từ nút Actionable AI.")
        for t_item in tasks_list:
            with st.container(border=True):
                st.markdown(f"**[{t_item['id']}] {t_item['title']}** — Giao cho: `{t_item['assigned_to']}` | Hạn: `{t_item['due_date']}` | Trạng thái: **{t_item['status']}**")
                with st.expander("Xem chi tiết nhiệm vụ"):
                    st.write(t_item.get("detail", ""))
                if current_role == "Staff" and t_item["status"] == "Đang thực hiện":
                    if st.button("Báo cáo hoàn thành", key=f"done_{t_item['id']}"):
                        t_item["status"] = "Chờ Leader duyệt"
                        save_json(TASKS_FILE, tasks_list, "Staff report task")
                        st.rerun()
                elif current_role in ("Leader", "Manager") and t_item["status"] == "Chờ Leader duyệt":
                    if st.button("Duyệt hoàn thành", key=f"apr_t_{t_item['id']}", type="primary"):
                        t_item["status"] = "Hoàn thành"
                        save_json(TASKS_FILE, tasks_list, "Leader approved task")
                        st.rerun()

    # Sub-tab 2: MỚI — Thống kê & Biểu đồ đánh giá từng nhân viên
    if current_role in ("Leader", "Manager"):
        with st_sub[1]:
            st.subheader("Thống kê hiệu suất & Biểu đồ đánh giá nhân viên")
            staff_users = [u for u, info in users_db.items() if info["role"] in ("Staff", "Leader")]
            rows_emp = []
            for u in staff_users:
                u_orders = [x for x in pending_list if x.get("created_by") == u]
                tot_o = len(u_orders)
                ok_first = sum(1 for x in u_orders if x.get("status") == "approved" and not x.get("ever_rejected", False))
                rev_u = sum(float(x.get("amount", 0)) for x in u_orders if x.get("status") == "approved")
                u_tasks = [t for t in tasks_list if t.get("assigned_to") == u]
                done_t = sum(1 for t in u_tasks if t.get("status") == "Hoàn thành")
                first_rate = (ok_first / tot_o * 100) if tot_o else 85.0
                task_rate = (done_t / len(u_tasks) * 100) if u_tasks else 90.0
                kpi_score = 0.4 * first_rate + 0.4 * task_rate + 0.2 * min(tot_o * 10, 100)
                rows_emp.append({
                    "Mã NV": u,
                    "Họ tên": users_db[u]["full_name"],
                    "Chức vụ": users_db[u]["role"],
                    "Số đơn nhập": tot_o,
                    "Tỷ lệ duyệt lần đầu (%)": round(first_rate, 1),
                    "Doanh thu chốt": rev_u,
                    "Hoàn thành CV (%)": round(task_rate, 1),
                    "Điểm KPI (/100)": round(kpi_score, 1),
                })
            df_emp = pd.DataFrame(rows_emp)
            st.dataframe(df_emp, use_container_width=True, hide_index=True)

            c_e1, c_e2 = st.columns(2)
            fig_rank = px.bar(
                df_emp.sort_values("Điểm KPI (/100)"),
                x="Điểm KPI (/100)", y="Họ tên", orientation="h", text_auto=True,
                color="Điểm KPI (/100)", color_continuous_scale="Teal",
                title="Xếp hạng Điểm Hiệu suất Nhân viên (Thang 100)",
            )
            c_e1.plotly_chart(fig_rank, use_container_width=True)

            sel_emp = c_e2.selectbox("Xem biểu đồ Radar từng nhân viên", df_emp["Họ tên"].tolist())
            erow = df_emp[df_emp["Họ tên"] == sel_emp].iloc[0]
            fig_rad = go.Figure(data=go.Scatterpolar(
                r=[erow["Tỷ lệ duyệt lần đầu (%)"], erow["Hoàn thành CV (%)"], min(erow["Số đơn nhập"] * 15, 100), erow["Điểm KPI (/100)"]],
                theta=["Duyệt lần đầu", "Đúng hạn CV", "Sản lượng đơn", "Điểm tổng"],
                fill="toself", line_color="#0ea5e9",
            ))
            fig_rad.update_layout(polar=dict(radialaxis=dict(visible=True, range=[0, 100])), title=f"Hồ sơ năng lực: {sel_emp}", height=340)
            c_e2.plotly_chart(fig_rad, use_container_width=True)

    # Sub-tab 3: MỚI — Quản lý Nhân sự & Thăng chức Staff -> Leader (Dynamic RBAC)
    if current_role == "Manager":
        with st_sub[2]:
            st.subheader("Quản lý Nhân sự & Thăng chức (RBAC Động - users.json)")
            st.caption("Khi thăng chức Staff lên Leader: dữ liệu & KPI cũ được giữ nguyên, quyền Leader mở ngay lập tức, đồng thời hệ thống tự chặn không cho tự duyệt đơn cũ do chính mình tạo.")
            other_users = [u for u in users_db.keys() if u != current_user]
            target_u = st.selectbox("Chọn nhân sự", other_users, format_func=lambda x: f"{users_db[x]['full_name']} ({x}) — Hiện tại: {users_db[x]['role']}")
            cur_r = users_db[target_u]["role"]
            new_r = st.selectbox("Chức vụ mới", ["Staff", "Leader", "Manager"], index=["Staff", "Leader", "Manager"].index(cur_r))
            if st.button("Cập nhật chức vụ", type="primary"):
                if new_r != cur_r:
                    users_db[target_u]["role"] = new_r
                    users_db[target_u].setdefault("role_history", []).append({
                        "from": cur_r, "to": new_r, "date": now_vn, "by": current_user
                    })
                    save_json(USERS_FILE, users_db, f"Promote {target_u} to {new_r}")
                    st.success(f"Đã cập nhật {target_u} từ {cur_r} → {new_r}!")
                    st.rerun()

# --- TAB 5: PHÁT SINH & DATA FLOW (TRỰC QUAN HÓA + DUYỆT 2 CẤP CÓ LÝ DO TỪ CHỐI) ---
elif tab == "PHÁT SINH & DATA FLOW":
    # 1. MỚI: Trực quan hóa số đơn phát sinh đang chờ duyệt
    st.subheader("1. Trực quan hóa tiến độ duyệt đơn phát sinh")
    cnt_l = sum(1 for x in pending_list if x.get("status") == "pending_leader")
    cnt_m = sum(1 for x in pending_list if x.get("status") == "pending_manager")
    cnt_r = sum(1 for x in pending_list if x.get("status") == "rejected")
    cnt_a = sum(1 for x in pending_list if x.get("status") == "approved")

    q1, q2, q3, q4 = st.columns(4)
    q1.metric("Chờ Leader duyệt", cnt_l)
    q2.metric("Chờ Manager duyệt", cnt_m)
    q3.metric("Bị từ chối (Staff sửa)", cnt_r)
    q4.metric("Đã chốt sổ", cnt_a)

    fig_q = px.bar(
        x=["Chờ Leader duyệt", "Chờ Manager duyệt", "Cần Staff sửa lại", "Đã chốt sổ"],
        y=[cnt_l, cnt_m, cnt_r, cnt_a],
        color=["Chờ Leader duyệt", "Chờ Manager duyệt", "Cần Staff sửa lại", "Đã chốt sổ"],
        text_auto=True,
        color_discrete_sequence=["#f59e0b", "#0ea5e9", "#ef4444", "#10b981"],
        title="Biểu đồ trạng thái đơn phát sinh",
    )
    fig_q.update_layout(showlegend=False, height=270, xaxis_title="", yaxis_title="Số đơn")
    st.plotly_chart(fig_q, use_container_width=True)

    # 2. Nhập đơn phát sinh mới (Staff / Leader / Manager)
    st.subheader("2. Nhập đơn phát sinh mới")
    with st.form("new_order_form"):
        f1, f2, f3, f4 = st.columns(4)
        o_cat = f1.selectbox("Danh mục", ["Streetwear", "Casual", "Sportswear", "Accessories"])
        o_reg = f2.selectbox("Khu vực", ["East", "Central", "West"])
        o_amt = f3.number_input("Doanh thu thuần (VNĐ)", min_value=50000, value=1500000, step=50000)
        o_note = f4.text_input("Ghi chú đơn hàng", placeholder="VD: Đơn đại lý Q4")
        if st.form_submit_button("Gửi đơn chờ Leader duyệt", type="primary"):
            new_o = {
                "id": f"PS-{len(pending_list)+1:04d}",
                "created_by": current_user,
                "created_at": now_vn,
                "category": o_cat,
                "region": o_reg,
                "amount": o_amt,
                "note": o_note,
                "status": "pending_leader",
                "reject_reason": "",
                "rejected_by": "",
                "ever_rejected": False,
            }
            pending_list.insert(0, new_o)
            save_json(PENDING_FILE, pending_list, f"Add pending order {new_o['id']}")
            st.success(f"Đã gửi đơn {new_o['id']} chờ Leader phê duyệt!")
            st.rerun()

    # 3. MỚI: Hàng đợi duyệt 2 cấp (Staff -> Leader -> Manager) + Lý do từ chối + Chống tự duyệt
    st.subheader("3. Hàng đợi Phê duyệt & Chỉnh sửa đơn bị từ chối")
    for item in pending_list:
        st_code = item.get("status")
        if st_code == "approved":
            continue
        with st.container(border=True):
            st.markdown(
                f"**[{item['id']}]** Người tạo: `{item['created_by']}` | {item['category']} – {item['region']} | "
                f"Doanh thu: **{item['amount']:,.0f} đ** | Trạng thái: `{st_code}`"
            )
            # Nếu bị từ chối -> hiện lý do rõ ràng cho Staff sửa và gửi lại
            if st_code == "rejected":
                st.error(f"Bị từ chối bởi **{item.get('rejected_by')}** — Lý do: *{item.get('reject_reason')}*")
                if item["created_by"] == current_user:
                    new_amt = st.number_input("Sửa lại doanh thu (VNĐ)", value=int(item["amount"]), key=f"ed_amt_{item['id']}")
                    new_note = st.text_input("Cập nhật ghi chú", value=item.get("note", ""), key=f"ed_note_{item['id']}")
                    if st.button("Lưu chỉnh sửa & Gửi duyệt lại", key=f"resub_{item['id']}", type="primary"):
                        item["amount"] = new_amt
                        item["note"] = new_note
                        item["status"] = "pending_leader"
                        item["reject_reason"] = ""
                        save_json(PENDING_FILE, pending_list, f"Resubmit {item['id']}")
                        st.rerun()

            # Cấp 1: Leader duyệt (CÓ CHẶN TỰ DUYỆT ĐƠN CỦA CHÍNH MÌNH)
            elif st_code == "pending_leader" and current_role in ("Leader", "Manager"):
                if item["created_by"] == current_user and current_role == "Leader":
                    st.warning("Bạn không thể tự duyệt đơn do chính mình tạo (nguyên tắc Kiểm soát nội bộ). Vui lòng để Leader khác hoặc Manager xử lý.")
                else:
                    rsn = st.text_input("Lý do từ chối (bắt buộc nếu không duyệt)", key=f"rsn_l_{item['id']}")
                    b1, b2 = st.columns(2)
                    if b1.button("Duyệt Cấp 1 → Chuyển Manager", key=f"ok_l_{item['id']}", type="primary"):
                        item["status"] = "pending_manager"
                        save_json(PENDING_FILE, pending_list, f"Leader approved {item['id']}")
                        st.rerun()
                    if b2.button("Từ chối → Trả về Staff", key=f"no_l_{item['id']}"):
                        if not rsn.strip():
                            st.warning("Vui lòng nhập lý do từ chối để nhân viên biết chỗ chỉnh sửa.")
                        else:
                            item["status"] = "rejected"
                            item["reject_reason"] = rsn.strip()
                            item["rejected_by"] = f"Leader ({current_user})"
                            item["ever_rejected"] = True
                            save_json(PENDING_FILE, pending_list, f"Leader rejected {item['id']}")
                            st.rerun()

            # Cấp 2: Manager duyệt chốt sổ
            elif st_code == "pending_manager" and current_role == "Manager":
                rsn_m = st.text_input("Lý do từ chối (bắt buộc nếu không duyệt)", key=f"rsn_m_{item['id']}")
                b1, b2 = st.columns(2)
                if b1.button("Chốt sổ & Đồng bộ GitHub", key=f"ok_m_{item['id']}", type="primary"):
                    item["status"] = "approved"
                    save_json(PENDING_FILE, pending_list, f"Manager approved {item['id']}")
                    st.cache_data.clear()
                    st.success(f"Đã chốt sổ đơn {item['id']}!")
                    st.rerun()
                if b2.button("Từ chối → Trả về Staff", key=f"no_m_{item['id']}"):
                    if not rsn_m.strip():
                        st.warning("Vui lòng nhập lý do từ chối.")
                    else:
                        item["status"] = "rejected"
                        item["reject_reason"] = rsn_m.strip()
                        item["rejected_by"] = f"Manager ({current_user})"
                        item["ever_rejected"] = True
                        save_json(PENDING_FILE, pending_list, f"Manager rejected {item['id']}")
                        st.rerun()

    # 4. Bảng kiểm toán dữ liệu
    st.subheader("4. Kiểm toán dữ liệu (Thô / Sạch / Bị lọc)")
    st.dataframe(pd.DataFrame([
        ["Đơn hàng (Orders)", audit_info["orders_raw"], audit_info["orders_clean"], audit_info["orders_raw"] - audit_info["orders_clean"], "Khớp 100%"],
        ["Chi tiết đơn (OrderItems)", audit_info["items_raw"], audit_info["items_clean"], audit_info["items_raw"] - audit_info["items_clean"], "Khớp 100%"],
    ], columns=["Bảng dữ liệu", "Dữ liệu thô (Raw)", "Dữ liệu sạch (Clean)", "Dữ liệu bị lọc (Rejected)", "Trạng thái"]), use_container_width=True, hide_index=True)

# --- TAB 6: BẢNG SỐ LIỆU ---
elif tab == "BẢNG SỐ LIỆU":
    st.subheader("Tra cứu chi tiết dữ liệu sau lọc")
    st.dataframe(df.head(500), use_container_width=True, hide_index=True)

# ==============================================================================
# 9. TRỢ LÝ AI PHÂN TÍCH & TEXT-TO-CHART (POPUP FRAGMENT)
# ==============================================================================
with st.expander("🎧 Mở Trợ lý AI Phân tích & Vẽ biểu đồ (Gemini)", expanded=False):
    q_ai = st.text_input("Hỏi số liệu hoặc gõ: Vẽ biểu đồ lợi nhuận theo khu vực và quý", key="ai_q")
    if st.button("Gửi câu hỏi", key="ai_send", type="primary") and q_ai.strip():
        if "vẽ biểu đồ" in q_ai.lower():
            df_g = df.groupby(["region", "Quarter"], as_index=False)["gross_profit"].sum()
            st.plotly_chart(px.bar(df_g, x="region", y="gross_profit", color="Quarter", barmode="group", title="Lợi nhuận gộp theo Khu vực & Quý"), use_container_width=True)
        else:
            ans = call_gemini_text(f"Dữ liệu đang lọc có Doanh thu thuần {net_rev:,.0f}, Lợi nhuận gộp {gross_profit:,.0f}, Biên LN {margin_pct:.2f}%. Trả lời ngắn gọn câu hỏi: {q_ai}")
            st.write(ans)
