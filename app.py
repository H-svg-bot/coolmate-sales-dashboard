import os, io, re, glob, json, base64, shutil, pickle, zipfile, requests
from datetime import datetime, date, timedelta, timezone
import pandas as pd
import numpy as np
import streamlit as st
import plotly.graph_objects as go
from plotly.subplots import make_subplots

VN_TZ = timezone(timedelta(hours=7))
def now_vn(): return datetime.now(VN_TZ)
def today_vn(): return now_vn().date()

try:
    import python_calamine  # noqa: F401
    EXCEL_ENGINE = "calamine"
except ImportError:
    EXCEL_ENGINE = "openpyxl"

try:
    from sklearn.ensemble import RandomForestRegressor, RandomForestClassifier, IsolationForest
    from sklearn.metrics import r2_score, mean_absolute_percentage_error
    HAS_SKLEARN = True
except ImportError:
    HAS_SKLEARN = False

# =====================================================================
# 1. CẤU HÌNH TRANG, PHÂN QUYỀN ĐỘNG 5 CẤP (SYSADMIN + 4 CẤP BUSINESS)
# =====================================================================
st.set_page_config(page_title="COOLMATE - Phân Tích & Dự Báo Bán Hàng (AI/ML)", layout="wide", initial_sidebar_state="expanded")

base_dir = os.path.dirname(os.path.abspath(__file__))
data_dir = os.path.join(base_dir, "Data_Sales")
cache_path = os.path.join(base_dir, ".cache_dashboard.pkl")
log_path = os.path.join(base_dir, ".update_history.json")
pending_path = os.path.join(base_dir, ".pending_queue.json")
tasks_path = os.path.join(base_dir, ".tasks_workflow.json")
users_path = os.path.join(base_dir, "users.json")
pending_uploads_dir = os.path.join(base_dir, ".pending_uploads")
manual_excel_path = os.path.join(data_dir, "Du_lieu_phat_sinh_web.xlsx")
logo_file_path = os.path.join(base_dir, "logo_coolmate.png")

DEFAULT_USERS = {
    "sysadmin": {"password": "sys123", "role": "sysadmin", "name": "Quản trị Hệ thống (SysAdmin)", "role_history": []},
    "bgd": {"password": "bgd123", "role": "moderator", "name": "Ban Giám Đốc (Moderator)", "role_history": []},
    "manager": {"password": "manager123", "role": "manager", "name": "Quản lý Vận hành (Manager)", "role_history": []},
    "leader": {"password": "leader123", "role": "leader", "name": "Trưởng nhóm (Leader)", "role_history": []},
    "nhanvien": {"password": "123456", "role": "staff", "name": "Nguyễn Văn An (Staff)", "role_history": []},
    "nhanvien2": {"password": "123456", "role": "staff", "name": "Lê Minh Châu (Staff)", "role_history": []},
}

ROLE_LABELS = {
    "sysadmin": "SysAdmin • Full (Kỹ thuật & RBAC)",
    "moderator": "Business • Moderator / BGĐ (Read)",
    "manager": "Business • Operation / Manager (R/W/M)",
    "leader": "Business • Leader (R/W)",
    "staff": "Business • Execution / Staff (R/W giới hạn)",
}

def normalize_role(r):
    r_low = str(r).strip().lower()
    if r_low in ("sysadmin", "admin"): return "sysadmin"
    if r_low in ("moderator", "bgd"): return "moderator"
    if r_low in ("manager", "operation"): return "manager"
    if r_low == "leader": return "leader"
    return "staff"

def load_users_db():
    if os.path.exists(users_path):
        try:
            with open(users_path, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, dict) and raw:
                out = {}
                for k, v in raw.items():
                    out[k] = {
                        "password": str(v.get("password", "123456")),
                        "role": normalize_role(v.get("role", "staff")),
                        "name": v.get("name") or v.get("full_name") or k,
                        "role_history": v.get("role_history", []),
                    }
                return out
        except Exception:
            pass
    with open(users_path, "w", encoding="utf-8") as f:
        json.dump(DEFAULT_USERS, f, ensure_ascii=False, indent=2)
    return dict(DEFAULT_USERS)

def save_users_db(db):
    with open(users_path, "w", encoding="utf-8") as f:
        json.dump(db, f, ensure_ascii=False, indent=2)

for k, v in [
    ("active_page", "TỔNG QUAN"), ("user_role", None), ("user_name", ""),
    ("username", ""), ("ai_chat_history", []), ("ocr_prefill", {})
]:
    if k not in st.session_state:
        st.session_state[k] = v

T = {
    "navy": "#132245", "navy_light": "#1e3a5f", "cyan": "#0ea5e9", "cyan_dark": "#0284c7",
    "bg": "#eef5fb", "card_bg": "#ffffff", "sub_card_bg": "#f1f7fd",
    "border": "#cbd5e1", "text": "#0f172a", "text_muted": "#475569", "text_sub": "#64748b",
    "grid": "#e2e8f0", "zero": "#94a3b8", "tick": "#1e293b",
    "bar_pos": "#0ea5e9", "bar_neg": "#e11d48", "line_color": "#132245", "line_warn": "#f59e0b",
}

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"] {{ font-family: 'Inter', sans-serif !important; }}
.stApp, [data-testid="stAppViewContainer"] {{ background-color: {T['bg']} !important; color: {T['text']} !important; }}
[data-testid="stHeader"] {{ background: transparent !important; border: none !important; height: 3.1rem !important; pointer-events: none !important; }}
[data-testid="stHeader"] button {{ pointer-events: auto !important; }}
[data-testid="stAppDeployButton"], [data-testid="stMainMenu"], [data-testid="stDecoration"] {{ display: none !important; }}
.block-container {{ padding-top: 0.9rem !important; padding-bottom: 5rem !important; max-width: 98% !important; }}
h1, h2, h3, h4 {{ color: {T['navy']} !important; font-weight: 800 !important; letter-spacing: -0.015em; }}
h4 {{ font-size: 1.08rem !important; }}
.stCaption, [data-testid="stCaptionContainer"] p {{ color: {T['text_muted']} !important; font-size: 12.6px !important; }}
[data-testid="stSidebarCollapsedControl"] button, [data-testid="collapsedControl"] button,
[data-testid="stSidebarCollapseButton"] button, button[data-testid="stExpandSidebarButton"],
button[data-testid="stBaseButton-headerNoPadding"] {{
    background-color: {T['cyan']} !important; color: #ffffff !important;
    border: 1.5px solid #ffffff !important; border-radius: 8px !important; opacity: 1 !important; visibility: visible !important;
}}
[data-testid="stSidebarCollapsedControl"] svg, [data-testid="stSidebarCollapseButton"] svg,
button[data-testid="stExpandSidebarButton"] svg {{ fill: #ffffff !important; color: #ffffff !important; }}
[data-testid="stSidebar"] {{ background: linear-gradient(180deg, #0f1d3a 0%, #162a54 100%) !important; border-right: 1px solid #1e3a5f !important; }}
[data-testid="stSidebar"] h3, [data-testid="stSidebar"] h4, [data-testid="stSidebar"] label p {{ color: #ffffff !important; font-weight: 700 !important; }}
[data-testid="stSidebar"] .stCaption, [data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {{ color: #bae6fd !important; }}
[data-testid="stSidebar"] hr {{ border-color: rgba(255,255,255,0.18) !important; }}
div[data-baseweb="select"] > div, div[data-baseweb="select"] input {{ background-color: #ffffff !important; color: #0f172a !important; border: 1.2px solid #94a3b8 !important; border-radius: 8px !important; }}
div[data-baseweb="select"] input::placeholder, div[data-baseweb="select"] [class*="placeholder"] {{ color: #475569 !important; opacity: 1 !important; }}
div[data-baseweb="select"] svg {{ fill: #0284c7 !important; }}
span[data-baseweb="tag"] {{ background-color: {T['cyan']} !important; border-radius: 6px !important; }}
span[data-baseweb="tag"] span {{ color: #ffffff !important; font-weight: 600 !important; }}
[data-testid="stMain"] [data-testid="stWidgetLabel"] p, [data-testid="stMain"] label p,
[data-testid="stMain"] [data-testid="stRadio"] label, [data-testid="stMain"] [data-testid="stRadio"] p {{ color: #0f172a !important; font-weight: 700 !important; opacity: 1 !important; }}
[data-testid="stMain"] [data-testid="stDateInput"] div[data-baseweb="input"], [data-testid="stMain"] [data-testid="stDateInput"] input {{ background-color: #ffffff !important; color: #0f172a !important; }}
[data-testid="stMain"] [data-testid="stDateInput"] svg {{ fill: #0284c7 !important; }}
[data-testid="stMain"] [data-testid="stNumberInput"] button {{ background-color: #e2e8f0 !important; color: #0f172a !important; border-left: 1px solid #cbd5e1 !important; }}
[data-testid="stMain"] [data-testid="stNumberInput"] button svg {{ fill: #0f172a !important; }}
div[data-testid="stButton"] > button {{ background-color: #e0f2fe !important; color: #0369a1 !important; border: 1.2px solid #7dd3fc !important; border-radius: 8px !important; font-weight: 700 !important; font-size: 13px !important; transition: all 0.18s ease !important; }}
div[data-testid="stButton"] > button:hover {{ background-color: #bae6fd !important; border-color: {T['cyan']} !important; color: {T['navy']} !important; }}
.st-key-nav_0 button, .st-key-nav_1 button, .st-key-nav_2 button, .st-key-nav_3 button, .st-key-nav_4 button, .st-key-nav_5 button {{ background: #ffffff !important; color: {T['navy']} !important; border: 1.2px solid #cbd5e1 !important; border-radius: 9px !important; font-size: 12.4px !important; font-weight: 700 !important; height: 42px !important; box-shadow: 0 2px 5px rgba(19, 34, 69, 0.06) !important; }}
.st-key-nav_active_0 button, .st-key-nav_active_1 button, .st-key-nav_active_2 button, .st-key-nav_active_3 button, .st-key-nav_active_4 button, .st-key-nav_active_5 button {{ background: linear-gradient(135deg, {T['cyan']} 0%, {T['cyan_dark']} 100%) !important; color: #ffffff !important; border: none !important; border-radius: 9px !important; font-size: 12.4px !important; font-weight: 800 !important; height: 42px !important; box-shadow: 0 4px 12px rgba(14, 165, 233, 0.35) !important; }}
.st-key-nav_active_0 button p, .st-key-nav_active_1 button p, .st-key-nav_active_2 button p, .st-key-nav_active_3 button p, .st-key-nav_active_4 button p, .st-key-nav_active_5 button p {{ color: #ffffff !important; }}
.st-key-btn_refresh button {{ background-color: #ffffff !important; border: 1.3px solid {T['cyan']} !important; border-radius: 9px !important; height: 42px !important; background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%230EA5E9' stroke-width='2.4' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M21 12a9 9 0 1 1-2.64-6.36'/%3E%3Cpolyline points='21 3 21 9 15 9'/%3E%3C/svg%3E") !important; background-repeat: no-repeat !important; background-position: center !important; background-size: 18px 18px !important; }}
.st-key-btn_word button {{ background-color: {T['cyan']} !important; color: #ffffff !important; border: none !important; }}
.st-key-btn_excel button {{ background-color: #10b981 !important; color: #ffffff !important; border: none !important; }}
.st-key-btn_word button p, .st-key-btn_excel button p {{ color: #ffffff !important; }}
div[data-testid="stDownloadButton"] > button, div[data-testid="stFormSubmitButton"] > button, .st-key-btn_confirm_modal button {{ background: linear-gradient(135deg, {T['cyan']} 0%, {T['cyan_dark']} 100%) !important; color: #ffffff !important; border: none !important; border-radius: 8px !important; font-weight: 700 !important; }}
div[data-testid="stDownloadButton"] > button p, div[data-testid="stFormSubmitButton"] > button p, .st-key-btn_confirm_modal button p {{ color: #ffffff !important; }}
.st-key-btn_cancel_modal button {{ background-color: #fff1f2 !important; color: #e11d48 !important; border: 1.2px solid #fda4af !important; }}
.st-key-fab_ai_btn {{ position: fixed !important; bottom: 76px !important; right: 24px !important; z-index: 99999 !important; width: auto !important; }}
.st-key-fab_ai_btn button {{ width: 60px !important; height: 60px !important; min-height: 60px !important; padding: 0 !important; border-radius: 50% !important; border: 2.5px solid #ffffff !important; background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%23FFFFFF' stroke-width='2.2' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M3 14v-3a9 9 0 0 1 18 0v3'/%3E%3Cpath d='M21 19a2 2 0 0 1-2 2h-1a2 2 0 0 1-2-2v-3a2 2 0 0 1 2-2h3zM3 19a2 2 0 0 0 2 2h1a2 2 0 0 0 2-2v-3a2 2 0 0 0-2-2H3z'/%3E%3C/svg%3E"), linear-gradient(135deg, #0ea5e9 0%, #132245 100%) !important; background-repeat: no-repeat, no-repeat !important; background-position: center, center !important; background-size: 28px 28px, 100% 100% !important; box-shadow: 0 8px 24px rgba(14, 165, 233, 0.45), 0 0 0 5px rgba(14, 165, 233, 0.18) !important; transition: transform 0.2s ease !important; }}
.st-key-fab_ai_btn button:hover {{ transform: scale(1.08) translateY(-2px) !important; }}
div[data-baseweb="modal"] [role="dialog"], div[data-testid="stDialog"] [role="dialog"] {{ background-color: #f4f9fd !important; color: #0f172a !important; border: 1.5px solid #93c5fd !important; border-radius: 14px !important; }}
div[role="dialog"] h1, div[role="dialog"] h2, div[role="dialog"] h3, div[role="dialog"] [data-testid="stDialogHeader"] *, div[role="dialog"] .stCaption p, div[role="dialog"] .modal-subtitle {{ color: #0f172a !important; }}
div[role="dialog"] button[aria-label="Close"] svg {{ fill: #0f172a !important; }}
input, textarea, div[data-baseweb="input"] > div, div[data-baseweb="base-input"] {{ background-color: #ffffff !important; color: #0f172a !important; }}
.filter-pill-bar {{ background: linear-gradient(90deg, #132245 0%, #1e3a5f 100%); border-radius: 10px; padding: 11px 18px; margin: 10px 0 14px 0; font-size: 12.8px; color: #e2e8f0; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; box-shadow: 0 4px 12px rgba(19, 34, 69, 0.16); }}
.filter-pill-bar b {{ color: #38bdf8; }}
.time-badge {{ background-color: rgba(14, 165, 233, 0.22); border: 1px solid #38bdf8; color: #ffffff; padding: 4px 12px; border-radius: 999px; font-weight: 700; font-size: 12px; }}
.pending-alert {{ background-color: #fffbeb; border: 1.5px solid #f59e0b; border-radius: 10px; padding: 10px 16px; margin-bottom: 14px; color: #b45309; font-weight: 700; font-size: 13px; }}
.insight-strip {{ background: #ffffff; border: 1.2px solid #cbd5e1; border-radius: 11px; padding: 13px 18px; margin: 14px 0 16px 0; display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 12px; box-shadow: 0 3px 10px rgba(19, 34, 69, 0.06); }}
.insight-item {{ border-left: 3.5px solid {T['cyan']}; padding-left: 11px; }}
.insight-label {{ font-size: 11px; text-transform: uppercase; font-weight: 800; color: {T['cyan_dark']}; }}
.insight-val {{ font-size: 14.5px; font-weight: 800; color: {T['navy']}; margin-top: 2px; }}
.kpi-card {{ background-color: #ffffff; border: 1.2px solid #cbd5e1; border-top: 4px solid {T['cyan']}; border-radius: 11px; padding: 14px; box-shadow: 0 4px 10px rgba(19, 34, 69, 0.07); height: 100%; }}
.kpi-card-blue {{ border-top-color: {T['navy']} !important; }}
.kpi-card-amber {{ border-top-color: #f59e0b !important; }}
.kpi-card-red {{ border-top-color: #e11d48 !important; }}
.kpi-card-green {{ border-top-color: #10b981 !important; }}
.kpi-label {{ font-size: 11.4px; font-weight: 800; text-transform: uppercase; color: #334155; margin-bottom: 5px; }}
.kpi-value {{ font-size: 23px; font-weight: 900; color: #0f172a; }}
.kpi-sub {{ font-size: 11.6px; color: #475569; font-weight: 500; margin-top: 5px; }}
.modal-subtitle {{ font-size: 13px; color: #334155; margin-bottom: 14px; }}
.overview-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 10px; margin-bottom: 18px; }}
.overview-item {{ background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 9px; padding: 10px 12px; }}
.overview-item-label {{ font-size: 11px; color: {T['cyan_dark']}; text-transform: uppercase; font-weight: 700; }}
.overview-item-val {{ font-size: 15px; font-weight: 800; color: #0f172a; margin-top: 3px; }}
.chat-bubble-user {{ background: #0ea5e9; color: #ffffff; border-radius: 12px 12px 2px 12px; padding: 9px 13px; margin: 6px 0 6px 16%; font-size: 13.4px; font-weight: 500; }}
.chat-bubble-ai {{ background: #ffffff; color: #0f172a; border: 1px solid #cbd5e1; border-left: 4px solid #132245; border-radius: 12px 12px 12px 2px; padding: 10px 14px; margin: 6px 6% 10px 0; font-size: 13.4px; line-height: 1.5; }}
.flow-wrap {{ display: flex; flex-wrap: wrap; align-items: stretch; justify-content: space-between; gap: 8px; margin: 10px 0 6px 0; }}
.flow-box {{ flex: 1 1 160px; background: #f8fbff; border: 1.3px solid #cbd5e1; border-top: 3.5px solid {T['navy']}; border-radius: 10px; padding: 10px 12px; }}
.flow-box-green {{ border-top-color: {T['cyan']} !important; background: #f0f9ff !important; }}
.flow-box-amber {{ border-top-color: #f59e0b !important; background: #fffbeb !important; }}
.flow-step {{ font-size: 10.5px; font-weight: 800; color: {T['cyan_dark']}; text-transform: uppercase; margin-bottom: 3px; }}
.flow-title {{ font-size: 13px; font-weight: 800; color: {T['navy']}; margin-bottom: 4px; }}
.flow-desc {{ font-size: 11.8px; color: #334155; line-height: 1.4; }}
.flow-arrow {{ display: flex; align-items: center; font-size: 18px; font-weight: 800; color: #64748b; padding: 0 2px; }}
div[data-testid="stVerticalBlockBorderWrapper"] {{ background-color: #ffffff !important; border: 1.2px solid #cbd5e1 !important; border-radius: 12px !important; padding: 13px 15px 9px 15px !important; box-shadow: 0 3px 10px rgba(19, 34, 69, 0.06) !important; }}
</style>
""", unsafe_allow_html=True)

def render_coolmate_logo(pad_left=36):
    if os.path.exists(logo_file_path):
        with open(logo_file_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode()
        return f"<div style='padding-left:{pad_left}px;'><img src='data:image/png;base64,{b64}' style='height:34px; object-fit:contain; border-radius:6px;'/></div>"
    return f"""
    <div style="display:flex; align-items:center; gap:6px; padding-left:{pad_left}px;">
        <svg width="24" height="24" viewBox="0 0 64 64" fill="none">
            <path d="M10 34H25L35 12H45L33 38C31.5 41 28.5 43 25 43H6L10 34Z" fill="{T['navy']}"/>
            <path d="M54 30H39L29 52H19L31 26C32.5 23 35.5 21 39 21H58L54 30Z" fill="{T['cyan']}"/>
        </svg>
        <div style="display:flex; align-items:center; font-weight:800; font-size:18px; color:{T['navy']};">
            <span>COOL</span>
            <span style="background:{T['cyan']}; color:#ffffff; padding:1px 6px; border-radius:5px; margin-left:4px;">MATE</span>
        </div>
    </div>"""

# =====================================================================
# MÀN HÌNH ĐĂNG NHẬP ĐỘNG (SYSADMIN + 4 CẤP BUSINESS)
# =====================================================================
users_db = load_users_db()
if not st.session_state["username"]:
    st.markdown("<div style='height:45px;'></div>", unsafe_allow_html=True)
    _, col_mid, _ = st.columns([1.25, 1.5, 1.25])
    with col_mid:
        with st.container(border=True):
            st.markdown(f"<div style='display:flex; justify-content:center; margin:12px 0 6px 0;'>{render_coolmate_logo(0)}</div>", unsafe_allow_html=True)
            st.markdown("<h3 style='text-align:center; margin-top:4px;'>ĐĂNG NHẬP HỆ THỐNG BÁO CÁO</h3>", unsafe_allow_html=True)
            st.caption("SysAdmin (Full) | Business: BGĐ → Manager → Leader → Staff")
            with st.form("login_form"):
                u_in = st.text_input("Tên đăng nhập", placeholder="sysadmin / bgd / manager / leader / nhanvien")
                p_in = st.text_input("Mật khẩu", type="password", placeholder="Nhập mật khẩu...")
                if st.form_submit_button("Đăng nhập hệ thống", use_container_width=True):
                    u_key = u_in.strip().lower()
                    acc = users_db.get(u_key)
                    if acc and acc["password"] == p_in:
                        st.session_state["username"] = u_key
                        st.session_state["user_role"] = acc["role"]
                        st.session_state["user_name"] = acc["name"]
                        st.rerun()
                    else:
                        st.error("Sai tên đăng nhập hoặc mật khẩu!")
    st.stop()

current_username = st.session_state["username"]
if current_username not in users_db:
    st.session_state["username"], st.session_state["user_role"], st.session_state["user_name"] = "", None, ""
    st.rerun()
st.session_state["user_role"] = users_db[current_username]["role"]
st.session_state["user_name"] = users_db[current_username]["name"]

role = st.session_state["user_role"]
is_sysadmin = (role == "sysadmin")
is_moderator = (role == "moderator")
is_manager = (role == "manager")
is_leader = (role == "leader")
is_staff = (role == "staff")

# =====================================================================
# 2. GEMINI AI (CHAT 2 LỚP TEXT-TO-PANDAS, OCR, TEXT-TO-CHART & ACTIONABLE AI)
# =====================================================================
GEMINI_MODEL = "gemini-3.5-flash-lite"

def get_gemini_api_key():
    try: return st.secrets.get("GEMINI_API_KEY", "").strip()
    except Exception: return os.environ.get("GEMINI_API_KEY", "").strip()

def call_gemini_chat(user_question, data_context, history):
    api_key = get_gemini_api_key()
    if not api_key: return "Chưa cấu hình `GEMINI_API_KEY` trong Streamlit Secrets."
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent?key={api_key}"
    sys_prompt = f"Bạn là Chuyên viên Phân tích Kinh doanh của COOLMATE. Trả lời ngắn gọn, súc tích bằng tiếng Việt dựa trên số liệu sau:\n{data_context}\nNếu hỏi chiến lược tương lai, nêu 3 hành động cụ thể."
    contents = [{"role": "user", "parts": [{"text": sys_prompt}]}]
    for msg in history[-6:]:
        contents.append({"role": "user" if msg["role"] == "user" else "model", "parts": [{"text": msg["content"]}]})
    contents.append({"role": "user", "parts": [{"text": user_question}]})
    try:
        res = requests.post(url, json={"contents": contents}, timeout=30)
        if res.status_code == 200:
            return res.json()["candidates"][0]["content"]["parts"][0]["text"]
        return f"Lỗi Gemini API ({res.status_code}): {res.text[:200]}"
    except Exception as e:
        return f"Không thể kết nối Gemini AI: {e}"

def ask_gemini_smart(user_question, df_src, ret_src, pending_q, tasks_l, users_d, data_ctx, history):
    api_key = get_gemini_api_key()
    if not api_key: return "Chưa cấu hình `GEMINI_API_KEY` trong Streamlit Secrets."
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent?key={api_key}"
    schema_prompt = (
        "Bạn là trợ lý phân tích dữ liệu Python/Pandas cho hệ thống COOLMATE. Các biến có sẵn:\n"
        "- `df` (DataFrame): order_id, order_date (datetime64), Year, Quarter ('Q1'-'Q4'), MonthNum, YearMonth ('YYYY-MM'), YearWeek ('YYYY-Wxx'), category, region, channel_group, promo_type, quantity, net_revenue, list_revenue, cogs_total, gross_profit\n"
        "- `returns` (DataFrame): order_id, order_date, Year, Quarter, YearMonth, YearWeek, return_reason, refund_amount\n"
        "- `pending_queue` (list of dict): req_id, stage ('pending_leader','pending_admin','rejected','approved'), submitted_by, submitted_by_user, submitted_at, reject_reason, rejected_by, title\n"
        "- `tasks_list` (list of dict): task_id, title, assigned_by, assigned_to, assigned_to_name, priority, deadline, status\n"
        "- `users_db` (dict): username -> {name, role ('sysadmin','moderator','manager','leader','staff'), role_history}\n\n"
        "Nếu câu hỏi cần tra cứu/tính toán số liệu cụ thể (theo ngày/tuần/tháng/quý/năm, danh mục, khu vực, đơn từ chối, nhiệm vụ, nhân sự...), "
        'hãy trả về JSON thuần: {"need_code": true, "code": "<code Python gán kết quả vào biến result>"}.\n'
        'Nếu là câu hỏi chung/chiến lược không cần tính toán, trả về: {"need_code": false}.\n'
        "Lưu ý: Không dùng import, không dùng open/os. Luôn dùng observed=True khi groupby.\n"
        f"Câu hỏi: {user_question}"
    )
    calc_result = None
    try:
        r1 = requests.post(url, json={"contents": [{"role": "user", "parts": [{"text": schema_prompt}]}]}, timeout=25)
        if r1.status_code == 200:
            txt1 = r1.json()["candidates"][0]["content"]["parts"][0]["text"]
            m = re.search(r"\{.*\}", txt1, re.S)
            if m:
                spec = json.loads(m.group(0))
                if spec.get("need_code") and spec.get("code"):
                    safe_builtins = {
                        "len": len, "sum": sum, "min": min, "max": max, "round": round,
                        "sorted": sorted, "list": list, "dict": dict, "set": set,
                        "str": str, "int": int, "float": float, "abs": abs, "enumerate": enumerate,
                    }
                    local_env = {
                        "df": df_src, "returns": ret_src, "pending_queue": pending_q,
                        "tasks_list": tasks_l, "users_db": users_d, "result": None,
                    }
                    exec(spec["code"], {"__builtins__": safe_builtins, "pd": pd, "np": np}, local_env)
                    if local_env.get("result") is not None:
                        calc_result = str(local_env["result"])[:3000]
    except Exception:
        calc_result = None

    extra_ctx = data_ctx
    if calc_result is not None:
        extra_ctx += f"\n\n[KẾT QUẢ TÍNH TOÁN TRỰC TIẾP TỪ DỮ LIỆU GỐC CHO CÂU HỎI NÀY]:\n{calc_result}"
    return call_gemini_chat(user_question, extra_ctx, history)

def call_gemini_ocr(img_bytes, mime_type, cat_options, reg_options):
    api_key = get_gemini_api_key()
    if not api_key: return None, "Chưa cấu hình `GEMINI_API_KEY` trong Streamlit Secrets."
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent?key={api_key}"
    prompt = (
        f"Đọc ảnh hóa đơn/đơn hàng này và trả về JSON thuần (không markdown). Danh mục: {cat_options}. Khu vực: {reg_options}. "
        "Kênh: ['Organic / Direct','Paid','CRM / Email','Referral']. KM: ['(blank)','percentage','fixed']. "
        'Mẫu: {"order_date":"YYYY-MM-DD","category":"...","region":"...","channel_label":"...","promo_type":"(blank)","qty":2,"unit_price":500000,"discount_amt":0,"list_price":550000,"cogs":350000}'
    )
    payload = {"contents": [{"role": "user", "parts": [{"text": prompt}, {"inline_data": {"mime_type": mime_type, "data": base64.b64encode(img_bytes).decode()}}]}]}
    try:
        res = requests.post(url, json=payload, timeout=35)
        if res.status_code != 200: return None, f"Lỗi Gemini Vision API ({res.status_code})."
        m = re.search(r"\{.*\}", res.json()["candidates"][0]["content"]["parts"][0]["text"], re.S)
        if not m: return None, "AI không nhận diện được hóa đơn từ ảnh này."
        return json.loads(m.group(0)), "Đã trích xuất hóa đơn thành công! Kiểm tra lại form bên dưới."
    except Exception as e:
        return None, f"Lỗi OCR: {e}"

def call_gemini_chart_spec(user_question):
    api_key = get_gemini_api_key()
    if not api_key: return None
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent?key={api_key}"
    prompt = (
        "Người dùng muốn vẽ biểu đồ từ bảng dữ liệu bán hàng có các cột:\n"
        "- Trục phân loại (x hoặc color): 'category', 'region', 'channel_group', 'promo_type', 'Quarter', 'Year', 'YearMonth'\n"
        "- Chỉ số (y): 'net_revenue' (doanh thu), 'gross_profit' (lợi nhuận), 'quantity' (số lượng), 'order_id' (số đơn)\n"
        "- Loại biểu đồ (chart_type): 'bar', 'line', 'pie'\n"
        "Trả về DUY NHẤT 1 JSON thuần (không markdown) theo mẫu:\n"
        '{"chart_type": "bar", "x": "region", "y": "gross_profit", "color": "Quarter", "title": "Lợi nhuận gộp theo Khu vực và Quý"}\n'
        f"Yêu cầu người dùng: {user_question}"
    )
    try:
        res = requests.post(url, json={"contents": [{"role": "user", "parts": [{"text": prompt}]}]}, timeout=25)
        if res.status_code != 200: return None
        m = re.search(r"\{.*\}", res.json()["candidates"][0]["content"]["parts"][0]["text"], re.S)
        return json.loads(m.group(0)) if m else None
    except Exception:
        return None

def build_dynamic_chart(df_src, spec):
    valid_x = {"category", "region", "channel_group", "promo_type", "Quarter", "Year", "YearMonth"}
    valid_y = {"net_revenue", "gross_profit", "quantity", "order_id"}
    x_col = spec.get("x") if spec.get("x") in valid_x else "category"
    y_col = spec.get("y") if spec.get("y") in valid_y else "net_revenue"
    c_col = spec.get("color") if (spec.get("color") in valid_x and spec.get("color") != x_col) else None
    ctype = spec.get("chart_type", "bar")
    title = spec.get("title", f"{y_col} theo {x_col}")
    agg_fn = "nunique" if y_col == "order_id" else "sum"
    grp_cols = [x_col, c_col] if c_col else [x_col]
    agg = df_src.groupby(grp_cols, as_index=False, observed=True).agg(val=(y_col, agg_fn))
    palette = ["#0ea5e9", "#132245", "#10b981", "#f59e0b", "#6366f1", "#e11d48"]
    if ctype == "pie":
        agg_pie = df_src.groupby(x_col, as_index=False, observed=True).agg(val=(y_col, agg_fn))
        fig = go.Figure(go.Pie(labels=agg_pie[x_col].astype(str), values=agg_pie["val"], hole=0.48, textinfo="label+percent", marker=dict(colors=palette)))
    else:
        fig = go.Figure()
        if c_col:
            for idx, (g_val, sub) in enumerate(agg.groupby(c_col, observed=True)):
                if ctype == "line":
                    fig.add_trace(go.Scatter(name=str(g_val), x=sub[x_col].astype(str), y=sub["val"], mode="lines+markers", line=dict(color=palette[idx % len(palette)], width=2.5)))
                else:
                    fig.add_trace(go.Bar(name=str(g_val), x=sub[x_col].astype(str), y=sub["val"], marker_color=palette[idx % len(palette)]))
            fig.update_layout(barmode="group")
        else:
            if ctype == "line":
                fig.add_trace(go.Scatter(x=agg[x_col].astype(str), y=agg["val"], mode="lines+markers", line=dict(color=T["cyan"], width=2.8)))
            else:
                fig.add_trace(go.Bar(x=agg[x_col].astype(str), y=agg["val"], marker_color=T["cyan"], text=[fmt_short(v) for v in agg["val"]], textposition="outside", cliponaxis=False))
    fig.update_layout(title=dict(text=f"<b>{title}</b>", x=0.01, font=dict(size=13.5, color=T["navy"])), height=310, margin=dict(l=45, r=20, t=48, b=30), plot_bgcolor="#ffffff", paper_bgcolor="#ffffff", font=dict(color="#0f172a"), yaxis=dict(gridcolor="#e2e8f0"))
    return fig

def call_gemini_action_task(anom_df, promo_df, ret_rate):
    neg_p = promo_df[promo_df["gross_profit"] < 0]["promo_type"].astype(str).tolist()
    top_w = anom_df.iloc[0]["YearWeek"] if not anom_df.empty else "tuần gần nhất"
    fallback = {
        "title": f"Kiểm tra bất thường {top_w} & rà soát khuyến mãi {', '.join(neg_p) if neg_p else 'giảm giá sâu'}",
        "detail": f"- Kiểm tra chi tiết đơn hàng thuộc tuần {top_w}.\n- Rà soát nhóm khuyến mãi lỗ gộp: {', '.join(neg_p) if neg_p else 'Không có'}.\n- Đối chiếu lý do hoàn trả (hiện tại {ret_rate:.2%}) để đề xuất phương án xử lý.",
        "priority": "Cao", "days": 2,
    }
    api_key = get_gemini_api_key()
    if not api_key: return fallback
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent?key={api_key}"
    prompt = (
        f"Dựa trên cảnh báo: Tuần bất thường: {anom_df.head(3).to_dict(orient='records')}; "
        f"Khuyến mãi âm LN: {neg_p}; Tỷ lệ hoàn trả: {ret_rate:.2%}. "
        'Tạo 1 nhiệm vụ hành động cụ thể dạng JSON thuần: {"title": "Tiêu đề ngắn dưới 100 ký tự", "detail": "3 gạch đầu dòng hướng dẫn cụ thể nhân viên cần kiểm tra gì", "priority": "Cao", "days": 2}'
    )
    try:
        res = requests.post(url, json={"contents": [{"role": "user", "parts": [{"text": prompt}]}]}, timeout=25)
        if res.status_code == 200:
            m = re.search(r"\{.*\}", res.json()["candidates"][0]["content"]["parts"][0]["text"], re.S)
            if m: return json.loads(m.group(0))
    except Exception:
        pass
    return fallback

# =====================================================================
# 3. XỬ LÝ DỮ LIỆU, KIỂM TOÁN, GITHUB API & MACHINE LEARNING
# =====================================================================
def fmt_short(v):
    av = abs(v)
    if av >= 1e9: return f"{v/1e9:.2f} Tỷ"
    if av >= 1e6: return f"{v/1e6:.1f} Tr"
    if av >= 1e3: return f"{v/1e3:.0f} K"
    return f"{v:,.0f}"

def push_file_to_github(local_path, repo_path, commit_msg="Auto sync from Streamlit"):
    try:
        token, repo, branch = st.secrets.get("GITHUB_TOKEN", ""), st.secrets.get("GITHUB_REPO", ""), st.secrets.get("GITHUB_BRANCH", "main")
    except Exception:
        return False, "Chưa cấu hình Secrets."
    if not token or not repo: return False, "Chưa cấu hình GITHUB_TOKEN / GITHUB_REPO."
    url = f"https://api.github.com/repos/{repo}/contents/{repo_path}"
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"}
    res_get = requests.get(url, headers=headers, params={"ref": branch}, timeout=15)
    sha = res_get.json().get("sha") if res_get.status_code == 200 else None
    with open(local_path, "rb") as f: content_b64 = base64.b64encode(f.read()).decode("utf-8")
    payload = {"message": commit_msg, "content": content_b64, "branch": branch}
    if sha: payload["sha"] = sha
    res_put = requests.put(url, headers=headers, json=payload, timeout=30)
    return (True, "Đã đồng bộ vĩnh viễn lên GitHub.") if res_put.status_code in (200, 201) else (False, f"Lỗi GitHub API ({res_put.status_code})")

def load_json_list(path):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f: return json.load(f)
        except Exception: return []
    return []

def save_json_list(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    try:
        push_file_to_github(path, os.path.basename(path), f"Sync {os.path.basename(path)}")
    except Exception:
        pass

def append_update_history(tx_type, detail, status="Đã duyệt", amount=0.0):
    history = load_json_list(log_path)
    now_str = now_vn().strftime("%d/%m/%Y %H:%M:%S")
    history.insert(0, {
        "Thời gian": now_str,
        "Người thực hiện": st.session_state["user_name"],
        "username": current_username,
        "Phân loại": tx_type,
        "Trạng thái": status,
        "Chi tiết": detail,
        "Giá trị": amount,
    })
    save_json_list(log_path, history[:120])
    return now_str

def add_to_pending_queue(ptx, initial_stage="pending_leader"):
    queue = load_json_list(pending_path)
    req_id = f"REQ-{now_vn().strftime('%H%M%S%f')[:8]}"
    payload_copy = dict(ptx["payload"])
    if ptx["kind"] == "excel":
        os.makedirs(pending_uploads_dir, exist_ok=True)
        temp_path = os.path.join(pending_uploads_dir, f"{req_id}_{payload_copy['file_name']}")
        with open(temp_path, "wb") as f: f.write(payload_copy.pop("file_bytes"))
        payload_copy["temp_path"] = temp_path
    else:
        for k in ["order_date", "return_date"]:
            if k in payload_copy and not isinstance(payload_copy[k], str):
                payload_copy[k] = payload_copy[k].strftime("%Y-%m-%d")
    queue.insert(0, {
        "req_id": req_id,
        "stage": initial_stage,
        "submitted_by": st.session_state["user_name"],
        "submitted_by_user": current_username,
        "submitted_at": now_vn().strftime("%d/%m/%Y %H:%M:%S"),
        "leader_approved_by": "" if initial_stage == "pending_leader" else st.session_state["user_name"],
        "reject_reason": "",
        "rejected_by": "",
        "ever_rejected": False,
        "kind": ptx["kind"],
        "title": ptx["title"],
        "payload": payload_copy,
        "overview_fields": ptx["overview_fields"],
    })
    save_json_list(pending_path, queue)
    return req_id

def clear_cache_and_reload():
    if os.path.exists(cache_path):
        try: os.remove(cache_path)
        except Exception: pass
    st.cache_data.clear()

def get_folder_signature(folder_path):
    if not os.path.exists(folder_path): return ()
    return tuple((os.path.basename(f), os.path.getsize(f), int(os.path.getmtime(f))) for f in sorted(glob.glob(os.path.join(folder_path, "*.xlsx"))) if not os.path.basename(f).startswith("~$"))

@st.cache_data(show_spinner="Đang nạp & kiểm toán dữ liệu từ Data_Sales...")
def load_and_clean_data(folder_path, cache_file, folder_sig):
    if not folder_sig: return pd.DataFrame(), pd.DataFrame(), {}
    if os.path.exists(cache_file):
        try:
            with open(cache_file, "rb") as f: cached = pickle.load(f)
            if cached.get("sig") == folder_sig and cached.get("version") == "v7_ml_daterange" and "order_date" in cached.get("df", pd.DataFrame()).columns:
                return cached["df"], cached["returns"], cached["audit"]
        except Exception: pass
    orders_list, items_list, products_list, geo_list, promos_list, returns_list = [], [], [], [], [], []
    for name, _, _ in folder_sig:
        xls = pd.ExcelFile(os.path.join(folder_path, name), engine=EXCEL_ENGINE)
        sheets = {s.lower(): s for s in xls.sheet_names}
        if "orders" in sheets:
            d = pd.read_excel(xls, sheet_name=sheets["orders"], usecols=["order_id", "order_date", "zip", "order_status", "order_source"])
            if not d.empty: d["nguon_tep"] = name; orders_list.append(d)
        if "orderitems" in sheets:
            d = pd.read_excel(xls, sheet_name=sheets["orderitems"], usecols=["order_id", "product_id", "quantity", "unit_price", "discount_amount", "promo_id"])
            if not d.empty: d["nguon_tep"] = name; items_list.append(d)
        if "products" in sheets:
            d = pd.read_excel(xls, sheet_name=sheets["products"], usecols=["product_id", "category", "price", "cogs"])
            if not d.empty: products_list.append(d)
        if "geography" in sheets:
            d = pd.read_excel(xls, sheet_name=sheets["geography"], usecols=["zip", "region"])
            if not d.empty: geo_list.append(d)
        if "promotions" in sheets:
            d = pd.read_excel(xls, sheet_name=sheets["promotions"], usecols=["promo_id", "promo_type"])
            if not d.empty: promos_list.append(d)
        if "returns" in sheets:
            d = pd.read_excel(xls, sheet_name=sheets["returns"], usecols=["return_id", "order_id", "return_reason", "refund_amount"])
            if not d.empty: returns_list.append(d)
    if not orders_list or not items_list: return pd.DataFrame(), pd.DataFrame(), {}
    orders_raw = pd.concat(orders_list, ignore_index=True)
    ord_dup = orders_raw.duplicated(subset=["order_id"], keep="first")
    ord_inv = (~ord_dup) & orders_raw["order_status"].astype(str).str.strip().str.lower().isin(["cancelled", "created"])
    ord_rej = ord_dup | ord_inv
    orders_rejected = orders_raw.loc[ord_rej].copy()
    orders_rejected["Ly_do_bi_loc"] = np.where(ord_dup.loc[ord_rej], "Trùng mã order_id", "Trạng thái không hợp lệ (" + orders_raw.loc[ord_rej, "order_status"].astype(str) + ")")
    orders = orders_raw.loc[~ord_rej].copy()
    items_raw = pd.concat(items_list, ignore_index=True)
    valid_oids = set(pd.to_numeric(orders["order_id"], errors="coerce").dropna().unique())
    item_oid_num = pd.to_numeric(items_raw["order_id"], errors="coerce")
    item_valid = item_oid_num.isin(valid_oids)
    items_rejected = items_raw.loc[~item_valid].copy()
    ord_dedup = orders_raw.drop_duplicates(subset=["order_id"])
    st_map = dict(zip(pd.to_numeric(ord_dedup["order_id"], errors="coerce"), ord_dedup["order_status"].astype(str)))
    items_rejected["Ly_do_bi_loc"] = item_oid_num.loc[~item_valid].map(lambda x: f"Thuộc đơn bị loại ({st_map[x]})" if x in st_map else "Không khớp order_id hợp lệ")
    items = items_raw.loc[item_valid].copy()
    products = pd.concat(products_list, ignore_index=True).drop_duplicates(subset=["product_id"]) if products_list else pd.DataFrame()
    geo = pd.concat(geo_list, ignore_index=True).drop_duplicates(subset=["zip"]) if geo_list else pd.DataFrame()
    promos = pd.concat(promos_list, ignore_index=True).drop_duplicates(subset=["promo_id"]) if promos_list else pd.DataFrame()
    returns = pd.concat(returns_list, ignore_index=True).drop_duplicates(subset=["return_id"]) if returns_list else pd.DataFrame()
    orders["order_date"] = pd.to_datetime(orders["order_date"])
    iso_cal = orders["order_date"].dt.isocalendar()
    orders["Year"] = orders["order_date"].dt.year.astype("int16")
    orders["Quarter"] = "Q" + orders["order_date"].dt.quarter.astype(str)
    orders["MonthNum"] = orders["order_date"].dt.month.astype("int8")
    orders["YearMonth"] = orders["order_date"].dt.strftime("%Y-%m")
    orders["YearWeek"] = iso_cal["year"].astype(str) + "-W" + iso_cal["week"].astype(str).str.zfill(2)
    orders["channel_group"] = orders["order_source"].map({"organic_search": "Organic / Direct", "direct": "Organic / Direct", "paid_search": "Paid", "social_media": "Paid", "email_campaign": "CRM / Email", "referral": "Referral"}).fillna("Other")
    if not geo.empty: orders = orders.merge(geo, on="zip", how="left")
    orders["region"] = orders["region"].fillna("Unknown")
    orders["order_id"] = pd.to_numeric(orders["order_id"], errors="coerce")
    items["order_id"] = pd.to_numeric(items["order_id"], errors="coerce")
    items["product_id"] = items["product_id"].astype(str)
    if not products.empty: products["product_id"] = products["product_id"].astype(str)
    df = items.merge(orders[["order_id", "order_date", "Year", "Quarter", "MonthNum", "YearMonth", "YearWeek", "region", "channel_group", "nguon_tep"]], on="order_id", how="inner", suffixes=("", "_ord"))
    if "nguon_tep_ord" in df.columns: df["nguon_tep"] = df["nguon_tep_ord"]
    if not products.empty: df = df.merge(products, on="product_id", how="left")
    if not promos.empty:
        df["promo_id"], promos["promo_id"] = df["promo_id"].astype(str), promos["promo_id"].astype(str)
        df = df.merge(promos, on="promo_id", how="left")
    df["category"] = df["category"].fillna("Unknown")
    df["promo_type"] = df["promo_type"].fillna("(blank)")
    for col in ["quantity", "unit_price", "discount_amount", "price", "cogs"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)
    df["net_revenue"] = df["quantity"] * df["unit_price"] - df["discount_amount"]
    df["list_revenue"] = df["quantity"] * df["price"]
    df["cogs_total"] = df["quantity"] * df["cogs"]
    df["gross_profit"] = df["net_revenue"] - df["cogs_total"]
    df = df[["order_id", "order_date", "Year", "Quarter", "MonthNum", "YearMonth", "YearWeek", "category", "region", "channel_group", "promo_type", "nguon_tep", "quantity", "net_revenue", "list_revenue", "cogs_total", "gross_profit"]].copy()
    df["YearMonth"] = pd.Categorical(df["YearMonth"], categories=sorted(df["YearMonth"].unique()), ordered=True)
    df["YearWeek"] = pd.Categorical(df["YearWeek"], categories=sorted(df["YearWeek"].unique()), ordered=True)
    for col in ["Quarter", "category", "region", "channel_group", "promo_type", "nguon_tep"]: df[col] = df[col].astype("category")
    if not returns.empty:
        returns["order_id"] = pd.to_numeric(returns["order_id"], errors="coerce")
        returns["refund_amount"] = pd.to_numeric(returns["refund_amount"], errors="coerce").fillna(0.0)
        returns = returns.merge(orders[["order_id", "order_date", "Year", "Quarter", "YearMonth", "YearWeek"]], on="order_id", how="inner")[["order_id", "order_date", "Year", "Quarter", "YearMonth", "YearWeek", "return_reason", "refund_amount"]].copy()
        returns["return_reason"] = returns["return_reason"].astype("category")
    audit_summary = pd.DataFrame([
        {"Bảng dữ liệu": "Đơn hàng (Orders)", "Dữ liệu thô (Raw)": len(orders_raw), "Dữ liệu sạch (Clean)": len(orders), "Dữ liệu bị lọc (Rejected)": len(orders_rejected), "Tỷ lệ giữ lại": f"{(len(orders)/len(orders_raw)):.2%}" if len(orders_raw) else "0%", "Trạng thái": "Khớp 100%"},
        {"Bảng dữ liệu": "Chi tiết đơn (OrderItems)", "Dữ liệu thô (Raw)": len(items_raw), "Dữ liệu sạch (Clean)": len(df), "Dữ liệu bị lọc (Rejected)": len(items_rejected), "Tỷ lệ giữ lại": f"{(len(df)/len(items_raw)):.2%}" if len(items_raw) else "0%", "Trạng thái": "Khớp 100%"},
    ])
    ord_reasons = orders_rejected["Ly_do_bi_loc"].value_counts().reset_index() if not orders_rejected.empty else pd.DataFrame(columns=["Ly_do_bi_loc", "count"])
    ord_reasons.columns = ["Lý do bị lọc (Orders)", "Số dòng bị loại"]
    audit_data = {"summary": audit_summary, "ord_reasons": ord_reasons, "orders_raw": orders_raw, "orders_clean": orders[["order_id", "order_date", "zip", "order_status", "order_source", "region", "channel_group", "nguon_tep"]], "orders_rejected": orders_rejected, "items_raw": items_raw, "items_rejected": items_rejected}
    try:
        with open(cache_file, "wb") as f: pickle.dump({"sig": folder_sig, "version": "v7_ml_daterange", "df": df, "returns": returns, "audit": audit_data}, f, protocol=pickle.HIGHEST_PROTOCOL)
    except Exception: pass
    return df, returns, audit_data

@st.cache_data(show_spinner=False)
def run_ml_forecast_3m(monthly_df):
    if monthly_df.empty or len(monthly_df) < 4 or not HAS_SKLEARN: return None
    m = monthly_df.copy().reset_index(drop=True)
    m["ym_str"] = m["YearMonth"].astype(str)
    m["month_num"] = m["ym_str"].str.split("-").str[1].astype(int)
    m["quarter_num"] = ((m["month_num"] - 1) // 3) + 1
    m["t_idx"] = np.arange(len(m), dtype=float)
    m["lag1_rev"] = m["net_revenue"].shift(1).bfill()
    m["lag2_rev"] = m["net_revenue"].shift(2).bfill()
    X = m[["t_idx", "month_num", "quarter_num", "lag1_rev", "lag2_rev"]].to_numpy(dtype=float)
    y_rev, y_gp, y_ord = m["net_revenue"].to_numpy(dtype=float), m["gross_profit"].to_numpy(dtype=float), m["orders"].to_numpy(dtype=float)
    rf_rev = RandomForestRegressor(n_estimators=120, max_depth=6, random_state=42).fit(X, y_rev)
    rf_gp = RandomForestRegressor(n_estimators=120, max_depth=6, random_state=42).fit(X, y_gp)
    rf_ord = RandomForestRegressor(n_estimators=100, max_depth=6, random_state=42).fit(X, y_ord)
    pred_in = rf_rev.predict(X)
    r2, mape, resid_std = float(r2_score(y_rev, pred_in)), float(mean_absolute_percentage_error(np.maximum(y_rev, 1.0), pred_in)), float(np.std(y_rev - pred_in))
    last_y, last_m = map(int, m["ym_str"].iloc[-1].split("-"))
    lag1, lag2, t_next = float(y_rev[-1]), float(y_rev[-2] if len(y_rev) >= 2 else y_rev[-1]), float(len(m))
    future_rows = []
    for _ in range(3):
        last_y, last_m = (last_y + 1, 1) if last_m == 12 else (last_y, last_m + 1)
        x_f = np.array([[t_next, last_m, ((last_m - 1) // 3) + 1, lag1, lag2]], dtype=float)
        p_rev = max(0.0, float(rf_rev.predict(x_f)[0]))
        future_rows.append({"YearMonth": f"{last_y}-{last_m:02d}", "rev": p_rev, "rev_low": max(0.0, p_rev - resid_std), "rev_high": p_rev + resid_std, "gp": float(rf_gp.predict(x_f)[0]), "orders": max(1, int(round(rf_ord.predict(x_f)[0])))})
        lag2, lag1, t_next = lag1, p_rev, t_next + 1.0
    first_chg = ((future_rows[0]["rev"] - y_rev[-1]) / y_rev[-1]) if y_rev[-1] > 0 else 0.0
    return {"future": pd.DataFrame(future_rows), "r2": r2, "mape": mape, "first_chg": first_chg}

@st.cache_resource(show_spinner=False)
def train_ml_return_model(df_all, ret_all, sig):
    if df_all.empty or ret_all.empty or not HAS_SKLEARN: return None
    s = df_all.sample(n=min(15000, len(df_all)), random_state=42).copy()
    s["is_ret"] = s["order_id"].isin(set(ret_all["order_id"].unique())).astype(int)
    if s["is_ret"].nunique() < 2: return None
    s["disc_rate"] = np.where(s["list_revenue"] > 0, (s["list_revenue"] - s["net_revenue"]) / s["list_revenue"], 0.0)
    cat_m = {v: i for i, v in enumerate(sorted(df_all["category"].cat.categories.tolist()))}
    reg_m = {v: i for i, v in enumerate(sorted(df_all["region"].cat.categories.tolist()))}
    chan_m = {v: i for i, v in enumerate(sorted(df_all["channel_group"].cat.categories.tolist()))}
    promo_m = {v: i for i, v in enumerate(sorted(df_all["promo_type"].cat.categories.tolist()))}
    X = pd.DataFrame({"Danh mục": s["category"].astype(str).map(cat_m).fillna(0), "Khu vực": s["region"].astype(str).map(reg_m).fillna(0), "Kênh bán": s["channel_group"].astype(str).map(chan_m).fillna(0), "Khuyến mãi": s["promo_type"].astype(str).map(promo_m).fillna(0), "Số lượng": s["quantity"].astype(float), "Tỷ lệ giảm giá": s["disc_rate"].astype(float)})
    clf = RandomForestClassifier(n_estimators=80, max_depth=7, class_weight="balanced", random_state=42, n_jobs=-1).fit(X, s["is_ret"].to_numpy())
    imp_df = pd.DataFrame({"Yếu tố": X.columns, "Mức độ ảnh hưởng": clf.feature_importances_}).sort_values("Mức độ ảnh hưởng", ascending=True)
    return {"model": clf, "maps": (cat_m, reg_m, chan_m, promo_m), "imp": imp_df}

@st.cache_data(show_spinner=False)
def detect_weekly_anomalies(weekly_df):
    if weekly_df.empty or len(weekly_df) < 8 or not HAS_SKLEARN: return pd.DataFrame()
    w = weekly_df.copy().reset_index(drop=True)
    w["anomaly"] = IsolationForest(contamination=0.08, random_state=42).fit_predict(w[["net_revenue", "gross_profit", "orders", "margin"]].fillna(0.0).to_numpy(dtype=float))
    anom = w[w["anomaly"] == -1].copy()
    if anom.empty: return pd.DataFrame()
    med_rev = w["net_revenue"].median()
    anom["Nhận định AI"] = np.where(anom["net_revenue"] < med_rev * 0.7, "Doanh thu sụt giảm bất thường", np.where(anom["margin"] < 0.03, "Biên lợi nhuận giảm sâu bất thường", "Tăng trưởng / biến động đột biến"))
    return anom[["YearWeek", "net_revenue", "gross_profit", "orders", "margin", "Nhận định AI"]].sort_values("YearWeek", ascending=False)

def _load_existing_manual_sheets():
    sheets = {
        "orders": pd.DataFrame(columns=["order_id", "order_date", "zip", "order_status", "order_source"]),
        "orderitems": pd.DataFrame(columns=["order_id", "product_id", "quantity", "unit_price", "discount_amount", "promo_id"]),
        "products": pd.DataFrame(columns=["product_id", "category", "price", "cogs"]),
        "geography": pd.DataFrame(columns=["zip", "region"]),
        "promotions": pd.DataFrame(columns=["promo_id", "promo_type"]),
        "returns": pd.DataFrame(columns=["return_id", "order_id", "return_date", "return_reason", "return_quantity", "refund_amount"]),
    }
    if os.path.exists(manual_excel_path):
        xls = pd.ExcelFile(manual_excel_path, engine="openpyxl")
        for s in sheets:
            if s in xls.sheet_names: sheets[s] = pd.read_excel(xls, s)
    return sheets

def _write_manual_sheets(sheets):
    os.makedirs(data_dir, exist_ok=True)
    with pd.ExcelWriter(manual_excel_path, engine="openpyxl") as writer:
        for s_name, df_s in sheets.items(): df_s.to_excel(writer, sheet_name=s_name, index=False)

def save_sale_transaction(p):
    sheets = _load_existing_manual_sheets()
    ts_id = int(now_vn().strftime("%H%M%S%f")[:9])
    oid, pid, zc = 900000000 + ts_id, f"WEB_P_{ts_id}", f"WEB_Z_{p['region']}"
    prid = f"WEB_PR_{p['promo_type']}" if p["promo_type"] != "(blank)" else None
    sheets["orders"] = pd.concat([sheets["orders"], pd.DataFrame([{"order_id": oid, "order_date": pd.to_datetime(p["order_date"]), "zip": zc, "order_status": "delivered", "order_source": p["channel_src"]}])], ignore_index=True)
    sheets["orderitems"] = pd.concat([sheets["orderitems"], pd.DataFrame([{"order_id": oid, "product_id": pid, "quantity": int(p["qty"]), "unit_price": float(p["unit_price"]), "discount_amount": float(p["discount_amt"]), "promo_id": prid}])], ignore_index=True)
    sheets["products"] = pd.concat([sheets["products"], pd.DataFrame([{"product_id": pid, "category": p["category"], "price": float(p["list_price"]), "cogs": float(p["cogs"])}])], ignore_index=True)
    sheets["geography"] = pd.concat([sheets["geography"], pd.DataFrame([{"zip": zc, "region": p["region"]}])], ignore_index=True).drop_duplicates(subset=["zip"])
    if prid: sheets["promotions"] = pd.concat([sheets["promotions"], pd.DataFrame([{"promo_id": prid, "promo_type": p["promo_type"]}])], ignore_index=True).drop_duplicates(subset=["promo_id"])
    _write_manual_sheets(sheets)
    return oid

def save_return_transaction(p):
    sheets = _load_existing_manual_sheets()
    rid = f"RET-WEB-{now_vn().strftime('%Y%m%d%H%M%S')}"
    sheets["returns"] = pd.concat([sheets["returns"], pd.DataFrame([{"return_id": rid, "order_id": int(p["order_id"]), "return_date": pd.to_datetime(p["return_date"]), "return_reason": p["return_reason"], "return_quantity": int(p["return_qty"]), "refund_amount": float(p["refund_amount"])}])], ignore_index=True)
    _write_manual_sheets(sheets)
    return rid

def commit_transaction_to_dashboard(kind, p):
    if kind == "sale":
        oid = save_sale_transaction(p)
        net_val = float(p['qty']) * float(p['unit_price']) - float(p['discount_amt'])
        _, msg = push_file_to_github(manual_excel_path, "Data_Sales/Du_lieu_phat_sinh_web.xlsx", f"Add sale order #{oid}")
        ts = append_update_history("Bán hàng", f"Đơn #{oid} | {p['category']} | {p['region']} | +{net_val:,.0f}", "Manager đã chốt", amount=net_val)
        return f"Đã chốt ĐƠN BÁN HÀNG #{oid} lúc {ts}. ({msg})"
    if kind == "return":
        rid = save_return_transaction(p)
        _, msg = push_file_to_github(manual_excel_path, "Data_Sales/Du_lieu_phat_sinh_web.xlsx", f"Add return {rid}")
        ts = append_update_history("Trả hàng", f"{rid} | Đơn #{int(p['order_id'])} | -{float(p['refund_amount']):,.0f}", "Manager đã chốt", amount=-float(p['refund_amount']))
        return f"Đã chốt ĐƠN TRẢ HÀNG {rid} lúc {ts}. ({msg})"
    if kind == "excel":
        os.makedirs(data_dir, exist_ok=True)
        dest_path = os.path.join(data_dir, p["file_name"])
        if "temp_path" in p and os.path.exists(p["temp_path"]): shutil.move(p["temp_path"], dest_path)
        elif "file_bytes" in p:
            with open(dest_path, "wb") as f: f.write(p["file_bytes"])
        _, msg = push_file_to_github(dest_path, f"Data_Sales/{p['file_name']}", f"Upload {p['file_name']}")
        ts = append_update_history("Tải tệp Excel (.xlsx)", f"Tệp: {p['file_name']} ({p['file_size_kb']:,.1f} KB)", "Manager đã chốt")
        return f"Đã chốt tệp '{p['file_name']}' lúc {ts}. ({msg})"
    return "Đã cập nhật."

@st.dialog("XÁC NHẬN GIAO DỊCH (OVERVIEW)", width="large")
def open_overview_dialog(ptx):
    if is_manager or is_sysadmin:
        note, btn_txt = "Quyền Manager/SysAdmin — ghi trực tiếp & đồng bộ GitHub.", "Xác nhận & Chốt sổ ngay"
    elif is_leader:
        note, btn_txt = "Quyền Leader — chuyển lên Manager chốt sổ.", "Gửi lên Manager chốt dữ liệu"
    else:
        note, btn_txt = "Quyền Staff — gửi Leader kiểm duyệt (Cấp 1).", "Gửi cho Leader kiểm duyệt"
    st.markdown(f"<div class='modal-subtitle'><b>{ptx['title']}</b> — {note}</div>", unsafe_allow_html=True)
    ov_html = "".join([f"<div class='overview-item'><div class='overview-item-label'>{k}</div><div class='overview-item-val'>{v}</div></div>" for k, v in ptx['overview_fields'].items()])
    st.markdown(f"<div class='overview-grid'>{ov_html}</div>", unsafe_allow_html=True)
    c_ok, c_can = st.columns(2, gap="medium")
    with c_ok:
        if st.button(btn_txt, key="btn_confirm_modal", use_container_width=True):
            if is_manager or is_sysadmin:
                st.session_state["last_success_msg"] = commit_transaction_to_dashboard(ptx["kind"], ptx["payload"]); clear_cache_and_reload()
            elif is_leader:
                req_id = add_to_pending_queue(ptx, "pending_admin"); append_update_history(ptx["title"], f"Mã {req_id} — Leader tạo, chờ Manager", "Chờ Manager")
                st.session_state["last_success_msg"] = f"Đã gửi yêu cầu {req_id} lên Manager phê duyệt."
            else:
                req_id = add_to_pending_queue(ptx, "pending_leader"); append_update_history(ptx["title"], f"Mã {req_id} — Staff gửi, chờ Leader", "Chờ Leader")
                st.session_state["last_success_msg"] = f"Đã gửi yêu cầu {req_id} tới Leader kiểm tra."
            st.session_state["ocr_prefill"] = {}; st.rerun()
    with c_can:
        if st.button("Hủy bỏ", key="btn_cancel_modal", use_container_width=True): st.rerun()

current_sig = get_folder_signature(data_dir)
df_main, returns, audit_data = load_and_clean_data(data_dir, cache_path, current_sig)
if df_main.empty: st.error("Không tìm thấy dữ liệu hợp lệ trong thư mục 'Data_Sales'."); st.stop()

update_history, pending_queue, tasks_list = load_json_list(log_path), load_json_list(pending_path), load_json_list(tasks_path)
for q in pending_queue:
    if "stage" not in q: q["stage"] = "pending_leader"
pending_for_leader = [q for q in pending_queue if q.get("stage") == "pending_leader"]
pending_for_admin = [q for q in pending_queue if q.get("stage") == "pending_admin"]
rejected_items = [q for q in pending_queue if q.get("stage") == "rejected"]
approved_items = [q for q in pending_queue if q.get("stage") == "approved"]
last_update_time = update_history[0].get("Thời gian", "Chưa có") if update_history else "Chưa có giao dịch mới"

# =====================================================================
# 4. SIDEBAR (LỌC KHOẢNG NGÀY + 8 BỘ LỌC + XUẤT BÁO CÁO)
# =====================================================================
with st.sidebar:
    st.markdown(f"#### {st.session_state['user_name']}")
    st.caption(ROLE_LABELS.get(role, role))
    if st.button("Đăng xuất", key="btn_logout", use_container_width=True):
        st.session_state["username"], st.session_state["user_role"], st.session_state["user_name"] = "", None, ""; st.rerun()
    st.divider()
    st.markdown("### Bộ lọc phân tích")

    min_dt = df_main["order_date"].min().date()
    max_dt = df_main["order_date"].max().date()
    use_date_range = st.checkbox("Lọc theo khoảng ngày cụ thể", value=False)
    sel_date_range = None
    if use_date_range:
        sel_date_range = st.date_input(
            "Từ ngày → Đến ngày",
            value=(min_dt, max_dt),
            min_value=min_dt,
            max_value=max_dt,
            format="DD/MM/YYYY",
        )

    sel_year = st.multiselect("Năm", sorted(df_main["Year"].unique().tolist()), placeholder="Tất cả các năm")
    sel_quarter = st.multiselect("Quý", ["Q1", "Q2", "Q3", "Q4"], placeholder="Tất cả các quý")
    sel_month = st.multiselect("Tháng", sorted(df_main["MonthNum"].unique().tolist()), placeholder="Tất cả các tháng")
    sel_week = st.multiselect("Tuần", sorted(df_main["YearWeek"].cat.categories.tolist()), placeholder="Tất cả các tuần")
    sel_cat = st.multiselect("Danh mục", sorted(df_main["category"].cat.categories.tolist()), placeholder="Tất cả danh mục")
    sel_reg = st.multiselect("Khu vực", sorted(df_main["region"].cat.categories.tolist()), placeholder="Tất cả khu vực")
    sel_chan = st.multiselect("Kênh bán", sorted(df_main["channel_group"].cat.categories.tolist()), placeholder="Tất cả kênh bán")
    sel_promo = st.multiselect("Loại khuyến mãi", sorted(df_main["promo_type"].cat.categories.tolist()), placeholder="Tất cả khuyến mãi")
    st.divider()
    st.markdown("#### Xuất báo cáo")
    sb_w, sb_e = st.columns(2, gap="small")
    with sb_w: clicked_word = st.button("Word", key="btn_word", use_container_width=True)
    with sb_e: clicked_excel = st.button("Excel", key="btn_excel", use_container_width=True)
    sidebar_dl_placeholder = st.empty()

valid_date_range = use_date_range and isinstance(sel_date_range, tuple) and len(sel_date_range) == 2
has_any_filter = any([valid_date_range, sel_year, sel_quarter, sel_month, sel_week, sel_cat, sel_reg, sel_chan, sel_promo])
has_yearly_filter = any([valid_date_range, sel_year, sel_cat, sel_reg, sel_chan, sel_promo])

def apply_filters(df, ignore_quarter_month=False):
    if (ignore_quarter_month and not has_yearly_filter) or (not ignore_quarter_month and not has_any_filter): return df
    mask = np.ones(len(df), dtype=bool)
    if valid_date_range:
        s_d, e_d = sel_date_range
        od = df["order_date"].dt.date
        mask &= ((od >= s_d) & (od <= e_d)).to_numpy()
    if sel_year: mask &= df["Year"].isin(sel_year).to_numpy()
    if not ignore_quarter_month:
        if sel_quarter: mask &= df["Quarter"].isin(sel_quarter).to_numpy()
        if sel_month: mask &= df["MonthNum"].isin(sel_month).to_numpy()
        if sel_week: mask &= df["YearWeek"].isin(sel_week).to_numpy()
    if sel_cat: mask &= df["category"].isin(sel_cat).to_numpy()
    if sel_reg: mask &= df["region"].isin(sel_reg).to_numpy()
    if sel_chan: mask &= df["channel_group"].isin(sel_chan).to_numpy()
    if sel_promo: mask &= df["promo_type"].isin(sel_promo).to_numpy()
    return df.loc[mask]

df_filtered = apply_filters(df_main, False)
df_yearly_base = apply_filters(df_main, True)
df_ret_filtered = returns if not has_any_filter else (returns[returns["order_id"].isin(df_filtered["order_id"].unique())] if (not returns.empty and not df_filtered.empty) else pd.DataFrame(columns=["order_id", "order_date", "Year", "Quarter", "YearMonth", "YearWeek", "return_reason", "refund_amount"]))

# =====================================================================
# 5. TÍNH TOÁN KPI, BIỂU ĐỒ & NGỮ CẢNH AI ĐẦY ĐỦ
# =====================================================================
monthly = df_filtered.groupby("YearMonth", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum"), orders=("order_id", "nunique")).sort_values("YearMonth")
monthly["margin"] = np.where(monthly["net_revenue"] != 0, monthly["gross_profit"] / monthly["net_revenue"], 0)
monthly["aov"] = np.where(monthly["orders"] != 0, monthly["net_revenue"] / monthly["orders"], 0)
weekly = df_filtered.groupby("YearWeek", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum"), orders=("order_id", "nunique"), quantity=("quantity", "sum")).sort_values("YearWeek")
weekly["margin"] = np.where(weekly["net_revenue"] != 0, weekly["gross_profit"] / weekly["net_revenue"], 0)
weekly["aov"] = np.where(weekly["orders"] != 0, weekly["net_revenue"] / weekly["orders"], 0)
quarterly = df_filtered.groupby("Quarter", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum")).sort_values("Quarter")
yearly = df_yearly_base.groupby("Year", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum")).sort_values("Year")
yearly["yoy"] = yearly["net_revenue"].pct_change()
yearly_yoy = yearly.dropna(subset=["yoy"])

list_rev, net_rev = df_filtered["list_revenue"].sum(), df_filtered["net_revenue"].sum()
total_discount = list_rev - net_rev
total_refund = df_ret_filtered["refund_amount"].sum() if not df_ret_filtered.empty else 0.0
latest_yoy = float(yearly_yoy["yoy"].iloc[-1]) if not yearly_yoy.empty else 0.0
total_cogs, gross_profit = df_filtered["cogs_total"].sum(), df_filtered["gross_profit"].sum()
profit_margin = (gross_profit / net_rev) if net_rev else 0.0
cogs_rate = (total_cogs / net_rev) if net_rev else 0.0
discount_rate = (total_discount / list_rev) if list_rev else 0.0
order_count, total_qty = df_filtered["order_id"].nunique(), df_filtered["quantity"].sum()
gp_per_order = (gross_profit / order_count) if order_count else 0.0
aov = (net_rev / order_count) if order_count else 0.0
upt = (total_qty / order_count) if order_count else 0.0
return_order_count = df_ret_filtered["order_id"].nunique() if not df_ret_filtered.empty else 0
return_rate = (total_refund / net_rev) if net_rev else 0.0

kpi_group_1 = [("1. DOANH THU NIÊM YẾT", f"{list_rev:,.0f}", "Tổng SL × Giá niêm yết"), ("2. TỔNG CHIẾT KHẤU", f"{total_discount:,.0f}", "Niêm yết − Bán"), ("3. DT TRƯỚC HOÀN", f"{net_rev:,.0f}", "Sau chiết khấu"), ("4. TIỀN HOÀN TRẢ", f"{total_refund:,.0f}", "Tổng hoàn đơn trả"), ("5. DOANH THU THUẦN", f"{net_rev:,.0f}", "Sau chiết khấu"), ("6. TĂNG TRƯỞNG YOY", f"{latest_yoy:+.1%}", "So năm trước")]
kpi_group_2 = [("7. TỔNG GIÁ VỐN", f"{total_cogs:,.0f}", "SL × Giá vốn"), ("8. LỢI NHUẬN GỘP", f"{gross_profit:,.0f}", "DT thuần − Giá vốn"), ("9. BIÊN LN GỘP", f"{profit_margin:.2%}", "LN gộp / DT thuần"), ("10. TỶ LỆ GIÁ VỐN", f"{cogs_rate:.1%}", "COGS / DT bán"), ("11. GIẢM GIÁ THỰC", f"{discount_rate:.1%}", "Chiết khấu / Niêm yết"), ("12. LN TB / ĐƠN", f"{gp_per_order:,.0f}", "LN gộp / Số đơn")]
kpi_group_3 = [("13. TỔNG ĐƠN HÀNG", f"{order_count:,.0f}", "Đơn hợp lệ"), ("14. TỔNG SP BÁN", f"{total_qty:,.0f}", "Tổng số lượng"), ("15. GIÁ TRỊ ĐƠN (AOV)", f"{aov:,.0f}", "DT thuần / Số đơn"), ("16. SP / ĐƠN (UPT)", f"{upt:.2f}", "Tổng SP / Số đơn"), ("17. ĐƠN HOÀN TRẢ", f"{return_order_count:,.0f}", "Số đơn trả"), ("18. TỶ LỆ HOÀN TRẢ", f"{return_rate:.2%}", "Hoàn trả / DT bán")]
all_18_kpis = kpi_group_1 + kpi_group_2 + kpi_group_3
kpi_18_df = pd.DataFrame(all_18_kpis, columns=["Chỉ số KPI (18 bảng)", "Giá trị", "Diễn giải"])
top_6_kpis = [("DOANH THU THUẦN", f"{net_rev:,.0f}", "Sau chiết khấu"), ("LỢI NHUẬN GỘP", f"{gross_profit:,.0f}", "DT thuần − Giá vốn"), ("BIÊN LỢI NHUẬN", f"{profit_margin:.2%}", "Tỷ suất sinh lời"), ("SỐ ĐƠN HÀNG", f"{order_count:,.0f}", "Đơn hợp lệ"), ("GIÁ TRỊ ĐƠN (AOV)", f"{aov:,.0f}", "DT trung bình/đơn"), ("GIẢM GIÁ THỰC", f"{discount_rate:.1%}", "So giá niêm yết")]

cat_agg = df_filtered.groupby("category", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum")).sort_values("net_revenue", ascending=False)
reg_agg = df_filtered.groupby("region", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum")).sort_values("net_revenue", ascending=False)
chan_agg = df_filtered.groupby("channel_group", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum")).sort_values("net_revenue", ascending=False)
promo = df_filtered.groupby("promo_type", as_index=False, observed=True).agg(gross_profit=("gross_profit", "sum")).sort_values("gross_profit")
ret = df_ret_filtered.groupby("return_reason", as_index=False, observed=True).agg(refund_amount=("refund_amount", "sum")).sort_values("refund_amount") if not df_ret_filtered.empty else pd.DataFrame(columns=["return_reason", "refund_amount"])

top_cat_name = str(cat_agg.iloc[0]["category"]) if not cat_agg.empty else "N/A"
top_cat_share = (cat_agg.iloc[0]["net_revenue"] / net_rev) if (not cat_agg.empty and net_rev > 0) else 0
top_reg_name = str(reg_agg.iloc[0]["region"]) if not reg_agg.empty else "N/A"
top_chan_name = str(chan_agg.iloc[0]["channel_group"]) if not chan_agg.empty else "N/A"

ml_fc = run_ml_forecast_3m(monthly)
next_m_label = ml_fc["future"].iloc[0]["YearMonth"] if ml_fc else "N/A"
next_m_rev = ml_fc["future"].iloc[0]["rev"] if ml_fc else 0.0
next_m_chg = ml_fc["first_chg"] if ml_fc else 0.0

def make_bar_labeled(x, y, title, orientation="v", color_neg=False, is_percent=False):
    colors = [T["bar_neg"] if (color_neg and val < 0) else T["bar_pos"] for val in y]
    labels = [f"{v:.1%}" if is_percent else fmt_short(v) for v in y]
    fig = go.Figure(go.Bar(x=x if orientation == "v" else y, y=y if orientation == "v" else x, orientation=orientation, marker=dict(color=colors), text=labels, textposition="outside", textfont=dict(size=10.5, color=T["text"]), cliponaxis=False))
    fig.update_layout(title=dict(text=f"<b>{title}</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=335, margin=dict(l=125 if orientation == "h" else 60, r=55 if orientation == "h" else 24, t=54, b=36), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), xaxis=dict(automargin=True, showgrid=(orientation == "h"), gridcolor=T["grid"], zerolinecolor=T["zero"], tickfont=dict(color=T["tick"], size=11)), yaxis=dict(automargin=True, showgrid=(orientation == "v"), gridcolor=T["grid"], zerolinecolor=T["zero"], tickfont=dict(color=T["tick"], size=11)))
    return fig

fig_combo_m = make_subplots(specs=[[{"secondary_y": True}]])
fig_combo_m.add_trace(go.Bar(name="Doanh thu thuần", x=monthly["YearMonth"].astype(str), y=monthly["net_revenue"], marker_color=T["bar_pos"]), secondary_y=False)
fig_combo_m.add_trace(go.Scatter(name="Biên LN (%)", x=monthly["YearMonth"].astype(str), y=monthly["margin"], mode="lines+markers", line=dict(color=T["line_color"], width=2.2), marker=dict(size=4)), secondary_y=True)
fig_combo_m.update_layout(title=dict(text="<b>Doanh thu thuần & Biên lợi nhuận (%) theo tháng</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=345, margin=dict(l=55, r=45, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
fig_combo_m.update_yaxes(showgrid=True, gridcolor=T["grid"], secondary_y=False); fig_combo_m.update_yaxes(showgrid=False, tickformat=".0%", secondary_y=True)

fig_combo_y = make_subplots(specs=[[{"secondary_y": True}]])
fig_combo_y.add_trace(go.Bar(name="Doanh thu năm", x=yearly["Year"].astype(str), y=yearly["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in yearly["net_revenue"]], textposition="outside", cliponaxis=False), secondary_y=False)
fig_combo_y.add_trace(go.Scatter(name="Tăng trưởng YoY (%)", x=yearly["Year"].astype(str), y=yearly["yoy"], mode="lines+markers+text", line=dict(color=T["line_warn"], width=2.8), text=[f"{v:+.1%}" if pd.notna(v) else "" for v in yearly["yoy"]], textposition="top center"), secondary_y=True)
fig_combo_y.update_layout(title=dict(text="<b>Doanh thu thuần theo năm & Tăng trưởng YoY (%)</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=345, margin=dict(l=55, r=45, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
fig_combo_y.update_yaxes(showgrid=True, gridcolor=T["grid"], secondary_y=False); fig_combo_y.update_yaxes(showgrid=False, tickformat=".0%", secondary_y=True)

fig_qtr = go.Figure([go.Bar(name="Doanh thu thuần", x=quarterly["Quarter"].astype(str), y=quarterly["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in quarterly["net_revenue"]], textposition="outside", cliponaxis=False), go.Bar(name="Lợi nhuận gộp", x=quarterly["Quarter"].astype(str), y=quarterly["gross_profit"], marker_color=T["navy"], text=[fmt_short(v) for v in quarterly["gross_profit"]], textposition="outside", cliponaxis=False)])
fig_qtr.update_layout(barmode="group", title=dict(text="<b>Doanh thu thuần & Lợi nhuận gộp theo Quý</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=345, margin=dict(l=55, r=20, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))

fig_ord_aov = make_subplots(specs=[[{"secondary_y": True}]])
fig_ord_aov.add_trace(go.Bar(name="Số đơn hàng", x=monthly["YearMonth"].astype(str), y=monthly["orders"], marker_color=T["navy"]), secondary_y=False)
fig_ord_aov.add_trace(go.Scatter(name="AOV", x=monthly["YearMonth"].astype(str), y=monthly["aov"], mode="lines+markers", line=dict(color=T["line_warn"], width=2.2), marker=dict(size=4)), secondary_y=True)
fig_ord_aov.update_layout(title=dict(text="<b>Số đơn hàng & Giá trị đơn trung bình (AOV)</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=345, margin=dict(l=55, r=45, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
fig_ord_aov.update_yaxes(showgrid=True, gridcolor=T["grid"], secondary_y=False); fig_ord_aov.update_yaxes(showgrid=False, secondary_y=True)

fig_donut_ov = go.Figure(go.Pie(labels=cat_agg["category"].astype(str), values=cat_agg["net_revenue"], hole=0.52, textinfo="label+percent", texttemplate="<b>%{label}</b><br>%{percent}", marker=dict(colors=["#0ea5e9", "#132245", "#10b981", "#f59e0b", "#6366f1"])))
fig_donut_ov.update_layout(title=dict(text="<b>Cơ cấu Doanh thu theo Danh mục</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=345, margin=dict(l=20, r=20, t=50, b=20), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), showlegend=False)

fig_chan_ov = go.Figure([go.Bar(name="Doanh thu thuần", x=chan_agg["channel_group"].astype(str), y=chan_agg["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in chan_agg["net_revenue"]], textposition="outside", cliponaxis=False), go.Bar(name="Lợi nhuận gộp", x=chan_agg["channel_group"].astype(str), y=chan_agg["gross_profit"], marker_color=T["navy"], text=[fmt_short(v) for v in chan_agg["gross_profit"]], textposition="outside", cliponaxis=False)])
fig_chan_ov.update_layout(barmode="group", title=dict(text="<b>Doanh thu & Lợi nhuận theo Kênh bán</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=345, margin=dict(l=55, r=20, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))

fig_promo = make_bar_labeled(promo["promo_type"].astype(str), promo["gross_profit"], "Lợi nhuận gộp theo loại khuyến mãi", orientation="h", color_neg=True)
fig_ret = make_bar_labeled(ret["return_reason"].astype(str), ret["refund_amount"], "Tiền hoàn trả theo lý do", orientation="h")

charts_to_export = [("Doanh thu & Biên LN theo tháng", fig_combo_m), ("Doanh thu năm & YoY", fig_combo_y), ("Doanh thu & LN theo Quý", fig_qtr), ("Số đơn & AOV", fig_ord_aov), ("Cơ cấu Danh mục", fig_donut_ov), ("Kênh bán hàng", fig_chan_ov), ("Khuyến mãi", fig_promo), ("Hoàn trả", fig_ret)]

date_info_str = f"Ngày: {sel_date_range[0].strftime('%d/%m/%Y')} → {sel_date_range[1].strftime('%d/%m/%Y')} • " if valid_date_range else ""
filter_info = f"{date_info_str}Năm: {sel_year or 'Tất cả'} • Quý: {sel_quarter or 'Tất cả'} • Tháng: {sel_month or 'Tất cả'} • Tuần: {sel_week or 'Tất cả'} • Danh mục: {sel_cat or 'Tất cả'} • Khu vực: {sel_reg or 'Tất cả'} • Kênh: {sel_chan or 'Tất cả'} • KM: {sel_promo or 'Tất cả'}"

rej_details = [f"{q['req_id']} (NV: {q.get('submitted_by')}, từ chối bởi: {q.get('rejected_by')}, lý do: {q.get('reject_reason')})" for q in rejected_items]
yearly_ctx = ", ".join([f"{int(r['Year'])}: {fmt_short(r['net_revenue'])}" for _, r in yearly.iterrows()])
ai_data_context = (
    f"Phạm vi: {filter_info}\n"
    f"DT thuần: {net_rev:,.0f} | LN gộp: {gross_profit:,.0f} | Biên LN: {profit_margin:.2%} | COGS: {total_cogs:,.0f} | Chiết khấu: {total_discount:,.0f} ({discount_rate:.1%})\n"
    f"Đơn: {order_count:,.0f} | AOV: {aov:,.0f} | YoY: {latest_yoy:+.1%} | Hoàn trả: {total_refund:,.0f} ({return_rate:.2%})\n"
    f"Top danh mục: {top_cat_name} ({top_cat_share:.1%}) | Khu vực: {top_reg_name} | Kênh: {top_chan_name}\n"
    f"Theo Năm: {yearly_ctx}\n"
    f"KM: {promo.to_dict(orient='records')}\nHoàn trả: {ret.tail(3).to_dict(orient='records')}\n"
    f"Dự báo ML tháng {next_m_label}: {next_m_rev:,.0f} ({next_m_chg:+.1%})\n"
    f"Tiến độ duyệt đơn phát sinh: Chờ Leader={len(pending_for_leader)}, Chờ Manager={len(pending_for_admin)}, Bị từ chối={len(rejected_items)}, Đã chốt={len(approved_items)}\n"
    f"Chi tiết đơn bị từ chối: {'; '.join(rej_details) if rej_details else 'Không có'}"
)

# =====================================================================
# 6. XUẤT WORD & EXCEL
# =====================================================================
def create_word_report():
    from docx import Document; from docx.shared import Inches
    doc = Document(); doc.add_heading("COOLMATE - BÁO CÁO PHÂN TÍCH & DỰ BÁO (AI/ML)", level=1); doc.add_paragraph(f"Phạm vi: {filter_info} | Cập nhật: {last_update_time}")
    doc.add_heading("1. 18 chỉ số KPI", level=2); tbl = doc.add_table(rows=1, cols=3); tbl.style = "Table Grid"
    for i, h in enumerate(["Chỉ số KPI", "Giá trị", "Diễn giải"]): tbl.rows[0].cells[i].text = h
    for t, v, s in all_18_kpis:
        r = tbl.add_row().cells; r[0].text, r[1].text, r[2].text = str(t), str(v), str(s)
    for title, fig in charts_to_export:
        doc.add_paragraph(title, style="Heading 3"); doc.add_picture(io.BytesIO(fig.to_image(format="png", width=960, height=450, scale=2)), width=Inches(6.2))
    out = io.BytesIO(); doc.save(out); return out.getvalue()

def create_excel_report():
    from openpyxl.drawing.image import Image as XLImage; from openpyxl.styles import Font
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        kpi_18_df.to_excel(writer, sheet_name="18_Bang_KPI", startrow=3, index=False)
        ws = writer.sheets["18_Bang_KPI"]; ws["A1"], ws["A2"] = "COOLMATE - BÁO CÁO (18 KPI & AI/ML)", f"Phạm vi: {filter_info}"
        ws["A1"].font = Font(size=15, bold=True, color="132245")
        for col_l, w in [("A", 30), ("B", 20), ("C", 34)]: ws.column_dimensions[col_l].width = w
        for idx, (_, fig) in enumerate(charts_to_export):
            img = XLImage(io.BytesIO(fig.to_image(format="png", width=880, height=410, scale=1.5))); img.width, img.height = 540, 260; ws.add_image(img, f"E{4 + idx * 17}")
        if ml_fc: ml_fc["future"].to_excel(writer, sheet_name="ML_Du_Bao_3_Thang", index=False)
        weekly.to_excel(writer, sheet_name="KPI_Theo_Tuan", index=False); monthly.to_excel(writer, sheet_name="Theo_Thang", index=False); yearly.to_excel(writer, sheet_name="Theo_Nam_YoY", index=False)
    return out.getvalue()

if clicked_word:
    with sidebar_dl_placeholder.container():
        with st.spinner("Đang tạo Word..."):
            try: st.download_button("Tải file Word (.docx)", data=create_word_report(), file_name="COOLMATE_Bao_Cao_AI.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
            except Exception as e: st.error(f"Lỗi: {e}")

if clicked_excel:
    with sidebar_dl_placeholder.container():
        with st.spinner("Đang tạo Excel..."):
            try: st.download_button("Tải file Excel (.xlsx)", data=create_excel_report(), file_name="COOLMATE_Bao_Cao_AI.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            except Exception as e: st.error(f"Lỗi: {e}")

# =====================================================================
# 7. THANH ĐIỀU HƯỚNG 6 MỤC
# =====================================================================
my_pending_cnt = (
    len(pending_for_admin) if (is_manager or is_sysadmin)
    else (len(pending_for_leader) if is_leader
    else (len([q for q in rejected_items if q.get("submitted_by_user") == current_username]) if is_staff else 0))
)
pending_badge = f" ({my_pending_cnt})" if my_pending_cnt else ""
task_report_cnt = len([t for t in tasks_list if t.get("status") == "Chờ Leader duyệt"])
task_badge = f" ({task_report_cnt})" if ((is_leader or is_manager) and task_report_cnt) else ""
nav_items = ["TỔNG QUAN", "KPI TỔNG", "DỰ BÁO ML & RỦI RO", "PHÂN CÔNG & BÁO CÁO", "PHÁT SINH & DATA FLOW", "BẢNG SỐ LIỆU"]
if st.session_state["active_page"] not in nav_items:
    st.session_state["active_page"] = "TỔNG QUAN"

col_logo, col_nav, col_ref = st.columns([1.35, 6.6, 0.42], vertical_alignment="center")
with col_logo: st.markdown(render_coolmate_logo(), unsafe_allow_html=True)
with col_nav:
    for idx, (ncol, item) in enumerate(zip(st.columns(len(nav_items), gap="small"), nav_items)):
        label = f"{item}{pending_badge}" if item == "PHÁT SINH & DATA FLOW" else (f"{item}{task_badge}" if item == "PHÂN CÔNG & BÁO CÁO" else item)
        with ncol:
            if st.button(label, key=f"nav_active_{idx}" if st.session_state["active_page"] == item else f"nav_{idx}", use_container_width=True):
                st.session_state["active_page"] = item; st.rerun()
with col_ref:
    if st.button("\u200b", key="btn_refresh", help="Làm mới dữ liệu", use_container_width=True): clear_cache_and_reload(); st.rerun()

st.markdown(f"<div class='filter-pill-bar'><div><b>Phạm vi dữ liệu:</b> &nbsp;{filter_info}</div><div class='time-badge'>{st.session_state['user_name']} • Cập nhật: {last_update_time}</div></div>", unsafe_allow_html=True)
if is_leader and pending_for_leader: st.markdown(f"<div class='pending-alert'>THÔNG BÁO LEADER: Có {len(pending_for_leader)} giao dịch chờ Leader kiểm duyệt (Cấp 1).</div>", unsafe_allow_html=True)
if (is_manager or is_sysadmin) and pending_for_admin: st.markdown(f"<div class='pending-alert'>THÔNG BÁO MANAGER: Có {len(pending_for_admin)} giao dịch chờ Manager phê duyệt chốt sổ (Cấp 2).</div>", unsafe_allow_html=True)
if is_staff and my_pending_cnt: st.markdown(f"<div class='pending-alert'>THÔNG BÁO STAFF: Bạn có {my_pending_cnt} đơn bị từ chối cần chỉnh sửa & gửi lại ở tab PHÁT SINH & DATA FLOW.</div>", unsafe_allow_html=True)
if "last_success_msg" in st.session_state: st.success(st.session_state.pop("last_success_msg"))

# =====================================================================
# 8. NỘI DUNG 6 TRANG
# =====================================================================
page = st.session_state["active_page"]

if page == "TỔNG QUAN":
    for col, (t, v, s) in zip(st.columns(6), top_6_kpis):
        with col: st.markdown(f"<div class='kpi-card'><div class='kpi-label'>{t}</div><div class='kpi-value'>{v}</div><div class='kpi-sub'>{s}</div></div>", unsafe_allow_html=True)
    st.markdown(f"<div class='insight-strip'><div class='insight-item'><div class='insight-label'>Danh mục dẫn đầu</div><div class='insight-val'>{top_cat_name} ({top_cat_share:.1%})</div></div><div class='insight-item'><div class='insight-label'>Khu vực mạnh nhất</div><div class='insight-val'>{top_reg_name}</div></div><div class='insight-item'><div class='insight-label'>Kênh chủ lực</div><div class='insight-val'>{top_chan_name}</div></div><div class='insight-item'><div class='insight-label'>Dự báo ML tháng {next_m_label}</div><div class='insight-val'>{fmt_short(next_m_rev)} ({next_m_chg:+.1%})</div></div></div>", unsafe_allow_html=True)
    for l_f, r_f in [(fig_combo_m, fig_combo_y), (fig_qtr, fig_ord_aov), (fig_donut_ov, fig_chan_ov), (fig_promo, fig_ret)]:
        c1, c2 = st.columns(2)
        with c1:
            with st.container(border=True): st.plotly_chart(l_f, use_container_width=True, theme=None)
        with c2:
            with st.container(border=True): st.plotly_chart(r_f, use_container_width=True, theme=None)

elif page == "KPI TỔNG":
    st.markdown("#### Hệ thống 18 chỉ số KPI Tổng hợp (Lọc động theo Khoảng ngày / Năm / Quý / Tháng / Tuần)")
    for title_g, data_g, cls in [("**Nhóm 1: Doanh thu & Tăng trưởng (KPI 1 – 6)**", kpi_group_1, ""), ("**Nhóm 2: Lợi nhuận & Chi phí (KPI 7 – 12)**", kpi_group_2, "kpi-card-blue"), ("**Nhóm 3: Đơn hàng, Sản phẩm & Hoàn trả (KPI 13 – 18)**", kpi_group_3, "kpi-card-amber")]:
        st.markdown(title_g)
        for col, (t, v, s) in zip(st.columns(6), data_g):
            with col: st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{t}</div><div class='kpi-value'>{v}</div><div class='kpi-sub'>{s}</div></div>", unsafe_allow_html=True)
        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown("#### Bảng tổng hợp 18 chỉ số KPI chuẩn báo cáo")
        st.dataframe(kpi_18_df, use_container_width=True, hide_index=True)
        st.download_button("Tải CSV 18 Bảng KPI", data=kpi_18_df.to_csv(index=False).encode("utf-8-sig"), file_name="COOLMATE_18_KPI.csv", mime="text/csv")

elif page == "DỰ BÁO ML & RỦI RO":
    with st.container(border=True):
        st.markdown("#### 1. Dự báo 3 tháng tương lai (ML — Random Forest Regressor)")
        if ml_fc:
            fut, f1 = ml_fc["future"], ml_fc["future"].iloc[0]
            st.caption(f"Độ phù hợp R² = {ml_fc['r2']:.2%} | Sai số MAPE = {ml_fc['mape']:.2%}")
            for col, (lbl, val, sub, cls) in zip(st.columns(4, gap="small"), [
                (f"DỰ BÁO {f1['YearMonth']}", f"{f1['rev']:,.0f}", f"Biến động: {ml_fc['first_chg']:+.1%}", ""),
                ("TỔNG 3 THÁNG TỚI", f"{fut['rev'].sum():,.0f}", f"LN dự kiến: {fut['gp'].sum():,.0f}", "kpi-card-blue"),
                ("ĐỘ CHÍNH XÁC (R²)", f"{ml_fc['r2']:.2%}", f"MAPE: {ml_fc['mape']:.2%}", ""),
                (f"SỐ ĐƠN ({f1['YearMonth']})", f"{int(f1['orders']):,}", f"3 tháng: {int(fut['orders'].sum()):,} đơn", "kpi-card-amber"),
            ]):
                with col: st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)
            m_tail = monthly.tail(12)
            fig_fc = go.Figure()
            fig_fc.add_trace(go.Scatter(name="Thực tế", x=m_tail["YearMonth"].astype(str), y=m_tail["net_revenue"], mode="lines+markers+text", line=dict(color=T["navy"], width=3), text=[fmt_short(v) for v in m_tail["net_revenue"]], textposition="top center"))
            fig_fc.add_trace(go.Scatter(name="Dự báo ML (3 tháng)", x=[str(m_tail["YearMonth"].iloc[-1])] + fut["YearMonth"].tolist(), y=[float(m_tail["net_revenue"].iloc[-1])] + fut["rev"].tolist(), mode="lines+markers+text", line=dict(color=T["cyan"], width=3, dash="dash"), marker=dict(size=9, symbol="diamond"), text=[""] + [fmt_short(v) for v in fut["rev"]], textposition="top center"))
            fig_fc.update_layout(title=dict(text="<b>Quá khứ & Dự báo Machine Learning 3 tháng tương lai</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=325, margin=dict(l=55, r=40, t=54, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            st.plotly_chart(fig_fc, use_container_width=True, theme=None)
            st.dataframe(fut.rename(columns={"YearMonth": "Tháng", "rev": "DT dự báo", "rev_low": "Thận trọng", "rev_high": "Lạc quan", "gp": "LN dự báo", "orders": "Số đơn"}), use_container_width=True, hide_index=True)
    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown("#### 2. Phòng giả lập Kịch bản Chiến lược (What-If Simulator)")
        w1, w2, w3, w4 = st.columns(4, gap="medium")
        with w1: chg_price = st.slider("Điều chỉnh Giá bán (%)", -15, 20, 2) / 100.0
        with w2: chg_disc = st.slider("Thay đổi Chiết khấu (%)", -50, 50, -15) / 100.0
        with w3: chg_vol = st.slider("Tăng/Giảm Sản lượng (%)", -30, 50, 10) / 100.0
        with w4: chg_ret = st.slider("Thay đổi Hoàn trả (%)", -50, 30, -20) / 100.0
        sim_net = max(0.0, list_rev * (1 + chg_price) * (1 + chg_vol) - total_discount * (1 + chg_disc) * (1 + chg_vol))
        sim_gp = sim_net - total_cogs * (1 + chg_vol)
        sim_m = (sim_gp / sim_net) if sim_net > 0 else 0.0
        sim_ref = max(0.0, total_refund * (1 + chg_ret))
        for col, (lbl, val, sub, cls) in zip(st.columns(4, gap="small"), [
            ("DOANH THU GIẢ LẬP", f"{sim_net:,.0f}", f"Chênh: {sim_net-net_rev:+,.0f}", ""),
            ("LỢI NHUẬN GIẢ LẬP", f"{sim_gp:,.0f}", f"Chênh: {sim_gp-gross_profit:+,.0f}", "kpi-card-blue"),
            ("BIÊN LN MỚI", f"{sim_m:.2%}", f"Hiện tại: {profit_margin:.2%}", ""),
            ("HOÀN TRẢ GIẢ LẬP", f"{sim_ref:,.0f}", f"Tiết kiệm: {total_refund-sim_ref:+,.0f}", "kpi-card-amber"),
        ]):
            with col: st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)
        fig_wf = go.Figure([go.Bar(name="Thực tế", x=["Doanh thu", "Lợi nhuận gộp", "Hoàn trả"], y=[net_rev, gross_profit, total_refund], marker_color=T["navy"], text=[fmt_short(net_rev), fmt_short(gross_profit), fmt_short(total_refund)], textposition="outside"), go.Bar(name="Giả lập", x=["Doanh thu", "Lợi nhuận gộp", "Hoàn trả"], y=[sim_net, sim_gp, sim_ref], marker_color=T["cyan"], text=[fmt_short(sim_net), fmt_short(sim_gp), fmt_short(sim_ref)], textposition="outside")])
        fig_wf.update_layout(barmode="group", height=290, margin=dict(l=50, r=20, t=36, b=28), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"]))
        st.plotly_chart(fig_wf, use_container_width=True, theme=None)
    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown("#### 3. Dự đoán Rủi ro Hoàn trả (Random Forest) & Tuần bất thường (Isolation Forest)")
        ret_ml = train_ml_return_model(df_main, returns, current_sig)
        if ret_ml:
            c_sim, c_imp = st.columns([1.15, 1], gap="large")
            with c_sim:
                s1, s2 = st.columns(2)
                with s1:
                    sim_cat = st.selectbox("Danh mục", sorted(df_main["category"].cat.categories.tolist()), key="sim_cat")
                    sim_reg = st.selectbox("Khu vực", sorted(df_main["region"].cat.categories.tolist()), key="sim_reg")
                    sim_qty = st.number_input("Số lượng", 1, 50, 2, key="sim_qty")
                with s2:
                    sim_chan = st.selectbox("Kênh bán", sorted(df_main["channel_group"].cat.categories.tolist()), key="sim_chan")
                    sim_promo = st.selectbox("Khuyến mãi", sorted(df_main["promo_type"].cat.categories.tolist()), key="sim_promo")
                    sim_disc = st.slider("Giảm giá (%)", 0, 70, 15, key="sim_disc") / 100.0
                cm, rm, chm, pm = ret_ml["maps"]
                prob = float(ret_ml["model"].predict_proba(pd.DataFrame([{"Danh mục": cm.get(sim_cat, 0), "Khu vực": rm.get(sim_reg, 0), "Kênh bán": chm.get(sim_chan, 0), "Khuyến mãi": pm.get(sim_promo, 0), "Số lượng": float(sim_qty), "Tỷ lệ giảm giá": float(sim_disc)}]))[0][1])
                rlbl, rcls = ("RỦI RO CAO", "kpi-card-red") if prob >= 0.45 else (("TRUNG BÌNH", "kpi-card-amber") if prob >= 0.25 else ("AN TOÀN", ""))
                st.markdown(f"<div class='kpi-card {rcls}' style='margin-top:8px;'><div class='kpi-label'>XÁC SUẤT HOÀN TRẢ DỰ ĐOÁN BỞI AI</div><div class='kpi-value'>{prob:.1%} — {rlbl}</div></div>", unsafe_allow_html=True)
            with c_imp:
                st.plotly_chart(make_bar_labeled(ret_ml["imp"]["Yếu tố"], ret_ml["imp"]["Mức độ ảnh hưởng"], "Yếu tố ảnh hưởng hoàn trả", orientation="h", is_percent=True), use_container_width=True, theme=None)
        anom_df = detect_weekly_anomalies(weekly)
        if not anom_df.empty:
            st.caption(f"Isolation Forest phát hiện **{len(anom_df)} tuần bất thường**:")
            st.dataframe(anom_df.head(8), use_container_width=True, hide_index=True)
        # Actionable AI: chỉ hiện cho Leader, Manager, SysAdmin (ẩn với Staff và BGĐ Moderator)
        if is_manager or is_leader or is_sysadmin:
            st.divider()
            ac1, ac2 = st.columns([3.2, 1.3], vertical_alignment="center")
            with ac1:
                st.markdown("**Actionable AI:** Tự động chuyển cảnh báo bất thường & rủi ro thành nhiệm vụ (kèm hướng dẫn chi tiết) giao cho Nhân viên.")
            with ac2:
                if st.button("AI tạo nhiệm vụ xử lý", key="btn_ai_create_task", use_container_width=True):
                    with st.spinner("AI đang phân tích cảnh báo & soạn chi tiết nhiệm vụ..."):
                        t_ai = call_gemini_action_task(anom_df, promo, return_rate)
                        new_id = f"CV-{len(tasks_list) + 1:03d}"
                        detail_txt = str(t_ai.get("detail", "")).strip()
                        if not detail_txt:
                            detail_txt = f"- **Tuần cần kiểm tra:** {anom_df.iloc[0]['YearWeek'] if not anom_df.empty else 'Tuần gần nhất'}.\n- **Tỷ lệ hoàn trả hiện tại:** {return_rate:.2%}.\n- **Yêu cầu báo cáo:** Tổng hợp nguyên nhân gốc rễ và gửi lại Leader."
                        tasks_list.insert(0, {
                            "task_id": new_id,
                            "title": f"[AI Đề xuất] {t_ai.get('title', 'Rà soát tuần bất thường & tỷ lệ hoàn trả')}",
                            "detail": detail_txt,
                            "assigned_by": f"AI Actionable ({st.session_state['user_name']})",
                            "assigned_to": "nhanvien",
                            "assigned_to_name": users_db.get("nhanvien", {}).get("name", "Nhân viên bán hàng"),
                            "priority": t_ai.get("priority", "Cao"),
                            "deadline": (today_vn() + timedelta(days=int(t_ai.get("days", 2)))).strftime("%d/%m/%Y"),
                            "status": "Đang thực hiện",
                            "staff_report": "", "leader_feedback": "",
                            "updated_at": now_vn().strftime("%d/%m/%Y %H:%M"),
                        })
                        save_json_list(tasks_path, tasks_list)
                        st.session_state["last_success_msg"] = f"AI đã tạo nhiệm vụ {new_id} và đẩy sang tab PHÂN CÔNG & BÁO CÁO!"
                        st.rerun()

elif page == "PHÂN CÔNG & BÁO CÁO":
    if not tasks_list:
        tasks_list = [{"task_id": "CV-001", "title": "Đối chiếu đơn phát sinh tuần & kiểm tra lý do hoàn trả", "detail": "- Đối chiếu danh sách đơn mới nhập trong tuần.\n- Kiểm tra nhóm lý do hoàn trả cao nhất và báo cáo lại Leader.", "assigned_by": "Trưởng nhóm (Leader)", "assigned_to": "nhanvien", "assigned_to_name": users_db.get("nhanvien", {}).get("name", "Nhân viên bán hàng"), "priority": "Cao", "deadline": (today_vn() + timedelta(days=2)).strftime("%d/%m/%Y"), "status": "Đang thực hiện", "staff_report": "", "leader_feedback": "", "updated_at": now_vn().strftime("%d/%m/%Y %H:%M")}]
        save_json_list(tasks_path, tasks_list)

    sub_labels = ["Phân công & Báo cáo"]
    if is_moderator or is_manager or is_leader or is_sysadmin:
        sub_labels.append("Đánh giá Nhân viên (Biểu đồ)")
    if is_sysadmin:
        sub_labels.append("Quản trị Phân quyền & Thăng chức (SysAdmin)")
    st_subs = st.tabs(sub_labels)

    with st_subs[0]:
        c_l, c_r = st.columns([1.05, 1.45], gap="large")
        with c_l:
            with st.container(border=True):
                if is_moderator:
                    st.markdown("#### Chế độ Giám sát (Moderator — BGĐ)")
                    st.info("Tài khoản Ban Giám Đốc có quyền **Read (Chỉ xem)** để theo dõi tiến độ thực thi công việc và đánh giá hiệu suất toàn đội ngũ.")
                elif is_manager or is_leader or is_sysadmin:
                    st.markdown("#### Giao nhiệm vụ mới")
                    assignable = [(u, info["name"]) for u, info in users_db.items() if info["role"] in (("staff", "leader") if (is_manager or is_sysadmin) else ("staff",))]
                    with st.form("form_assign_task"):
                        t_title = st.text_input("Nội dung nhiệm vụ")
                        t_detail = st.text_area("Hướng dẫn chi tiết (tùy chọn)", placeholder="Nhập các bước cụ thể nhân viên cần thực hiện...")
                        t_u = st.selectbox("Giao cho", [u for u, _ in assignable], format_func=lambda x: users_db[x]["name"])
                        t_prio = st.selectbox("Ưu tiên", ["Cao", "Trung bình", "Thấp"])
                        t_due = st.date_input("Hạn chót", value=today_vn() + timedelta(days=3))
                        if st.form_submit_button("Tạo & Giao nhiệm vụ", use_container_width=True) and t_title.strip():
                            tasks_list.insert(0, {"task_id": f"CV-{len(tasks_list)+1:03d}", "title": t_title.strip(), "detail": t_detail.strip(), "assigned_by": st.session_state["user_name"], "assigned_to": t_u, "assigned_to_name": users_db[t_u]["name"], "priority": t_prio, "deadline": t_due.strftime("%d/%m/%Y"), "status": "Đang thực hiện", "staff_report": "", "leader_feedback": "", "updated_at": now_vn().strftime("%d/%m/%Y %H:%M")})
                            save_json_list(tasks_path, tasks_list); st.rerun()
                else:
                    st.markdown("#### Nhân viên gửi báo cáo cho Leader")
                    my_open = [t for t in tasks_list if t.get("assigned_to") in (current_username, st.session_state["user_name"], "Nhân viên bán hàng") and t["status"] != "Hoàn thành"]
                    if my_open:
                        with st.form("form_staff_report"):
                            sel_t = st.selectbox("Chọn nhiệm vụ", [f"{t['task_id']} — {t['title']}" for t in my_open])
                            rep_txt = st.text_area("Nội dung báo cáo tiến độ")
                            if st.form_submit_button("Gửi báo cáo lên Leader", use_container_width=True):
                                tid = sel_t.split(" — ")[0]
                                for t in tasks_list:
                                    if t["task_id"] == tid: t["staff_report"], t["status"], t["updated_at"] = rep_txt.strip() or "Đã hoàn tất.", "Chờ Leader duyệt", now_vn().strftime("%d/%m/%Y %H:%M")
                                save_json_list(tasks_path, tasks_list); st.rerun()
                    else: st.success("Đã hoàn thành toàn bộ nhiệm vụ!")
        with c_r:
            with st.container(border=True):
                st.markdown("#### Danh sách phân công & Báo cáo")
                for idx_t, t in enumerate(tasks_list):
                    st.markdown(f"**[{t['task_id']}] {t['title']}**")
                    st.caption(f"{t['assigned_by']} → {t.get('assigned_to_name', t['assigned_to'])} | Ưu tiên: {t['priority']} | Hạn: {t['deadline']} | **{t['status']}**")
                    with st.expander("Xem chi tiết nhiệm vụ"):
                        st.markdown(t.get("detail") or "Chưa có mô tả chi tiết cho nhiệm vụ này.")
                        st.caption(f"Cập nhật lần cuối: {t.get('updated_at', 'N/A')}")
                    if t.get("staff_report"): st.info(f"Báo cáo NV ({t['updated_at']}): {t['staff_report']}")
                    if (is_leader or is_manager or is_sysadmin) and t["status"] == "Chờ Leader duyệt":
                        b1, b2 = st.columns(2)
                        with b1:
                            if st.button("Duyệt hoàn thành", key=f"done_{t['task_id']}", use_container_width=True):
                                t["status"], t["updated_at"] = "Hoàn thành", now_vn().strftime("%d/%m/%Y %H:%M"); save_json_list(tasks_path, tasks_list); st.rerun()
                        with b2:
                            if st.button("Yêu cầu bổ sung", key=f"redo_{t['task_id']}", use_container_width=True):
                                t["status"], t["updated_at"] = "Cần bổ sung", now_vn().strftime("%d/%m/%Y %H:%M"); save_json_list(tasks_path, tasks_list); st.rerun()
                    if idx_t < len(tasks_list) - 1: st.divider()

    if is_moderator or is_manager or is_leader or is_sysadmin:
        with st_subs[1]:
            with st.container(border=True):
                st.markdown("#### Thống kê hiệu suất & Biểu đồ đánh giá từng nhân viên")
                eval_users = [u for u, info in users_db.items() if info["role"] in ("staff", "leader")]
                emp_rows = []
                for u in eval_users:
                    uname = users_db[u]["name"]
                    u_q = [q for q in pending_queue if q.get("submitted_by_user") == u or q.get("submitted_by") == uname]
                    u_approved = [q for q in u_q if q.get("stage") == "approved"]
                    u_first_ok = [q for q in u_approved if not q.get("ever_rejected", False)]
                    tot_o = len(u_q)
                    first_rate = (len(u_first_ok) / len(u_approved) * 100.0) if u_approved else (85.0 if tot_o == 0 else 70.0)
                    u_tasks = [t for t in tasks_list if t.get("assigned_to") in (u, uname)]
                    done_t = sum(1 for t in u_tasks if t.get("status") == "Hoàn thành")
                    task_rate = (done_t / len(u_tasks) * 100.0) if u_tasks else 90.0
                    kpi_score = round(0.4 * first_rate + 0.4 * task_rate + 0.2 * min(tot_o * 15, 100), 1)
                    emp_rows.append({
                        "Tài khoản": u,
                        "Họ tên": uname,
                        "Chức vụ": users_db[u]["role"].upper(),
                        "Tổng đơn đã gửi": tot_o,
                        "Đơn đã chốt": len(u_approved),
                        "Tỷ lệ duyệt lần đầu (%)": round(first_rate, 1),
                        "Hoàn thành CV (%)": round(task_rate, 1),
                        "Điểm KPI (/100)": kpi_score,
                    })
                df_emp = pd.DataFrame(emp_rows)
                st.dataframe(df_emp, use_container_width=True, hide_index=True)

                ec1, ec2 = st.columns(2, gap="large")
                with ec1:
                    df_emp_s = df_emp.sort_values("Điểm KPI (/100)", ascending=True)
                    fig_emp_bar = go.Figure(go.Bar(
                        x=df_emp_s["Điểm KPI (/100)"], y=df_emp_s["Họ tên"], orientation="h",
                        marker_color=T["cyan"], text=[f"{v:.1f}" for v in df_emp_s["Điểm KPI (/100)"]], textposition="outside",
                    ))
                    fig_emp_bar.update_layout(title=dict(text="<b>Xếp hạng Điểm KPI Nhân viên (Thang 100)</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=320, xaxis=dict(range=[0, 112], gridcolor=T["grid"]), plot_bgcolor="#fff", paper_bgcolor="#fff", font=dict(color=T["text"]))
                    st.plotly_chart(fig_emp_bar, use_container_width=True, theme=None)
                with ec2:
                    sel_emp_name = st.selectbox("Xem hồ sơ năng lực (Radar Chart)", df_emp["Họ tên"].tolist(), key="sel_emp_radar")
                    er = df_emp[df_emp["Họ tên"] == sel_emp_name].iloc[0]
                    fig_rad = go.Figure(go.Scatterpolar(
                        r=[er["Tỷ lệ duyệt lần đầu (%)"], er["Hoàn thành CV (%)"], min(er["Tổng đơn đã gửi"] * 20, 100), er["Điểm KPI (/100)"]],
                        theta=["Duyệt lần đầu (%)", "Hoàn thành CV (%)", "Sản lượng đơn", "Điểm tổng KPI"],
                        fill="toself", line=dict(color=T["cyan"], width=2.5), fillcolor="rgba(14,165,233,0.22)",
                    ))
                    fig_rad.update_layout(polar=dict(radialaxis=dict(visible=True, range=[0, 100])), title=dict(text=f"<b>Hồ sơ năng lực: {sel_emp_name}</b>", x=0.01, font=dict(size=14, color=T["navy"])), height=300, paper_bgcolor="#fff", font=dict(color=T["text"]))
                    st.plotly_chart(fig_rad, use_container_width=True, theme=None)

    # CHỈ DÀNH RIÊNG CHO SYSADMIN (Tách biệt khỏi khối Business)
    if is_sysadmin:
        with st_subs[2]:
            with st.container(border=True):
                st.markdown("#### Quản trị Phân quyền & Thăng chức (SysAdmin — Dynamic RBAC)")
                st.caption("Tách biệt hoàn toàn quyền Kỹ thuật (SysAdmin) và Nghiệp vụ (Business). Khi thăng chức Staff → Leader: (1) Bảo toàn 100% lịch sử & KPI cũ; (2) Mở khóa quyền mới tức thì; (3) Tự động chặn Leader mới tự duyệt đơn cũ của chính mình.")
                other_us = [u for u in users_db.keys() if u != current_username]
                all_roles = ["staff", "leader", "manager", "moderator", "sysadmin"]
                target_u = st.selectbox("Chọn nhân sự cần điều chỉnh quyền", other_us, format_func=lambda x: f"{users_db[x]['name']} ({x}) — Hiện tại: {ROLE_LABELS[users_db[x]['role']]}")
                cur_r = users_db[target_u]["role"]
                new_r = st.selectbox("Vai trò mới", all_roles, index=all_roles.index(cur_r), format_func=lambda x: ROLE_LABELS[x])
                if st.button("Cập nhật chức vụ & Đồng bộ GitHub", key="btn_promote_user", use_container_width=False):
                    if new_r != cur_r:
                        users_db[target_u]["role"] = new_r
                        users_db[target_u].setdefault("role_history", []).append({
                            "from": cur_r, "to": new_r, "date": now_vn().strftime("%d/%m/%Y %H:%M"), "by": current_username
                        })
                        save_users_db(users_db)
                        push_file_to_github(users_path, "users.json", f"SysAdmin update role {target_u}: {cur_r} -> {new_r}")
                        st.session_state["last_success_msg"] = f"SysAdmin đã cập nhật {users_db[target_u]['name']} sang {ROLE_LABELS[new_r]}!"
                        st.rerun()
                    else:
                        st.info("Vai trò mới trùng với vai trò hiện tại.")

elif page == "PHÁT SINH & DATA FLOW":
    with st.container(border=True):
        st.markdown("#### 1. Sơ đồ Luồng nghiệp vụ & Dữ liệu (Business & Data Flow)")
        st.markdown("""<div class="flow-wrap"><div class="flow-box"><div class="flow-step">Bước 1 • Staff</div><div class="flow-title">Nhập đơn & AI OCR</div><div class="flow-desc">Nhập tay, Excel hoặc ảnh hóa đơn Gemini Vision.</div></div><div class="flow-arrow">→</div><div class="flow-box flow-box-amber"><div class="flow-step" style="color:#d97706;">Bước 2 • Leader</div><div class="flow-title">Duyệt Cấp 1</div><div class="flow-desc">Kiểm tra (chặn tự duyệt); từ chối phải ghi lý do.</div></div><div class="flow-arrow">→</div><div class="flow-box flow-box-green"><div class="flow-step">Bước 3 • Manager</div><div class="flow-title">Chốt sổ & GitHub</div><div class="flow-desc">Ghi Excel, kiểm toán Thô/Sạch & đồng bộ.</div></div><div class="flow-arrow">→</div><div class="flow-box"><div class="flow-step">Bước 4 • AI/ML</div><div class="flow-title">18 KPI & Dự báo</div><div class="flow-desc">Tự động cập nhật Random Forest, What-If & AI.</div></div><div class="flow-arrow">→</div><div class="flow-box flow-box-green"><div class="flow-step">Bước 5 • BGĐ</div><div class="flow-title">Giám sát chiến lược</div><div class="flow-desc">Moderator (BGĐ) xem báo cáo & ra quyết định.</div></div></div>""", unsafe_allow_html=True)

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown("#### 2. Trực quan hóa Tiến độ Phê duyệt Đơn phát sinh")
        q_counts = [len(pending_for_leader), len(pending_for_admin), len(rejected_items), len(approved_items)]
        q_labels = ["Chờ Leader duyệt", "Chờ Manager duyệt", "Bị từ chối (Staff sửa)", "Đã chốt sổ"]
        q_cls = ["kpi-card-amber", "", "kpi-card-red", "kpi-card-green"]
        for col, lbl, val, cls in zip(st.columns(4, gap="small"), q_labels, q_counts, q_cls):
            with col:
                st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val:,}</div><div class='kpi-sub'>Đơn phát sinh</div></div>", unsafe_allow_html=True)
        fig_q = go.Figure(go.Bar(
            x=q_labels, y=q_counts,
            marker_color=["#f59e0b", "#0ea5e9", "#e11d48", "#10b981"],
            text=[str(v) for v in q_counts], textposition="outside",
        ))
        fig_q.update_layout(height=250, margin=dict(l=40, r=20, t=25, b=28), plot_bgcolor="#fff", paper_bgcolor="#fff", font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"], rangemode="tozero"))
        st.plotly_chart(fig_q, use_container_width=True, theme=None)

    active_queue = [q for q in pending_queue if q.get("stage") != "approved"]
    if active_queue:
        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
        with st.container(border=True):
            st.markdown(f"#### Hàng đợi phê duyệt & Đơn cần chỉnh sửa ({len(active_queue)})")
            for idx_q, item in enumerate(active_queue):
                stg = item.get("stage", "pending_leader")
                st_lbl = {"pending_leader": "Chờ Leader duyệt (Cấp 1)", "pending_admin": "Chờ Manager chốt (Cấp 2)", "rejected": "Bị từ chối — Cần Staff sửa lại"}.get(stg, stg)
                st.markdown(f"**[{item['req_id']}] {item['title']}** — `{st_lbl}`")
                st.caption(f"Gửi bởi {item.get('submitted_by','Staff')} ({item.get('submitted_by_user','')}) lúc {item['submitted_at']}")

                if stg == "rejected":
                    st.error(f"Bị từ chối bởi **{item.get('rejected_by', 'Quản lý')}** — Lý do: *{item.get('reject_reason', 'Cần kiểm tra lại số liệu')}*")
                    if item.get("submitted_by_user") == current_username or is_staff:
                        if item["kind"] == "sale":
                            ed1, ed2, ed3 = st.columns(3)
                            with ed1: new_qty = st.number_input("Sửa Số lượng", 1, value=int(item["payload"].get("qty", 1)), key=f"eq_{item['req_id']}")
                            with ed2: new_p = st.number_input("Sửa Đơn giá", 0.0, value=float(item["payload"].get("unit_price", 0.0)), step=10000.0, key=f"ep_{item['req_id']}")
                            with ed3: new_d = st.number_input("Sửa Giảm giá", 0.0, value=float(item["payload"].get("discount_amt", 0.0)), step=10000.0, key=f"ed_{item['req_id']}")
                            if st.button("Lưu chỉnh sửa & Gửi Leader duyệt lại", key=f"resub_{item['req_id']}"):
                                item["payload"]["qty"], item["payload"]["unit_price"], item["payload"]["discount_amt"] = int(new_qty), float(new_p), float(new_d)
                                item["stage"], item["reject_reason"] = "pending_leader", ""
                                save_json_list(pending_path, pending_queue)
                                st.session_state["last_success_msg"] = f"Đã cập nhật & gửi lại đơn {item['req_id']} cho Leader!"
                                st.rerun()
                        else:
                            if st.button("Gửi duyệt lại", key=f"resub2_{item['req_id']}"):
                                item["stage"], item["reject_reason"] = "pending_leader", ""
                                save_json_list(pending_path, pending_queue); st.rerun()

                elif is_leader and stg == "pending_leader":
                    if item.get("submitted_by_user") == current_username:
                        st.warning("Đơn này do chính bạn tạo trước đây (khi còn là Staff). Theo nguyên tắc kiểm soát nội bộ, bạn không thể tự duyệt — vui lòng chờ Leader khác hoặc Manager xử lý.")
                    else:
                        rsn_l = st.text_input("Lý do từ chối (bắt buộc nếu không duyệt)", key=f"rsn_l_{item['req_id']}")
                        b1, b2 = st.columns(2)
                        with b1:
                            if st.button("Duyệt Cấp 1 → Chuyển Manager", key=f"ld_ok_{item['req_id']}", use_container_width=True):
                                item["stage"] = "pending_admin"
                                item["leader_approved_by"] = st.session_state["user_name"]
                                save_json_list(pending_path, pending_queue); st.rerun()
                        with b2:
                            if st.button("Từ chối → Trả về Staff", key=f"ld_rej_{item['req_id']}", use_container_width=True):
                                if not rsn_l.strip():
                                    st.warning("Vui lòng nhập lý do từ chối để Staff biết chỗ chỉnh sửa.")
                                else:
                                    item["stage"] = "rejected"
                                    item["reject_reason"] = rsn_l.strip()
                                    item["rejected_by"] = st.session_state["user_name"]
                                    item["ever_rejected"] = True
                                    save_json_list(pending_path, pending_queue); st.rerun()

                elif (is_manager or is_sysadmin) and stg in ("pending_admin", "pending_leader"):
                    rsn_a = st.text_input("Lý do từ chối (bắt buộc nếu không duyệt)", key=f"rsn_a_{item['req_id']}")
                    b1, b2 = st.columns(2)
                    with b1:
                        if st.button("Manager Chốt sổ & Đồng bộ GitHub", key=f"ad_ok_{item['req_id']}", use_container_width=True):
                            st.session_state["last_success_msg"] = commit_transaction_to_dashboard(item["kind"], item["payload"])
                            item["stage"] = "approved"
                            save_json_list(pending_path, pending_queue); clear_cache_and_reload(); st.rerun()
                    with b2:
                        if st.button("Từ chối → Trả về Staff", key=f"ad_rej_{item['req_id']}", use_container_width=True):
                            if not rsn_a.strip():
                                st.warning("Vui lòng nhập lý do từ chối để Staff biết chỗ chỉnh sửa.")
                            else:
                                item["stage"] = "rejected"
                                item["reject_reason"] = rsn_a.strip()
                                item["rejected_by"] = st.session_state["user_name"]
                                item["ever_rejected"] = True
                                save_json_list(pending_path, pending_queue); st.rerun()
                if idx_q < len(active_queue) - 1: st.divider()

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown("#### 3. Kiểm toán dữ liệu (Thô / Sạch / Bị lọc)")
        st.dataframe(audit_data["summary"], use_container_width=True, hide_index=True)

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
    if is_moderator:
        with st.container(border=True):
            st.markdown("#### 4. Lịch sử phê duyệt & cập nhật (Chế độ Read-Only cho BGĐ)")
            if update_history: st.dataframe(pd.DataFrame(update_history), use_container_width=True, hide_index=True)
            else: st.info("Chưa có giao dịch phát sinh.")
    else:
        in1, in2 = st.columns([1.25, 1], gap="large")
        with in1:
            with st.container(border=True):
                st.markdown("#### 4. Ghi nhận giao dịch phát sinh")
                tx_mode = st.radio("Loại giao dịch:", ["Đơn bán hàng", "Đơn bị trả hàng"], horizontal=True)
                if tx_mode == "Đơn bán hàng":
                    cat_list, reg_list = sorted(df_main["category"].cat.categories.tolist()), sorted(df_main["region"].cat.categories.tolist())
                    ch_opts = {"Organic / Direct": "organic_search", "Paid": "paid_search", "CRM / Email": "email_campaign", "Referral": "referral"}
                    ch_list, pr_list = list(ch_opts.keys()), ["(blank)", "percentage", "fixed"]
                    with st.expander("Nhập nhanh bằng AI đọc ảnh hóa đơn (OCR)"):
                        ocr_f = st.file_uploader("Tải ảnh hóa đơn (.png, .jpg)", type=["png", "jpg", "jpeg"])
                        if st.button("AI đọc ảnh & tự điền", use_container_width=True, disabled=(ocr_f is None)):
                            with st.spinner("Gemini Vision đang đọc ảnh..."):
                                ext, msg = call_gemini_ocr(ocr_f.getvalue(), ocr_f.type or "image/jpeg", cat_list, reg_list)
                                if ext: st.session_state["ocr_prefill"] = ext; st.session_state["last_success_msg"] = msg; st.rerun()
                                else: st.error(msg)
                    pf = st.session_state.get("ocr_prefill", {})
                    try: pf_d = datetime.strptime(str(pf.get("order_date", "")), "%Y-%m-%d").date()
                    except Exception: pf_d = today_vn()
                    with st.form("form_sale_order"):
                        r1, r2 = st.columns(2)
                        with r1:
                            inp_date = st.date_input("Ngày bán", value=pf_d)
                            inp_cat = st.selectbox("Danh mục", cat_list, index=cat_list.index(pf["category"]) if pf.get("category") in cat_list else 0)
                            inp_reg = st.selectbox("Khu vực", reg_list, index=reg_list.index(pf["region"]) if pf.get("region") in reg_list else 0)
                        with r2:
                            inp_ch = st.selectbox("Kênh bán", ch_list, index=ch_list.index(pf["channel_label"]) if pf.get("channel_label") in ch_list else 0)
                            inp_pr = st.selectbox("Khuyến mãi", pr_list, index=pr_list.index(pf["promo_type"]) if pf.get("promo_type") in pr_list else 0)
                            inp_qty = st.number_input("Số lượng", 1, value=max(1, int(pf.get("qty", 2))), step=1)
                        c1, c2, c3, c4 = st.columns(4)
                        with c1: inp_p = st.number_input("Đơn giá", 0.0, value=float(pf.get("unit_price", 500000.0)), step=10000.0)
                        with c2: inp_d = st.number_input("Giảm giá", 0.0, value=float(pf.get("discount_amt", 0.0)), step=10000.0)
                        with c3: inp_l = st.number_input("Niêm yết", 0.0, value=float(pf.get("list_price", 550000.0)), step=10000.0)
                        with c4: inp_c = st.number_input("Giá vốn", 0.0, value=float(pf.get("cogs", 350000.0)), step=10000.0)
                        if st.form_submit_button("Xem trước Overview đơn bán hàng", use_container_width=True):
                            net_a = inp_qty * inp_p - inp_d
                            open_overview_dialog({"kind": "sale", "title": "ĐƠN BÁN HÀNG MỚI", "payload": {"order_date": inp_date, "category": inp_cat, "region": inp_reg, "channel_src": ch_opts[inp_ch], "promo_type": inp_pr, "qty": inp_qty, "unit_price": inp_p, "discount_amt": inp_d, "list_price": inp_l, "cogs": inp_c}, "overview_fields": {"Ngày bán": inp_date.strftime("%d/%m/%Y"), "Danh mục": inp_cat, "Khu vực": inp_reg, "Số lượng": f"{int(inp_qty):,}", "Doanh thu": f"+{net_a:,.0f}", "Lợi nhuận": f"+{net_a - inp_qty*inp_c:,.0f}"}})
                else:
                    def_oid = int(df_main["order_id"].iloc[-1])
                    with st.form("form_return_order"):
                        ret_oid = st.number_input("Mã đơn (order_id)", 1, value=def_oid, step=1)
                        ret_date = st.date_input("Ngày trả", value=today_vn())
                        ret_reason = st.selectbox("Lý do", sorted(returns["return_reason"].cat.categories.tolist()) if not returns.empty else ["wrong_size", "defective"])
                        ret_qty = st.number_input("SL trả", 1, value=1, step=1)
                        ret_ref = st.number_input("Tiền hoàn", 0.0, value=500000.0, step=10000.0)
                        if st.form_submit_button("Xem trước Overview đơn trả hàng", use_container_width=True):
                            open_overview_dialog({"kind": "return", "title": "ĐƠN TRẢ HÀNG", "payload": {"order_id": int(ret_oid), "return_date": ret_date, "return_reason": ret_reason, "return_qty": int(ret_qty), "refund_amount": float(ret_ref)}, "overview_fields": {"Mã đơn": f"#{int(ret_oid)}", "Lý do": ret_reason, "Tiền hoàn": f"{ret_ref:,.0f}"}})
        with in2:
            with st.container(border=True):
                st.markdown("#### Tải lên tệp Excel dữ liệu phát sinh (.xlsx)")
                uploaded_file = st.file_uploader("Chọn tệp Excel bán / trả hàng", type=["xlsx"], key="excel_tx_uploader")
                if st.button("Xem trước Overview tệp Excel", use_container_width=True, disabled=(uploaded_file is None)):
                    if uploaded_file is not None:
                        open_overview_dialog({
                            "kind": "excel", "title": "TỆP DỮ LIỆU EXCEL MỚI",
                            "payload": {"file_name": uploaded_file.name, "file_bytes": uploaded_file.getbuffer().tobytes(), "file_size_kb": uploaded_file.size / 1024.0},
                            "overview_fields": {"Phân loại": "Tải tệp Excel (.xlsx)", "Tên tệp": uploaded_file.name, "Dung lượng": f"{uploaded_file.size / 1024:,.1f} KB", "Thư mục đích": "Data_Sales"}
                        })
            st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
            with st.container(border=True):
                st.markdown("#### Lịch sử phê duyệt & cập nhật")
                if update_history: st.dataframe(pd.DataFrame(update_history), use_container_width=True, hide_index=True)
                else: st.info("Chưa có giao dịch phát sinh.")

elif page == "BẢNG SỐ LIỆU":
    t1, t2 = st.columns(2)
    with t1:
        with st.container(border=True): st.markdown("#### Theo năm & YoY"); st.dataframe(yearly, use_container_width=True, hide_index=True)
        with st.container(border=True): st.markdown("#### Khuyến mãi"); st.dataframe(promo, use_container_width=True, hide_index=True)
    with t2:
        with st.container(border=True): st.markdown("#### Hoàn trả"); st.dataframe(ret, use_container_width=True, hide_index=True)
        with st.container(border=True): st.markdown("#### Theo tháng"); st.dataframe(monthly, use_container_width=True, hide_index=True)

# =====================================================================
# 9. NÚT TRỢ LÝ AI NỔI & POPUP CHAT (TEXT-TO-PANDAS + TEXT-TO-CHART)
# =====================================================================
@st.dialog("TRỢ LÝ AI PHÂN TÍCH & VẼ BIỂU ĐỒ (GEMINI)", width="large")
def open_ai_assistant_dialog():
    st.caption("Hỏi bất kỳ số liệu nào (Ngày/Tuần/Tháng/Quý/Năm, đơn bị từ chối, nhân sự...) hoặc gõ 'Vẽ biểu đồ...' để AI tự tạo biểu đồ.")
    quick_qs = [
        "Tóm tắt tình hình kinh doanh",
        "Vẽ biểu đồ lợi nhuận theo khu vực và quý",
        "Trong năm 2020 tháng nào bán được nhiều nhất?",
        "Có bao nhiêu đơn phát sinh bị từ chối và lý do là gì?",
    ]
    chosen_q = None
    for row_qs in [quick_qs[:2], quick_qs[2:]]:
        for col, q_txt in zip(st.columns(2, gap="small"), row_qs):
            with col:
                if st.button(q_txt, key=f"ai_q_{q_txt}", use_container_width=True):
                    chosen_q = q_txt
    st.divider()
    for idx_m, msg in enumerate(st.session_state["ai_chat_history"]):
        cls = "chat-bubble-user" if msg["role"] == "user" else "chat-bubble-ai"
        prefix = "<b>Bạn:</b> " if msg["role"] == "user" else "<b>Trợ lý AI:</b> "
        st.markdown(f"<div class='{cls}'>{prefix}{msg['content']}</div>", unsafe_allow_html=True)
        if msg.get("chart_spec"):
            st.plotly_chart(build_dynamic_chart(df_filtered, msg["chart_spec"]), use_container_width=True, theme=None, key=f"ai_chart_{idx_m}")
    with st.form("ai_popup_chat_form", clear_on_submit=True):
        c_in, c_send, c_clr = st.columns([4.2, 1, 1], vertical_alignment="center")
        with c_in:
            typed_q = st.text_input("Câu hỏi", label_visibility="collapsed", placeholder="Hỏi số liệu bất kỳ hoặc gõ: Vẽ biểu đồ doanh thu theo kênh bán...")
        with c_send:
            sent = st.form_submit_button("Gửi", use_container_width=True)
        with c_clr:
            cleared = st.form_submit_button("Xóa", use_container_width=True)
    if cleared:
        st.session_state["ai_chat_history"] = []
        st.rerun(scope="fragment")
    user_q = chosen_q or (typed_q.strip() if sent and typed_q.strip() else None)
    if user_q:
        st.session_state["ai_chat_history"].append({"role": "user", "content": user_q})
        q_low = user_q.lower()
        is_chart_req = any(k in q_low for k in ["vẽ", "biểu đồ", "chart", "đồ thị"])
        with st.spinner("Trợ lý AI đang xử lý..."):
            if is_chart_req:
                spec = call_gemini_chart_spec(user_q)
                if spec:
                    st.session_state["ai_chat_history"].append({
                        "role": "assistant",
                        "content": f"Đã vẽ xong biểu đồ **{spec.get('title', '')}** dựa trên dữ liệu đang lọc:",
                        "chart_spec": spec,
                    })
                else:
                    ans = ask_gemini_smart(user_q, df_filtered, df_ret_filtered, pending_queue, tasks_list, users_db, ai_data_context, st.session_state["ai_chat_history"][:-1])
                    st.session_state["ai_chat_history"].append({"role": "assistant", "content": ans})
            else:
                ans = ask_gemini_smart(user_q, df_filtered, df_ret_filtered, pending_queue, tasks_list, users_db, ai_data_context, st.session_state["ai_chat_history"][:-1])
                st.session_state["ai_chat_history"].append({"role": "assistant", "content": ans})
        st.rerun(scope="fragment")

if st.button("\u200b", key="fab_ai_btn", help="Mở Trợ lý AI Phân tích & Vẽ biểu đồ"):
    open_ai_assistant_dialog()
