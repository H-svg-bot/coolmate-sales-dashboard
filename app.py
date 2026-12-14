import os
import io
import re
import glob
import json
import base64
import shutil
import pickle
import zipfile
import requests
from datetime import datetime, date, timedelta, timezone
VN_TZ = timezone(timedelta(hours=7))
def now_vn(): return datetime.now(VN_TZ)
def today_vn(): return now_vn().date()
import pandas as pd
import numpy as np
import streamlit as st
import plotly.graph_objects as go
from plotly.subplots import make_subplots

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
# 1. CẤU HÌNH TRANG, PHÂN QUYỀN 3 CẤP & GIAO DIỆN SÁNG CHUYÊN NGHIỆP
# =====================================================================
st.set_page_config(
    page_title="COOLMATE - Hệ Thống Phân Tích & Dự Báo Bán Hàng (AI/ML)",
    layout="wide",
    initial_sidebar_state="expanded",
)

ACCOUNTS = {
    "admin": {"password": "admin123", "role": "admin", "name": "Quản trị viên (Admin)"},
    "leader": {"password": "leader123", "role": "leader", "name": "Trưởng nhóm (Leader)"},
    "nhanvien": {"password": "123456", "role": "staff", "name": "Nhân viên bán hàng"},
}

for k, v in [
    ("active_page", "TỔNG QUAN"),
    ("user_role", None),
    ("user_name", ""),
    ("ai_chat_history", []),
    ("ocr_prefill", {}),
]:
    if k not in st.session_state:
        st.session_state[k] = v

T = {
    "bg": "#f4f7fb",
    "sidebar_bg": "#ffffff",
    "card_bg": "#ffffff",
    "sub_card_bg": "#f8fafc",
    "border": "#e2e8f0",
    "input_border": "#cbd5e1",
    "text": "#0f172a",
    "text_muted": "#475569",
    "text_sub": "#64748b",
    "grid": "#e2e8f0",
    "zero": "#94a3b8",
    "tick": "#334155",
    "pill_text": "#1e293b",
    "badge_bg": "#ecfdf5",
    "badge_text": "#047857",
    "shadow": "rgba(15, 23, 42, 0.06)",
    "bar_pos": "#059669",
    "bar_neg": "#dc2626",
    "line_color": "#2563eb",
    "line_warn": "#d97706",
    "logo_fill": "#0f172a",
    "logo_box_text": "#ffffff",
}

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"] {{ font-family: 'Inter', sans-serif !important; }}
.stApp, [data-testid="stAppViewContainer"] {{ background-color: {T['bg']} !important; color: {T['text']} !important; }}
[data-testid="stHeader"] {{ background: transparent !important; border: none !important; height: 3.2rem !important; pointer-events: none !important; }}
[data-testid="stHeader"] button {{ pointer-events: auto !important; }}
[data-testid="stAppDeployButton"], [data-testid="stMainMenu"], [data-testid="stDecoration"] {{ display: none !important; }}
.block-container {{ padding-top: 0.9rem !important; padding-bottom: 2.5rem !important; max-width: 98% !important; }}

[data-testid="stSidebarCollapsedControl"] button, [data-testid="collapsedControl"] button,
button[data-testid="stExpandSidebarButton"], button[data-testid="stBaseButton-headerNoPadding"] {{
    background-color: #ffffff !important; color: #059669 !important; border: 1.5px solid #059669 !important;
    border-radius: 10px !important; height: 38px !important; width: 40px !important; pointer-events: auto !important;
}}
[data-testid="stSidebar"] {{ background-color: {T['sidebar_bg']} !important; border-right: 1px solid {T['border']} !important; }}
[data-testid="stSidebar"] h3, [data-testid="stSidebar"] h4, [data-testid="stSidebar"] label p {{ color: {T['text']} !important; font-weight: 600 !important; }}
[data-testid="stSidebar"] .stCaption {{ color: {T['text_muted']} !important; }}

.st-key-nav_0 button, .st-key-nav_1 button, .st-key-nav_2 button,
.st-key-nav_3 button, .st-key-nav_4 button, .st-key-nav_5 button, .st-key-nav_6 button {{
    background: #ffffff !important;
    color: #334155 !important; border: 1.2px solid #cbd5e1 !important; border-radius: 10px !important;
    font-size: 11.6px !important; font-weight: 700 !important; height: 42px !important;
    box-shadow: 0 2px 5px rgba(15, 23, 42, 0.04) !important; transition: all 0.18s ease !important;
}}
.st-key-nav_0 button:hover, .st-key-nav_1 button:hover, .st-key-nav_2 button:hover,
.st-key-nav_3 button:hover, .st-key-nav_4 button:hover, .st-key-nav_5 button:hover, .st-key-nav_6 button:hover {{
    border-color: #059669 !important; color: #059669 !important; background: #ecfdf5 !important; transform: translateY(-1px);
}}
.st-key-nav_active_0 button, .st-key-nav_active_1 button, .st-key-nav_active_2 button,
.st-key-nav_active_3 button, .st-key-nav_active_4 button, .st-key-nav_active_5 button, .st-key-nav_active_6 button {{
    background: linear-gradient(135deg, #059669 0%, #047857 100%) !important;
    color: #ffffff !important; border: 1.2px solid #047857 !important; border-radius: 10px !important;
    font-size: 11.6px !important; font-weight: 800 !important; height: 42px !important;
    box-shadow: 0 4px 12px rgba(5, 150, 105, 0.28) !important;
}}

.st-key-btn_refresh button {{
    background-color: #ffffff !important; border: 1.2px solid #2563eb !important; border-radius: 10px !important; height: 42px !important;
    background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%232563EB' stroke-width='2.4' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M21 12a9 9 0 1 1-2.64-6.36'/%3E%3Cpolyline points='21 3 21 9 15 9'/%3E%3C/svg%3E") !important;
    background-repeat: no-repeat !important; background-position: center !important; background-size: 18px 18px !important;
}}
.st-key-btn_word button {{ background-color: #eff6ff !important; color: #1d4ed8 !important; border: 1.2px solid #93c5fd !important; border-radius: 8px !important; font-weight: 700 !important; }}
.st-key-btn_excel button {{ background-color: #ecfdf5 !important; color: #047857 !important; border: 1.2px solid #6ee7b7 !important; border-radius: 8px !important; font-weight: 700 !important; }}

div[data-testid="stDownloadButton"] > button, div[data-testid="stFormSubmitButton"] > button, .st-key-btn_confirm_modal button {{
    background-color: #059669 !important; color: #ffffff !important; border: none !important; border-radius: 8px !important; font-weight: 700 !important;
}}
.st-key-btn_cancel_modal button {{ background-color: #fef2f2 !important; color: #dc2626 !important; border: 1.2px solid #fca5a5 !important; border-radius: 8px !important; font-weight: 700 !important; }}

div[data-testid="stDialog"] div[role="dialog"] {{ background-color: #ffffff !important; border: 1.5px solid #059669 !important; border-radius: 14px !important; color: {T['text']} !important; }}
.modal-subtitle {{ font-size: 13px; color: {T['text_muted']}; margin-bottom: 14px; }}
.overview-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 10px; margin-bottom: 18px; }}
.overview-item {{ background-color: {T['sub_card_bg']}; border: 1px solid {T['border']}; border-radius: 8px; padding: 10px 12px; }}
.overview-item-label {{ font-size: 11px; color: {T['text_muted']}; text-transform: uppercase; font-weight: 600; }}
.overview-item-val {{ font-size: 15px; font-weight: 700; color: {T['text']}; margin-top: 3px; }}

.filter-pill-bar {{
    background-color: #ffffff; border: 1px solid {T['border']}; border-left: 4px solid #059669;
    border-radius: 10px; padding: 10px 16px; margin: 10px 0 14px 0; font-size: 12.6px; color: {T['pill_text']};
    display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;
    box-shadow: 0 2px 6px {T['shadow']};
}}
.filter-pill-bar b {{ color: #047857; }}
.time-badge {{ background-color: {T['badge_bg']}; border: 1px solid #a7f3d0; color: {T['badge_text']}; padding: 3px 11px; border-radius: 999px; font-weight: 600; font-size: 12px; }}
.pending-alert {{ background-color: #fffbeb; border: 1.5px solid #f59e0b; border-radius: 10px; padding: 10px 16px; margin-bottom: 14px; color: #b45309; font-weight: 700; font-size: 13px; }}

.insight-strip {{ background-color: #ffffff; border: 1px solid {T['border']}; border-radius: 12px; padding: 12px 18px; margin: 14px 0 16px 0; display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 12px; box-shadow: 0 2px 6px {T['shadow']}; }}
.insight-item {{ border-left: 3px solid #2563eb; padding-left: 10px; }}
.insight-label {{ font-size: 11px; text-transform: uppercase; font-weight: 700; color: {T['text_muted']}; }}
.insight-val {{ font-size: 13.5px; font-weight: 700; color: {T['text']}; margin-top: 2px; }}

.kpi-card {{ background-color: #ffffff; border: 1px solid {T['border']}; border-top: 3.5px solid #059669; border-radius: 12px; padding: 14px; box-shadow: 0 3px 10px {T['shadow']}; height: 100%; }}
.kpi-card-blue {{ border-top-color: #2563eb !important; }}
.kpi-card-amber {{ border-top-color: #d97706 !important; }}
.kpi-card-red {{ border-top-color: #dc2626 !important; }}
.kpi-label {{ font-size: 11px; font-weight: 700; text-transform: uppercase; color: {T['text_muted']}; margin-bottom: 5px; }}
.kpi-value {{ font-size: 21px; font-weight: 800; color: {T['text']}; }}
.kpi-sub {{ font-size: 11.2px; color: {T['text_sub']}; margin-top: 5px; }}

.flow-wrap {{ display: flex; flex-wrap: wrap; align-items: stretch; justify-content: space-between; gap: 8px; margin: 10px 0 6px 0; }}
.flow-box {{ flex: 1 1 160px; background: #f8fafc; border: 1.5px solid #cbd5e1; border-top: 3.5px solid #2563eb; border-radius: 10px; padding: 10px 12px; }}
.flow-box-green {{ border-top-color: #059669 !important; background: #f0fdf4 !important; }}
.flow-box-amber {{ border-top-color: #d97706 !important; background: #fffbeb !important; }}
.flow-step {{ font-size: 10.5px; font-weight: 800; color: #2563eb; text-transform: uppercase; margin-bottom: 3px; }}
.flow-title {{ font-size: 13px; font-weight: 700; color: #0f172a; margin-bottom: 4px; }}
.flow-desc {{ font-size: 11.5px; color: #475569; line-height: 1.4; }}
.flow-arrow {{ display: flex; align-items: center; font-size: 18px; font-weight: 800; color: #94a3b8; padding: 0 2px; }}

div[data-testid="stVerticalBlockBorderWrapper"] {{ background-color: #ffffff !important; border: 1px solid {T['border']} !important; border-radius: 12px !important; padding: 12px 14px 8px 14px !important; box-shadow: 0 3px 10px {T['shadow']} !important; }}
div[data-baseweb="select"] > div {{ background-color: #ffffff !important; border: 1px solid {T['input_border']} !important; border-radius: 8px !important; color: {T['text']} !important; }}
span[data-baseweb="tag"] {{ background-color: #059669 !important; border-radius: 6px !important; }}
span[data-baseweb="tag"] span {{ color: #ffffff !important; font-weight: 600 !important; }}
</style>
""", unsafe_allow_html=True)

base_dir = os.path.dirname(os.path.abspath(__file__))
data_dir = os.path.join(base_dir, "Data_Sales")
cache_path = os.path.join(base_dir, ".cache_dashboard.pkl")
log_path = os.path.join(base_dir, ".update_history.json")
pending_path = os.path.join(base_dir, ".pending_queue.json")
tasks_path = os.path.join(base_dir, ".tasks_workflow.json")
pending_uploads_dir = os.path.join(base_dir, ".pending_uploads")
manual_excel_path = os.path.join(data_dir, "Du_lieu_phat_sinh_web.xlsx")
logo_file_path = os.path.join(base_dir, "logo_coolmate.png")


def render_coolmate_logo(pad_left=36):
    if os.path.exists(logo_file_path):
        with open(logo_file_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode()
        return f"<div style='padding-left:{pad_left}px;'><img src='data:image/png;base64,{b64}' style='height:34px; object-fit:contain; border-radius:6px;'/></div>"
    return f"""
    <div style="display:flex; align-items:center; gap:6px; padding-left:{pad_left}px;">
        <svg width="24" height="24" viewBox="0 0 64 64" fill="none">
            <path d="M10 34H25L35 12H45L33 38C31.5 41 28.5 43 25 43H6L10 34Z" fill="{T['logo_fill']}"/>
            <path d="M54 30H39L29 52H19L31 26C32.5 23 35.5 21 39 21H58L54 30Z" fill="{T['logo_fill']}"/>
        </svg>
        <div style="display:flex; align-items:center; font-weight:800; font-size:16px; color:{T['logo_fill']};">
            <span>COOL</span>
            <span style="background:{T['logo_fill']}; color:{T['logo_box_text']}; padding:1px 5px; border-radius:4px; margin-left:3px;">MATE</span>
        </div>
    </div>"""


# =====================================================================
# MÀN HÌNH ĐĂNG NHẬP 3 CẤP
# =====================================================================
if not st.session_state["user_role"]:
    st.markdown("<div style='height:45px;'></div>", unsafe_allow_html=True)
    _, col_mid, _ = st.columns([1.25, 1.5, 1.25])
    with col_mid:
        with st.container(border=True):
            st.markdown(f"<div style='display:flex; justify-content:center; margin:12px 0 6px 0;'>{render_coolmate_logo(0)}</div>", unsafe_allow_html=True)
            st.markdown("<h3 style='text-align:center; margin-top:4px; color:#0f172a;'>ĐĂNG NHẬP HỆ THỐNG BÁO CÁO</h3>", unsafe_allow_html=True)
            st.caption("Hệ thống phân quyền 3 cấp: Nhân viên → Leader → Admin")
            with st.form("login_form"):
                u_in = st.text_input("Tên đăng nhập", placeholder="admin / leader / nhanvien")
                p_in = st.text_input("Mật khẩu", type="password", placeholder="Nhập mật khẩu...")
                if st.form_submit_button("Đăng nhập hệ thống", use_container_width=True):
                    acc = ACCOUNTS.get(u_in.strip().lower())
                    if acc and acc["password"] == p_in:
                        st.session_state["user_role"] = acc["role"]
                        st.session_state["user_name"] = acc["name"]
                        st.rerun()
                    else:
                        st.error("Sai tên đăng nhập hoặc mật khẩu!")
    st.stop()

role = st.session_state["user_role"]
is_admin = role == "admin"
is_leader = role == "leader"
is_staff = role == "staff"


# =====================================================================
# 2. HÀM GỌI GEMINI AI (TRỢ LÝ HỎI-ĐÁP & OCR ĐỌC ẢNH HÓA ĐƠN)
# =====================================================================
def get_gemini_api_key():
    try:
        return st.secrets.get("GEMINI_API_KEY", "").strip()
    except Exception:
        return os.environ.get("GEMINI_API_KEY", "").strip()


def call_gemini_chat(user_question, data_context, history):
    api_key = get_gemini_api_key()
    if not api_key:
        return "Chưa cấu hình `GEMINI_API_KEY` trong Streamlit Secrets. Hãy thêm `GEMINI_API_KEY = \"AIza...\"` vào mục Secrets trên Streamlit Cloud để kích hoạt Trợ lý AI."
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={api_key}"
    sys_prompt = (
        "Bạn là Chuyên viên Phân tích Dữ liệu Kinh doanh (AI Business Analyst) của COOLMATE. "
        "Hãy trả lời ngắn gọn, súc tích, chuyên nghiệp bằng tiếng Việt, dựa hoàn toàn trên số liệu thực tế sau đây:\n\n"
        f"{data_context}\n\n"
        "Nếu người dùng hỏi giải pháp tương lai, hãy đưa ra 3 hành động cụ thể, có con số dẫn chứng."
    )
    contents = [{"role": "user", "parts": [{"text": sys_prompt}]}]
    for msg in history[-6:]:
        r_name = "user" if msg["role"] == "user" else "model"
        contents.append({"role": r_name, "parts": [{"text": msg["content"]}]})
    contents.append({"role": "user", "parts": [{"text": user_question}]})

    try:
        res = requests.post(url, json={"contents": contents}, timeout=30)
        if res.status_code == 200:
            return res.json()["candidates"][0]["content"]["parts"][0]["text"]
        return f"Lỗi Gemini API ({res.status_code}): {res.text[:200]}"
    except Exception as e:
        return f"Không thể kết nối Gemini AI: {e}"


def call_gemini_ocr(img_bytes, mime_type, cat_options, reg_options):
    api_key = get_gemini_api_key()
    if not api_key:
        return None, "Chưa cấu hình `GEMINI_API_KEY` trong Streamlit Secrets."
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={api_key}"
    b64_img = base64.b64encode(img_bytes).decode("utf-8")
    prompt = (
        "Hãy đọc ảnh hóa đơn / tin nhắn đặt hàng này và trích xuất thông tin đơn hàng thành JSON thuần (không kèm markdown). "
        f"Các danh mục hợp lệ: {cat_options}. Các khu vực hợp lệ: {reg_options}. "
        "Các kênh hợp lệ: ['Organic / Direct', 'Paid', 'CRM / Email', 'Referral']. "
        "Các khuyến mãi hợp lệ: ['(blank)', 'percentage', 'fixed']. "
        "Trả về đúng định dạng JSON với các khóa sau (nếu ảnh không ghi rõ thì ước lượng hợp lý): "
        '{"order_date": "YYYY-MM-DD", "category": "...", "region": "...", "channel_label": "...", '
        '"promo_type": "(blank)", "qty": 2, "unit_price": 500000, "discount_amt": 0, "list_price": 550000, "cogs": 350000}'
    )
    payload = {
        "contents": [{
            "role": "user",
            "parts": [
                {"text": prompt},
                {"inline_data": {"mime_type": mime_type, "data": b64_img}},
            ],
        }]
    }
    try:
        res = requests.post(url, json=payload, timeout=35)
        if res.status_code != 200:
            return None, f"Lỗi Gemini Vision API ({res.status_code})."
        raw_txt = res.json()["candidates"][0]["content"]["parts"][0]["text"]
        m = re.search(r"\{.*\}", raw_txt, re.S)
        if not m:
            return None, "AI không nhận diện được cấu trúc hóa đơn từ ảnh này."
        data = json.loads(m.group(0))
        return data, "Đã trích xuất thông tin hóa đơn thành công! Kiểm tra lại form bên dưới rồi bấm Xem trước Overview."
    except Exception as e:
        return None, f"Lỗi đọc ảnh OCR: {e}"


# =====================================================================
# 3. HÀM XỬ LÝ DỮ LIỆU, KIỂM TOÁN & ĐỒNG BỘ GITHUB API
# =====================================================================
def fmt_short(v):
    av = abs(v)
    if av >= 1e9: return f"{v/1e9:.2f} Tỷ"
    if av >= 1e6: return f"{v/1e6:.1f} Tr"
    if av >= 1e3: return f"{v/1e3:.0f} K"
    return f"{v:,.0f}"


def load_json_list(path):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f: return json.load(f)
        except Exception: return []
    return []


def save_json_list(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def append_update_history(tx_type, detail, status="Đã duyệt"):
    history = load_json_list(log_path)
    now_str = now_vn().strftime("%d/%m/%Y %H:%M:%S")
    history.insert(0, {"Thời gian": now_str, "Người thực hiện": st.session_state["user_name"], "Phân loại": tx_type, "Trạng thái": status, "Chi tiết": detail})
    save_json_list(log_path, history[:80])
    return now_str


def add_to_pending_queue(ptx, initial_stage="pending_leader"):
    queue = load_json_list(pending_path)
    req_id = f"REQ-{datetime.now().strftime('%H%M%S%f')[:8]}"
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
        "submitted_at": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "leader_approved_by": "" if initial_stage == "pending_leader" else st.session_state["user_name"],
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
    return tuple(
        (os.path.basename(f), os.path.getsize(f), int(os.path.getmtime(f)))
        for f in sorted(glob.glob(os.path.join(folder_path, "*.xlsx")))
        if not os.path.basename(f).startswith("~$")
    )


@st.cache_data(show_spinner="Đang nạp, làm sạch và kiểm toán dữ liệu từ thư mục Data_Sales...")
def load_and_clean_data(folder_path, cache_file, folder_sig):
    if not folder_sig: return pd.DataFrame(), pd.DataFrame(), {}
    if os.path.exists(cache_file):
        try:
            with open(cache_file, "rb") as f: cached = pickle.load(f)
            c_df, c_ret, c_audit = cached.get("df", pd.DataFrame()), cached.get("returns", pd.DataFrame()), cached.get("audit", {})
            if cached.get("sig") == folder_sig and cached.get("version") == "v6_ml_weekly" and "YearWeek" in c_df.columns:
                return c_df, c_ret, c_audit
        except Exception: pass

    orders_list, items_list, products_list, geo_list, promos_list, returns_list = [], [], [], [], [], []
    for name, _, _ in folder_sig:
        xls = pd.ExcelFile(os.path.join(folder_path, name), engine=EXCEL_ENGINE)
        sheets = {s.lower(): s for s in xls.sheet_names}
        if "orders" in sheets:
            d = pd.read_excel(xls, sheet_name=sheets["orders"], usecols=["order_id", "order_date", "zip", "order_status", "order_source"])
            if not d.empty:
                d["nguon_tep"] = name
                orders_list.append(d)
        if "orderitems" in sheets:
            d = pd.read_excel(xls, sheet_name=sheets["orderitems"], usecols=["order_id", "product_id", "quantity", "unit_price", "discount_amount", "promo_id"])
            if not d.empty:
                d["nguon_tep"] = name
                items_list.append(d)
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
    ord_dup_mask = orders_raw.duplicated(subset=["order_id"], keep="first")
    ord_status_low = orders_raw["order_status"].astype(str).str.strip().str.lower()
    ord_invalid_mask = (~ord_dup_mask) & ord_status_low.isin(["cancelled", "created"])
    ord_rej_mask = ord_dup_mask | ord_invalid_mask

    orders_rejected = orders_raw.loc[ord_rej_mask].copy()
    orders_rejected["Ly_do_bi_loc"] = np.where(
        ord_dup_mask.loc[ord_rej_mask],
        "Trùng mã order_id",
        "Trạng thái không hợp lệ (" + orders_raw.loc[ord_rej_mask, "order_status"].astype(str) + ")"
    )
    orders = orders_raw.loc[~ord_rej_mask].copy()

    items_raw = pd.concat(items_list, ignore_index=True)
    valid_oids = set(pd.to_numeric(orders["order_id"], errors="coerce").dropna().unique())
    item_oid_num = pd.to_numeric(items_raw["order_id"], errors="coerce")
    item_valid_mask = item_oid_num.isin(valid_oids)

    items_rejected = items_raw.loc[~item_valid_mask].copy()
    ord_dedup_map = orders_raw.drop_duplicates(subset=["order_id"])
    status_lookup = dict(zip(pd.to_numeric(ord_dedup_map["order_id"], errors="coerce"), ord_dedup_map["order_status"].astype(str)))
    items_rejected["Ly_do_bi_loc"] = item_oid_num.loc[~item_valid_mask].map(
        lambda x: f"Thuộc đơn bị loại ({status_lookup[x]})" if x in status_lookup else "Không khớp mã order_id hợp lệ"
    )
    items = items_raw.loc[item_valid_mask].copy()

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
    orders["channel_group"] = orders["order_source"].map({
        "organic_search": "Organic / Direct", "direct": "Organic / Direct",
        "paid_search": "Paid", "social_media": "Paid",
        "email_campaign": "CRM / Email", "referral": "Referral"
    }).fillna("Other")
    if not geo.empty: orders = orders.merge(geo, on="zip", how="left")
    orders["region"] = orders["region"].fillna("Unknown")

    orders["order_id"] = pd.to_numeric(orders["order_id"], errors="coerce")
    items["order_id"] = pd.to_numeric(items["order_id"], errors="coerce")
    items["product_id"] = items["product_id"].astype(str)
    if not products.empty: products["product_id"] = products["product_id"].astype(str)

    df = items.merge(
        orders[["order_id", "Year", "Quarter", "MonthNum", "YearMonth", "YearWeek", "region", "channel_group", "nguon_tep"]],
        on="order_id", how="inner", suffixes=("", "_ord")
    )
    if "nguon_tep_ord" in df.columns:
        df["nguon_tep"] = df["nguon_tep_ord"]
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

    df = df[["order_id", "Year", "Quarter", "MonthNum", "YearMonth", "YearWeek", "category", "region", "channel_group", "promo_type", "nguon_tep", "quantity", "net_revenue", "list_revenue", "cogs_total", "gross_profit"]].copy()
    df["YearMonth"] = pd.Categorical(df["YearMonth"], categories=sorted(df["YearMonth"].unique()), ordered=True)
    df["YearWeek"] = pd.Categorical(df["YearWeek"], categories=sorted(df["YearWeek"].unique()), ordered=True)
    for col in ["Quarter", "category", "region", "channel_group", "promo_type", "nguon_tep"]:
        df[col] = df[col].astype("category")

    if not returns.empty:
        returns["order_id"] = pd.to_numeric(returns["order_id"], errors="coerce")
        returns["refund_amount"] = pd.to_numeric(returns["refund_amount"], errors="coerce").fillna(0.0)
        returns = returns.merge(orders[["order_id", "Year", "Quarter", "YearMonth", "YearWeek"]], on="order_id", how="inner")[["order_id", "Year", "Quarter", "YearMonth", "YearWeek", "return_reason", "refund_amount"]].copy()
        returns["return_reason"] = returns["return_reason"].astype("category")

    n_ord_raw, n_ord_clean, n_ord_rej = len(orders_raw), len(orders), len(orders_rejected)
    n_it_raw, n_it_clean, n_it_rej = len(items_raw), len(df), len(items_rejected)
    audit_summary = pd.DataFrame([
        {
            "Bảng dữ liệu": "Đơn hàng (Orders)",
            "Dữ liệu thô (Raw)": n_ord_raw,
            "Dữ liệu sạch (Clean)": n_ord_clean,
            "Dữ liệu bị lọc (Rejected)": n_ord_rej,
            "Tỷ lệ giữ lại": f"{(n_ord_clean / n_ord_raw):.2%}" if n_ord_raw else "0%",
            "Trạng thái": "Khớp 100%" if n_ord_raw == n_ord_clean + n_ord_rej else "Lệch",
        },
        {
            "Bảng dữ liệu": "Chi tiết đơn (OrderItems)",
            "Dữ liệu thô (Raw)": n_it_raw,
            "Dữ liệu sạch (Clean)": n_it_clean,
            "Dữ liệu bị lọc (Rejected)": n_it_rej,
            "Tỷ lệ giữ lại": f"{(n_it_clean / n_it_raw):.2%}" if n_it_raw else "0%",
            "Trạng thái": "Khớp 100%" if n_it_raw == n_it_clean + n_it_rej else "Lệch",
        },
    ])
    ord_reasons = orders_rejected["Ly_do_bi_loc"].value_counts().reset_index() if not orders_rejected.empty else pd.DataFrame(columns=["Ly_do_bi_loc", "count"])
    ord_reasons.columns = ["Lý do bị lọc (Orders)", "Số dòng bị loại"]

    audit_data = {
        "summary": audit_summary,
        "ord_reasons": ord_reasons,
        "orders_raw": orders_raw,
        "orders_clean": orders[["order_id", "order_date", "zip", "order_status", "order_source", "region", "channel_group", "nguon_tep"]],
        "orders_rejected": orders_rejected,
        "items_raw": items_raw,
        "items_rejected": items_rejected,
    }

    try:
        with open(cache_file, "wb") as f:
            pickle.dump({"sig": folder_sig, "version": "v6_ml_weekly", "df": df, "returns": returns, "audit": audit_data}, f, protocol=pickle.HIGHEST_PROTOCOL)
    except Exception: pass
    return df, returns, audit_data


# =====================================================================
# 4. CÁC MÔ HÌNH MACHINE LEARNING (SCIKIT-LEARN)
# =====================================================================
@st.cache_data(show_spinner=False)
def run_ml_forecast_3m(monthly_df):
    if monthly_df.empty or len(monthly_df) < 4 or not HAS_SKLEARN:
        return None
    m = monthly_df.copy().reset_index(drop=True)
    m["ym_str"] = m["YearMonth"].astype(str)
    m["month_num"] = m["ym_str"].str.split("-").str[1].astype(int)
    m["quarter_num"] = ((m["month_num"] - 1) // 3) + 1
    m["t_idx"] = np.arange(len(m), dtype=float)
    m["lag1_rev"] = m["net_revenue"].shift(1).bfill()
    m["lag2_rev"] = m["net_revenue"].shift(2).bfill()

    feat_cols = ["t_idx", "month_num", "quarter_num", "lag1_rev", "lag2_rev"]
    X = m[feat_cols].to_numpy(dtype=float)
    y_rev = m["net_revenue"].to_numpy(dtype=float)
    y_gp = m["gross_profit"].to_numpy(dtype=float)
    y_ord = m["orders"].to_numpy(dtype=float)

    rf_rev = RandomForestRegressor(n_estimators=120, max_depth=6, random_state=42)
    rf_gp = RandomForestRegressor(n_estimators=120, max_depth=6, random_state=42)
    rf_ord = RandomForestRegressor(n_estimators=100, max_depth=6, random_state=42)
    rf_rev.fit(X, y_rev)
    rf_gp.fit(X, y_gp)
    rf_ord.fit(X, y_ord)

    pred_in = rf_rev.predict(X)
    r2 = float(r2_score(y_rev, pred_in))
    mape = float(mean_absolute_percentage_error(np.maximum(y_rev, 1.0), pred_in))
    resid_std = float(np.std(y_rev - pred_in))

    last_y, last_m = map(int, m["ym_str"].iloc[-1].split("-"))
    lag1, lag2 = float(y_rev[-1]), float(y_rev[-2] if len(y_rev) >= 2 else y_rev[-1])
    t_next = float(len(m))
    future_rows = []
    for _ in range(3):
        last_y, last_m = (last_y + 1, 1) if last_m == 12 else (last_y, last_m + 1)
        q_num = ((last_m - 1) // 3) + 1
        x_f = np.array([[t_next, last_m, q_num, lag1, lag2]], dtype=float)
        p_rev = max(0.0, float(rf_rev.predict(x_f)[0]))
        p_gp = float(rf_gp.predict(x_f)[0])
        p_ord = max(1, int(round(rf_ord.predict(x_f)[0])))
        future_rows.append({
            "YearMonth": f"{last_y}-{last_m:02d}",
            "rev": p_rev,
            "rev_low": max(0.0, p_rev - resid_std),
            "rev_high": p_rev + resid_std,
            "gp": p_gp,
            "orders": p_ord,
        })
        lag2, lag1 = lag1, p_rev
        t_next += 1.0

    last_actual_rev = float(y_rev[-1])
    first_chg = ((future_rows[0]["rev"] - last_actual_rev) / last_actual_rev) if last_actual_rev > 0 else 0.0
    return {"future": pd.DataFrame(future_rows), "r2": r2, "mape": mape, "first_chg": first_chg}


@st.cache_resource(show_spinner=False)
def train_ml_return_model(df_all, ret_all, sig):
    if df_all.empty or ret_all.empty or not HAS_SKLEARN:
        return None
    ret_oids = set(ret_all["order_id"].unique())
    sample_df = df_all.sample(n=min(15000, len(df_all)), random_state=42).copy()
    sample_df["is_returned"] = sample_df["order_id"].isin(ret_oids).astype(int)
    if sample_df["is_returned"].nunique() < 2:
        return None

    sample_df["disc_rate"] = np.where(sample_df["list_revenue"] > 0, (sample_df["list_revenue"] - sample_df["net_revenue"]) / sample_df["list_revenue"], 0.0)
    cats = sorted(df_all["category"].cat.categories.tolist())
    regs = sorted(df_all["region"].cat.categories.tolist())
    chans = sorted(df_all["channel_group"].cat.categories.tolist())
    promos = sorted(df_all["promo_type"].cat.categories.tolist())

    cat_map = {v: i for i, v in enumerate(cats)}
    reg_map = {v: i for i, v in enumerate(regs)}
    chan_map = {v: i for i, v in enumerate(chans)}
    promo_map = {v: i for i, v in enumerate(promos)}

    X = pd.DataFrame({
        "Danh mục": sample_df["category"].astype(str).map(cat_map).fillna(0),
        "Khu vực": sample_df["region"].astype(str).map(reg_map).fillna(0),
        "Kênh bán": sample_df["channel_group"].astype(str).map(chan_map).fillna(0),
        "Khuyến mãi": sample_df["promo_type"].astype(str).map(promo_map).fillna(0),
        "Số lượng": sample_df["quantity"].astype(float),
        "Tỷ lệ giảm giá": sample_df["disc_rate"].astype(float),
    })
    y = sample_df["is_returned"].to_numpy()

    clf = RandomForestClassifier(n_estimators=80, max_depth=7, class_weight="balanced", random_state=42, n_jobs=-1)
    clf.fit(X, y)
    imp_df = pd.DataFrame({"Yếu tố": X.columns, "Mức độ ảnh hưởng": clf.feature_importances_}).sort_values("Mức độ ảnh hưởng", ascending=True)
    return {"model": clf, "maps": (cat_map, reg_map, chan_map, promo_map), "imp": imp_df}


@st.cache_data(show_spinner=False)
def detect_weekly_anomalies(weekly_df):
    if weekly_df.empty or len(weekly_df) < 8 or not HAS_SKLEARN:
        return pd.DataFrame()
    w = weekly_df.copy().reset_index(drop=True)
    iso = IsolationForest(contamination=0.08, random_state=42)
    X = w[["net_revenue", "gross_profit", "orders", "margin"]].fillna(0.0).to_numpy(dtype=float)
    w["anomaly"] = iso.fit_predict(X)
    anom = w[w["anomaly"] == -1].copy()
    if anom.empty:
        return pd.DataFrame()
    med_rev = w["net_revenue"].median()
    anom["Nhận định AI"] = np.where(
        anom["net_revenue"] < med_rev * 0.7, "Doanh thu sụt giảm bất thường",
        np.where(anom["margin"] < 0.03, "Biên lợi nhuận giảm sâu bất thường", "Tăng trưởng / biến động đột biến")
    )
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
    ts_id = int(datetime.now().strftime("%H%M%S%f")[:9])
    oid, pid, zc = 900000000 + ts_id, f"WEB_P_{ts_id}", f"WEB_Z_{p['region']}"
    prid = f"WEB_PR_{p['promo_type']}" if p["promo_type"] != "(blank)" else None
    sheets["orders"] = pd.concat([sheets["orders"], pd.DataFrame([{"order_id": oid, "order_date": pd.to_datetime(p["order_date"]), "zip": zc, "order_status": "delivered", "order_source": p["channel_src"]}])], ignore_index=True)
    sheets["orderitems"] = pd.concat([sheets["orderitems"], pd.DataFrame([{"order_id": oid, "product_id": pid, "quantity": int(p["qty"]), "unit_price": float(p["unit_price"]), "discount_amount": float(p["discount_amt"]), "promo_id": prid}])], ignore_index=True)
    sheets["products"] = pd.concat([sheets["products"], pd.DataFrame([{"product_id": pid, "category": p["category"], "price": float(p["list_price"]), "cogs": float(p["cogs"])}])], ignore_index=True)
    sheets["geography"] = pd.concat([sheets["geography"], pd.DataFrame([{"zip": zc, "region": p["region"]}])], ignore_index=True).drop_duplicates(subset=["zip"])
    if prid:
        sheets["promotions"] = pd.concat([sheets["promotions"], pd.DataFrame([{"promo_id": prid, "promo_type": p["promo_type"]}])], ignore_index=True).drop_duplicates(subset=["promo_id"])
    _write_manual_sheets(sheets)
    return oid


def save_return_transaction(p):
    sheets = _load_existing_manual_sheets()
    rid = f"RET-WEB-{datetime.now().strftime('%Y%m%d%H%M%S')}"
    sheets["returns"] = pd.concat([sheets["returns"], pd.DataFrame([{"return_id": rid, "order_id": int(p["order_id"]), "return_date": pd.to_datetime(p["return_date"]), "return_reason": p["return_reason"], "return_quantity": int(p["return_qty"]), "refund_amount": float(p["refund_amount"])}])], ignore_index=True)
    _write_manual_sheets(sheets)
    return rid


def push_file_to_github(local_path, repo_path, commit_msg="Auto sync from Streamlit"):
    try:
        token = st.secrets.get("GITHUB_TOKEN", "")
        repo = st.secrets.get("GITHUB_REPO", "")
        branch = st.secrets.get("GITHUB_BRANCH", "main")
    except Exception:
        return False, "Chưa cấu hình Secrets (đang chạy cục bộ)."
    if not token or not repo:
        return False, "Chưa cấu hình GITHUB_TOKEN / GITHUB_REPO."

    url = f"https://api.github.com/repos/{repo}/contents/{repo_path}"
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"}
    sha = None
    res_get = requests.get(url, headers=headers, params={"ref": branch}, timeout=15)
    if res_get.status_code == 200:
        sha = res_get.json().get("sha")

    with open(local_path, "rb") as f:
        content_b64 = base64.b64encode(f.read()).decode("utf-8")

    payload = {"message": commit_msg, "content": content_b64, "branch": branch}
    if sha: payload["sha"] = sha
    res_put = requests.put(url, headers=headers, json=payload, timeout=30)
    if res_put.status_code in (200, 201):
        return True, "Đã đồng bộ vĩnh viễn lên GitHub."
    return False, f"Lỗi GitHub API ({res_put.status_code})"


def commit_transaction_to_dashboard(kind, p):
    if kind == "sale":
        oid = save_sale_transaction(p)
        _, sync_msg = push_file_to_github(manual_excel_path, "Data_Sales/Du_lieu_phat_sinh_web.xlsx", f"Add sale order #{oid}")
        net_add = float(p["qty"]) * float(p["unit_price"]) - float(p["discount_amt"])
        ts = append_update_history("Bán hàng", f"Đơn #{oid} | {p['category']} | {p['region']} | +{net_add:,.0f}", "Admin đã duyệt")
        return f"Admin đã chốt ĐƠN BÁN HÀNG #{oid} lúc {ts}. ({sync_msg})"
    if kind == "return":
        rid = save_return_transaction(p)
        _, sync_msg = push_file_to_github(manual_excel_path, "Data_Sales/Du_lieu_phat_sinh_web.xlsx", f"Add return {rid}")
        ts = append_update_history("Trả hàng", f"{rid} | Đơn #{int(p['order_id'])} | -{float(p['refund_amount']):,.0f}", "Admin đã duyệt")
        return f"Admin đã chốt ĐƠN TRẢ HÀNG {rid} lúc {ts}. ({sync_msg})"
    if kind == "excel":
        os.makedirs(data_dir, exist_ok=True)
        dest_path = os.path.join(data_dir, p["file_name"])
        if "temp_path" in p and os.path.exists(p["temp_path"]):
            shutil.move(p["temp_path"], dest_path)
        elif "file_bytes" in p:
            with open(dest_path, "wb") as f: f.write(p["file_bytes"])
        _, sync_msg = push_file_to_github(dest_path, f"Data_Sales/{p['file_name']}", f"Upload {p['file_name']}")
        ts = append_update_history("Tải tệp Excel (.xlsx)", f"Tệp: {p['file_name']} ({p['file_size_kb']:,.1f} KB)", "Admin đã duyệt")
        return f"Admin đã chốt & nạp tệp '{p['file_name']}' lúc {ts}. ({sync_msg})"
    return "Đã cập nhật."


def build_audit_excel_bytes(audit_dict):
    from openpyxl import Workbook
    wb = Workbook(write_only=True)
    for s_name, df_s in [
        ("Tong_Hop_Kiem_Toan", audit_dict["summary"]),
        ("Ly_Do_Bi_Loc", audit_dict["ord_reasons"]),
        ("Du_Lieu_Tho_Orders", audit_dict["orders_raw"]),
        ("Du_Lieu_Sach_Orders", audit_dict["orders_clean"]),
        ("Du_Lieu_Bi_Loc_Orders", audit_dict["orders_rejected"]),
    ]:
        ws = wb.create_sheet(title=s_name)
        ws.append(list(df_s.columns))
        for row in df_s.astype(object).where(pd.notna(df_s), "").itertuples(index=False, name=None):
            ws.append(list(row))
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_audit_zip_bytes(audit_dict, df_clean_all):
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("1_Tong_Hop_Kiem_Toan.csv", audit_dict["summary"].to_csv(index=False).encode("utf-8-sig"))
        zf.writestr("2_Orders_Tho_Raw.csv", audit_dict["orders_raw"].to_csv(index=False).encode("utf-8-sig"))
        zf.writestr("3_Orders_Sach_Clean.csv", audit_dict["orders_clean"].to_csv(index=False).encode("utf-8-sig"))
        zf.writestr("4_Orders_Bi_Loc_Rejected.csv", audit_dict["orders_rejected"].to_csv(index=False).encode("utf-8-sig"))
        zf.writestr("5_OrderItems_Tho_Raw.csv", audit_dict["items_raw"].to_csv(index=False).encode("utf-8-sig"))
        zf.writestr("6_OrderItems_Sach_Clean.csv", df_clean_all.to_csv(index=False).encode("utf-8-sig"))
        zf.writestr("7_OrderItems_Bi_Loc_Rejected.csv", audit_dict["items_rejected"].to_csv(index=False).encode("utf-8-sig"))
    return out.getvalue()


@st.dialog("XÁC NHẬN GIAO DỊCH (OVERVIEW)", width="large")
def open_overview_dialog(ptx):
    if is_admin:
        note = "Quyền Admin — bấm xác nhận sẽ ghi trực tiếp vào dữ liệu chính thức và đồng bộ GitHub."
        btn_txt = "Xác nhận & Ghi vào Dashboard"
    elif is_leader:
        note = "Quyền Leader — giao dịch sẽ chuyển thẳng lên hàng đợi chờ Admin phê duyệt chốt sổ."
        btn_txt = "Gửi lên Admin chốt dữ liệu"
    else:
        note = "Quyền Nhân viên — giao dịch sẽ gửi cho Leader kiểm tra (Cấp 1) trước khi chuyển Admin."
        btn_txt = "Gửi cho Leader kiểm duyệt"

    st.markdown(f"<div class='modal-subtitle'><b>{ptx['title']}</b> — {note}</div>", unsafe_allow_html=True)
    items_html = "".join([f"<div class='overview-item'><div class='overview-item-label'>{k}</div><div class='overview-item-val'>{v}</div></div>" for k, v in ptx["overview_fields"].items()])
    st.markdown(f"<div class='overview-grid'>{items_html}</div>", unsafe_allow_html=True)
    c_ok, c_can = st.columns(2, gap="medium")
    with c_ok:
        if st.button(btn_txt, key="btn_confirm_modal", use_container_width=True):
            if is_admin:
                st.session_state["last_success_msg"] = commit_transaction_to_dashboard(ptx["kind"], ptx["payload"])
                clear_cache_and_reload()
            elif is_leader:
                req_id = add_to_pending_queue(ptx, initial_stage="pending_admin")
                append_update_history(ptx["title"], f"Mã {req_id} — Leader tạo, chờ Admin duyệt", "Chờ Admin")
                st.session_state["last_success_msg"] = f"Đã gửi yêu cầu {req_id} lên Admin phê duyệt chốt dữ liệu."
            else:
                req_id = add_to_pending_queue(ptx, initial_stage="pending_leader")
                append_update_history(ptx["title"], f"Mã {req_id} — Nhân viên gửi, chờ Leader duyệt", "Chờ Leader")
                st.session_state["last_success_msg"] = f"Đã gửi yêu cầu {req_id} tới Leader kiểm tra."
            st.session_state["ocr_prefill"] = {}
            st.rerun()
    with c_can:
        if st.button("Hủy bỏ", key="btn_cancel_modal", use_container_width=True):
            st.rerun()


current_sig = get_folder_signature(data_dir)
df_main, returns, audit_data = load_and_clean_data(data_dir, cache_path, current_sig)
if df_main.empty:
    st.error("Không tìm thấy dữ liệu hợp lệ trong thư mục 'Data_Sales'.")
    st.stop()

update_history = load_json_list(log_path)
pending_queue = load_json_list(pending_path)
tasks_list = load_json_list(tasks_path)
for q in pending_queue:
    if "stage" not in q:
        q["stage"] = "pending_leader"

pending_for_leader = [q for q in pending_queue if q.get("stage") == "pending_leader"]
pending_for_admin = [q for q in pending_queue if q.get("stage") == "pending_admin"]
last_update_time = update_history[0].get("Thời gian", "Chưa có") if update_history else "Chưa có giao dịch mới"

# =====================================================================
# 5. THANH SIDEBAR: TÀI KHOẢN + 8 BỘ LỌC (CÓ LỌC TUẦN) + XUẤT BÁO CÁO
# =====================================================================
with st.sidebar:
    role_badge = {"admin": "Cấp 3 • Toàn quyền", "leader": "Cấp 2 • Duyệt & Giao việc", "staff": "Cấp 1 • Nhập liệu & Báo cáo"}[role]
    st.markdown(f"#### {st.session_state['user_name']}")
    st.caption(role_badge)
    if st.button("Đăng xuất", key="btn_logout", use_container_width=True):
        st.session_state["user_role"] = None
        st.session_state["user_name"] = ""
        st.rerun()

    st.divider()
    st.markdown("### Bộ lọc phân tích")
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

has_any_filter = any([sel_year, sel_quarter, sel_month, sel_week, sel_cat, sel_reg, sel_chan, sel_promo])
has_yearly_filter = any([sel_year, sel_cat, sel_reg, sel_chan, sel_promo])


def apply_filters(df, ignore_quarter_month=False):
    if (ignore_quarter_month and not has_yearly_filter) or (not ignore_quarter_month and not has_any_filter):
        return df
    mask = np.ones(len(df), dtype=bool)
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


df_filtered = apply_filters(df_main, ignore_quarter_month=False)
df_yearly_base = apply_filters(df_main, ignore_quarter_month=True)
df_ret_filtered = returns if not has_any_filter else (
    returns[returns["order_id"].isin(df_filtered["order_id"].unique())]
    if (not returns.empty and not df_filtered.empty)
    else pd.DataFrame(columns=["order_id", "Year", "Quarter", "YearMonth", "YearWeek", "return_reason", "refund_amount"])
)

# =====================================================================
# 6. TÍNH TOÁN KPI TỔNG, KPI TUẦN & ML DỰ BÁO
# =====================================================================
monthly = df_filtered.groupby("YearMonth", as_index=False, observed=True).agg(
    net_revenue=("net_revenue", "sum"),
    gross_profit=("gross_profit", "sum"),
    orders=("order_id", "nunique"),
).sort_values("YearMonth")
monthly["margin"] = np.where(monthly["net_revenue"] != 0, monthly["gross_profit"] / monthly["net_revenue"], 0)
monthly["aov"] = np.where(monthly["orders"] != 0, monthly["net_revenue"] / monthly["orders"], 0)

weekly = df_filtered.groupby("YearWeek", as_index=False, observed=True).agg(
    net_revenue=("net_revenue", "sum"),
    gross_profit=("gross_profit", "sum"),
    orders=("order_id", "nunique"),
    quantity=("quantity", "sum"),
).sort_values("YearWeek")
weekly["margin"] = np.where(weekly["net_revenue"] != 0, weekly["gross_profit"] / weekly["net_revenue"], 0)
weekly["aov"] = np.where(weekly["orders"] != 0, weekly["net_revenue"] / weekly["orders"], 0)

quarterly = df_filtered.groupby("Quarter", as_index=False, observed=True).agg(
    net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum")
).sort_values("Quarter")
yearly = df_yearly_base.groupby("Year", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum")).sort_values("Year")
yearly["yoy"] = yearly["net_revenue"].pct_change()
yearly_yoy = yearly.dropna(subset=["yoy"])

list_rev = df_filtered["list_revenue"].sum()
sales_net_before_ret = df_filtered["net_revenue"].sum()
total_discount = list_rev - sales_net_before_ret
total_refund = df_ret_filtered["refund_amount"].sum() if not df_ret_filtered.empty else 0.0
net_rev = sales_net_before_ret
latest_yoy = float(yearly_yoy["yoy"].iloc[-1]) if not yearly_yoy.empty else 0.0
total_cogs = df_filtered["cogs_total"].sum()
gross_profit = df_filtered["gross_profit"].sum()
profit_margin = (gross_profit / net_rev) if net_rev != 0 else 0.0
cogs_rate = (total_cogs / sales_net_before_ret) if sales_net_before_ret != 0 else 0.0
discount_rate = (total_discount / list_rev) if list_rev != 0 else 0.0
order_count = df_filtered["order_id"].nunique()
gp_per_order = (gross_profit / order_count) if order_count != 0 else 0.0
total_qty = df_filtered["quantity"].sum()
aov = (net_rev / order_count) if order_count != 0 else 0.0
upt = (total_qty / order_count) if order_count != 0 else 0.0
return_order_count = df_ret_filtered["order_id"].nunique() if not df_ret_filtered.empty else 0
return_rate = (total_refund / sales_net_before_ret) if sales_net_before_ret != 0 else 0.0

kpi_group_1 = [
    ("1. DOANH THU NIÊM YẾT", f"{list_rev:,.0f}", "Tổng SL × Giá niêm yết"),
    ("2. TỔNG TIỀN CHIẾT KHẤU", f"{total_discount:,.0f}", "Giá niêm yết − Doanh thu bán"),
    ("3. DOANH THU TRƯỚC HOÀN", f"{sales_net_before_ret:,.0f}", "Doanh thu sau chiết khấu"),
    ("4. TỔNG TIỀN HOÀN TRẢ", f"{total_refund:,.0f}", "Tổng hoàn tiền đơn trả"),
    ("5. DOANH THU THUẦN", f"{net_rev:,.0f}", "Sau chiết khấu"),
    ("6. TĂNG TRƯỞNG YOY GẦN NHẤT", f"{latest_yoy:+.1%}", "So với năm liền trước"),
]
kpi_group_2 = [
    ("7. TỔNG GIÁ VỐN (COGS)", f"{total_cogs:,.0f}", "Tổng SL × Giá vốn đơn vị"),
    ("8. LỢI NHUẬN GỘP", f"{gross_profit:,.0f}", "Doanh thu thuần − Giá vốn"),
    ("9. BIÊN LỢI NHUẬN GỘP", f"{profit_margin:.2%}", "Lợi nhuận gộp / Doanh thu thuần"),
    ("10. TỶ LỆ GIÁ VỐN", f"{cogs_rate:.1%}", "Giá vốn / Doanh thu bán"),
    ("11. TỶ LỆ GIẢM GIÁ THỰC", f"{discount_rate:.1%}", "Chiết khấu / Giá niêm yết"),
    ("12. LỢI NHUẬN TB / ĐƠN", f"{gp_per_order:,.0f}", "Lợi nhuận gộp / Số đơn"),
]
kpi_group_3 = [
    ("13. TỔNG SỐ ĐƠN HÀNG", f"{order_count:,.0f}", "Đơn hợp lệ không trùng lặp"),
    ("14. TỔNG SẢN PHẨM BÁN", f"{total_qty:,.0f}", "Tổng số lượng bán ra"),
    ("15. GIÁ TRỊ ĐƠN TB (AOV)", f"{aov:,.0f}", "Doanh thu thuần / Số đơn"),
    ("16. SẢN PHẨM TB / ĐƠN (UPT)", f"{upt:.2f}", "Tổng sản phẩm / Số đơn"),
    ("17. SỐ ĐƠN BỊ HOÀN TRẢ", f"{return_order_count:,.0f}", "Số đơn phát sinh trả hàng"),
    ("18. TỶ LỆ HOÀN TRẢ", f"{return_rate:.2%}", "Tiền hoàn trả / Doanh thu bán"),
]
all_18_kpis = kpi_group_1 + kpi_group_2 + kpi_group_3
kpi_18_df = pd.DataFrame([(t, v, s) for t, v, s in all_18_kpis], columns=["Chỉ số KPI (18 bảng)", "Giá trị", "Diễn giải / Công thức"])
top_6_kpis = [
    ("DOANH THU THUẦN", f"{net_rev:,.0f}", "Sau chiết khấu"),
    ("LỢI NHUẬN GỘP", f"{gross_profit:,.0f}", "Doanh thu thuần trừ giá vốn"),
    ("BIÊN LỢI NHUẬN", f"{profit_margin:.2%}", "Tỷ suất sinh lời gộp"),
    ("SỐ ĐƠN HÀNG", f"{order_count:,.0f}", "Đơn hợp lệ không trùng lặp"),
    ("GIÁ TRỊ ĐƠN TB (AOV)", f"{aov:,.0f}", "Doanh thu TB mỗi đơn"),
    ("TỶ LỆ GIẢM GIÁ THỰC", f"{discount_rate:.1%}", "So với tổng giá niêm yết"),
]

cat_agg = df_filtered.groupby("category", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum")).sort_values("net_revenue", ascending=False)
reg_agg = df_filtered.groupby("region", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum")).sort_values("net_revenue", ascending=False)
chan_agg = df_filtered.groupby("channel_group", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum")).sort_values("net_revenue", ascending=False)
promo = df_filtered.groupby("promo_type", as_index=False, observed=True).agg(gross_profit=("gross_profit", "sum")).sort_values("gross_profit")
ret = df_ret_filtered.groupby("return_reason", as_index=False, observed=True).agg(refund_amount=("refund_amount", "sum")).sort_values("refund_amount") if not df_ret_filtered.empty else pd.DataFrame(columns=["return_reason", "refund_amount"])

top_cat_name = str(cat_agg.iloc[0]["category"]) if not cat_agg.empty else "N/A"
top_cat_share = (cat_agg.iloc[0]["net_revenue"] / sales_net_before_ret) if (not cat_agg.empty and sales_net_before_ret > 0) else 0
top_reg_name = str(reg_agg.iloc[0]["region"]) if not reg_agg.empty else "N/A"
top_chan_name = str(chan_agg.iloc[0]["channel_group"]) if not chan_agg.empty else "N/A"

ml_fc = run_ml_forecast_3m(monthly)
next_m_label = ml_fc["future"].iloc[0]["YearMonth"] if ml_fc else "N/A"
next_m_rev = ml_fc["future"].iloc[0]["rev"] if ml_fc else 0.0
next_m_chg = ml_fc["first_chg"] if ml_fc else 0.0


def make_bar_labeled(x, y, title, orientation="v", color_neg=False, is_percent=False):
    colors = [T["bar_neg"] if (color_neg and val < 0) else T["bar_pos"] for val in y]
    labels = [f"{v:.1%}" if is_percent else fmt_short(v) for v in y]
    fig = go.Figure(go.Bar(
        x=x if orientation == "v" else y, y=y if orientation == "v" else x, orientation=orientation,
        marker=dict(color=colors), text=labels, textposition="outside", textfont=dict(size=10.5, color=T["text"]), cliponaxis=False,
    ))
    fig.update_layout(
        title=dict(text=f"<b>{title}</b>", x=0.01, font=dict(size=14, color=T["text"])), height=335,
        margin=dict(l=125 if orientation == "h" else 60, r=55 if orientation == "h" else 24, t=54, b=36),
        plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]),
        xaxis=dict(automargin=True, showgrid=(orientation == "h"), gridcolor=T["grid"], zerolinecolor=T["zero"], tickfont=dict(color=T["tick"], size=11)),
        yaxis=dict(automargin=True, showgrid=(orientation == "v"), gridcolor=T["grid"], zerolinecolor=T["zero"], tickfont=dict(color=T["tick"], size=11)),
    )
    return fig


fig_combo_m = make_subplots(specs=[[{"secondary_y": True}]])
fig_combo_m.add_trace(go.Bar(name="Doanh thu thuần", x=monthly["YearMonth"].astype(str), y=monthly["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in monthly["net_revenue"]], textposition="outside", textfont=dict(size=9, color=T["text"]), cliponaxis=False), secondary_y=False)
fig_combo_m.add_trace(go.Scatter(name="Biên lợi nhuận (%)", x=monthly["YearMonth"].astype(str), y=monthly["margin"], mode="lines+markers+text", line=dict(color=T["line_color"], width=2.5), text=[f"{v:.0%}" for v in monthly["margin"]], textposition="top center", textfont=dict(size=9, color=T["line_color"])), secondary_y=True)
fig_combo_m.update_layout(title=dict(text="<b>Doanh thu thuần & Biên lợi nhuận (%) theo tháng</b>", x=0.01, font=dict(size=14, color=T["text"])), height=345, margin=dict(l=55, r=45, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
fig_combo_m.update_yaxes(showgrid=True, gridcolor=T["grid"], tickfont=dict(color=T["tick"]), secondary_y=False)
fig_combo_m.update_yaxes(showgrid=False, tickformat=".0%", tickfont=dict(color=T["line_color"]), secondary_y=True)

fig_combo_y = make_subplots(specs=[[{"secondary_y": True}]])
fig_combo_y.add_trace(go.Bar(name="Doanh thu năm", x=yearly["Year"].astype(str), y=yearly["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in yearly["net_revenue"]], textposition="outside", textfont=dict(size=10.5, color=T["text"]), cliponaxis=False), secondary_y=False)
fig_combo_y.add_trace(go.Scatter(name="Tăng trưởng YoY (%)", x=yearly["Year"].astype(str), y=yearly["yoy"], mode="lines+markers+text", line=dict(color=T["line_warn"], width=2.8), text=[f"{v:+.1%}" if pd.notna(v) else "" for v in yearly["yoy"]], textposition="top center", textfont=dict(size=10.5, color=T["line_warn"])), secondary_y=True)
fig_combo_y.update_layout(title=dict(text="<b>Doanh thu thuần theo năm & Tăng trưởng YoY (%)</b>", x=0.01, font=dict(size=14, color=T["text"])), height=345, margin=dict(l=55, r=45, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
fig_combo_y.update_yaxes(showgrid=True, gridcolor=T["grid"], tickfont=dict(color=T["tick"]), secondary_y=False)
fig_combo_y.update_yaxes(showgrid=False, tickformat=".0%", tickfont=dict(color=T["line_warn"]), secondary_y=True)

fig_qtr = go.Figure()
fig_qtr.add_trace(go.Bar(name="Doanh thu thuần", x=quarterly["Quarter"].astype(str), y=quarterly["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in quarterly["net_revenue"]], textposition="outside", cliponaxis=False))
fig_qtr.add_trace(go.Bar(name="Lợi nhuận gộp", x=quarterly["Quarter"].astype(str), y=quarterly["gross_profit"], marker_color=T["line_color"], text=[fmt_short(v) for v in quarterly["gross_profit"]], textposition="outside", cliponaxis=False))
fig_qtr.update_layout(barmode="group", title=dict(text="<b>Doanh thu thuần & Lợi nhuận gộp theo Quý</b>", x=0.01, font=dict(size=14, color=T["text"])), height=345, margin=dict(l=55, r=20, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"], tickfont=dict(color=T["tick"])), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))

fig_ord_aov = make_subplots(specs=[[{"secondary_y": True}]])
fig_ord_aov.add_trace(go.Bar(name="Số đơn hàng", x=monthly["YearMonth"].astype(str), y=monthly["orders"], marker_color=T["line_color"], text=[fmt_short(v) for v in monthly["orders"]], textposition="outside", textfont=dict(size=9, color=T["text"]), cliponaxis=False), secondary_y=False)
fig_ord_aov.add_trace(go.Scatter(name="Giá trị đơn TB (AOV)", x=monthly["YearMonth"].astype(str), y=monthly["aov"], mode="lines+markers+text", line=dict(color=T["line_warn"], width=2.5), text=[fmt_short(v) for v in monthly["aov"]], textposition="top center", textfont=dict(size=9, color=T["line_warn"])), secondary_y=True)
fig_ord_aov.update_layout(title=dict(text="<b>Số đơn hàng & Giá trị đơn trung bình (AOV) theo tháng</b>", x=0.01, font=dict(size=14, color=T["text"])), height=345, margin=dict(l=55, r=45, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
fig_ord_aov.update_yaxes(showgrid=True, gridcolor=T["grid"], tickfont=dict(color=T["tick"]), secondary_y=False)
fig_ord_aov.update_yaxes(showgrid=False, tickfont=dict(color=T["line_warn"]), secondary_y=True)

fig_donut_ov = go.Figure(go.Pie(labels=cat_agg["category"].astype(str), values=cat_agg["net_revenue"], hole=0.52, textinfo="label+percent", texttemplate="<b>%{label}</b><br>%{percent}", marker=dict(colors=["#059669", "#2563eb", "#d97706", "#7c3aed", "#0891b2"])))
fig_donut_ov.update_layout(title=dict(text="<b>Cơ cấu Doanh thu theo Danh mục sản phẩm</b>", x=0.01, font=dict(size=14, color=T["text"])), height=345, margin=dict(l=20, r=20, t=50, b=20), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), showlegend=False)

fig_chan_ov = go.Figure()
fig_chan_ov.add_trace(go.Bar(name="Doanh thu thuần", x=chan_agg["channel_group"].astype(str), y=chan_agg["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in chan_agg["net_revenue"]], textposition="outside", cliponaxis=False))
fig_chan_ov.add_trace(go.Bar(name="Lợi nhuận gộp", x=chan_agg["channel_group"].astype(str), y=chan_agg["gross_profit"], marker_color=T["line_color"], text=[fmt_short(v) for v in chan_agg["gross_profit"]], textposition="outside", cliponaxis=False))
fig_chan_ov.update_layout(barmode="group", title=dict(text="<b>Doanh thu & Lợi nhuận theo Kênh bán hàng</b>", x=0.01, font=dict(size=14, color=T["text"])), height=345, margin=dict(l=55, r=20, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"], tickfont=dict(color=T["tick"])), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))

fig_promo = make_bar_labeled(promo["promo_type"].astype(str), promo["gross_profit"], "Lợi nhuận gộp theo loại khuyến mãi", orientation="h", color_neg=True)
fig_ret = make_bar_labeled(ret["return_reason"].astype(str), ret["refund_amount"], "Tiền hoàn trả theo lý do", orientation="h")

charts_to_export = [
    ("Doanh thu thuần & Biên lợi nhuận (%) theo tháng", fig_combo_m),
    ("Doanh thu thuần theo năm & Tăng trưởng YoY (%)", fig_combo_y),
    ("Doanh thu thuần & Lợi nhuận gộp theo Quý", fig_qtr),
    ("Số đơn hàng & Giá trị đơn trung bình (AOV) theo tháng", fig_ord_aov),
    ("Cơ cấu Doanh thu theo Danh mục sản phẩm", fig_donut_ov),
    ("Doanh thu & Lợi nhuận theo Kênh bán hàng", fig_chan_ov),
    ("Lợi nhuận gộp theo loại khuyến mãi", fig_promo),
    ("Tiền hoàn trả theo lý do", fig_ret),
]
filter_info = f"Năm: {sel_year or 'Tất cả'} • Quý: {sel_quarter or 'Tất cả'} • Tháng: {sel_month or 'Tất cả'} • Tuần: {sel_week or 'Tất cả'} • Danh mục: {sel_cat or 'Tất cả'} • Khu vực: {sel_reg or 'Tất cả'} • Kênh: {sel_chan or 'Tất cả'} • KM: {sel_promo or 'Tất cả'}"

# Ngữ cảnh dữ liệu cung cấp cho Trợ lý AI
ai_data_context = (
    f"- Phạm vi đang lọc: {filter_info}\n"
    f"- Doanh thu thuần: {net_rev:,.0f} | Lợi nhuận gộp: {gross_profit:,.0f} | Biên LN: {profit_margin:.2%}\n"
    f"- Tổng giá vốn (COGS): {total_cogs:,.0f} | Chiết khấu: {total_discount:,.0f} ({discount_rate:.1%})\n"
    f"- Số đơn hàng: {order_count:,.0f} | AOV: {aov:,.0f} | UPT: {upt:.2f} | Tăng trưởng YoY gần nhất: {latest_yoy:+.1%}\n"
    f"- Hoàn trả: {return_order_count:,.0f} đơn | Tiền hoàn: {total_refund:,.0f} ({return_rate:.2%})\n"
    f"- Danh mục dẫn đầu: {top_cat_name} ({top_cat_share:.1%}) | Khu vực mạnh nhất: {top_reg_name} | Kênh chủ lực: {top_chan_name}\n"
    f"- Lợi nhuận theo khuyến mãi: {promo.to_dict(orient='records')}\n"
    f"- Top lý do hoàn trả: {ret.tail(3).to_dict(orient='records')}\n"
    f"- Dự báo ML tháng {next_m_label}: Doanh thu {next_m_rev:,.0f} ({next_m_chg:+.1%})\n"
)


# =====================================================================
# 7. XUẤT BÁO CÁO WORD & EXCEL
# =====================================================================
def create_word_report():
    from docx import Document
    from docx.shared import Inches
    doc = Document()
    doc.add_heading("COOLMATE - BÁO CÁO PHÂN TÍCH & DỰ BÁO BÁN HÀNG (AI/ML)", level=1)
    doc.add_paragraph(f"Phạm vi lọc: {filter_info} | Cập nhật: {last_update_time}")
    doc.add_heading("1. Bảng tổng hợp 18 chỉ số KPI", level=2)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    for i, h in enumerate(["Chỉ số KPI", "Giá trị", "Diễn giải"]): table.rows[0].cells[i].text = h
    for title, val, sub in all_18_kpis:
        r = table.add_row().cells
        r[0].text, r[1].text, r[2].text = str(title), str(val), str(sub)
    if ml_fc:
        doc.add_heading("2. Dự báo Machine Learning (Random Forest - 3 tháng tới)", level=2)
        doc.add_paragraph(f"Độ chính xác mô hình: R² = {ml_fc['r2']:.2%} | Sai số MAPE = {ml_fc['mape']:.2%}")
        for _, row in ml_fc["future"].iterrows():
            doc.add_paragraph(f"- Tháng {row['YearMonth']}: Doanh thu dự báo {row['rev']:,.0f} | Lợi nhuận gộp {row['gp']:,.0f} | Số đơn {int(row['orders']):,}")
    doc.add_heading("3. Hệ thống 8 biểu đồ phân tích", level=2)
    for chart_title, fig in charts_to_export:
        doc.add_paragraph(chart_title, style="Heading 3")
        doc.add_picture(io.BytesIO(fig.to_image(format="png", width=960, height=450, scale=2)), width=Inches(6.2))
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def create_excel_report():
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Font, PatternFill, Alignment
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        kpi_18_df.to_excel(writer, sheet_name="18_Bang_KPI", startrow=3, index=False)
        ws = writer.sheets["18_Bang_KPI"]
        ws["A1"], ws["A2"] = "COOLMATE - BÁO CÁO BÁN HÀNG (18 KPI & AI/ML)", f"Phạm vi: {filter_info}"
        ws["A1"].font = Font(size=15, bold=True, color="0F3D2E")
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 30, 20, 34
        hfill = PatternFill(start_color="0F3D2E", end_color="0F3D2E", fill_type="solid")
        for cell in (ws["A4"], ws["B4"], ws["C4"]):
            cell.fill, cell.font, cell.alignment = hfill, Font(bold=True, color="FFFFFF"), Alignment(horizontal="center")
        for idx, (_, fig) in enumerate(charts_to_export):
            xl_img = XLImage(io.BytesIO(fig.to_image(format="png", width=880, height=410, scale=1.5)))
            xl_img.width, xl_img.height = 540, 260
            ws.add_image(xl_img, f"E{4 + idx * 17}")
        if ml_fc:
            ml_fc["future"].to_excel(writer, sheet_name="ML_Du_Bao_3_Thang", index=False)
        weekly.to_excel(writer, sheet_name="KPI_Theo_Tuan", index=False)
        monthly.to_excel(writer, sheet_name="Theo_Thang", index=False)
        yearly.to_excel(writer, sheet_name="Theo_Nam_YoY", index=False)
        promo.to_excel(writer, sheet_name="Khuyen_Mai", index=False)
        ret.to_excel(writer, sheet_name="Hoan_Tra", index=False)
    return out.getvalue()


if clicked_word:
    with sidebar_dl_placeholder.container():
        with st.spinner("Đang tạo Word..."):
            try:
                st.download_button("Tải file Word (.docx)", data=create_word_report(), file_name="COOLMATE_Bao_Cao_AI.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
            except Exception as e:
                st.error(f"Lỗi: {e}")

if clicked_excel:
    with sidebar_dl_placeholder.container():
        with st.spinner("Đang tạo Excel..."):
            try:
                st.download_button("Tải file Excel (.xlsx)", data=create_excel_report(), file_name="COOLMATE_Bao_Cao_AI.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            except Exception as e:
                st.error(f"Lỗi: {e}")

# =====================================================================
# 8. THANH ĐIỀU HƯỚNG 7 MỤC (CÓ TRỢ LÝ AI)
# =====================================================================
my_pending_cnt = len(pending_for_admin) if is_admin else (len(pending_for_leader) if is_leader else len(pending_queue))
pending_badge = f" ({my_pending_cnt})" if my_pending_cnt else ""
task_report_cnt = len([t for t in tasks_list if t.get("status") == "Chờ Leader duyệt"])
task_badge = f" ({task_report_cnt})" if (is_leader and task_report_cnt) else ""

nav_items = [
    "TỔNG QUAN",
    "KPI TỔNG & TUẦN",
    "DỰ BÁO ML & RỦI RO",
    "TRỢ LÝ AI",
    "PHÂN CÔNG & BÁO CÁO",
    "PHÁT SINH & DATA FLOW",
    "BẢNG SỐ LIỆU",
]
col_logo, col_nav, col_ref = st.columns([1.3, 6.8, 0.4], vertical_alignment="center")

with col_logo:
    st.markdown(render_coolmate_logo(), unsafe_allow_html=True)
with col_nav:
    for idx, (ncol, item) in enumerate(zip(st.columns(len(nav_items), gap="small"), nav_items)):
        label = f"{item}{pending_badge}" if item == "PHÁT SINH & DATA FLOW" else (f"{item}{task_badge}" if item == "PHÂN CÔNG & BÁO CÁO" else item)
        with ncol:
            if st.button(label, key=f"nav_active_{idx}" if st.session_state["active_page"] == item else f"nav_{idx}", use_container_width=True):
                st.session_state["active_page"] = item
                st.rerun()
with col_ref:
    if st.button("\u200b", key="btn_refresh", help="Làm mới dữ liệu từ Data_Sales", use_container_width=True):
        clear_cache_and_reload()
        st.rerun()

st.markdown(f"<div class='filter-pill-bar'><div><b>Phạm vi dữ liệu:</b> &nbsp;{filter_info}</div><div class='time-badge'>{st.session_state['user_name']} • Cập nhật: {last_update_time}</div></div>", unsafe_allow_html=True)

if is_leader and pending_for_leader:
    st.markdown(f"<div class='pending-alert'>THÔNG BÁO LEADER: Có {len(pending_for_leader)} giao dịch từ Nhân viên đang chờ Leader kiểm duyệt (Cấp 1). Vào mục PHÁT SINH & DATA FLOW.</div>", unsafe_allow_html=True)
if is_admin and pending_for_admin:
    st.markdown(f"<div class='pending-alert'>THÔNG BÁO ADMIN: Có {len(pending_for_admin)} giao dịch đã qua Leader đang chờ Admin phê duyệt chốt sổ (Cấp 2). Vào mục PHÁT SINH & DATA FLOW.</div>", unsafe_allow_html=True)
if "last_success_msg" in st.session_state:
    st.success(st.session_state.pop("last_success_msg"))

# =====================================================================
# 9. NỘI DUNG TỪNG TRANG
# =====================================================================
page = st.session_state["active_page"]

if page == "TỔNG QUAN":
    for col, (title, val, sub) in zip(st.columns(6), top_6_kpis):
        with col:
            st.markdown(f"<div class='kpi-card'><div class='kpi-label'>{title}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)
    st.markdown(f"""
    <div class="insight-strip">
        <div class="insight-item"><div class="insight-label">Danh mục dẫn đầu</div><div class="insight-val">{top_cat_name} ({top_cat_share:.1%})</div></div>
        <div class="insight-item"><div class="insight-label">Khu vực mạnh nhất</div><div class="insight-val">{top_reg_name}</div></div>
        <div class="insight-item"><div class="insight-label">Kênh bán chủ lực</div><div class="insight-val">{top_chan_name}</div></div>
        <div class="insight-item"><div class="insight-label">Dự báo ML tháng {next_m_label}</div><div class="insight-val">{fmt_short(next_m_rev)} ({next_m_chg:+.1%})</div></div>
    </div>""", unsafe_allow_html=True)
    for left_fig, right_fig in [(fig_combo_m, fig_combo_y), (fig_qtr, fig_ord_aov), (fig_donut_ov, fig_chan_ov), (fig_promo, fig_ret)]:
        c1, c2 = st.columns(2)
        with c1:
            with st.container(border=True): st.plotly_chart(left_fig, use_container_width=True, theme=None)
        with c2:
            with st.container(border=True): st.plotly_chart(right_fig, use_container_width=True, theme=None)

elif page == "KPI TỔNG & TUẦN":
    with st.container(border=True):
        st.markdown("#### A. Hiệu suất KPI theo Tuần (Weekly KPI — Tuần gần nhất so với tuần liền trước)")
        if not weekly.empty:
            w_last = weekly.iloc[-1]
            w_prev = weekly.iloc[-2] if len(weekly) >= 2 else w_last
            def _wow(cur, prv):
                return f"{((cur - prv) / prv):+.1%} vs tuần trước" if prv != 0 else "Tuần đầu tiên"

            w_ret_last = df_ret_filtered[df_ret_filtered["YearWeek"] == w_last["YearWeek"]]["refund_amount"].sum() if not df_ret_filtered.empty else 0.0
            wk_cards = [
                (f"DOANH THU TUẦN ({w_last['YearWeek']})", f"{w_last['net_revenue']:,.0f}", _wow(w_last["net_revenue"], w_prev["net_revenue"]), ""),
                ("LỢI NHUẬN GỘP TUẦN", f"{w_last['gross_profit']:,.0f}", _wow(w_last["gross_profit"], w_prev["gross_profit"]), ""),
                ("BIÊN LỢI NHUẬN TUẦN", f"{w_last['margin']:.2%}", f"Tuần trước: {w_prev['margin']:.2%}", "kpi-card-blue"),
                ("SỐ ĐƠN HÀNG TUẦN", f"{int(w_last['orders']):,}", _wow(w_last["orders"], w_prev["orders"]), "kpi-card-blue"),
                ("GIÁ TRỊ ĐƠN TB (AOV)", f"{w_last['aov']:,.0f}", _wow(w_last["aov"], w_prev["aov"]), ""),
                ("TIỀN HOÀN TRẢ TUẦN", f"{w_ret_last:,.0f}", f"Tổng SP bán: {int(w_last['quantity']):,}", "kpi-card-amber"),
            ]
            for col, (lbl, val, sub, cls) in zip(st.columns(6), wk_cards):
                with col:
                    st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)

            st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
            wk_tail = weekly.tail(16)
            fig_wk = make_subplots(specs=[[{"secondary_y": True}]])
            fig_wk.add_trace(go.Bar(name="Doanh thu tuần", x=wk_tail["YearWeek"].astype(str), y=wk_tail["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in wk_tail["net_revenue"]], textposition="outside", cliponaxis=False), secondary_y=False)
            fig_wk.add_trace(go.Scatter(name="Số đơn hàng tuần", x=wk_tail["YearWeek"].astype(str), y=wk_tail["orders"], mode="lines+markers+text", line=dict(color=T["line_color"], width=2.5), text=[f"{int(v):,}" for v in wk_tail["orders"]], textposition="top center", textfont=dict(size=9.5, color=T["line_color"])), secondary_y=True)
            fig_wk.update_layout(title=dict(text="<b>Xu hướng Doanh thu thuần & Số đơn hàng (16 tuần gần nhất)</b>", x=0.01, font=dict(size=14, color=T["text"])), height=320, margin=dict(l=55, r=45, t=54, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            fig_wk.update_yaxes(showgrid=True, gridcolor=T["grid"], tickfont=dict(color=T["tick"]), secondary_y=False)
            fig_wk.update_yaxes(showgrid=False, tickfont=dict(color=T["line_color"]), secondary_y=True)
            st.plotly_chart(fig_wk, use_container_width=True, theme=None)

            with st.expander("Xem bảng chi tiết KPI theo từng tuần & Tải CSV"):
                st.dataframe(weekly.sort_values("YearWeek", ascending=False), use_container_width=True, hide_index=True)
                st.download_button("Tải CSV KPI Tuần", data=weekly.to_csv(index=False).encode("utf-8-sig"), file_name="COOLMATE_KPI_Tuan.csv", mime="text/csv")

    st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)
    st.markdown("#### B. Hệ thống 18 chỉ số KPI Tổng hợp (Đồng bộ 100% Excel)")
    for grp_title, grp_data, cls in [
        ("**Nhóm 1: Doanh thu & Tăng trưởng (KPI 1 – 6)**", kpi_group_1, ""),
        ("**Nhóm 2: Lợi nhuận & Chi phí (KPI 7 – 12)**", kpi_group_2, "kpi-card-blue"),
        ("**Nhóm 3: Đơn hàng, Sản phẩm & Hoàn trả (KPI 13 – 18)**", kpi_group_3, "kpi-card-amber"),
    ]:
        st.markdown(grp_title)
        for col, (title, val, sub) in zip(st.columns(6), grp_data):
            with col: st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{title}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)
        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown("#### Bảng tổng hợp 18 chỉ số KPI chuẩn báo cáo")
        st.dataframe(kpi_18_df, use_container_width=True, hide_index=True)
        st.download_button("Tải CSV 18 Bảng KPI", data=kpi_18_df.to_csv(index=False).encode("utf-8-sig"), file_name="COOLMATE_18_KPI.csv", mime="text/csv")

elif page == "DỰ BÁO ML & RỦI RO":
    if not HAS_SKLEARN:
        st.warning("Chưa cài thư viện `scikit-learn`. Hãy thêm `scikit-learn` vào `requirements.txt` để bật các mô hình Machine Learning.")

    # ML 1: DỰ BÁO 3 THÁNG TƯƠNG LAI
    with st.container(border=True):
        st.markdown("#### 1. Dự báo Doanh thu & Lợi nhuận 3 tháng tương lai (ML — Random Forest Regressor)")
        if ml_fc:
            fut = ml_fc["future"]
            f1 = fut.iloc[0]
            st.caption(f"Mô hình học quy luật mùa vụ (Tháng, Quý) và độ trễ (Lag-1, Lag-2) | Độ phù hợp R² = {ml_fc['r2']:.2%} | Sai số MAPE = {ml_fc['mape']:.2%}")
            for col, (lbl, val, sub, cls) in zip(st.columns(4, gap="small"), [
                (f"DỰ BÁO THÁNG {f1['YearMonth']}", f"{f1['rev']:,.0f}", f"Biến động: {ml_fc['first_chg']:+.1%} vs tháng gần nhất", ""),
                ("TỔNG DỰ BÁO 3 THÁNG TỚI", f"{fut['rev'].sum():,.0f}", f"Lợi nhuận dự kiến: {fut['gp'].sum():,.0f}", "kpi-card-blue"),
                ("ĐỘ CHÍNH XÁC MÔ HÌNH (R²)", f"{ml_fc['r2']:.2%}", f"Sai số MAPE: {ml_fc['mape']:.2%}", ""),
                (f"DỰ BÁO SỐ ĐƠN ({f1['YearMonth']})", f"{int(f1['orders']):,}", f"3 tháng tới: {int(fut['orders'].sum()):,} đơn", "kpi-card-amber"),
            ]):
                with col:
                    st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)

            st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
            m_tail = monthly.tail(12)
            fig_fc = go.Figure()
            fig_fc.add_trace(go.Scatter(name="Thực tế (12 tháng gần nhất)", x=m_tail["YearMonth"].astype(str), y=m_tail["net_revenue"], mode="lines+markers+text", line=dict(color=T["bar_pos"], width=3), text=[fmt_short(v) for v in m_tail["net_revenue"]], textposition="top center", textfont=dict(size=9.5, color=T["text"])))
            x_f = [str(m_tail["YearMonth"].iloc[-1])] + fut["YearMonth"].tolist()
            y_f = [float(m_tail["net_revenue"].iloc[-1])] + fut["rev"].tolist()
            fig_fc.add_trace(go.Scatter(name="Dự báo ML (3 tháng tới)", x=x_f, y=y_f, mode="lines+markers+text", line=dict(color=T["line_color"], width=3, dash="dash"), marker=dict(size=9, symbol="diamond", color=T["line_color"]), text=[""] + [fmt_short(v) for v in fut["rev"]], textposition="top center", textfont=dict(size=10, color=T["line_color"])))
            fig_fc.add_trace(go.Scatter(name="Vùng tin cậy (±1 SD)", x=fut["YearMonth"].tolist() + fut["YearMonth"].tolist()[::-1], y=fut["rev_high"].tolist() + fut["rev_low"].tolist()[::-1], fill="toself", fillcolor="rgba(37, 99, 235, 0.12)", line=dict(color="rgba(255,255,255,0)"), hoverinfo="skip"))
            fig_fc.update_layout(title=dict(text="<b>Biểu đồ Quá khứ & Dự báo Machine Learning 3 tháng tương lai</b>", x=0.01, font=dict(size=14, color=T["text"])), height=330, margin=dict(l=55, r=40, t=54, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"], tickfont=dict(color=T["tick"])), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            st.plotly_chart(fig_fc, use_container_width=True, theme=None)

            fut_disp = fut.copy()
            fut_disp.columns = ["Tháng dự báo", "Doanh thu dự báo", "Kịch bản Thận trọng", "Kịch bản Lạc quan", "Lợi nhuận gộp dự báo", "Số đơn dự báo"]
            st.dataframe(fut_disp, use_container_width=True, hide_index=True)

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    # TÍNH NĂNG 3: PHÒNG GIẢ LẬP KỊCH BẢN KINH DOANH (WHAT-IF STRATEGY SIMULATOR)
    with st.container(border=True):
        st.markdown("#### 2. Phòng giả lập Kịch bản Chiến lược Tương lai (What-If Strategy Simulator)")
        st.caption("Kéo các thanh trượt để mô phỏng tác động của quyết định quản trị (giá bán, chiết khấu, sản lượng, hoàn trả) lên Doanh thu & Lợi nhuận gộp:")
        w1, w2, w3, w4 = st.columns(4, gap="medium")
        with w1: chg_price = st.slider("Điều chỉnh Giá bán (%)", -15, 20, 2, key="wf_price") / 100.0
        with w2: chg_disc = st.slider("Thay đổi Chiết khấu (%)", -50, 50, -15, key="wf_disc") / 100.0
        with w3: chg_vol = st.slider("Tăng/Giảm Sản lượng (%)", -30, 50, 10, key="wf_vol") / 100.0
        with w4: chg_ret = st.slider("Thay đổi Hoàn trả (%)", -50, 30, -20, key="wf_ret") / 100.0

        sim_list_rev = list_rev * (1 + chg_price) * (1 + chg_vol)
        sim_discount = total_discount * (1 + chg_disc) * (1 + chg_vol)
        sim_net_rev = max(0.0, sim_list_rev - sim_discount)
        sim_cogs = total_cogs * (1 + chg_vol)
        sim_gp = sim_net_rev - sim_cogs
        sim_margin = (sim_gp / sim_net_rev) if sim_net_rev > 0 else 0.0
        sim_refund = max(0.0, total_refund * (1 + chg_ret))

        for col, (lbl, val, sub, cls) in zip(st.columns(4, gap="small"), [
            ("DOANH THU GIẢ LẬP", f"{sim_net_rev:,.0f}", f"Chênh lệch: {sim_net_rev - net_rev:+,.0f} ({((sim_net_rev - net_rev)/net_rev if net_rev else 0):+.1%})", ""),
            ("LỢI NHUẬN GỘP GIẢ LẬP", f"{sim_gp:,.0f}", f"Chênh lệch: {sim_gp - gross_profit:+,.0f} ({((sim_gp - gross_profit)/gross_profit if gross_profit else 0):+.1%})", "kpi-card-blue"),
            ("BIÊN LỢI NHUẬN MỚI", f"{sim_margin:.2%}", f"Hiện tại: {profit_margin:.2%} ({(sim_margin - profit_margin)*100:+.2f}% điểm)", ""),
            ("TIỀN HOÀN TRẢ GIẢ LẬP", f"{sim_refund:,.0f}", f"Tiết kiệm được: {total_refund - sim_refund:+,.0f}", "kpi-card-amber"),
        ]):
            with col:
                st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)

        fig_wf = go.Figure()
        fig_wf.add_trace(go.Bar(name="Thực tế hiện tại", x=["Doanh thu thuần", "Lợi nhuận gộp", "Tiền hoàn trả"], y=[net_rev, gross_profit, total_refund], marker_color="#94a3b8", text=[fmt_short(net_rev), fmt_short(gross_profit), fmt_short(total_refund)], textposition="outside", cliponaxis=False))
        fig_wf.add_trace(go.Bar(name="Kịch bản Giả lập", x=["Doanh thu thuần", "Lợi nhuận gộp", "Tiền hoàn trả"], y=[sim_net_rev, sim_gp, sim_refund], marker_color=T["bar_pos"], text=[fmt_short(sim_net_rev), fmt_short(sim_gp), fmt_short(sim_refund)], textposition="outside", cliponaxis=False))
        fig_wf.update_layout(barmode="group", title=dict(text="<b>So sánh Thực tế vs. Kịch bản Chiến lược Giả lập</b>", x=0.01, font=dict(size=14, color=T["text"])), height=300, margin=dict(l=55, r=20, t=52, b=30), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"], tickfont=dict(color=T["tick"])), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
        st.plotly_chart(fig_wf, use_container_width=True, theme=None)

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    # ML 2: DỰ ĐOÁN RỦI RO HOÀN TRẢ ĐƠN HÀNG
    with st.container(border=True):
        st.markdown("#### 3. Mô phỏng Dự đoán Rủi ro Hoàn trả đơn hàng mới (ML — Random Forest Classifier)")
        ret_ml = train_ml_return_model(df_main, returns, current_sig)
        if ret_ml:
            c_sim, c_imp = st.columns([1.15, 1], gap="large")
            with c_sim:
                s1, s2 = st.columns(2)
                with s1:
                    sim_cat = st.selectbox("Danh mục sản phẩm", sorted(df_main["category"].cat.categories.tolist()), key="sim_cat")
                    sim_reg = st.selectbox("Khu vực giao hàng", sorted(df_main["region"].cat.categories.tolist()), key="sim_reg")
                    sim_qty = st.number_input("Số lượng sản phẩm / đơn", min_value=1, max_value=50, value=2, key="sim_qty")
                with s2:
                    sim_chan = st.selectbox("Kênh bán hàng", sorted(df_main["channel_group"].cat.categories.tolist()), key="sim_chan")
                    sim_promo = st.selectbox("Loại khuyến mãi", sorted(df_main["promo_type"].cat.categories.tolist()), key="sim_promo")
                    sim_disc = st.slider("Tỷ lệ giảm giá dự kiến (%)", min_value=0, max_value=70, value=15, key="sim_disc") / 100.0

                cat_m, reg_m, chan_m, promo_m = ret_ml["maps"]
                x_sim = pd.DataFrame([{
                    "Danh mục": cat_m.get(sim_cat, 0), "Khu vực": reg_m.get(sim_reg, 0),
                    "Kênh bán": chan_m.get(sim_chan, 0), "Khuyến mãi": promo_m.get(sim_promo, 0),
                    "Số lượng": float(sim_qty), "Tỷ lệ giảm giá": float(sim_disc),
                }])
                prob = float(ret_ml["model"].predict_proba(x_sim)[0][1])
                if prob >= 0.45:
                    risk_lbl, risk_cls, advice = "RỦI RO CAO", "kpi-card-red", "Cần kiểm soát kỹ tư vấn size & chất lượng đóng gói trước khi chạy chiến dịch này."
                elif prob >= 0.25:
                    risk_lbl, risk_cls, advice = "RỦI RO TRUNG BÌNH", "kpi-card-amber", "Nên theo dõi tỷ lệ hoàn hàng trong 3 ngày đầu triển khai."
                else:
                    risk_lbl, risk_cls, advice = "AN TOÀN (RỦI RO THẤP)", "", "Cấu hình đơn hàng tối ưu, có thể đẩy mạnh ngân sách."
                st.markdown(f"<div class='kpi-card {risk_cls}' style='margin-top:8px;'><div class='kpi-label'>XÁC SUẤT HOÀN TRẢ DỰ ĐOÁN BỞI AI</div><div class='kpi-value'>{prob:.1%} — {risk_lbl}</div><div class='kpi-sub'>{advice}</div></div>", unsafe_allow_html=True)
            with c_imp:
                imp_df = ret_ml["imp"]
                st.plotly_chart(make_bar_labeled(imp_df["Yếu tố"], imp_df["Mức độ ảnh hưởng"], "Mức độ ảnh hưởng đến tỷ lệ hoàn trả (Feature Importance)", orientation="h", is_percent=True), use_container_width=True, theme=None)

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    # ML 3: PHÁT HIỆN BẤT THƯỜNG & BẢNG RỦI RO
    with st.container(border=True):
        st.markdown("#### 4. Phát hiện Tuần bất thường tự động (ML — Isolation Forest) & Bảng Đánh giá Rủi ro")
        anom_df = detect_weekly_anomalies(weekly)
        if not anom_df.empty:
            st.caption(f"Thuật toán Isolation Forest phát hiện **{len(anom_df)} tuần** có biến động bất thường:")
            st.dataframe(anom_df.head(8), use_container_width=True, hide_index=True)

        neg_promos = promo[promo["gross_profit"] < 0]
        neg_months = monthly[monthly["margin"] < 0]
        top_ret_reason = str(ret.iloc[-1]["return_reason"]) if not ret.empty else "Không có"
        top_ret_val = float(ret.iloc[-1]["refund_amount"]) if not ret.empty else 0.0
        risk_df = pd.DataFrame([
            {"Hạng mục rủi ro": "1. Rủi ro Khuyến mãi gây lỗ gộp", "Chỉ báo": f"{len(neg_promos)} nhóm KM âm lợi nhuận" if not neg_promos.empty else "An toàn", "Mức độ": "CAO" if not neg_promos.empty else "THẤP", "Đề xuất hành động": f"Giới hạn trần chiết khấu cho nhóm '{', '.join(neg_promos['promo_type'].astype(str))}'." if not neg_promos.empty else "Duy trì chính sách hiện tại."},
            {"Hạng mục rủi ro": "2. Rủi ro Hoàn trả & Chất lượng", "Chỉ báo": f"Tỷ lệ hoàn trả: {return_rate:.2%} ({fmt_short(total_refund)})", "Mức độ": "CAO" if return_rate >= 0.05 else ("TRUNG BÌNH" if return_rate >= 0.03 else "THẤP"), "Đề xuất hành động": f"Lý do lớn nhất: '{top_ret_reason}' ({fmt_short(top_ret_val)}). Siết QC & tư vấn size."},
            {"Hạng mục rủi ro": "3. Rủi ro Tập trung danh mục", "Chỉ báo": f"'{top_cat_name}' chiếm {top_cat_share:.1%}", "Mức độ": "CAO" if top_cat_share >= 0.55 else ("TRUNG BÌNH" if top_cat_share >= 0.35 else "THẤP"), "Đề xuất hành động": "Đẩy mạnh bán chéo (cross-sell) sang các danh mục còn lại."},
            {"Hạng mục rủi ro": "4. Rủi ro Biến động biên lợi nhuận", "Chỉ báo": f"{len(neg_months)} tháng biên âm | Biên TB: {profit_margin:.2%}", "Mức độ": "CAO" if len(neg_months) >= 3 else ("TRUNG BÌNH" if len(neg_months) >= 1 else "THẤP"), "Đề xuất hành động": "Kiểm soát COGS và trần giảm giá trong các đợt sale lớn."},
        ])
        st.dataframe(risk_df, use_container_width=True, hide_index=True)

# ---------------------------------------------------------------------
# TÍNH NĂNG 1: TRỢ LÝ AI HỎI – ĐÁP TRỰC TIẾP VỚI DỮ LIỆU
# ---------------------------------------------------------------------
elif page == "TRỢ LÝ AI":
    with st.container(border=True):
        h_ai1, h_ai2 = st.columns([3.5, 1], vertical_alignment="center")
        with h_ai1:
            st.markdown("#### Trợ lý AI Phân tích Kinh doanh (AI Business Analyst — Gemini)")
            st.caption("Hỏi đáp trực tiếp bằng tiếng Việt trên toàn bộ số liệu đang lọc, dự báo ML 3 tháng và cảnh báo rủi ro.")
        with h_ai2:
            if st.button("Xóa lịch sử chat", use_container_width=True):
                st.session_state["ai_chat_history"] = []
                st.rerun()

        q_cols = st.columns(4, gap="small")
        quick_qs = [
            "Tóm tắt tình hình kinh doanh hiện tại",
            "Điểm nghẽn nào đang làm giảm lợi nhuận?",
            "Đề xuất 3 hành động ưu tiên cho tháng tới",
            "Phân tích rủi ro hoàn trả và cách giảm",
        ]
        chosen_q = None
        for col, q_txt in zip(q_cols, quick_qs):
            with col:
                if st.button(q_txt, use_container_width=True):
                    chosen_q = q_txt

        st.divider()
        for msg in st.session_state["ai_chat_history"]:
            with st.chat_message(msg["role"]):
                st.markdown(msg["content"])

        typed_q = st.chat_input("Đặt câu hỏi về doanh thu, lợi nhuận, rủi ro hoặc chiến lược tháng tới...")
        user_q = chosen_q or typed_q
        if user_q:
            st.session_state["ai_chat_history"].append({"role": "user", "content": user_q})
            with st.chat_message("user"):
                st.markdown(user_q)
            with st.chat_message("assistant"):
                with st.spinner("Trợ lý AI đang phân tích dữ liệu..."):
                    ans = call_gemini_chat(user_q, ai_data_context, st.session_state["ai_chat_history"][:-1])
                    st.markdown(ans)
            st.session_state["ai_chat_history"].append({"role": "assistant", "content": ans})
            st.rerun()

elif page == "PHÂN CÔNG & BÁO CÁO":
    if not tasks_list:
        tasks_list = [{
            "task_id": "CV-001", "title": "Đối chiếu đơn phát sinh tuần và kiểm tra lý do hoàn trả",
            "assigned_by": "Trưởng nhóm (Leader)", "assigned_to": "Nhân viên bán hàng",
            "priority": "Cao", "deadline": (today_vn() + timedelta(days=2)).strftime("%d/%m/%Y"),
            "status": "Đang thực hiện", "staff_report": "", "leader_feedback": "",
            "updated_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
        }]
        save_json_list(tasks_path, tasks_list)

    t_total = len(tasks_list)
    t_doing = len([t for t in tasks_list if t["status"] in ("Đang thực hiện", "Cần bổ sung")])
    t_wait = len([t for t in tasks_list if t["status"] == "Chờ Leader duyệt"])
    t_done = len([t for t in tasks_list if t["status"] == "Hoàn thành"])
    for col, (lbl, val, sub, cls) in zip(st.columns(4, gap="small"), [
        ("TỔNG NHIỆM VỤ", f"{t_total}", "Phân công trong kỳ", "kpi-card-blue"),
        ("ĐANG THỰC HIỆN", f"{t_doing}", "Nhân viên đang xử lý", "kpi-card-amber"),
        ("CHỜ LEADER DUYỆT", f"{t_wait}", "Nhân viên đã nộp báo cáo", "kpi-card-blue"),
        ("ĐÃ HOÀN THÀNH", f"{t_done}", "Leader đã nghiệm thu", ""),
    ]):
        with col:
            st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
    col_left, col_right = st.columns([1.05, 1.45], gap="large")
    with col_left:
        with st.container(border=True):
            if is_admin or is_leader:
                st.markdown("#### Giao nhiệm vụ mới (Phân công công việc)")
                with st.form("form_assign_task"):
                    t_title = st.text_input("Nội dung nhiệm vụ", placeholder="Ví dụ: Nhập đơn phát sinh & kiểm tra tồn kho khu vực Central...")
                    t_assignee = st.selectbox("Giao cho", ["Nhân viên bán hàng", "Trưởng nhóm (Leader)"] if is_admin else ["Nhân viên bán hàng"])
                    c_p1, c_p2 = st.columns(2)
                    with c_p1: t_prio = st.selectbox("Mức ưu tiên", ["Cao", "Trung bình", "Thấp"])
                    with c_p2: t_due = st.date_input("Hạn hoàn thành", value=date.today() + timedelta(days=3))
                    if st.form_submit_button("Tạo & Giao nhiệm vụ", use_container_width=True):
                        if not t_title.strip():
                            st.error("Vui lòng nhập nội dung nhiệm vụ.")
                        else:
                            new_id = f"CV-{len(tasks_list) + 1:03d}"
                            tasks_list.insert(0, {
                                "task_id": new_id, "title": t_title.strip(),
                                "assigned_by": st.session_state["user_name"], "assigned_to": t_assignee,
                                "priority": t_prio, "deadline": t_due.strftime("%d/%m/%Y"),
                                "status": "Đang thực hiện", "staff_report": "", "leader_feedback": "",
                                "updated_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
                            })
                            save_json_list(tasks_path, tasks_list)
                            st.session_state["last_success_msg"] = f"Đã giao nhiệm vụ {new_id} cho {t_assignee}."
                            st.rerun()
            else:
                st.markdown("#### Nhân viên gửi báo cáo cho Leader")
                my_open = [t for t in tasks_list if t["assigned_to"] == "Nhân viên bán hàng" and t["status"] != "Hoàn thành"]
                if my_open:
                    with st.form("form_staff_report"):
                        sel_task_lbl = st.selectbox("Chọn nhiệm vụ cần báo cáo", [f"{t['task_id']} — {t['title']}" for t in my_open])
                        rep_content = st.text_area("Nội dung báo cáo tiến độ / kết quả gửi Leader", placeholder="Mô tả số đơn đã nhập, vấn đề phát sinh hoặc đề xuất...")
                        if st.form_submit_button("Gửi báo cáo lên Leader", use_container_width=True):
                            tid = sel_task_lbl.split(" — ")[0]
                            for t in tasks_list:
                                if t["task_id"] == tid:
                                    t["staff_report"] = rep_content.strip() or "Đã hoàn tất theo yêu cầu."
                                    t["status"] = "Chờ Leader duyệt"
                                    t["updated_at"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                            save_json_list(tasks_path, tasks_list)
                            st.session_state["last_success_msg"] = f"Đã gửi báo cáo nhiệm vụ {tid} cho Leader kiểm duyệt."
                            st.rerun()
                else:
                    st.success("Bạn đã hoàn thành toàn bộ nhiệm vụ được giao!")

    with col_right:
        with st.container(border=True):
            st.markdown("#### Danh sách phân công & Theo dõi báo cáo")
            for idx_t, t in enumerate(tasks_list):
                st.markdown(f"**[{t['task_id']}] {t['title']}**")
                st.caption(f"Giao bởi: {t['assigned_by']} → Phụ trách: {t['assigned_to']} | Ưu tiên: {t['priority']} | Hạn: {t['deadline']} | Trạng thái: **{t['status']}**")
                if t.get("staff_report"): st.info(f"Báo cáo của Nhân viên ({t['updated_at']}): {t['staff_report']}")
                if t.get("leader_feedback"): st.caption(f"Phản hồi của Leader/Admin: {t['leader_feedback']}")
                if (is_leader or is_admin) and t["status"] == "Chờ Leader duyệt":
                    fb_col, ok_col, rej_col = st.columns([2.2, 1, 1], vertical_alignment="center")
                    with fb_col: fb_txt = st.text_input("Ghi chú phản hồi", key=f"fb_{t['task_id']}", label_visibility="collapsed", placeholder="Nhận xét cho nhân viên...")
                    with ok_col:
                        if st.button("Duyệt hoàn thành", key=f"done_{t['task_id']}", use_container_width=True):
                            t["status"], t["leader_feedback"], t["updated_at"] = "Hoàn thành", fb_txt or "Đạt yêu cầu.", datetime.now().strftime("%d/%m/%Y %H:%M")
                            save_json_list(tasks_path, tasks_list)
                            st.session_state["last_success_msg"] = f"Đã nghiệm thu hoàn thành nhiệm vụ {t['task_id']}."
                            st.rerun()
                    with rej_col:
                        if st.button("Yêu cầu bổ sung", key=f"redo_{t['task_id']}", use_container_width=True):
                            t["status"], t["leader_feedback"], t["updated_at"] = "Cần bổ sung", fb_txt or "Cần bổ sung thêm số liệu.", datetime.now().strftime("%d/%m/%Y %H:%M")
                            save_json_list(tasks_path, tasks_list)
                            st.session_state["last_success_msg"] = f"Đã trả lại nhiệm vụ {t['task_id']}."
                            st.rerun()
                if idx_t < len(tasks_list) - 1: st.divider()

elif page == "PHÁT SINH & DATA FLOW":
    with st.container(border=True):
        st.markdown("#### 1. Sơ đồ Luồng xử lý dữ liệu Python (Python Data Flow)")
        st.markdown("""
        <div class="flow-wrap">
            <div class="flow-box"><div class="flow-step">Bước 1 • Thu thập</div><div class="flow-title">Đọc Data_Sales & AI OCR</div><div class="flow-desc">Quét tự động tệp <b>.xlsx</b> & đọc ảnh hóa đơn bằng Gemini Vision.</div></div>
            <div class="flow-arrow">→</div>
            <div class="flow-box flow-box-amber"><div class="flow-step" style="color:#d97706;">Bước 2 • Làm sạch & Audit</div><div class="flow-title">Tách Thô / Sạch / Bị lọc</div><div class="flow-desc">Loại trùng <i>order_id</i> và đơn <i>cancelled/created</i>; đối chiếu khớp 100%.</div></div>
            <div class="flow-arrow">→</div>
            <div class="flow-box"><div class="flow-step">Bước 3 • Mô hình hóa</div><div class="flow-title">Gộp Star Schema</div><div class="flow-desc">Merge 6 bảng & tính Net Revenue, COGS, Gross Profit, YearWeek.</div></div>
            <div class="flow-arrow">→</div>
            <div class="flow-box flow-box-green"><div class="flow-step" style="color:#059669;">Bước 4 • AI / ML & What-If</div><div class="flow-title">Dự báo, Giả lập & Trợ lý AI</div><div class="flow-desc">Random Forest, Isolation Forest, What-If Simulator & Chat Gemini.</div></div>
            <div class="flow-arrow">→</div>
            <div class="flow-box flow-box-green"><div class="flow-step" style="color:#059669;">Bước 5 • Khép kín 3 cấp</div><div class="flow-title">NV → Leader → Admin</div><div class="flow-desc">Admin chốt đơn → ghi <i>Du_lieu_phat_sinh_web.xlsx</i> → đồng bộ GitHub API.</div></div>
        </div>""", unsafe_allow_html=True)

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown("#### 2. Thống kê dữ liệu phát sinh")
        df_extra = df_main[df_main["nguon_tep"].astype(str) != "Dữ liệu gốc.xlsx"]
        ex_orders = df_extra["order_id"].nunique() if not df_extra.empty else 0
        ex_rev = df_extra["net_revenue"].sum() if not df_extra.empty else 0.0
        ex_gp = df_extra["gross_profit"].sum() if not df_extra.empty else 0.0
        for col, (lbl, val, sub, cls) in zip(st.columns(4, gap="small"), [
            ("ĐƠN PHÁT SINH ĐÃ CHỐT", f"{ex_orders:,}", "Ghi nhận ngoài Dữ liệu gốc", ""),
            ("DOANH THU PHÁT SINH", f"{ex_rev:,.0f}", "Đã cộng vào KPI Tổng", ""),
            ("LỢI NHUẬN PHÁT SINH", f"{ex_gp:,.0f}", "Doanh thu − Giá vốn phát sinh", "kpi-card-blue"),
            ("HÀNG ĐỢI CHỜ DUYỆT", f"{len(pending_queue):,}", f"Chờ Leader: {len(pending_for_leader)} | Chờ Admin: {len(pending_for_admin)}", "kpi-card-amber"),
        ]):
            with col: st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)
        if not df_extra.empty:
            ex_by_file = df_extra.groupby("nguon_tep", as_index=False, observed=True).agg(So_don=("order_id", "nunique"), So_luong=("quantity", "sum"), Doanh_thu=("net_revenue", "sum"), Loi_nhuan=("gross_profit", "sum"))
            ex_by_file.columns = ["Tệp nguồn phát sinh", "Số đơn", "Tổng SL", "Doanh thu thuần", "Lợi nhuận gộp"]
            st.dataframe(ex_by_file, use_container_width=True, hide_index=True)

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    if pending_queue:
        with st.container(border=True):
            st.markdown(f"#### 3. Hàng đợi phê duyệt 3 cấp (Nhân viên → Leader → Admin) — Tổng: {len(pending_queue)}")
            for idx_q, item in enumerate(pending_queue):
                stage_lbl = "Bước 1: Chờ Leader kiểm tra" if item.get("stage") == "pending_leader" else "Bước 2: Leader đã duyệt → Chờ Admin chốt"
                summary_str = " | ".join([f"{k}: {v}" for k, v in list(item["overview_fields"].items())[:6]])
                q_c1, q_c2, q_c3 = st.columns([4.2, 1.2, 0.9], vertical_alignment="center")
                with q_c1:
                    st.markdown(f"**[{item['req_id']}] {item['title']}** — `{stage_lbl}`")
                    st.caption(f"Gửi bởi {item.get('submitted_by', 'Nhân viên')} lúc {item['submitted_at']} | {summary_str}")
                if is_leader and item.get("stage") == "pending_leader":
                    with q_c2:
                        if st.button("Duyệt → Chuyển Admin", key=f"ld_ok_{item['req_id']}", use_container_width=True):
                            for x in pending_queue:
                                if x["req_id"] == item["req_id"]:
                                    x["stage"], x["leader_approved_by"] = "pending_admin", st.session_state["user_name"]
                            save_json_list(pending_path, pending_queue)
                            append_update_history(item["title"], f"Mã {item['req_id']} — Leader duyệt, chuyển Admin", "Chờ Admin")
                            st.session_state["last_success_msg"] = f"Leader đã duyệt {item['req_id']} và chuyển lên Admin."
                            st.rerun()
                    with q_c3:
                        if st.button("Từ chối", key=f"ld_rej_{item['req_id']}", use_container_width=True):
                            append_update_history(item["title"], f"Mã {item['req_id']} ({summary_str})", "Leader từ chối")
                            save_json_list(pending_path, [x for x in pending_queue if x["req_id"] != item["req_id"]])
                            st.session_state["last_success_msg"] = f"Leader đã từ chối yêu cầu {item['req_id']}."
                            st.rerun()
                elif is_admin:
                    with q_c2:
                        if st.button("Admin Chốt & Ghi Data", key=f"ad_ok_{item['req_id']}", use_container_width=True):
                            st.session_state["last_success_msg"] = commit_transaction_to_dashboard(item["kind"], item["payload"])
                            save_json_list(pending_path, [x for x in pending_queue if x["req_id"] != item["req_id"]])
                            clear_cache_and_reload()
                            st.rerun()
                    with q_c3:
                        if st.button("Từ chối", key=f"ad_rej_{item['req_id']}", use_container_width=True):
                            append_update_history(item["title"], f"Mã {item['req_id']} ({summary_str})", "Admin từ chối")
                            save_json_list(pending_path, [x for x in pending_queue if x["req_id"] != item["req_id"]])
                            st.session_state["last_success_msg"] = f"Admin đã từ chối yêu cầu {item['req_id']}."
                            st.rerun()
                if idx_q < len(pending_queue) - 1: st.divider()
        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    with st.container(border=True):
        h_left, h_right = st.columns([2.2, 1.8], vertical_alignment="center")
        with h_left: st.markdown("#### 4. Kiểm toán & Đối chiếu dữ liệu (Thô / Sạch / Bị lọc)")
        with h_right:
            exp_c1, exp_c2 = st.columns(2, gap="small")
            with exp_c1:
                if st.button("Xuất Excel (.xlsx)", key="btn_gen_audit_xlsx", use_container_width=True):
                    st.session_state["audit_xlsx_bytes"] = build_audit_excel_bytes(audit_data)
            with exp_c2:
                if st.button("Xuất gói CSV (.zip)", key="btn_gen_audit_zip", use_container_width=True):
                    st.session_state["audit_zip_bytes"] = build_audit_zip_bytes(audit_data, df_main)
        if "audit_xlsx_bytes" in st.session_state or "audit_zip_bytes" in st.session_state:
            dl_c1, dl_c2 = st.columns(2, gap="small")
            with dl_c1:
                if "audit_xlsx_bytes" in st.session_state:
                    st.download_button("Tải xuống Excel Kiểm toán (.xlsx)", data=st.session_state["audit_xlsx_bytes"], file_name="COOLMATE_Kiem_Toan_Du_Lieu.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            with dl_c2:
                if "audit_zip_bytes" in st.session_state:
                    st.download_button("Tải xuống gói CSV Kiểm toán (.zip)", data=st.session_state["audit_zip_bytes"], file_name="COOLMATE_Kiem_Toan_Full_CSV.zip", mime="application/zip", use_container_width=True)

        sum_df = audit_data["summary"]
        for col, (lbl, val, sub, cls) in zip(st.columns(4, gap="small"), [
            ("TỔNG ĐƠN THÔ (RAW)", f"{int(sum_df.iloc[0]['Dữ liệu thô (Raw)']):,}", "Đọc từ thư mục Data_Sales", ""),
            ("ĐƠN SẠCH HỢP LỆ", f"{int(sum_df.iloc[0]['Dữ liệu sạch (Clean)']):,}", "Đưa vào tính 18 KPI & Biểu đồ", ""),
            ("ĐƠN BỊ LỌC LOẠI", f"{int(sum_df.iloc[0]['Dữ liệu bị lọc (Rejected)']):,}", "Trùng mã / Trạng thái không hợp lệ", "kpi-card-amber"),
            ("TỶ LỆ DỮ LIỆU SẠCH", f"{sum_df.iloc[0]['Tỷ lệ giữ lại']}", "Đối chiếu chuẩn 100%", "kpi-card-blue"),
        ]):
            with col: st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)
        tab_sum, tab_rej = st.tabs(["Tổng hợp & Lý do bị lọc", "Xem trước dữ liệu bị lọc (100 dòng đầu)"])
        with tab_sum:
            t_left, t_right = st.columns([1.45, 1], gap="medium")
            with t_left: st.dataframe(audit_data["summary"], use_container_width=True, hide_index=True, height=115)
            with t_right: st.dataframe(audit_data["ord_reasons"], use_container_width=True, hide_index=True, height=115)
        with tab_rej:
            st.dataframe(audit_data["orders_rejected"].head(100), use_container_width=True, hide_index=True, height=250)

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    in_col1, in_col2 = st.columns([1.25, 1], gap="large")
    with in_col1:
        with st.container(border=True):
            st.markdown("#### 5. Ghi nhận giao dịch phát sinh")
            tx_mode = st.radio("Chọn phân loại giao dịch:", options=["Đơn bán hàng", "Đơn bị trả hàng"], horizontal=True)
            if tx_mode == "Đơn bán hàng":
                # TÍNH NĂNG 2: NHẬP NHANH BẰNG ẢNH CHỤP HÓA ĐƠN (AI OCR)
                cat_list = sorted(df_main["category"].cat.categories.tolist())
                reg_list = sorted(df_main["region"].cat.categories.tolist())
                channel_options = {"Organic / Direct": "organic_search", "Paid": "paid_search", "CRM / Email": "email_campaign", "Referral": "referral"}
                chan_list = list(channel_options.keys())
                promo_list = ["(blank)", "percentage", "fixed"]

                with st.expander("Nhập nhanh bằng AI đọc ảnh hóa đơn / tin nhắn chốt đơn (OCR)", expanded=False):
                    ocr_file = st.file_uploader("Tải lên ảnh chụp hóa đơn (.png, .jpg, .jpeg)", type=["png", "jpg", "jpeg"], key="ocr_uploader")
                    if st.button("AI đọc ảnh & tự điền biểu mẫu", use_container_width=True, disabled=(ocr_file is None)):
                        with st.spinner("Gemini Vision đang đọc ảnh hóa đơn..."):
                            ext_data, msg_ocr = call_gemini_ocr(ocr_file.getvalue(), ocr_file.type or "image/jpeg", cat_list, reg_list)
                            if ext_data:
                                st.session_state["ocr_prefill"] = ext_data
                                st.session_state["last_success_msg"] = msg_ocr
                                st.rerun()
                            else:
                                st.error(msg_ocr)

                pf = st.session_state.get("ocr_prefill", {})
                try:
                    pf_date = datetime.strptime(str(pf.get("order_date", "")), "%Y-%m-%d").date()
                except Exception:
                    pf_date = date.today()
                pf_cat_idx = cat_list.index(pf["category"]) if pf.get("category") in cat_list else 0
                pf_reg_idx = reg_list.index(pf["region"]) if pf.get("region") in reg_list else 0
                pf_chan_idx = chan_list.index(pf["channel_label"]) if pf.get("channel_label") in chan_list else 0
                pf_promo_idx = promo_list.index(pf["promo_type"]) if pf.get("promo_type") in promo_list else 0

                with st.form("form_sale_order"):
                    r1c1, r1c2 = st.columns(2)
                    with r1c1:
                        inp_date = st.date_input("Ngày bán hàng", value=pf_date)
                        inp_cat = st.selectbox("Danh mục sản phẩm", cat_list, index=pf_cat_idx)
                        inp_reg = st.selectbox("Khu vực giao hàng", reg_list, index=pf_reg_idx)
                    with r1c2:
                        inp_chan_label = st.selectbox("Kênh bán hàng", chan_list, index=pf_chan_idx)
                        inp_promo = st.selectbox("Loại khuyến mãi", promo_list, index=pf_promo_idx)
                        inp_qty = st.number_input("Số lượng bán", min_value=1, value=max(1, int(pf.get("qty", 2))), step=1)
                    r2c1, r2c2, r2c3, r2c4 = st.columns(4)
                    with r2c1: inp_price = st.number_input("Đơn giá bán", min_value=0.0, value=float(pf.get("unit_price", 500000.0)), step=10000.0)
                    with r2c2: inp_disc = st.number_input("Tiền giảm giá", min_value=0.0, value=float(pf.get("discount_amt", 0.0)), step=10000.0)
                    with r2c3: inp_list = st.number_input("Giá niêm yết", min_value=0.0, value=float(pf.get("list_price", 550000.0)), step=10000.0)
                    with r2c4: inp_cogs = st.number_input("Giá vốn (COGS)", min_value=0.0, value=float(pf.get("cogs", 350000.0)), step=10000.0)
                    if st.form_submit_button("Xem trước Overview đơn bán hàng", use_container_width=True):
                        net_add, cogs_add = inp_qty * inp_price - inp_disc, inp_qty * inp_cogs
                        open_overview_dialog({
                            "kind": "sale", "title": "ĐƠN BÁN HÀNG MỚI",
                            "payload": {"order_date": inp_date, "category": inp_cat, "region": inp_reg, "channel_src": channel_options[inp_chan_label], "promo_type": inp_promo, "qty": inp_qty, "unit_price": inp_price, "discount_amt": inp_disc, "list_price": inp_list, "cogs": inp_cogs},
                            "overview_fields": {"Phân loại": "Đơn bán hàng", "Ngày bán": inp_date.strftime("%d/%m/%Y"), "Danh mục": inp_cat, "Khu vực": inp_reg, "Kênh bán": inp_chan_label, "Khuyến mãi": inp_promo, "Số lượng": f"{int(inp_qty):,}", "Doanh thu thuần": f"+{net_add:,.0f}", "Lợi nhuận gộp": f"+{net_add - cogs_add:,.0f}"}
                        })
            else:
                default_oid = int(df_main["order_id"].iloc[-1])
                reason_options = sorted(returns["return_reason"].cat.categories.tolist()) if not returns.empty else ["wrong_size", "defective", "not_as_described", "changed_mind", "late_delivery"]
                with st.form("form_return_order"):
                    rc1, rc2 = st.columns(2)
                    with rc1:
                        ret_oid = st.number_input("Mã đơn hàng bị trả (order_id)", min_value=1, value=default_oid, step=1)
                        ret_date = st.date_input("Ngày trả hàng", value=date.today())
                    with rc2:
                        ret_reason = st.selectbox("Lý do trả hàng", reason_options)
                        ret_qty = st.number_input("Số lượng trả lại", min_value=1, value=1, step=1)
                    ret_refund = st.number_input("Số tiền hoàn trả cho khách", min_value=0.0, value=500000.0, step=10000.0)
                    if st.form_submit_button("Xem trước Overview đơn trả hàng", use_container_width=True):
                        if int(ret_oid) not in set(df_main["order_id"].unique()):
                            st.error(f"Mã đơn hàng #{int(ret_oid)} chưa tồn tại (ví dụ: {default_oid}).")
                        else:
                            open_overview_dialog({
                                "kind": "return", "title": "ĐƠN BỊ TRẢ HÀNG",
                                "payload": {"order_id": int(ret_oid), "return_date": ret_date, "return_reason": ret_reason, "return_qty": int(ret_qty), "refund_amount": float(ret_refund)},
                                "overview_fields": {"Phân loại": "Đơn bị trả hàng", "Mã đơn gốc": f"#{int(ret_oid)}", "Ngày trả hàng": ret_date.strftime("%d/%m/%Y"), "Lý do trả": ret_reason, "Số lượng trả": f"{int(ret_qty):,}", "Tiền hoàn trả": f"{ret_refund:,.0f}"}
                            })

    with in_col2:
        with st.container(border=True):
            st.markdown("#### Tải lên tệp Excel bán / trả hàng (.xlsx)")
            uploaded_file = st.file_uploader("Chọn tệp Excel dữ liệu phát sinh", type=["xlsx"])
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
            else: st.info("Chưa có giao dịch phát sinh nào được ghi nhận.")

elif page == "BẢNG SỐ LIỆU":
    t1, t2 = st.columns(2)
    with t1:
        with st.container(border=True):
            st.markdown("#### Tổng hợp theo năm & Tăng trưởng YoY")
            st.dataframe(yearly, use_container_width=True, hide_index=True)
            st.download_button("Tải CSV Theo năm", data=yearly.to_csv(index=False).encode("utf-8-sig"), file_name="Theo_Nam_YoY.csv", mime="text/csv")
        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
        with st.container(border=True):
            st.markdown("#### Lợi nhuận gộp theo loại khuyến mãi")
            st.dataframe(promo, use_container_width=True, hide_index=True)
            st.download_button("Tải CSV Khuyến mãi", data=promo.to_csv(index=False).encode("utf-8-sig"), file_name="Khuyen_Mai.csv", mime="text/csv")
    with t2:
        with st.container(border=True):
            st.markdown("#### Tiền hoàn trả theo lý do")
            st.dataframe(ret, use_container_width=True, hide_index=True)
            st.download_button("Tải CSV Hoàn trả", data=ret.to_csv(index=False).encode("utf-8-sig"), file_name="Hoan_Tra.csv", mime="text/csv")
        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
        with st.container(border=True):
            st.markdown("#### Tổng hợp theo tháng")
            st.dataframe(monthly, use_container_width=True, hide_index=True)
            st.download_button("Tải CSV Theo tháng", data=monthly.to_csv(index=False).encode("utf-8-sig"), file_name="Theo_Thang.csv", mime="text/csv")
