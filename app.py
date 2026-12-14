import os
import io
import glob
import json
import base64
import shutil
import pickle
import zipfile
import requests
from datetime import datetime, date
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

# =====================================================================
# 1. CẤU HÌNH TRANG, TÀI KHOẢN & GIAO DIỆN
# =====================================================================
st.set_page_config(page_title="COOLMATE - Báo Cáo Phân Tích Dữ Liệu Bán Hàng", layout="wide", initial_sidebar_state="expanded")

ACCOUNTS = {
    "admin": {"password": "admin123", "role": "admin", "name": "Quản trị viên (Sếp)"},
    "nhanvien": {"password": "123456", "role": "staff", "name": "Nhân viên bán hàng"},
}

for k, v in [("active_page", "TỔNG QUAN"), ("user_role", None), ("user_name", "")]:
    if k not in st.session_state:
        st.session_state[k] = v

T = {
    "bg": "#0b1120", "sidebar_bg": "#0f172a", "card_bg": "#111827", "sub_card_bg": "#1e293b",
    "border": "#1f2937", "input_border": "#334155", "text": "#f8fafc", "text_muted": "#94a3b8",
    "text_sub": "#64748b", "grid": "#1f2937", "zero": "#475569", "tick": "#cbd5e1",
    "pill_text": "#e2e8f0", "badge_bg": "rgba(16, 185, 129, 0.14)", "badge_text": "#6ee7b7",
    "shadow": "rgba(0, 0, 0, 0.3)", "bar_pos": "#10b981", "bar_neg": "#f43f5e",
    "line_color": "#38bdf8", "line_warn": "#fbbf24", "logo_fill": "#ffffff", "logo_box_text": "#0b1120",
}

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html, body, [class*="css"] {{ font-family: 'Inter', sans-serif !important; }}
.stApp, [data-testid="stAppViewContainer"] {{ background-color: {T['bg']} !important; color: {T['text']} !important; }}
[data-testid="stHeader"] {{ background: transparent !important; border: none !important; height: 3.5rem !important; pointer-events: none !important; }}
[data-testid="stHeader"] button {{ pointer-events: auto !important; }}
[data-testid="stAppDeployButton"], [data-testid="stMainMenu"], [data-testid="stDecoration"] {{ display: none !important; }}
.block-container {{ padding-top: 1.0rem !important; padding-bottom: 2.5rem !important; max-width: 98% !important; }}

[data-testid="stSidebarCollapsedControl"] button, [data-testid="collapsedControl"] button,
button[data-testid="stExpandSidebarButton"], button[data-testid="stBaseButton-headerNoPadding"] {{
    background-color: {T['sub_card_bg']} !important; color: #10b981 !important; border: 1.5px solid #10b981 !important;
    border-radius: 10px !important; height: 40px !important; width: 42px !important; pointer-events: auto !important;
}}
[data-testid="stSidebar"] {{ background-color: {T['sidebar_bg']} !important; border-right: 1px solid {T['border']} !important; }}
[data-testid="stSidebar"] h3, [data-testid="stSidebar"] h4, [data-testid="stSidebar"] label p {{ color: {T['text']} !important; font-weight: 600 !important; }}
[data-testid="stSidebar"] .stCaption {{ color: {T['text_muted']} !important; }}

.st-key-nav_0 button, .st-key-nav_1 button, .st-key-nav_2 button, .st-key-nav_3 button, .st-key-nav_4 button {{
    background: linear-gradient(180deg, #273549 0%, #1e293b 100%) !important;
    color: #f8fafc !important; border: 1.5px solid #475569 !important; border-radius: 10px !important;
    font-size: 13px !important; font-weight: 700 !important; height: 44px !important;
    box-shadow: 0 4px 10px rgba(0, 0, 0, 0.45) !important; transition: all 0.2s ease !important;
}}
.st-key-nav_0 button:hover, .st-key-nav_1 button:hover, .st-key-nav_2 button:hover, .st-key-nav_3 button:hover, .st-key-nav_4 button:hover {{
    border-color: #34d399 !important; color: #34d399 !important; background: #2d3e57 !important; transform: translateY(-1px);
}}
.st-key-nav_active_0 button, .st-key-nav_active_1 button, .st-key-nav_active_2 button, .st-key-nav_active_3 button, .st-key-nav_active_4 button {{
    background: linear-gradient(135deg, #34d399 0%, #10b981 100%) !important;
    color: #022c22 !important; border: 1.5px solid #6ee7b7 !important; border-radius: 10px !important;
    font-size: 13px !important; font-weight: 800 !important; height: 44px !important;
    box-shadow: 0 0 18px rgba(16, 185, 129, 0.55) !important;
}}

.st-key-btn_refresh button {{
    background-color: {T['sub_card_bg']} !important; border: 1.5px solid #0284c7 !important; border-radius: 10px !important; height: 44px !important;
    background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%2338BDF8' stroke-width='2.4' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M21 12a9 9 0 1 1-2.64-6.36'/%3E%3Cpolyline points='21 3 21 9 15 9'/%3E%3C/svg%3E") !important;
    background-repeat: no-repeat !important; background-position: center !important; background-size: 19px 19px !important;
}}
.st-key-btn_word button {{ background-color: #172554 !important; color: #fff !important; border: 1.5px solid #2b7cd3 !important; border-radius: 9px !important; font-weight: 700 !important; }}
.st-key-btn_excel button {{ background-color: #052e16 !important; color: #fff !important; border: 1.5px solid #21a366 !important; border-radius: 9px !important; font-weight: 700 !important; }}

div[data-testid="stDownloadButton"] > button, div[data-testid="stFormSubmitButton"] > button, .st-key-btn_confirm_modal button {{
    background-color: #10b981 !important; color: #0b1120 !important; border: none !important; border-radius: 8px !important; font-weight: 700 !important;
}}
.st-key-btn_cancel_modal button {{ background-color: {T['sub_card_bg']} !important; color: #ef4444 !important; border: 1.5px solid #ef4444 !important; border-radius: 8px !important; font-weight: 700 !important; }}

div[data-testid="stDialog"] div[role="dialog"] {{ background-color: {T['sidebar_bg']} !important; border: 1.5px solid #10b981 !important; border-radius: 16px !important; color: {T['text']} !important; }}
div[data-testid="stDialog"] h1, div[data-testid="stDialog"] h2, div[data-testid="stDialog"] p, div[data-testid="stDialog"] span {{ color: {T['text']} !important; }}
.modal-subtitle {{ font-size: 13px; color: {T['text_muted']}; margin-bottom: 14px; }}
.overview-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 10px; margin-bottom: 18px; }}
.overview-item {{ background-color: {T['sub_card_bg']}; border: 1px solid {T['input_border']}; border-radius: 8px; padding: 10px 12px; }}
.overview-item-label {{ font-size: 11px; color: {T['text_muted']}; text-transform: uppercase; font-weight: 600; }}
.overview-item-val {{ font-size: 15px; font-weight: 700; color: {T['text']}; margin-top: 3px; }}

.filter-pill-bar {{
    background-color: {T['card_bg']}; border: 1px solid {T['border']}; border-left: 4px solid #10b981;
    border-radius: 10px; padding: 10px 16px; margin: 10px 0 14px 0; font-size: 12.8px; color: {T['pill_text']};
    display: flex; justify-content: space-between; flex-wrap: wrap; gap: 10px;
}}
.filter-pill-bar b {{ color: #10b981; }}
.time-badge {{ background-color: {T['badge_bg']}; border: 1px solid rgba(16, 185, 129, 0.35); color: {T['badge_text']}; padding: 2px 10px; border-radius: 999px; font-weight: 600; font-size: 12px; }}
.pending-alert {{ background-color: rgba(245, 158, 11, 0.14); border: 1.5px solid #f59e0b; border-radius: 10px; padding: 10px 16px; margin-bottom: 14px; color: #fbbf24; font-weight: 700; font-size: 13px; }}

.insight-strip {{ background-color: {T['card_bg']}; border: 1px solid {T['border']}; border-radius: 12px; padding: 12px 18px; margin: 14px 0 16px 0; display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 12px; }}
.insight-item {{ border-left: 3px solid #0284c7; padding-left: 10px; }}
.insight-label {{ font-size: 11px; text-transform: uppercase; font-weight: 700; color: {T['text_muted']}; }}
.insight-val {{ font-size: 13.5px; font-weight: 700; color: {T['text']}; margin-top: 2px; }}

.kpi-card {{ background-color: {T['card_bg']}; border: 1px solid {T['border']}; border-top: 3px solid #10b981; border-radius: 12px; padding: 14px; box-shadow: 0 6px 16px {T['shadow']}; height: 100%; }}
.kpi-card-blue {{ border-top-color: #0284c7 !important; }}
.kpi-card-amber {{ border-top-color: #f59e0b !important; }}
.kpi-label {{ font-size: 11px; font-weight: 700; text-transform: uppercase; color: {T['text_muted']}; margin-bottom: 5px; }}
.kpi-value {{ font-size: 21px; font-weight: 800; color: {T['text']}; }}
.kpi-sub {{ font-size: 11px; color: {T['text_sub']}; margin-top: 5px; }}

div[data-testid="stVerticalBlockBorderWrapper"] {{ background-color: {T['card_bg']} !important; border: 1px solid {T['border']} !important; border-radius: 12px !important; padding: 10px 12px 6px 12px !important; box-shadow: 0 6px 16px {T['shadow']} !important; }}
div[data-baseweb="select"] > div {{ background-color: {T['sub_card_bg']} !important; border: 1px solid {T['input_border']} !important; border-radius: 8px !important; color: {T['text']} !important; }}
div[data-baseweb="select"] input, div[data-baseweb="select"] span {{ color: {T['text']} !important; }}
span[data-baseweb="tag"] {{ background-color: #10b981 !important; border-radius: 6px !important; }}
span[data-baseweb="tag"] span {{ color: #0b1120 !important; font-weight: 700 !important; }}
</style>
""", unsafe_allow_html=True)

base_dir = os.path.dirname(os.path.abspath(__file__))
data_dir = os.path.join(base_dir, "Data_Sales")
cache_path = os.path.join(base_dir, ".cache_dashboard.pkl")
log_path = os.path.join(base_dir, ".update_history.json")
pending_path = os.path.join(base_dir, ".pending_queue.json")
pending_uploads_dir = os.path.join(base_dir, ".pending_uploads")
manual_excel_path = os.path.join(data_dir, "Du_lieu_phat_sinh_web.xlsx")
logo_file_path = os.path.join(base_dir, "logo_coolmate.png")


def render_coolmate_logo(pad_left=46):
    if os.path.exists(logo_file_path):
        with open(logo_file_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode()
        return f"<div style='padding-left:{pad_left}px;'><img src='data:image/png;base64,{b64}' style='height:38px; object-fit:contain; border-radius:6px;'/></div>"
    return f"""
    <div style="display:flex; align-items:center; gap:8px; padding-left:{pad_left}px;">
        <svg width="28" height="28" viewBox="0 0 64 64" fill="none">
            <path d="M10 34H25L35 12H45L33 38C31.5 41 28.5 43 25 43H6L10 34Z" fill="{T['logo_fill']}"/>
            <path d="M54 30H39L29 52H19L31 26C32.5 23 35.5 21 39 21H58L54 30Z" fill="{T['logo_fill']}"/>
        </svg>
        <div style="display:flex; align-items:center; font-weight:800; font-size:18px; color:{T['logo_fill']};">
            <span>COOL</span>
            <span style="background:{T['logo_fill']}; color:{T['logo_box_text']}; padding:1px 6px; border-radius:4px; margin-left:4px;">MATE</span>
        </div>
    </div>"""


# =====================================================================
# MÀN HÌNH ĐĂNG NHẬP BẮT BUỘC
# =====================================================================
if not st.session_state["user_role"]:
    st.markdown("<div style='height:55px;'></div>", unsafe_allow_html=True)
    _, col_mid, _ = st.columns([1.3, 1.4, 1.3])
    with col_mid:
        with st.container(border=True):
            st.markdown(f"<div style='display:flex; justify-content:center; margin:12px 0 8px 0;'>{render_coolmate_logo(0)}</div>", unsafe_allow_html=True)
            st.markdown("<h3 style='text-align:center; margin-top:4px;'>ĐĂNG NHẬP HỆ THỐNG BÁO CÁO</h3>", unsafe_allow_html=True)
            with st.form("login_form"):
                u_in = st.text_input("Tên đăng nhập", placeholder="Tên đăng nhập...")
                p_in = st.text_input("Mật khẩu", type="password", placeholder="Nhập mật khẩu...")
                if st.form_submit_button("Đăng nhập", use_container_width=True):
                    acc = ACCOUNTS.get(u_in.strip().lower())
                    if acc and acc["password"] == p_in:
                        st.session_state["user_role"] = acc["role"]
                        st.session_state["user_name"] = acc["name"]
                        st.rerun()
                    else:
                        st.error("Sai tên đăng nhập hoặc mật khẩu!")
    st.stop()

is_admin = st.session_state["user_role"] == "admin"


# =====================================================================
# 2. HÀM XỬ LÝ DỮ LIỆU, KIỂM TOÁN THÔ/SẠCH/BỊ LỌC & ĐỒNG BỘ GITHUB API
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
    now_str = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    history.insert(0, {"Thời gian": now_str, "Người thực hiện": st.session_state["user_name"], "Phân loại": tx_type, "Trạng thái": status, "Chi tiết": detail})
    save_json_list(log_path, history[:60])
    return now_str


def add_to_pending_queue(ptx):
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
        "req_id": req_id, "submitted_by": st.session_state["user_name"],
        "submitted_at": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        "kind": ptx["kind"], "title": ptx["title"],
        "payload": payload_copy, "overview_fields": ptx["overview_fields"],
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
    return tuple((os.path.basename(f), os.path.getsize(f), int(os.path.getmtime(f)))
                 for f in sorted(glob.glob(os.path.join(folder_path, "*.xlsx"))) if not os.path.basename(f).startswith("~$"))


@st.cache_data(show_spinner="Đang nạp, làm sạch và kiểm toán dữ liệu từ thư mục Data_Sales...")
def load_and_clean_data(folder_path, cache_file, folder_sig):
    if not folder_sig: return pd.DataFrame(), pd.DataFrame(), {}
    if os.path.exists(cache_file):
        try:
            with open(cache_file, "rb") as f: cached = pickle.load(f)
            c_df, c_ret, c_audit = cached.get("df", pd.DataFrame()), cached.get("returns", pd.DataFrame()), cached.get("audit", {})
            if cached.get("sig") == folder_sig and c_audit and "summary" in c_audit and "Trạng thái" in c_audit["summary"].columns and "quantity" in c_df.columns:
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

    # --- 1. KIỂM TOÁN BẢNG ORDERS (THÔ = SẠCH + BỊ LỌC) ---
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

    # --- 2. KIỂM TOÁN BẢNG ORDERITEMS (THÔ = SẠCH + BỊ LỌC) ---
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

    # --- 3. CHUẨN HÓA DỮ LIỆU SẠCH CHO DASHBOARD ---
    orders["order_date"] = pd.to_datetime(orders["order_date"])
    orders["Year"] = orders["order_date"].dt.year.astype("int16")
    orders["Quarter"] = "Q" + orders["order_date"].dt.quarter.astype(str)
    orders["MonthNum"] = orders["order_date"].dt.month.astype("int8")
    orders["YearMonth"] = orders["order_date"].dt.strftime("%Y-%m")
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

    df = items.merge(orders[["order_id", "Year", "Quarter", "MonthNum", "YearMonth", "region", "channel_group"]], on="order_id", how="inner")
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

    df = df[["order_id", "Year", "Quarter", "MonthNum", "YearMonth", "category", "region", "channel_group", "promo_type", "quantity", "net_revenue", "list_revenue", "cogs_total", "gross_profit"]].copy()
    df["YearMonth"] = pd.Categorical(df["YearMonth"], categories=sorted(df["YearMonth"].unique()), ordered=True)
    for col in ["Quarter", "category", "region", "channel_group", "promo_type"]: df[col] = df[col].astype("category")

    if not returns.empty:
        returns["order_id"] = pd.to_numeric(returns["order_id"], errors="coerce")
        returns["refund_amount"] = pd.to_numeric(returns["refund_amount"], errors="coerce").fillna(0.0)
        returns = returns.merge(orders[["order_id", "Year", "Quarter", "YearMonth"]], on="order_id", how="inner")[["order_id", "Year", "Quarter", "YearMonth", "return_reason", "refund_amount"]].copy()
        returns["return_reason"] = returns["return_reason"].astype("category")

    # --- 4. TỔNG HỢP BẢNG ĐỐI CHIẾU KIỂM TOÁN ---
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
            pickle.dump({"sig": folder_sig, "df": df, "returns": returns, "audit": audit_data}, f, protocol=pickle.HIGHEST_PROTOCOL)
    except Exception: pass
    return df, returns, audit_data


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
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
    }

    sha = None
    res_get = requests.get(url, headers=headers, params={"ref": branch}, timeout=15)
    if res_get.status_code == 200:
        sha = res_get.json().get("sha")

    with open(local_path, "rb") as f:
        content_b64 = base64.b64encode(f.read()).decode("utf-8")

    payload = {"message": commit_msg, "content": content_b64, "branch": branch}
    if sha:
        payload["sha"] = sha

    res_put = requests.put(url, headers=headers, json=payload, timeout=30)
    if res_put.status_code in (200, 201):
        return True, "Đã đồng bộ vĩnh viễn lên GitHub."
    return False, f"Lỗi GitHub API ({res_put.status_code})"


def commit_transaction_to_dashboard(kind, p):
    if kind == "sale":
        oid = save_sale_transaction(p)
        _, sync_msg = push_file_to_github(manual_excel_path, "Data_Sales/Du_lieu_phat_sinh_web.xlsx", f"Add sale order #{oid}")
        net_add = float(p["qty"]) * float(p["unit_price"]) - float(p["discount_amt"])
        ts = append_update_history("Bán hàng", f"Đơn #{oid} | {p['category']} | {p['region']} | +{net_add:,.0f}", "Đã duyệt")
        return f"Đã duyệt ĐƠN BÁN HÀNG #{oid} lúc {ts}. ({sync_msg})"
    if kind == "return":
        rid = save_return_transaction(p)
        _, sync_msg = push_file_to_github(manual_excel_path, "Data_Sales/Du_lieu_phat_sinh_web.xlsx", f"Add return {rid}")
        ts = append_update_history("Trả hàng", f"{rid} | Đơn #{int(p['order_id'])} | -{float(p['refund_amount']):,.0f}", "Đã duyệt")
        return f"Đã duyệt ĐƠN TRẢ HÀNG {rid} lúc {ts}. ({sync_msg})"
    if kind == "excel":
        os.makedirs(data_dir, exist_ok=True)
        dest_path = os.path.join(data_dir, p["file_name"])
        if "temp_path" in p and os.path.exists(p["temp_path"]):
            shutil.move(p["temp_path"], dest_path)
        elif "file_bytes" in p:
            with open(dest_path, "wb") as f: f.write(p["file_bytes"])
        _, sync_msg = push_file_to_github(dest_path, f"Data_Sales/{p['file_name']}", f"Upload {p['file_name']}")
        ts = append_update_history("Tải tệp Excel (.xlsx)", f"Tệp: {p['file_name']} ({p['file_size_kb']:,.1f} KB)", "Đã duyệt")
        return f"Đã duyệt & nạp tệp '{p['file_name']}' lúc {ts}. ({sync_msg})"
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


@st.dialog("OVERVIEW", width="large")
def open_overview_dialog(ptx):
    note = "Quyền Quản trị viên — bấm xác nhận sẽ cập nhật trực tiếp lên Dashboard." if is_admin else "Quyền Nhân viên — giao dịch sẽ gửi vào hàng đợi chờ Sếp phê duyệt."
    st.markdown(f"<div class='modal-subtitle'><b>{ptx['title']}</b> — {note}</div>", unsafe_allow_html=True)
    items_html = "".join([f"<div class='overview-item'><div class='overview-item-label'>{k}</div><div class='overview-item-val'>{v}</div></div>" for k, v in ptx["overview_fields"].items()])
    st.markdown(f"<div class='overview-grid'>{items_html}</div>", unsafe_allow_html=True)
    c_ok, c_can = st.columns(2, gap="medium")
    with c_ok:
        if st.button("Xác nhận & Cập nhật Dashboard" if is_admin else "Gửi yêu cầu chờ Sếp duyệt", key="btn_confirm_modal", use_container_width=True):
            if is_admin:
                st.session_state["last_success_msg"] = commit_transaction_to_dashboard(ptx["kind"], ptx["payload"])
                clear_cache_and_reload()
            else:
                req_id = add_to_pending_queue(ptx)
                st.session_state["last_success_msg"] = f"Đã gửi yêu cầu {req_id} thành công. Chờ Sếp đăng nhập phê duyệt."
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
last_update_time = update_history[0].get("Thời gian", "Chưa có") if update_history else "Chưa có giao dịch mới"

# =====================================================================
# 3. THANH SIDEBAR: TÀI KHOẢN + 7 BỘ LỌC + XUẤT BÁO CÁO
# =====================================================================
with st.sidebar:
    st.markdown(f"#### {st.session_state['user_name']}")
    if st.button("Đăng xuất", key="btn_logout", use_container_width=True):
        st.session_state["user_role"] = None
        st.session_state["user_name"] = ""
        st.rerun()

    st.divider()
    st.markdown("### Bộ lọc phân tích")
    sel_year = st.multiselect("Năm", sorted(df_main["Year"].unique().tolist()), placeholder="Tất cả các năm")
    sel_quarter = st.multiselect("Quý", ["Q1", "Q2", "Q3", "Q4"], placeholder="Tất cả các quý")
    sel_month = st.multiselect("Tháng", sorted(df_main["MonthNum"].unique().tolist()), placeholder="Tất cả các tháng")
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

has_any_filter = any([sel_year, sel_quarter, sel_month, sel_cat, sel_reg, sel_chan, sel_promo])
has_yearly_filter = any([sel_year, sel_cat, sel_reg, sel_chan, sel_promo])


def apply_filters(df, ignore_quarter_month=False):
    if (ignore_quarter_month and not has_yearly_filter) or (not ignore_quarter_month and not has_any_filter):
        return df
    mask = np.ones(len(df), dtype=bool)
    if sel_year: mask &= df["Year"].isin(sel_year).to_numpy()
    if not ignore_quarter_month:
        if sel_quarter: mask &= df["Quarter"].isin(sel_quarter).to_numpy()
        if sel_month: mask &= df["MonthNum"].isin(sel_month).to_numpy()
    if sel_cat: mask &= df["category"].isin(sel_cat).to_numpy()
    if sel_reg: mask &= df["region"].isin(sel_reg).to_numpy()
    if sel_chan: mask &= df["channel_group"].isin(sel_chan).to_numpy()
    if sel_promo: mask &= df["promo_type"].isin(sel_promo).to_numpy()
    return df.loc[mask]


df_filtered = apply_filters(df_main, ignore_quarter_month=False)
df_yearly_base = apply_filters(df_main, ignore_quarter_month=True)
df_ret_filtered = returns if not has_any_filter else (returns[returns["order_id"].isin(df_filtered["order_id"].unique())] if (not returns.empty and not df_filtered.empty) else pd.DataFrame(columns=["order_id", "Year", "Quarter", "YearMonth", "return_reason", "refund_amount"]))

# =====================================================================
# 4. TÍNH TOÁN 18 KPI & 8 BIỂU ĐỒ (ĐỒNG BỘ 100% VỚI EXCEL)
# =====================================================================
monthly = df_filtered.groupby("YearMonth", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum"), orders=("order_id", "nunique")).sort_values("YearMonth")
monthly["margin"] = np.where(monthly["net_revenue"] != 0, monthly["gross_profit"] / monthly["net_revenue"], 0)
monthly["aov"] = np.where(monthly["orders"] != 0, monthly["net_revenue"] / monthly["orders"], 0)

quarterly = df_filtered.groupby("Quarter", as_index=False, observed=True).agg(net_revenue=("net_revenue", "sum"), gross_profit=("gross_profit", "sum")).sort_values("Quarter")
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


def make_bar_labeled(x, y, title, orientation="v", color_neg=False, is_percent=False):
    colors = [T["bar_neg"] if (color_neg and val < 0) else T["bar_pos"] for val in y]
    labels = [f"{v:.1%}" if is_percent else fmt_short(v) for v in y]
    fig = go.Figure(go.Bar(x=x if orientation == "v" else y, y=y if orientation == "v" else x, orientation=orientation, marker=dict(color=colors), text=labels, textposition="outside", textfont=dict(size=10.5, color=T["text"]), cliponaxis=False))
    fig.update_layout(title=dict(text=f"<b>{title}</b>", x=0.01, font=dict(size=14.5, color=T["text"])), height=335, margin=dict(l=125 if orientation == "h" else 60, r=55 if orientation == "h" else 24, t=54, b=36), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), xaxis=dict(automargin=True, showgrid=(orientation == "h"), gridcolor=T["grid"], zerolinecolor=T["zero"], tickfont=dict(color=T["tick"], size=11)), yaxis=dict(automargin=True, showgrid=(orientation == "v"), gridcolor=T["grid"], zerolinecolor=T["zero"], tickfont=dict(color=T["tick"], size=11)))
    return fig


fig_combo_m = make_subplots(specs=[[{"secondary_y": True}]])
fig_combo_m.add_trace(go.Bar(name="Doanh thu thuần", x=monthly["YearMonth"].astype(str), y=monthly["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in monthly["net_revenue"]], textposition="outside", textfont=dict(size=9, color=T["text"]), cliponaxis=False), secondary_y=False)
fig_combo_m.add_trace(go.Scatter(name="Biên lợi nhuận (%)", x=monthly["YearMonth"].astype(str), y=monthly["margin"], mode="lines+markers+text", line=dict(color=T["line_color"], width=2.5), text=[f"{v:.0%}" for v in monthly["margin"]], textposition="top center", textfont=dict(size=9, color=T["line_color"])), secondary_y=True)
fig_combo_m.update_layout(title=dict(text="<b>Doanh thu thuần & Biên lợi nhuận (%) theo tháng</b>", x=0.01, font=dict(size=14.5, color=T["text"])), height=345, margin=dict(l=55, r=45, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
fig_combo_m.update_yaxes(showgrid=True, gridcolor=T["grid"], tickfont=dict(color=T["tick"]), secondary_y=False)
fig_combo_m.update_yaxes(showgrid=False, tickformat=".0%", tickfont=dict(color=T["line_color"]), secondary_y=True)

fig_combo_y = make_subplots(specs=[[{"secondary_y": True}]])
fig_combo_y.add_trace(go.Bar(name="Doanh thu năm", x=yearly["Year"].astype(str), y=yearly["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in yearly["net_revenue"]], textposition="outside", textfont=dict(size=10.5, color=T["text"]), cliponaxis=False), secondary_y=False)
fig_combo_y.add_trace(go.Scatter(name="Tăng trưởng YoY (%)", x=yearly["Year"].astype(str), y=yearly["yoy"], mode="lines+markers+text", line=dict(color=T["line_warn"], width=2.8), text=[f"{v:+.1%}" if pd.notna(v) else "" for v in yearly["yoy"]], textposition="top center", textfont=dict(size=10.5, color=T["line_warn"])), secondary_y=True)
fig_combo_y.update_layout(title=dict(text="<b>Doanh thu thuần theo năm & Tăng trưởng YoY (%)</b>", x=0.01, font=dict(size=14.5, color=T["text"])), height=345, margin=dict(l=55, r=45, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
fig_combo_y.update_yaxes(showgrid=True, gridcolor=T["grid"], tickfont=dict(color=T["tick"]), secondary_y=False)
fig_combo_y.update_yaxes(showgrid=False, tickformat=".0%", tickfont=dict(color=T["line_warn"]), secondary_y=True)

fig_qtr = go.Figure()
fig_qtr.add_trace(go.Bar(name="Doanh thu thuần", x=quarterly["Quarter"].astype(str), y=quarterly["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in quarterly["net_revenue"]], textposition="outside", cliponaxis=False))
fig_qtr.add_trace(go.Bar(name="Lợi nhuận gộp", x=quarterly["Quarter"].astype(str), y=quarterly["gross_profit"], marker_color=T["line_color"], text=[fmt_short(v) for v in quarterly["gross_profit"]], textposition="outside", cliponaxis=False))
fig_qtr.update_layout(barmode="group", title=dict(text="<b>Doanh thu thuần & Lợi nhuận gộp theo Quý</b>", x=0.01, font=dict(size=14.5, color=T["text"])), height=345, margin=dict(l=55, r=20, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"], tickfont=dict(color=T["tick"])), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))

fig_ord_aov = make_subplots(specs=[[{"secondary_y": True}]])
fig_ord_aov.add_trace(go.Bar(name="Số đơn hàng", x=monthly["YearMonth"].astype(str), y=monthly["orders"], marker_color=T["line_color"], text=[fmt_short(v) for v in monthly["orders"]], textposition="outside", textfont=dict(size=9, color=T["text"]), cliponaxis=False), secondary_y=False)
fig_ord_aov.add_trace(go.Scatter(name="Giá trị đơn TB (AOV)", x=monthly["YearMonth"].astype(str), y=monthly["aov"], mode="lines+markers+text", line=dict(color=T["line_warn"], width=2.5), text=[fmt_short(v) for v in monthly["aov"]], textposition="top center", textfont=dict(size=9, color=T["line_warn"])), secondary_y=True)
fig_ord_aov.update_layout(title=dict(text="<b>Số đơn hàng & Giá trị đơn trung bình (AOV) theo tháng</b>", x=0.01, font=dict(size=14.5, color=T["text"])), height=345, margin=dict(l=55, r=45, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
fig_ord_aov.update_yaxes(showgrid=True, gridcolor=T["grid"], tickfont=dict(color=T["tick"]), secondary_y=False)
fig_ord_aov.update_yaxes(showgrid=False, tickfont=dict(color=T["line_warn"]), secondary_y=True)

fig_donut_ov = go.Figure(go.Pie(labels=cat_agg["category"].astype(str), values=cat_agg["net_revenue"], hole=0.5, textinfo="label+percent", texttemplate="<b>%{label}</b><br>%{percent}"))
fig_donut_ov.update_layout(title=dict(text="<b>Cơ cấu Doanh thu theo Danh mục sản phẩm</b>", x=0.01, font=dict(size=14.5, color=T["text"])), height=345, margin=dict(l=20, r=20, t=50, b=20), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), showlegend=False)

fig_chan_ov = go.Figure()
fig_chan_ov.add_trace(go.Bar(name="Doanh thu thuần", x=chan_agg["channel_group"].astype(str), y=chan_agg["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in chan_agg["net_revenue"]], textposition="outside", cliponaxis=False))
fig_chan_ov.add_trace(go.Bar(name="Lợi nhuận gộp", x=chan_agg["channel_group"].astype(str), y=chan_agg["gross_profit"], marker_color=T["line_color"], text=[fmt_short(v) for v in chan_agg["gross_profit"]], textposition="outside", cliponaxis=False))
fig_chan_ov.update_layout(barmode="group", title=dict(text="<b>Doanh thu & Lợi nhuận theo Kênh bán hàng</b>", x=0.01, font=dict(size=14.5, color=T["text"])), height=345, margin=dict(l=55, r=20, t=58, b=34), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"], tickfont=dict(color=T["tick"])), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))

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
filter_info = f"Năm: {sel_year or 'Tất cả'} • Quý: {sel_quarter or 'Tất cả'} • Tháng: {sel_month or 'Tất cả'} • Danh mục: {sel_cat or 'Tất cả'} • Khu vực: {sel_reg or 'Tất cả'} • Kênh: {sel_chan or 'Tất cả'} • KM: {sel_promo or 'Tất cả'}"


# =====================================================================
# 5. XUẤT BÁO CÁO WORD & EXCEL
# =====================================================================
def create_word_report():
    from docx import Document
    from docx.shared import Inches
    doc = Document()
    doc.add_heading("COOLMATE - BÁO CÁO PHÂN TÍCH DỮ LIỆU BÁN HÀNG", level=1)
    doc.add_paragraph(f"Phạm vi lọc: {filter_info} | Cập nhật: {last_update_time}")
    doc.add_heading("1. Bảng tổng hợp 18 chỉ số KPI", level=2)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    for i, h in enumerate(["Chỉ số KPI", "Giá trị", "Diễn giải"]): table.rows[0].cells[i].text = h
    for title, val, sub in all_18_kpis:
        r = table.add_row().cells
        r[0].text, r[1].text, r[2].text = str(title), str(val), str(sub)
    doc.add_heading("2. Hệ thống 8 biểu đồ phân tích", level=2)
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
        ws["A1"], ws["A2"] = "COOLMATE - BÁO CÁO BÁN HÀNG (18 KPI)", f"Phạm vi: {filter_info}"
        ws["A1"].font = Font(size=15, bold=True, color="0F3D2E")
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width, ws.column_dimensions["C"].width = 30, 20, 34
        hfill = PatternFill(start_color="0F3D2E", end_color="0F3D2E", fill_type="solid")
        for cell in (ws["A4"], ws["B4"], ws["C4"]):
            cell.fill, cell.font, cell.alignment = hfill, Font(bold=True, color="FFFFFF"), Alignment(horizontal="center")
        for idx, (_, fig) in enumerate(charts_to_export):
            xl_img = XLImage(io.BytesIO(fig.to_image(format="png", width=880, height=410, scale=1.5)))
            xl_img.width, xl_img.height = 540, 260
            ws.add_image(xl_img, f"E{4 + idx * 17}")
        monthly.to_excel(writer, sheet_name="Theo_Thang", index=False)
        yearly.to_excel(writer, sheet_name="Theo_Nam_YoY", index=False)
        promo.to_excel(writer, sheet_name="Khuyen_Mai", index=False)
        ret.to_excel(writer, sheet_name="Hoan_Tra", index=False)
    return out.getvalue()


if clicked_word:
    with sidebar_dl_placeholder.container():
        with st.spinner("Đang tạo Word..."):
            try:
                st.download_button("Tải file Word (.docx)", data=create_word_report(), file_name="COOLMATE_Bao_Cao_18_KPI.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
            except Exception as e:
                st.error(f"Lỗi: {e}")

if clicked_excel:
    with sidebar_dl_placeholder.container():
        with st.spinner("Đang tạo Excel..."):
            try:
                st.download_button("Tải file Excel (.xlsx)", data=create_excel_report(), file_name="COOLMATE_Bao_Cao_18_KPI.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            except Exception as e:
                st.error(f"Lỗi: {e}")

# =====================================================================
# 6. THANH ĐIỀU HƯỚNG 1 DÒNG
# =====================================================================
pending_badge = f" ({len(pending_queue)})" if pending_queue else ""
nav_items = ["TỔNG QUAN", "18 BẢNG KPI", "PHÂN TÍCH CHUYÊN SÂU", "BẢNG SỐ LIỆU", "DỮ LIỆU PHÁT SINH"]
col_logo, col_nav, col_ref = st.columns([1.6, 5.8, 0.45], vertical_alignment="center")

with col_logo:
    st.markdown(render_coolmate_logo(), unsafe_allow_html=True)
with col_nav:
    for idx, (ncol, item) in enumerate(zip(st.columns(len(nav_items), gap="small"), nav_items)):
        label = f"{item}{pending_badge}" if item == "DỮ LIỆU PHÁT SINH" else item
        with ncol:
            if st.button(label, key=f"nav_active_{idx}" if st.session_state["active_page"] == item else f"nav_{idx}", use_container_width=True):
                st.session_state["active_page"] = item
                st.rerun()
with col_ref:
    if st.button("\u200b", key="btn_refresh", help="Cập nhật dữ liệu mới từ Data_Sales", use_container_width=True):
        clear_cache_and_reload()
        st.rerun()

st.markdown(f"<div class='filter-pill-bar'><div><b>Phạm vi dữ liệu:</b> &nbsp;{filter_info}</div><div class='time-badge'>{st.session_state['user_name']} • Cập nhật: {last_update_time}</div></div>", unsafe_allow_html=True)

if is_admin and pending_queue:
    st.markdown(f"<div class='pending-alert'>THÔNG BÁO QUẢN TRỊ: Có {len(pending_queue)} giao dịch phát sinh từ nhân viên đang chờ Sếp phê duyệt. Vào mục DỮ LIỆU PHÁT SINH để duyệt.</div>", unsafe_allow_html=True)
if "last_success_msg" in st.session_state:
    st.success(st.session_state.pop("last_success_msg"))

# =====================================================================
# 7. NỘI DUNG TỪNG TRANG
# =====================================================================
page = st.session_state["active_page"]

if page == "TỔNG QUAN":
    for col, (title, val, sub) in zip(st.columns(6), top_6_kpis):
        with col: st.markdown(f"<div class='kpi-card'><div class='kpi-label'>{title}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)
    st.markdown(f"""
    <div class="insight-strip">
        <div class="insight-item"><div class="insight-label">Danh mục dẫn đầu</div><div class="insight-val">{top_cat_name} ({top_cat_share:.1%})</div></div>
        <div class="insight-item"><div class="insight-label">Khu vực mạnh nhất</div><div class="insight-val">{top_reg_name}</div></div>
        <div class="insight-item"><div class="insight-label">Kênh bán chủ lực</div><div class="insight-val">{top_chan_name}</div></div>
        <div class="insight-item"><div class="insight-label">Tỷ lệ hoàn trả</div><div class="insight-val">{return_rate:.2%} ({total_refund:,.0f})</div></div>
    </div>""", unsafe_allow_html=True)
    for left_fig, right_fig in [(fig_combo_m, fig_combo_y), (fig_qtr, fig_ord_aov), (fig_donut_ov, fig_chan_ov), (fig_promo, fig_ret)]:
        c1, c2 = st.columns(2)
        with c1:
            with st.container(border=True): st.plotly_chart(left_fig, use_container_width=True, theme=None)
        with c2:
            with st.container(border=True): st.plotly_chart(right_fig, use_container_width=True, theme=None)

elif page == "18 BẢNG KPI":
    for grp_title, grp_data, cls in [
        ("#### Nhóm 1: Doanh thu & Tăng trưởng (KPI 1 – 6)", kpi_group_1, ""),
        ("#### Nhóm 2: Lợi nhuận & Chi phí (KPI 7 – 12)", kpi_group_2, "kpi-card-blue"),
        ("#### Nhóm 3: Đơn hàng, Sản phẩm & Hoàn trả (KPI 13 – 18)", kpi_group_3, "kpi-card-amber"),
    ]:
        st.markdown(grp_title)
        for col, (title, val, sub) in zip(st.columns(6), grp_data):
            with col: st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{title}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)
        st.markdown("<div style='height:14px;'></div>", unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown("#### Bảng tổng hợp 18 chỉ số KPI chuẩn báo cáo")
        st.dataframe(kpi_18_df, use_container_width=True, hide_index=True)
        st.download_button("Tải CSV 18 Bảng KPI", data=kpi_18_df.to_csv(index=False).encode("utf-8-sig"), file_name="COOLMATE_18_KPI.csv", mime="text/csv")

elif page == "PHÂN TÍCH CHUYÊN SÂU":
    with st.container(border=True):
        st.markdown("#### Theo dõi tiến độ mục tiêu doanh thu (Target Tracker)")
        tc1, tc2 = st.columns([1, 2.5], vertical_alignment="center")
        with tc1:
            rev_target = st.number_input("Nhập mục tiêu doanh thu kỳ này", min_value=1.0, value=max(float(round(net_rev * 1.15, -6)), 1000000.0), step=10000000.0)
        with tc2:
            pct_done = min(max(net_rev / rev_target, 0.0), 1.0) if rev_target > 0 else 0.0
            st.progress(pct_done, text=f"Hoàn thành {(net_rev / rev_target):.1%} | Thực đạt: {net_rev:,.0f} / {rev_target:,.0f} (Chênh lệch: {net_rev - rev_target:+,.0f})")
    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
    d1, d2 = st.columns(2)
    with d1:
        with st.container(border=True):
            fig_reg = go.Figure()
            fig_reg.add_trace(go.Bar(name="Doanh thu thuần", x=reg_agg["region"].astype(str), y=reg_agg["net_revenue"], marker_color=T["bar_pos"], text=[fmt_short(v) for v in reg_agg["net_revenue"]], textposition="outside", cliponaxis=False))
            fig_reg.add_trace(go.Bar(name="Lợi nhuận gộp", x=reg_agg["region"].astype(str), y=reg_agg["gross_profit"], marker_color=T["line_color"], text=[fmt_short(v) for v in reg_agg["gross_profit"]], textposition="outside", cliponaxis=False))
            fig_reg.update_layout(barmode="group", title=dict(text="<b>Doanh thu & Lợi nhuận theo Khu vực</b>", x=0.01, font=dict(size=14.5, color=T["text"])), height=350, margin=dict(l=55, r=20, t=54, b=36), plot_bgcolor=T["card_bg"], paper_bgcolor=T["card_bg"], font=dict(color=T["text"]), yaxis=dict(gridcolor=T["grid"], tickfont=dict(color=T["tick"])), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1))
            st.plotly_chart(fig_reg, use_container_width=True, theme=None)
    with d2:
        with st.container(border=True):
            st.plotly_chart(make_bar_labeled(cat_agg["category"].astype(str), cat_agg["gross_profit"], "Lợi nhuận gộp theo Danh mục sản phẩm", orientation="h", color_neg=True), use_container_width=True, theme=None)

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

elif page == "DỮ LIỆU PHÁT SINH":
    if pending_queue:
        with st.container(border=True):
            st.markdown(f"#### Danh sách giao dịch chờ phê duyệt ({len(pending_queue)})")
            if not is_admin:
                st.info("Các giao dịch dưới đây đang chờ Sếp (tài khoản `admin`) đăng nhập phê duyệt.")
            for idx_q, item in enumerate(pending_queue):
                summary_str = " | ".join([f"{k}: {v}" for k, v in list(item["overview_fields"].items())[:6]])
                q_c1, q_c2, q_c3 = st.columns([4.5, 1.0, 0.9], vertical_alignment="center")
                with q_c1:
                    st.markdown(f"**[{item['req_id']}] {item['title']}** — *Gửi bởi {item.get('submitted_by', 'Nhân viên')} lúc {item['submitted_at']}*")
                    st.caption(summary_str)
                if is_admin:
                    with q_c2:
                        if st.button("Duyệt", key=f"approve_{item['req_id']}", use_container_width=True):
                            st.session_state["last_success_msg"] = commit_transaction_to_dashboard(item["kind"], item["payload"])
                            save_json_list(pending_path, [x for x in pending_queue if x["req_id"] != item["req_id"]])
                            clear_cache_and_reload()
                            st.rerun()
                    with q_c3:
                        if st.button("Từ chối", key=f"reject_{item['req_id']}", use_container_width=True):
                            if item["kind"] == "excel" and "temp_path" in item["payload"] and os.path.exists(item["payload"]["temp_path"]):
                                try: os.remove(item["payload"]["temp_path"])
                                except Exception: pass
                            append_update_history(item["title"], f"Mã {item['req_id']} ({summary_str})", "Đã từ chối")
                            save_json_list(pending_path, [x for x in pending_queue if x["req_id"] != item["req_id"]])
                            st.session_state["last_success_msg"] = f"Đã từ chối yêu cầu {item['req_id']}."
                            st.rerun()
                if idx_q < len(pending_queue) - 1:
                    st.divider()
        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    # KHỐI KIỂM TOÁN & ĐỐI CHIẾU DỮ LIỆU (BỐ CỤC CHUYÊN NGHIỆP)
    with st.container(border=True):
        h_left, h_right = st.columns([2.2, 1.8], vertical_alignment="center")
        with h_left:
            st.markdown("#### Kiểm toán & Đối chiếu dữ liệu")
        with h_right:
            exp_c1, exp_c2 = st.columns(2, gap="small")
            with exp_c1:
                if st.button("Xuất Excel (.xlsx)", key="btn_gen_audit_xlsx", use_container_width=True):
                    with st.spinner("Đang tạo Excel..."):
                        st.session_state["audit_xlsx_bytes"] = build_audit_excel_bytes(audit_data)
            with exp_c2:
                if st.button("Xuất gói CSV (.zip)", key="btn_gen_audit_zip", use_container_width=True):
                    with st.spinner("Đang đóng gói CSV..."):
                        st.session_state["audit_zip_bytes"] = build_audit_zip_bytes(audit_data, df_main)

        if "audit_xlsx_bytes" in st.session_state or "audit_zip_bytes" in st.session_state:
            dl_c1, dl_c2 = st.columns(2, gap="small")
            with dl_c1:
                if "audit_xlsx_bytes" in st.session_state:
                    st.download_button(
                        "Tải xuống Excel Kiểm toán (.xlsx)",
                        data=st.session_state["audit_xlsx_bytes"],
                        file_name="COOLMATE_Kiem_Toan_Du_Lieu.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
            with dl_c2:
                if "audit_zip_bytes" in st.session_state:
                    st.download_button(
                        "Tải xuống gói CSV Kiểm toán (.zip)",
                        data=st.session_state["audit_zip_bytes"],
                        file_name="COOLMATE_Kiem_Toan_Full_CSV.zip",
                        mime="application/zip",
                        use_container_width=True,
                    )

        sum_df = audit_data["summary"]
        ord_raw_n = int(sum_df.iloc[0]["Dữ liệu thô (Raw)"])
        ord_clean_n = int(sum_df.iloc[0]["Dữ liệu sạch (Clean)"])
        ord_rej_n = int(sum_df.iloc[0]["Dữ liệu bị lọc (Rejected)"])
        ord_rate = sum_df.iloc[0]["Tỷ lệ giữ lại"]

        m_cols = st.columns(4, gap="small")
        for col, (lbl, val, sub, cls) in zip(m_cols, [
            ("TỔNG ĐƠN THÔ (RAW)", f"{ord_raw_n:,}", "Đọc từ thư mục Data_Sales", ""),
            ("ĐƠN SẠCH HỢP LỆ", f"{ord_clean_n:,}", "Đưa vào tính 18 KPI & Biểu đồ", ""),
            ("ĐƠN BỊ LỌC LOẠI", f"{ord_rej_n:,}", "Trùng mã / Trạng thái không hợp lệ", "kpi-card-amber"),
            ("TỶ LỆ DỮ LIỆU SẠCH", f"{ord_rate}", "Đối chiếu chuẩn 100%", "kpi-card-blue"),
        ]):
            with col:
                st.markdown(f"<div class='kpi-card {cls}'><div class='kpi-label'>{lbl}</div><div class='kpi-value'>{val}</div><div class='kpi-sub'>{sub}</div></div>", unsafe_allow_html=True)

        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

        tab_sum, tab_rej = st.tabs(["Tổng hợp & Lý do bị lọc", "Xem trước dữ liệu bị lọc (100 dòng đầu)"])
        with tab_sum:
            t_left, t_right = st.columns([1.45, 1], gap="medium")
            with t_left:
                st.caption("Bảng đối chiếu tổng hợp (Orders & OrderItems)")
                st.dataframe(audit_data["summary"], use_container_width=True, hide_index=True, height=115)
            with t_right:
                st.caption("Phân loại lý do bị lọc (Bảng Orders)")
                if not audit_data["ord_reasons"].empty:
                    st.dataframe(audit_data["ord_reasons"], use_container_width=True, hide_index=True, height=115)
                else:
                    st.success("Không có dòng đơn hàng nào bị lọc.")
        with tab_rej:
            if not audit_data["orders_rejected"].empty:
                st.dataframe(audit_data["orders_rejected"].head(100), use_container_width=True, hide_index=True, height=260)
            else:
                st.info("Danh sách dữ liệu bị lọc đang trống.")

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)

    in_col1, in_col2 = st.columns([1.25, 1], gap="large")
    with in_col1:
        with st.container(border=True):
            st.markdown("#### Ghi nhận giao dịch phát sinh")
            tx_mode = st.radio("Chọn phân loại giao dịch:", options=["Đơn bán hàng", "Đơn bị trả hàng"], horizontal=True)
            if tx_mode == "Đơn bán hàng":
                with st.form("form_sale_order"):
                    r1c1, r1c2 = st.columns(2)
                    with r1c1:
                        inp_date = st.date_input("Ngày bán hàng", value=date.today())
                        inp_cat = st.selectbox("Danh mục sản phẩm", sorted(df_main["category"].cat.categories.tolist()))
                        inp_reg = st.selectbox("Khu vực giao hàng", sorted(df_main["region"].cat.categories.tolist()))
                    with r1c2:
                        channel_options = {"Organic / Direct": "organic_search", "Paid": "paid_search", "CRM / Email": "email_campaign", "Referral": "referral"}
                        inp_chan_label = st.selectbox("Kênh bán hàng", list(channel_options.keys()))
                        inp_promo = st.selectbox("Loại khuyến mãi", ["(blank)", "percentage", "fixed"])
                        inp_qty = st.number_input("Số lượng bán", min_value=1, value=2, step=1)
                    r2c1, r2c2, r2c3, r2c4 = st.columns(4)
                    with r2c1: inp_price = st.number_input("Đơn giá bán", min_value=0.0, value=500000.0, step=10000.0)
                    with r2c2: inp_disc = st.number_input("Tiền giảm giá", min_value=0.0, value=0.0, step=10000.0)
                    with r2c3: inp_list = st.number_input("Giá niêm yết", min_value=0.0, value=550000.0, step=10000.0)
                    with r2c4: inp_cogs = st.number_input("Giá vốn (COGS)", min_value=0.0, value=350000.0, step=10000.0)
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
            if update_history:
                st.dataframe(pd.DataFrame(update_history), use_container_width=True, hide_index=True)
            else:
                st.info("Chưa có giao dịch phát sinh nào được ghi nhận.")
