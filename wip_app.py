"""
Aplikasi Streamlit Terpisah: Monitoring Saldo WIP (Working in Progress)
Rumus: Saldo WIP = Stok Awal Produk + Produksi + Penjualan (PGI bernilai negatif, stok awal = 0 per 30 Sep 2026)
Terintegrasi Google Sheets (Persisten saat Cloud Sleep) + Fallback Cache Lokal (.pkl)
"""

import streamlit as st
import pandas as pd
import numpy as np
from datetime import date
import io
import os
import json
import hmac
import gspread
from google.oauth2.service_account import Credentials

# ==========================================
# 1. KONFIGURASI HALAMAN & PROTEKSI LOGIN
# ==========================================
st.set_page_config(
    page_title="Monitoring Saldo WIP",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="expanded"
)

DEFAULT_OFFLINE_PASSWORD = "13102026"

def get_active_password():
    try:
        if "APP_PASSWORD" in st.secrets:
            return str(st.secrets["APP_PASSWORD"])
    except Exception:
        pass
    return DEFAULT_OFFLINE_PASSWORD

def check_password():
    if st.session_state.get("wip_auth", False):
        return True

    _, col_mid, _ = st.columns([1, 1.4, 1])
    with col_mid:
        st.markdown("### 🔒 Akses Terbatas — Monitoring Saldo WIP")
        st.caption("Masukkan kata sandi operasional untuk membuka dashboard.")
        with st.form("wip_login_form"):
            pwd_in = st.text_input("Kata Sandi", type="password", placeholder="Masukkan password...")
            if st.form_submit_button("🔓 Masuk ke Dashboard", use_container_width=True):
                if hmac.compare_digest(pwd_in, get_active_password()):
                    st.session_state["wip_auth"] = True
                    st.rerun()
                else:
                    st.error("❌ Kata sandi salah. Silakan coba lagi.")
    return False

if not check_password():
    st.stop()

DATA_DIR = "saved_data_wip"
FILE_MASTER = os.path.join(DATA_DIR, "master_wip.pkl")
FILE_PROD = os.path.join(DATA_DIR, "prod_wip.pkl")
FILE_PGI = os.path.join(DATA_DIR, "pgi_wip.pkl")
FILE_STOK_AWAL = os.path.join(DATA_DIR, "stok_awal_wip.pkl")

WS_MASTER = "Master WIP"
WS_PROD = "Data Produksi"
WS_PGI = "Data PGI"
WS_STOK_AWAL = "Stok Awal"

GSHEET_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

def clean_code(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s.strip()

def parse_num_id(series):
    if series is None or len(series) == 0:
        return pd.Series(dtype=float)

    def _conv(v):
        if pd.isna(v):
            return np.nan
        if isinstance(v, (int, float, np.number)):
            return float(v)
        s = str(v).replace("Rp", "").replace("rp", "").replace("\u00a0", "").replace(" ", "").strip()
        if not s:
            return np.nan
        if "," in s and "." in s:
            if s.rfind(",") > s.rfind("."):
                s = s.replace(".", "").replace(",", ".")
            else:
                s = s.replace(",", "")
        elif "," in s:
            s = s.replace(",", ".")
        try:
            return float(s)
        except Exception:
            return np.nan

    return series.apply(_conv)

def read_excel_or_csv(uploaded_file, preferred_sheet=None):
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    xls = pd.ExcelFile(uploaded_file)
    sheet_to_use = preferred_sheet if (preferred_sheet and preferred_sheet in xls.sheet_names) else xls.sheet_names[0]
    return pd.read_excel(uploaded_file, sheet_name=sheet_to_use)

def normalize_master_wip(df):
    if df is None or df.empty:
        return pd.DataFrame()
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    for c in d.columns:
        cl = c.lower()
        if any(k in cl for k in ["sales order", "material", "customer", "proyek", "mutu"]):
            d[c] = d[c].fillna("").apply(clean_code)
        elif any(k in cl for k in ["harga", "no.", "pu", "cogm"]):
            d[c] = parse_num_id(d[c])
    return d

def normalize_tx_wip(df, exact_date_col=None, fallback_keywords=None):
    if df is None or df.empty:
        return pd.DataFrame()
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]

    date_col = None
    if exact_date_col and exact_date_col in d.columns:
        date_col = exact_date_col
    elif fallback_keywords:
        date_col = next((c for c in d.columns if any(k in c.lower() for k in fallback_keywords)), None)

    if date_col:
        d[date_col] = pd.to_datetime(d[date_col], dayfirst=True, format="mixed", errors="coerce").dt.date
        d = d.dropna(subset=[date_col]).copy()

    for c in d.columns:
        cl = c.lower()
        if any(k in cl for k in ["sales order", "material", "proyek", "customer", "desc"]):
            d[c] = d[c].fillna("").apply(clean_code)
        elif any(k in cl for k in ["yield", "qty", "quantity", "amt", "vol"]):
            d[c] = parse_num_id(d[c]).fillna(0.0)
    return d

def save_pkl(df, path):
    os.makedirs(DATA_DIR, exist_ok=True)
    df.to_pickle(path)

def load_pkl(path):
    if os.path.exists(path):
        try:
            return pd.read_pickle(path)
        except Exception:
            return pd.DataFrame()
    return pd.DataFrame()

def has_gsheets_config():
    try:
        return "gcp_service_account" in st.secrets and "SPREADSHEET_ID" in st.secrets
    except Exception:
        return False

@st.cache_resource(show_spinner=False)
def get_gsheet_client():
    creds = Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]),
        scopes=GSHEET_SCOPES,
    )
    return gspread.authorize(creds)

def load_from_gsheet(ws_name, fallback_pkl):
    if has_gsheets_config():
        try:
            sh = get_gsheet_client().open_by_key(st.secrets["SPREADSHEET_ID"])
            ws = sh.worksheet(ws_name)
            values = ws.get_all_values()
            if values and len(values) > 1:
                headers = [str(h).strip() for h in values[0]]
                rows = values[1:]
                norm_rows = [
                    r + [""] * (len(headers) - len(r)) if len(r) < len(headers) else r[:len(headers)]
                    for r in rows
                ]
                df = pd.DataFrame(norm_rows, columns=headers)
                df = df[~df.apply(lambda row: all(str(x).strip() == "" for x in row), axis=1)].reset_index(drop=True)
                if not df.empty:
                    save_pkl(df, fallback_pkl)
                    return df
        except Exception:
            pass
    return load_pkl(fallback_pkl)

def save_to_gsheet(df, ws_name, fallback_pkl):
    save_pkl(df, fallback_pkl)
    if has_gsheets_config():
        try:
            sh = get_gsheet_client().open_by_key(st.secrets["SPREADSHEET_ID"])
            try:
                ws = sh.worksheet(ws_name)
            except gspread.WorksheetNotFound:
                ws = sh.add_worksheet(title=ws_name, rows=max(100, len(df) + 20), cols=max(15, len(df.columns) + 2))
            d_out = df.copy()
            for c in d_out.columns:
                if pd.api.types.is_datetime64_any_dtype(d_out[c]):
                    d_out[c] = d_out[c].dt.strftime("%Y-%m-%d")
                else:
                    d_out[c] = d_out[c].apply(
                        lambda v: v.isoformat() if hasattr(v, "isoformat") else ("" if pd.isna(v) else v)
                    )
            ws.clear()
            rows = [list(d_out.columns)] + d_out.values.tolist()
            ws.update(rows)
        except Exception as e:
            st.error(f"Gagal sinkron ke Google Sheets ({ws_name}): {e}")

def fmt_vol_1(val):
    if pd.isna(val):
        return "0,0"
    neg = "-" if val < 0 else ""
    s = f"{abs(float(val)):,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{neg}{s}"

def fmt_rp(val):
    if pd.isna(val):
        return "Rp 0"
    neg = "-" if val < 0 else ""
    return f"{neg}Rp {abs(float(val)):,.0f}".replace(",", ".")

def df_to_tsv(df_in):
    lines = ["\t".join(str(c) for c in df_in.columns)]
    for _, r in df_in.iterrows():
        lines.append("\t".join(str(v) for v in r.values))
    return "\n".join(lines)

def render_copy_btn(tsv_text, label="📋 Copy Tabel (Paste Excel/WA)", key_s="wip"):
    payload = json.dumps(tsv_text)
    uid = f"cp_{key_s}"
    code = f"""
    <div style="display:flex; align-items:center; gap:8px; margin: 4px 0;">
        <button id="{uid}" onclick="cpFunc_{uid}()" style="
            background-color:#2563EB; color:white; border:none; padding:6px 12px;
            border-radius:6px; font-size:13px; font-weight:600; cursor:pointer;">
            {label}
        </button>
        <span id="st_{uid}" style="font-size:12px; color:#166534; font-weight:600;"></span>
    </div>
    <script>
    function cpFunc_{uid}() {{
        const txt = {payload};
        const stEl = document.getElementById("st_{uid}");
        if (navigator.clipboard && navigator.clipboard.writeText) {{
            navigator.clipboard.writeText(txt).then(() => {{
                stEl.innerText = "✓ Tersalin!";
                setTimeout(() => {{ stEl.innerText = ""; }}, 2500);
            }}).catch(() => fb_{uid}(txt, stEl));
        }} else {{
            fb_{uid}(txt, stEl);
        }}
    }}
    function fb_{uid}(txt, stEl) {{
        const ta = document.createElement("textarea");
        ta.value = txt;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand("copy");
        document.body.removeChild(ta);
        stEl.innerText = "✓ Tersalin!";
        setTimeout(() => {{ stEl.innerText = ""; }}, 2500);
    }}
    </script>
    """
    st.components.v1.html(code, height=40)

@st.cache_data(show_spinner=False)
def render_table_png(df_in, row_types_tuple=None, title="Monitoring Saldo WIP"):
    try:
        import matplotlib.pyplot as plt
    except ImportError:
        return None

    rtypes = list(row_types_tuple) if row_types_tuple else None
    nr, nc = df_in.shape
    fig, ax = plt.subplots(figsize=(max(12, nc * 1.35), max(2.8, (nr + 2) * 0.4)), dpi=130)
    ax.axis("off")
    ax.set_title(title, fontsize=11.5, fontweight="bold", loc="left", pad=10, color="#0F172A")

    colors = []
    for i in range(nr):
        rt = rtypes[i] if rtypes and i < len(rtypes) else "data"
        if rt == "grandtotal":
            bg = "#DBEAFE"
        elif rt == "subtotal":
            bg = "#F1F5F9"
        else:
            bg = "#FFFFFF" if i % 2 == 0 else "#F8FAFC"
        colors.append([bg] * nc)

    tbl = ax.table(
        cellText=df_in.astype(str).values.tolist(),
        colLabels=[str(c) for c in df_in.columns],
        cellColours=colors,
        colColours=["#1E293B"] * nc,
        cellLoc="left",
        loc="center"
    )
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(8.0)
    tbl.scale(1.0, 1.32)

    for (r, c), cell in tbl.get_celld().items():
        cell.set_edgecolor("#CBD5E1")
        cell.set_linewidth(0.6)
        if r == 0:
            cell.get_text().set_color("#FFFFFF")
            cell.get_text().set_weight("bold")
        else:
            rt = rtypes[r - 1] if rtypes and (r - 1) < len(rtypes) else "data"
            if rt == "grandtotal":
                cell.get_text().set_color("#1E3A8A")
                cell.get_text().set_weight("bold")
            elif rt == "subtotal":
                cell.get_text().set_color("#0F172A")
                cell.get_text().set_weight("bold")
            else:
                cell.get_text().set_color("#1E293B")

    plt.tight_layout()
    buf = io.BytesIO()
    plt.savefig(buf, format="png", bbox_inches="tight", dpi=130)
    plt.close(fig)
    return buf.getvalue()

def style_total_rows(rtypes):
    def _style(row):
        rt = rtypes[row.name]
        if rt == "grandtotal":
            return ["background-color: #DBEAFE; font-weight: 700; color: #1E3A8A"] * len(row)
        if rt == "subtotal":
            return ["background-color: #F1F5F9; font-weight: 600; color: #0F172A"] * len(row)
        return [""] * len(row)
    return _style

# ==========================================
# 2. DEFAULT DATA AWAL & LOAD DARI GOOGLE SHEETS
# ==========================================
def default_master():
    rows = [
        {"No.": 1, "Nama Customer": "WASKITA - BRANTAS - KSO", "INT Proyek": "DPR 1", "Nama Proyek": "Pembangunan Gedung Dan Kawasan Lembaga DPR I IKN", "Mutu Produk": "RMX FC30 SL12 TW2 2026", "Kode Material": "3018128", "Kode Sales Order": "4330004588", "Harga Satuan (Rp)": 1560000, "Harga Satuan COGM (Rp)": 1383282},
        {"No.": 2, "Nama Customer": "WASKITA - BRANTAS - KSO", "INT Proyek": "DPR 1", "Nama Proyek": "Pembangunan Gedung Dan Kawasan Lembaga DPR I IKN", "Mutu Produk": "RMX B0  SL12 TW3", "Kode Material": "3018277", "Kode Sales Order": "4330004437", "Harga Satuan (Rp)": 1350000, "Harga Satuan COGM (Rp)": 1124148},
        {"No.": 3, "Nama Customer": "WASKITA - BRANTAS - KSO", "INT Proyek": "DPR 1", "Nama Proyek": "Pembangunan Gedung Dan Kawasan Lembaga DPR I IKN", "Mutu Produk": "RMX B0  SL12 TW3", "Kode Material": "3018277", "Kode Sales Order": "4330004548", "Harga Satuan (Rp)": 1350000, "Harga Satuan COGM (Rp)": 1124148},
        {"No.": 4, "Nama Customer": "WEGE-NINDYA-WIKA KSO", "INT Proyek": "DPR 2", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga DPR II Ibu Kota Nusantara", "Mutu Produk": "RMX FC30 SL18 FA 15% TW3 2026", "Kode Material": "3018260", "Kode Sales Order": "4330004549", "Harga Satuan (Rp)": 1570000, "Harga Satuan COGM (Rp)": 1355089},
        {"No.": 5, "Nama Customer": "WEGE-NINDYA-WIKA KSO", "INT Proyek": "DPR 2", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga DPR II Ibu Kota Nusantara", "Mutu Produk": "RMX FC30 SL12 TW2 2026", "Kode Material": "3018128", "Kode Sales Order": "4330004549", "Harga Satuan (Rp)": 1530000, "Harga Satuan COGM (Rp)": 1383282},
        {"No.": 6, "Nama Customer": "ADHI - PP - PENTA KSO", "INT Proyek": "DPD", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga DPD Ibu Kota Nusantara", "Mutu Produk": "RMX FC30 SL12 TW2 2026 DPD", "Kode Material": "3018129", "Kode Sales Order": "4330004543", "Harga Satuan (Rp)": 1530000, "Harga Satuan COGM (Rp)": 1383282},
        {"No.": 7, "Nama Customer": "ADHI - PP - PENTA KSO", "INT Proyek": "DPD", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga DPD Ibu Kota Nusantara", "Mutu Produk": "RMX FC30 SL18 TW2 2026 DPD", "Kode Material": "3018127", "Kode Sales Order": "4330004363", "Harga Satuan (Rp)": 1590000, "Harga Satuan COGM (Rp)": 1383282},
        {"No.": 8, "Nama Customer": "ADHI - PP - PENTA KSO", "INT Proyek": "DPD", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga DPD Ibu Kota Nusantara", "Mutu Produk": "RMX FC30 SL15 TW3 2026 DPD", "Kode Material": "3018393", "Kode Sales Order": "4330004532", "Harga Satuan (Rp)": 1560000, "Harga Satuan COGM (Rp)": 1355089},
        {"No.": 9, "Nama Customer": "ADHI - PP - PENTA KSO", "INT Proyek": "DPD", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga DPD Ibu Kota Nusantara", "Mutu Produk": "RMX FC30 SL15 TW3 2026 DPD", "Kode Material": "3018393", "Kode Sales Order": "4330004570", "Harga Satuan (Rp)": 1560000, "Harga Satuan COGM (Rp)": 1355089},
        {"No.": 10, "Nama Customer": "ADHI - DETA KSO", "INT Proyek": "MK", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga Mahkamah Konstitusi, Komisi Yudisial Dan Masjid Di Ibu Kota Nusantara", "Mutu Produk": "RMX B0  SL12 TW3", "Kode Material": "3018277", "Kode Sales Order": "4330004542", "Harga Satuan (Rp)": 1310000, "Harga Satuan COGM (Rp)": 1124148},
        {"No.": 11, "Nama Customer": "ADHI - DETA KSO", "INT Proyek": "MK", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga Mahkamah Konstitusi, Komisi Yudisial Dan Masjid Di Ibu Kota Nusantara", "Mutu Produk": "RMX FC25 SL12 TW2 2026", "Kode Material": "3018160", "Kode Sales Order": "4330004542", "Harga Satuan (Rp)": 1511000, "Harga Satuan COGM (Rp)": 1355089},
        {"No.": 12, "Nama Customer": "ADHI - DETA KSO", "INT Proyek": "MK", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga Mahkamah Konstitusi, Komisi Yudisial Dan Masjid Di Ibu Kota Nusantara", "Mutu Produk": "RMX FC30 SL12 TW2 2026", "Kode Material": "3018128", "Kode Sales Order": "4330004542", "Harga Satuan (Rp)": 1530000, "Harga Satuan COGM (Rp)": 1383282},
        {"No.": 13, "Nama Customer": "ADHI - DETA KSO", "INT Proyek": "MK", "Nama Proyek": "Pembangunan Bangunan Gedung Dan Kawasan Lembaga Mahkamah Konstitusi, Komisi Yudisial Dan Masjid Di Ibu Kota Nusantara", "Mutu Produk": "RMX FC30 SL18 TW2 2026 DPD", "Kode Material": "3018127", "Kode Sales Order": "4330004542", "Harga Satuan (Rp)": 1590000, "Harga Satuan COGM (Rp)": 1383282},
        {"No.": 14, "Nama Customer": "HK - PP - WIKA - WSKT KSO", "INT Proyek": "YDKTF", "Nama Proyek": "PROYEK PEMB. JALAN KAWASAN KOMPLEKS YUDIKATIF IKN", "Mutu Produk": "RMX FC10 NFA 10 CM YUDIKATIF", "Kode Material": "3018483", "Kode Sales Order": "4330004530", "Harga Satuan (Rp)": 1290000, "Harga Satuan COGM (Rp)": 1124148},
        {"No.": 15, "Nama Customer": "HK - PP - WIKA - WSKT KSO", "INT Proyek": "YDKTF", "Nama Proyek": "PROYEK PEMB. JALAN KAWASAN KOMPLEKS YUDIKATIF IKN", "Mutu Produk": "RMX FC20 NFA 10 CM YUDIKATIF", "Kode Material": "3018484", "Kode Sales Order": "4330004530", "Harga Satuan (Rp)": 1440000, "Harga Satuan COGM (Rp)": 1355089},
        {"No.": 16, "Nama Customer": "HK - PP - WIKA - WSKT KSO", "INT Proyek": "YDKTF", "Nama Proyek": "PROYEK PEMB. JALAN KAWASAN KOMPLEKS YUDIKATIF IKN", "Mutu Produk": "RMX FC30 NFA 10 CM YUDIKATIF", "Kode Material": "3018485", "Kode Sales Order": "4330004530", "Harga Satuan (Rp)": 1550000, "Harga Satuan COGM (Rp)": 1383282},
        {"No.": 17, "Nama Customer": "HK - PP - WIKA - WSKT KSO", "INT Proyek": "YDKTF", "Nama Proyek": "PROYEK PEMB. JALAN KAWASAN KOMPLEKS YUDIKATIF IKN", "Mutu Produk": "RMX FC30 SCC NFA 55-65 CM YUDIKATIF", "Kode Material": "3018486", "Kode Sales Order": "4330004530", "Harga Satuan (Rp)": 1690000, "Harga Satuan COGM (Rp)": 1383282},
    ]
    return normalize_master_wip(pd.DataFrame(rows))

def build_default_stok_awal(df_m):
    rows = []
    for _, r in df_m.iterrows():
        rows.append({
            "Key_SO_MAT": f"{clean_code(r.get('Kode Sales Order', ''))}_{clean_code(r.get('Kode Material', ''))}",
            "INT Proyek": str(r.get("INT Proyek", "")),
            "Nama Proyek": str(r.get("Nama Proyek", "")),
            "Kode Sales Order": clean_code(r.get("Kode Sales Order", "")),
            "Kode Material": clean_code(r.get("Kode Material", "")),
            "Mutu Produk": str(r.get("Mutu Produk", "")),
            "Stok Awal (m³)": 0.0
        })
    return pd.DataFrame(rows)

def load_initial_data():
    m_df = normalize_master_wip(load_from_gsheet(WS_MASTER, FILE_MASTER))
    if m_df.empty:
        if os.path.exists("Master Data WIP.xlsx"):
            try:
                m_df = normalize_master_wip(pd.read_excel("Master Data WIP.xlsx", sheet_name="Master Kontrak"))
            except Exception:
                m_df = default_master()
        else:
            m_df = default_master()
        save_to_gsheet(m_df, WS_MASTER, FILE_MASTER)

    p_df = normalize_tx_wip(
        load_from_gsheet(WS_PROD, FILE_PROD),
        exact_date_col="Confirmed finish date",
        fallback_keywords=["finish date", "tanggal", "tgl"]
    )
    if p_df.empty and os.path.exists("Data Produksi Cut Off.xlsx"):
        try:
            p_df = normalize_tx_wip(
                pd.read_excel("Data Produksi Cut Off.xlsx", sheet_name="COOIS_Prod. Cut Off"),
                exact_date_col="Confirmed finish date",
                fallback_keywords=["finish date", "tanggal", "tgl"]
            )
            save_to_gsheet(p_df, WS_PROD, FILE_PROD)
        except Exception:
            p_df = pd.DataFrame()

    g_df = normalize_tx_wip(
        load_from_gsheet(WS_PGI, FILE_PGI),
        exact_date_col="Posting Date",
        fallback_keywords=["posting", "tanggal", "tgl"]
    )
    if g_df.empty and os.path.exists("Data PGI Cut Off.xlsx"):
        try:
            g_df = normalize_tx_wip(
                pd.read_excel("Data PGI Cut Off.xlsx", sheet_name="PGI"),
                exact_date_col="Posting Date",
                fallback_keywords=["posting", "tanggal", "tgl"]
            )
            save_to_gsheet(g_df, WS_PGI, FILE_PGI)
        except Exception:
            g_df = pd.DataFrame()

    s_df = load_from_gsheet(WS_STOK_AWAL, FILE_STOK_AWAL)
    if s_df.empty:
        s_df = build_default_stok_awal(m_df)
        save_to_gsheet(s_df, WS_STOK_AWAL, FILE_STOK_AWAL)
    else:
        s_df["Kode Sales Order"] = s_df["Kode Sales Order"].apply(clean_code)
        s_df["Kode Material"] = s_df["Kode Material"].apply(clean_code)
        s_df["Key_SO_MAT"] = s_df["Kode Sales Order"] + "_" + s_df["Kode Material"]
        s_df["Stok Awal (m³)"] = parse_num_id(s_df["Stok Awal (m³)"]).fillna(0.0)

    return m_df, p_df, g_df, s_df

if "wip_master" not in st.session_state or "wip_prod" not in st.session_state or "wip_pgi" not in st.session_state or "wip_stok_awal" not in st.session_state:
    m0, p0, g0, s0 = load_initial_data()
    st.session_state.wip_master = m0
    st.session_state.wip_prod = p0
    st.session_state.wip_pgi = g0
    st.session_state.wip_stok_awal = s0

# ==========================================
# 3. SIDEBAR: UPLOAD EXCEL & KONTROL
# ==========================================
st.sidebar.title("Kontrol Saldo WIP")
st.sidebar.caption("Acuan Stok Awal: **0,0 m³** per akhir **30 Sep 2026**")
if has_gsheets_config():
    st.sidebar.success("☁️ Tersinkron ke Google Sheets")
else:
    st.sidebar.info("💾 Mode Cache Lokal (.pkl)")

if st.sidebar.button("🔄 Muat Ulang dari Google Sheets", use_container_width=True):
    for k in ["wip_master", "wip_prod", "wip_pgi", "wip_stok_awal"]:
        st.session_state.pop(k, None)
    st.rerun()

with st.sidebar.expander("📤 Upload Berkas Excel WIP", expanded=False):
    up_m = st.file_uploader("1. Master Data WIP (.xlsx/.csv)", type=["xlsx", "xls", "csv"], key="wip_up_m")
    if up_m is not None:
        df_um = normalize_master_wip(read_excel_or_csv(up_m, preferred_sheet="Master Kontrak"))
        st.session_state.wip_master = df_um
        save_to_gsheet(df_um, WS_MASTER, FILE_MASTER)
        st.session_state.wip_stok_awal = build_default_stok_awal(df_um)
        save_to_gsheet(st.session_state.wip_stok_awal, WS_STOK_AWAL, FILE_STOK_AWAL)
        st.success("✓ Master WIP diperbarui & tersimpan ke Google Sheets!")

    up_p = st.file_uploader("2. Data Produksi Cut Off (.xlsx/.csv)", type=["xlsx", "xls", "csv"], key="wip_up_p")
    if up_p is not None:
        df_up = normalize_tx_wip(
            read_excel_or_csv(up_p, preferred_sheet="COOIS_Prod. Cut Off"),
            exact_date_col="Confirmed finish date",
            fallback_keywords=["finish date", "tanggal", "tgl"]
        )
        st.session_state.wip_prod = df_up
        save_to_gsheet(df_up, WS_PROD, FILE_PROD)
        st.success(f"✓ Data Produksi WIP diperbarui ({len(df_up)} baris) & tersimpan ke Google Sheets!")

    up_g = st.file_uploader("3. Data PGI Cut Off (.xlsx/.csv)", type=["xlsx", "xls", "csv"], key="wip_up_g")
    if up_g is not None:
        df_ug = normalize_tx_wip(
            read_excel_or_csv(up_g, preferred_sheet="PGI"),
            exact_date_col="Posting Date",
            fallback_keywords=["posting", "tanggal", "tgl"]
        )
        st.session_state.wip_pgi = df_ug
        save_to_gsheet(df_ug, WS_PGI, FILE_PGI)
        st.success(f"✓ Data PGI WIP diperbarui ({len(df_ug)} baris) & tersimpan ke Google Sheets!")

    if st.button("🔄 Reset Stok Awal = 0 (30 Sep 2026)"):
        s_reset = build_default_stok_awal(st.session_state.wip_master)
        st.session_state.wip_stok_awal = s_reset
        save_to_gsheet(s_reset, WS_STOK_AWAL, FILE_STOK_AWAL)
        st.rerun()

st.sidebar.markdown("---")
if st.sidebar.button("🚪 Kunci / Keluar Sesi", use_container_width=True):
    st.session_state["wip_auth"] = False
    st.rerun()

# ==========================================
# 4. NORMALISASI DATA & INPUT MANUAL
# ==========================================
df_m = normalize_master_wip(st.session_state.wip_master).reset_index(drop=True)
df_p = normalize_tx_wip(
    st.session_state.wip_prod,
    exact_date_col="Confirmed finish date",
    fallback_keywords=["finish date", "tanggal", "tgl"]
).reset_index(drop=True)
df_g = normalize_tx_wip(
    st.session_state.wip_pgi,
    exact_date_col="Posting Date",
    fallback_keywords=["posting", "tanggal", "tgl"]
).reset_index(drop=True)
df_sa = st.session_state.wip_stok_awal.copy() if not st.session_state.wip_stok_awal.empty else build_default_stok_awal(df_m)

col_so_m = "Kode Sales Order" if "Kode Sales Order" in df_m.columns else next((c for c in df_m.columns if "sales order" in c.lower()), "Kode Sales Order")
col_mat_m = "Kode Material" if "Kode Material" in df_m.columns else next((c for c in df_m.columns if "material" in c.lower()), "Kode Material")
df_m["Kode Sales Order"] = df_m[col_so_m].apply(clean_code) if col_so_m in df_m.columns else ""
df_m["Kode Material"] = df_m[col_mat_m].apply(clean_code) if col_mat_m in df_m.columns else ""
df_m["Key_SO_MAT"] = df_m["Kode Sales Order"] + "_" + df_m["Kode Material"]

if "Nama Proyek" not in df_m.columns:
    df_m["Nama Proyek"] = df_m.get("INT Proyek", "")

int_proj_map = {r["Key_SO_MAT"]: str(r.get("INT Proyek", "")) for _, r in df_m.iterrows()}
nama_proj_map = {r["Key_SO_MAT"]: str(r.get("Nama Proyek", "")) for _, r in df_m.iterrows()}

col_pu_m = "Harga Satuan (Rp)" if "Harga Satuan (Rp)" in df_m.columns else next(
    (c for c in df_m.columns if ("harga satuan" in c.lower() and "cogm" not in c.lower() and "hpp" not in c.lower()) or c.lower().strip() in {"pu", "pu (rp)", "harga pu", "harga jual"}),
    None
)
col_cogs_m = "Harga Satuan COGM (Rp)" if "Harga Satuan COGM (Rp)" in df_m.columns else next(
    (c for c in df_m.columns if any(k in c.lower() for k in ["cogm", "hpp"])),
    None
)

df_m["PU_Satuan"] = parse_num_id(df_m[col_pu_m]).fillna(0.0) if col_pu_m and col_pu_m in df_m.columns else 0.0
df_m["COGM_Satuan"] = parse_num_id(df_m[col_cogs_m]).fillna(0.0) if col_cogs_m and col_cogs_m in df_m.columns else 0.0

col_so_p = next((c for c in df_p.columns if "sales order" in c.lower()), "Sales Order") if not df_p.empty else "Sales Order"
col_mat_p = next((c for c in df_p.columns if "material" in c.lower() and "desc" not in c.lower()), "Material") if not df_p.empty else "Material"
col_tgl_p = "Confirmed finish date" if (not df_p.empty and "Confirmed finish date" in df_p.columns) else (next((c for c in df_p.columns if any(k in c.lower() for k in ["finish date", "tanggal", "tgl"])), "Confirmed finish date") if not df_p.empty else "Confirmed finish date")
col_qty_p = "Confirmed Yield Quantity (GMEIN)" if (not df_p.empty and "Confirmed Yield Quantity (GMEIN)" in df_p.columns) else (next((c for c in df_p.columns if any(k in c.lower() for k in ["yield", "qty", "quantity", "vol"])), "Confirmed Yield Quantity (GMEIN)") if not df_p.empty else "Confirmed Yield Quantity (GMEIN)")

col_so_g = next((c for c in df_g.columns if "sales order" in c.lower()), "Sales Order") if not df_g.empty else "Sales Order"
col_mat_g = next((c for c in df_g.columns if "material" in c.lower() and "desc" not in c.lower()), "Material") if not df_g.empty else "Material"
col_tgl_g = "Posting Date" if (not df_g.empty and "Posting Date" in df_g.columns) else (next((c for c in df_g.columns if any(k in c.lower() for k in ["posting", "tanggal", "tgl"])), "Posting Date") if not df_g.empty else "Posting Date")
col_qty_g = "Qty in unit of entry" if (not df_g.empty and "Qty in unit of entry" in df_g.columns) else (next((c for c in df_g.columns if any(k in c.lower() for k in ["qty", "quantity", "vol"])), "Qty in unit of entry") if not df_g.empty else "Qty in unit of entry")

all_dates = []
if not df_p.empty and col_tgl_p in df_p.columns:
    all_dates.extend(df_p[col_tgl_p].dropna().tolist())
if not df_g.empty and col_tgl_g in df_g.columns:
    all_dates.extend(df_g[col_tgl_g].dropna().tolist())

min_d = min(all_dates) if all_dates else date(2026, 9, 30)
max_d = max(all_dates) if all_dates else date(2026, 11, 25)
all_projects = list(dict.fromkeys(df_m["INT Proyek"].dropna().astype(str).tolist())) if "INT Proyek" in df_m.columns else []

# ==========================================
# 5. HEADER & INPUT MANUAL PRODUKSI / PGI
# ==========================================
st.markdown("## 📦 Monitoring Saldo WIP (Working in Progress)")
st.caption("Rumus: **Saldo WIP = Stok Awal Produk + Produksi + Penjualan** (Penjualan PGI bernilai negatif; Stok Awal **0,0 m³** per akhir **30 Sep 2026**)")

item_opts = {
    f"[{i+1}] {r.get('INT Proyek', '')} | {r.get('Mutu Produk', '')} (SO: {r.get('Kode Sales Order', '')} | Mat: {r.get('Kode Material', '')})": i
    for i, r in df_m.iterrows()
}

im1, im2 = st.columns(2)
with im1:
    with st.expander("➕ Input Manual Produksi"):
        with st.form("form_in_prod"):
            sel_p = st.selectbox("Pilih Item Proyek / Mutu:", list(item_opts.keys()), key="sel_in_prod")
            ref_p = df_m.loc[item_opts[sel_p]]
            tgl_ip = st.date_input("Tanggal Produksi", value=max_d, key="tgl_in_prod")
            vol_ip = st.number_input("Volume Produksi (m³)", min_value=0.0, value=6.0, step=1.0, key="vol_in_prod")
            if st.form_submit_button("💾 Simpan Produksi Manual"):
                new_p = {
                    col_so_p: clean_code(ref_p.get("Kode Sales Order", "")),
                    col_mat_p: clean_code(ref_p.get("Kode Material", "")),
                    "Material description": str(ref_p.get("Mutu Produk", "")),
                    col_qty_p: float(vol_ip),
                    col_tgl_p: tgl_ip,
                    "Nama Customer": str(ref_p.get("Nama Customer", "")),
                    "Nama Proyek": str(ref_p.get("Nama Proyek", ""))
                }
                df_p_upd = normalize_tx_wip(
                    pd.concat([st.session_state.wip_prod, pd.DataFrame([new_p])], ignore_index=True),
                    exact_date_col=col_tgl_p,
                    fallback_keywords=["finish date", "tanggal", "tgl"]
                )
                st.session_state.wip_prod = df_p_upd
                save_to_gsheet(df_p_upd, WS_PROD, FILE_PROD)
                st.success("✓ Produksi manual tersimpan ke Google Sheets!")
                st.rerun()

with im2:
    with st.expander("🚚 Input Manual PGI (Penjualan)"):
        with st.form("form_in_pgi"):
            sel_g = st.selectbox("Pilih Item Proyek / Mutu:", list(item_opts.keys()), key="sel_in_pgi")
            ref_g = df_m.loc[item_opts[sel_g]]
            tgl_ig = st.date_input("Tanggal Posting PGI", value=max_d, key="tgl_in_pgi")
            vol_ig = st.number_input("Volume PGI / Penjualan (m³) — negatif untuk keluar", value=-6.0, step=1.0, key="vol_in_pgi")
            if st.form_submit_button("💾 Simpan PGI Manual"):
                new_g = {
                    col_so_g: clean_code(ref_g.get("Kode Sales Order", "")),
                    col_mat_g: clean_code(ref_g.get("Kode Material", "")),
                    "Material description": str(ref_g.get("Mutu Produk", "")),
                    col_qty_g: float(vol_ig),
                    col_tgl_g: tgl_ig,
                    "Nama Customer": str(ref_g.get("Nama Customer", "")),
                    "Nama Proyek": str(ref_g.get("Nama Proyek", ""))
                }
                df_g_upd = normalize_tx_wip(
                    pd.concat([st.session_state.wip_pgi, pd.DataFrame([new_g])], ignore_index=True),
                    exact_date_col=col_tgl_g,
                    fallback_keywords=["posting", "tanggal", "tgl"]
                )
                st.session_state.wip_pgi = df_g_upd
                save_to_gsheet(df_g_upd, WS_PGI, FILE_PGI)
                st.success("✓ PGI manual tersimpan ke Google Sheets!")
                st.rerun()

def compute_wip_df(d_start_val, d_end_val, stok_awal_map_in):
    if not df_p.empty and col_so_p in df_p.columns and col_mat_p in df_p.columns and col_tgl_p in df_p.columns and col_qty_p in df_p.columns:
        p_s = df_p[(df_p[col_tgl_p] >= d_start_val) & (df_p[col_tgl_p] <= d_end_val)].copy()
        p_s["Key_SO_MAT"] = p_s[col_so_p].apply(clean_code) + "_" + p_s[col_mat_p].apply(clean_code)
        pmap = p_s.groupby("Key_SO_MAT")[col_qty_p].sum()
    else:
        pmap = pd.Series(dtype=float)

    if not df_g.empty and col_so_g in df_g.columns and col_mat_g in df_g.columns and col_tgl_g in df_g.columns and col_qty_g in df_g.columns:
        g_s = df_g[(df_g[col_tgl_g] >= d_start_val) & (df_g[col_tgl_g] <= d_end_val)].copy()
        g_s["Key_SO_MAT"] = g_s[col_so_g].apply(clean_code) + "_" + g_s[col_mat_g].apply(clean_code)
        gmap = g_s.groupby("Key_SO_MAT")[col_qty_g].sum()
    else:
        gmap = pd.Series(dtype=float)

    out = df_m.copy()
    out["Stok Awal (m³)"] = out["Key_SO_MAT"].map(stok_awal_map_in).fillna(0.0)
    out["Produksi (m³)"] = out["Key_SO_MAT"].map(pmap).fillna(0.0)
    out["Penjualan (m³)"] = out["Key_SO_MAT"].map(gmap).fillna(0.0)
    out["Saldo WIP (m³)"] = out["Stok Awal (m³)"] + out["Produksi (m³)"] + out["Penjualan (m³)"]

    out["Prod Rp PU"] = out["Produksi (m³)"] * out["PU_Satuan"]
    out["Prod Rp COGM"] = out["Produksi (m³)"] * out["COGM_Satuan"]

    out["Penjualan Rp PU"] = out["Penjualan (m³)"] * out["PU_Satuan"]
    out["Penjualan Rp COGM"] = out["Penjualan (m³)"] * out["COGM_Satuan"]

    out["Saldo WIP Rp PU"] = out["Saldo WIP (m³)"] * out["PU_Satuan"]
    out["Saldo WIP Rp COGM"] = out["Saldo WIP (m³)"] * out["COGM_Satuan"]
    return out

def build_wip_table(df_full_grp, df_disp_grp, cols_to_show):
    rows_t = []
    rtypes_t = []
    for proj, _ in df_full_grp.groupby("INT Proyek", sort=False):
        grp = df_disp_grp[df_disp_grp["INT Proyek"] == proj]
        for _, r in grp.iterrows():
            rows_t.append({
                "INT Proyek": str(r.get("INT Proyek", "")),
                "Nama Proyek": str(r.get("Nama Proyek", "")),
                "Kode Sales Order": str(r.get("Kode Sales Order", "")),
                "Kode Material": str(r.get("Kode Material", "")),
                "Mutu Produk": str(r.get("Mutu Produk", "")),
                "Stok Awal (m³)": fmt_vol_1(r["Stok Awal (m³)"]),
                "Produksi (m³)": fmt_vol_1(r["Produksi (m³)"]),
                "Prod Rp PU": fmt_rp(r["Prod Rp PU"]),
                "Prod Rp COGM": fmt_rp(r["Prod Rp COGM"]),
                "Penjualan (m³)": fmt_vol_1(r["Penjualan (m³)"]),
                "Penjualan Rp PU": fmt_rp(r["Penjualan Rp PU"]),
                "Penjualan Rp COGM": fmt_rp(r["Penjualan Rp COGM"]),
                "Saldo WIP (m³)": fmt_vol_1(r["Saldo WIP (m³)"]),
                "Saldo WIP Rp PU": fmt_rp(r["Saldo WIP Rp PU"]),
                "Saldo WIP Rp COGM": fmt_rp(r["Saldo WIP Rp COGM"]),
            })
            rtypes_t.append("data")

        rows_t.append({
            "INT Proyek": f"SUBTOTAL {proj}",
            "Nama Proyek": "",
            "Kode Sales Order": "",
            "Kode Material": "",
            "Mutu Produk": f"{len(grp)} Item",
            "Stok Awal (m³)": fmt_vol_1(grp["Stok Awal (m³)"].sum()),
            "Produksi (m³)": fmt_vol_1(grp["Produksi (m³)"].sum()),
            "Prod Rp PU": fmt_rp(grp["Prod Rp PU"].sum()),
            "Prod Rp COGM": fmt_rp(grp["Prod Rp COGM"].sum()),
            "Penjualan (m³)": fmt_vol_1(grp["Penjualan (m³)"].sum()),
            "Penjualan Rp PU": fmt_rp(grp["Penjualan Rp PU"].sum()),
            "Penjualan Rp COGM": fmt_rp(grp["Penjualan Rp COGM"].sum()),
            "Saldo WIP (m³)": fmt_vol_1(grp["Saldo WIP (m³)"].sum()),
            "Saldo WIP Rp PU": fmt_rp(grp["Saldo WIP Rp PU"].sum()),
            "Saldo WIP Rp COGM": fmt_rp(grp["Saldo WIP Rp COGM"].sum()),
        })
        rtypes_t.append("subtotal")

    rows_t.append({
        "INT Proyek": "GRAND TOTAL",
        "Nama Proyek": "",
        "Kode Sales Order": "",
        "Kode Material": "",
        "Mutu Produk": f"{len(df_disp_grp)} Item",
        "Stok Awal (m³)": fmt_vol_1(df_disp_grp["Stok Awal (m³)"].sum()),
        "Produksi (m³)": fmt_vol_1(df_disp_grp["Produksi (m³)"].sum()),
        "Prod Rp PU": fmt_rp(df_disp_grp["Prod Rp PU"].sum()),
        "Prod Rp COGM": fmt_rp(df_disp_grp["Prod Rp COGM"].sum()),
        "Penjualan (m³)": fmt_vol_1(df_disp_grp["Penjualan (m³)"].sum()),
        "Penjualan Rp PU": fmt_rp(df_disp_grp["Penjualan Rp PU"].sum()),
        "Penjualan Rp COGM": fmt_rp(df_disp_grp["Penjualan Rp COGM"].sum()),
        "Saldo WIP (m³)": fmt_vol_1(df_disp_grp["Saldo WIP (m³)"].sum()),
        "Saldo WIP Rp PU": fmt_rp(df_disp_grp["Saldo WIP Rp PU"].sum()),
        "Saldo WIP Rp COGM": fmt_rp(df_disp_grp["Saldo WIP Rp COGM"].sum()),
    })
    rtypes_t.append("grandtotal")

    return pd.DataFrame(rows_t)[cols_to_show], rtypes_t

st.markdown("---")

# ==========================================
# 6. TABS UTAMA (TAB 1: PERIODE, TAB 2: BULANAN, TAB 3: EDIT)
# ==========================================
tab1, tab2, tab3 = st.tabs([
    "📊 1. Sisa Saldo WIP",
    "📅 2. Saldo WIP Bulanan",
    "✏️ 3. Edit Stok Awal & Data"
])

all_cols_wip = [
    "INT Proyek", "Nama Proyek", "Kode Sales Order", "Kode Material", "Mutu Produk",
    "Stok Awal (m³)",
    "Produksi (m³)", "Prod Rp PU", "Prod Rp COGM",
    "Penjualan (m³)", "Penjualan Rp PU", "Penjualan Rp COGM",
    "Saldo WIP (m³)", "Saldo WIP Rp PU", "Saldo WIP Rp COGM"
]
default_hidden_cols = {"Nama Proyek"}

with tab1:
    if "wip_d_start" not in st.session_state:
        st.session_state.wip_d_start = date(2026, 9, 30)
    if "wip_d_end" not in st.session_state:
        st.session_state.wip_d_end = max_d

    def apply_quick_period():
        opt = st.session_state.wip_quick_period
        if opt == "Sejak 30 Sep 2026 s.d. Akhir Data":
            st.session_state.wip_d_start = date(2026, 9, 30)
            st.session_state.wip_d_end = max_d
        elif opt == "Bulan Oktober 2026":
            st.session_state.wip_d_start = date(2026, 10, 1)
            st.session_state.wip_d_end = date(2026, 10, 31)
        elif opt == "Bulan November 2026":
            st.session_state.wip_d_start = date(2026, 11, 1)
            st.session_state.wip_d_end = date(2026, 11, 30)
        elif opt == "Semua Tanggal":
            st.session_state.wip_d_start = min_d
            st.session_state.wip_d_end = max_d

    fc1, fc2, fc3, fc4 = st.columns([2, 1.2, 1.2, 1])
    with fc1:
        st.selectbox(
            "Pilihan Periode Cepat:",
            ["Sejak 30 Sep 2026 s.d. Akhir Data", "Bulan Oktober 2026", "Bulan November 2026", "Semua Tanggal", "Kustom"],
            index=0,
            key="wip_quick_period",
            on_change=apply_quick_period
        )
    with fc2:
        d_start = pd.to_datetime(st.date_input("Dari Tanggal", key="wip_d_start")).date()
    with fc3:
        d_end = pd.to_datetime(st.date_input("Sampai Tanggal", key="wip_d_end")).date()
    with fc4:
        st.write("")
        with st.popover("👁️ Atur Kolom", use_container_width=True):
            vis_cols = [c for c in all_cols_wip if st.checkbox(c, value=(c not in default_hidden_cols), key=f"wip_col_{c}")]
    if not vis_cols:
        vis_cols = ["INT Proyek", "Nama Proyek", "Mutu Produk", "Stok Awal (m³)", "Produksi (m³)", "Penjualan (m³)", "Saldo WIP (m³)", "Saldo WIP Rp PU", "Saldo WIP Rp COGM"]

    sel_proj = st.multiselect(
        "🔍 Filter Proyek:",
        options=all_projects,
        default=all_projects,
        key="wip_proj_filter"
    )
    if not sel_proj:
        sel_proj = all_projects

    hide_wip_zero = st.toggle(
        "🙈 Sembunyikan Nilai Saldo WIP = 0",
        value=False,
        key="hide_wip_zero_t1"
    )

    if d_start > d_end:
        st.error("Tanggal awal tidak boleh melebihi tanggal akhir!")
    else:
        stok_awal_map = df_sa.groupby("Key_SO_MAT")["Stok Awal (m³)"].sum() if not df_sa.empty and "Key_SO_MAT" in df_sa.columns else pd.Series(dtype=float)
        df_calc_all = compute_wip_df(d_start, d_end, stok_awal_map)
        df_calc_proj = df_calc_all[df_calc_all["INT Proyek"].astype(str).isin(sel_proj)].copy()

        if hide_wip_zero:
            df_calc_disp = df_calc_proj[df_calc_proj["Saldo WIP (m³)"].round(4) != 0.0].copy()
        else:
            df_calc_disp = df_calc_proj.copy()

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Stok Awal Produk", f"{fmt_vol_1(df_calc_disp['Stok Awal (m³)'].sum())} m³")
        k2.metric("Produksi", f"{fmt_vol_1(df_calc_disp['Produksi (m³)'].sum())} m³", f"PU: {fmt_rp(df_calc_disp['Prod Rp PU'].sum())}", delta_color="off")
        k3.metric("Penjualan (PGI)", f"{fmt_vol_1(df_calc_disp['Penjualan (m³)'].sum())} m³", f"PU: {fmt_rp(df_calc_disp['Penjualan Rp PU'].sum())}", delta_color="off")
        k4.metric("Sisa Saldo WIP", f"{fmt_vol_1(df_calc_disp['Saldo WIP (m³)'].sum())} m³", f"COGM: {fmt_rp(df_calc_disp['Saldo WIP Rp COGM'].sum())}", delta_color="off")

        st.subheader(f"Sisa Saldo WIP Periode {d_start.strftime('%d/%m/%Y')} – {d_end.strftime('%d/%m/%Y')}")
        df_disp, rtypes = build_wip_table(df_calc_proj, df_calc_disp, vis_cols)
        st.dataframe(df_disp.style.apply(style_total_rows(rtypes), axis=1), use_container_width=True, hide_index=True)

        b1, b2, b3 = st.columns([1.3, 1.3, 1.5])
        with b1:
            render_copy_btn(df_to_tsv(df_disp), label="📋 Copy Tabel (Paste Excel/WA)", key_s="saldo_wip")
        with b2:
            png_b = render_table_png(df_disp, tuple(rtypes), title=f"Saldo WIP ({d_start} s.d. {d_end})")
            if png_b is not None:
                st.download_button("📸 Unduh Gambar Tabel (.PNG)", data=png_b, file_name=f"Saldo_WIP_{d_start}_sd_{d_end}.png", mime="image/png", key="dl_png_t1")
        with b3:
            xbuf = io.BytesIO()
            with pd.ExcelWriter(xbuf, engine="openpyxl") as w:
                df_disp.to_excel(w, sheet_name="Saldo_WIP", index=False)
            st.download_button("📥 Unduh Saldo WIP (Excel)", data=xbuf.getvalue(), file_name=f"Saldo_WIP_{d_start}_sd_{d_end}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_xlsx_t1")

with tab2:
    st.subheader("📅 Sisa Saldo WIP Bulanan (Sep, Okt, Nov)")
    st.caption("Stok awal tiap bulan otomatis mengambil saldo akhir bulan sebelumnya (acuan **0,0 m³** akhir 30 Sep 2026).")

    bulan_list = [
        ("Sep 2026", date(2026, 9, 1), date(2026, 9, 30)),
        ("Okt 2026", date(2026, 10, 1), date(2026, 10, 31)),
        ("Nov 2026", date(2026, 11, 1), date(2026, 11, 30)),
    ]

    mb1, mb2, mb3, mb4 = st.columns([1.4, 2.2, 1.0, 1.0])
    with mb1:
        pilih_bulan = st.selectbox("Pilih Bulan:", [b[0] for b in bulan_list], index=2, key="wip_pilih_bulan")
    with mb2:
        sel_proj_m = st.multiselect("🔍 Filter Proyek:", options=all_projects, default=all_projects, key="wip_proj_bulan")
    with mb3:
        st.write("")
        with st.popover("👁️ Atur Kolom", use_container_width=True):
            vis_cols_m = [c for c in all_cols_wip if st.checkbox(c, value=(c not in default_hidden_cols), key=f"wip_col_m_{c}")]
        if not vis_cols_m:
            vis_cols_m = ["INT Proyek", "Nama Proyek", "Mutu Produk", "Stok Awal (m³)", "Produksi (m³)", "Penjualan (m³)", "Saldo WIP (m³)", "Saldo WIP Rp PU", "Saldo WIP Rp COGM"]
    with mb4:
        st.write("")
        hide_wip_zero_m = st.toggle("🙈 Hide WIP = 0", value=False, key="hide_wip_zero_t2")

    if not sel_proj_m:
        sel_proj_m = all_projects

    base_sa = df_sa.groupby("Key_SO_MAT")["Stok Awal (m³)"].sum() if not df_sa.empty and "Key_SO_MAT" in df_sa.columns else pd.Series(dtype=float)
    rolling_sa = {k: float(base_sa.get(k, 0.0)) for k in df_m["Key_SO_MAT"].unique()}

    monthly_results = {}
    summary_rows = []

    for label_b, b_start, b_end in bulan_list:
        df_b = compute_wip_df(b_start, b_end, pd.Series(rolling_sa))
        monthly_results[label_b] = df_b.copy()

        df_b_proj = df_b[df_b["INT Proyek"].astype(str).isin(sel_proj_m)]
        summary_rows.append({
            "Bulan": label_b,
            "Stok Awal (m³)": fmt_vol_1(df_b_proj["Stok Awal (m³)"].sum()),
            "Produksi (m³)": fmt_vol_1(df_b_proj["Produksi (m³)"].sum()),
            "Prod Rp PU": fmt_rp(df_b_proj["Prod Rp PU"].sum()),
            "Prod Rp COGM": fmt_rp(df_b_proj["Prod Rp COGM"].sum()),
            "Penjualan (m³)": fmt_vol_1(df_b_proj["Penjualan (m³)"].sum()),
            "Penjualan Rp PU": fmt_rp(df_b_proj["Penjualan Rp PU"].sum()),
            "Penjualan Rp COGM": fmt_rp(df_b_proj["Penjualan Rp COGM"].sum()),
            "Saldo WIP Akhir (m³)": fmt_vol_1(df_b_proj["Saldo WIP (m³)"].sum()),
            "Saldo WIP Rp PU": fmt_rp(df_b_proj["Saldo WIP Rp PU"].sum()),
            "Saldo WIP Rp COGM": fmt_rp(df_b_proj["Saldo WIP Rp COGM"].sum()),
        })

        next_sa_map = df_b.groupby("Key_SO_MAT")["Saldo WIP (m³)"].sum().to_dict()
        for k in rolling_sa:
            rolling_sa[k] = float(next_sa_map.get(k, rolling_sa[k]))

    st.markdown("**Ringkasan Bulanan (Sep – Nov 2026)**")
    st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)

    st.markdown("---")
    df_cur_m_all = monthly_results[pilih_bulan]
    df_cur_m_proj = df_cur_m_all[df_cur_m_all["INT Proyek"].astype(str).isin(sel_proj_m)].copy()
    if hide_wip_zero_m:
        df_cur_m_disp = df_cur_m_proj[df_cur_m_proj["Saldo WIP (m³)"].round(4) != 0.0].copy()
    else:
        df_cur_m_disp = df_cur_m_proj.copy()

    st.markdown(f"**Rincian Saldo WIP — {pilih_bulan}**")
    df_m_tbl, rtypes_m = build_wip_table(df_cur_m_proj, df_cur_m_disp, vis_cols_m)
    st.dataframe(df_m_tbl.style.apply(style_total_rows(rtypes_m), axis=1), use_container_width=True, hide_index=True)

    mb_c1, mb_c2, _ = st.columns([1.3, 1.5, 1.5])
    with mb_c1:
        render_copy_btn(df_to_tsv(df_m_tbl), label="📋 Copy Tabel Bulanan", key_s="wip_bulanan")
    with mb_c2:
        xbuf_m = io.BytesIO()
        with pd.ExcelWriter(xbuf_m, engine="openpyxl") as wm:
            pd.DataFrame(summary_rows).to_excel(wm, sheet_name="Ringkasan_Bulanan", index=False)
            df_m_tbl.to_excel(wm, sheet_name=f"Rincian_{pilih_bulan.replace(' ', '_')}", index=False)
        st.download_button("📥 Unduh Rekap Bulanan (Excel)", data=xbuf_m.getvalue(), file_name=f"Saldo_WIP_Bulanan_{pilih_bulan.replace(' ', '_')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_xlsx_t2")

with tab3:
    # --- 1. Stok Awal Produk (Expander Tanda Panah) ---
    with st.expander("✏️ Edit Stok Awal Produk (m³)", expanded=False):
        ed_sa = st.data_editor(df_sa, num_rows="dynamic", use_container_width=True, key="wip_ed_sa")
        if st.button("💾 Simpan Stok Awal"):
            ed_sa_clean = ed_sa.copy()
            ed_sa_clean["Kode Sales Order"] = ed_sa_clean["Kode Sales Order"].apply(clean_code)
            ed_sa_clean["Kode Material"] = ed_sa_clean["Kode Material"].apply(clean_code)
            ed_sa_clean["Key_SO_MAT"] = ed_sa_clean["Kode Sales Order"] + "_" + ed_sa_clean["Kode Material"]
            ed_sa_clean["Stok Awal (m³)"] = parse_num_id(ed_sa_clean["Stok Awal (m³)"]).fillna(0.0)
            st.session_state.wip_stok_awal = ed_sa_clean
            save_to_gsheet(ed_sa_clean, WS_STOK_AWAL, FILE_STOK_AWAL)
            st.success("✓ Stok Awal tersimpan ke Google Sheets!")
            st.rerun()

    st.markdown("---")

    # --- 2. Tabel Data Produksi (Expander Tanda Panah + Filter Proyek + Atur Kolom) ---
    with st.expander("📋 Data Produksi (Cut Off + Input Manual)", expanded=True):
        if not df_p.empty:
            p_prep = df_p.copy().reset_index(drop=True)
            p_key_s = p_prep[col_so_p].apply(clean_code) + "_" + p_prep[col_mat_p].apply(clean_code) if (col_so_p in p_prep.columns and col_mat_p in p_prep.columns) else pd.Series([""] * len(p_prep), index=p_prep.index)
            p_prep["INT Proyek"] = p_key_s.map(int_proj_map).fillna("")
            if "Nama Proyek" not in p_prep.columns or p_prep["Nama Proyek"].astype(str).str.strip().eq("").all():
                p_prep["Nama Proyek"] = p_key_s.map(nama_proj_map).fillna("")
            else:
                p_prep["Nama Proyek"] = p_prep["Nama Proyek"].where(p_prep["Nama Proyek"].astype(str).str.strip() != "", p_key_s.map(nama_proj_map).fillna(""))
            p_prep["_orig_pos"] = p_prep.index

            candidate_cols_p = [c for c in [col_tgl_p, "INT Proyek", col_so_p, col_mat_p, "Material description", "Nama Proyek", col_qty_p] if c in p_prep.columns]
            default_hide_p = {"Nama Proyek"}

            fp_col, cp_col = st.columns([4, 1])
            with fp_col:
                sel_proj_p = st.multiselect(
                    "🔍 Filter Proyek (Data Produksi):",
                    options=all_projects,
                    default=all_projects,
                    key="t3_proj_prod"
                )
            with cp_col:
                st.write("")
                with st.popover("👁️ Atur Kolom", use_container_width=True):
                    vis_cols_p = [c for c in candidate_cols_p if st.checkbox(c, value=(c not in default_hide_p), key=f"t3_p_col_{c}")]
            if not vis_cols_p:
                vis_cols_p = candidate_cols_p
            if not sel_proj_p:
                sel_proj_p = all_projects

            mask_p = p_prep["INT Proyek"].astype(str).isin(sel_proj_p)
            df_p_filtered = p_prep[mask_p][vis_cols_p + ["_orig_pos"]].copy()

            ed_p = st.data_editor(
                df_p_filtered,
                num_rows="dynamic",
                use_container_width=True,
                key="wip_ed_prod",
                column_config={"_orig_pos": st.column_config.NumberColumn(disabled=True)},
                column_order=vis_cols_p,
            )
            if st.button("💾 Simpan Perubahan Produksi"):
                full_p_clean = normalize_tx_wip(
                    st.session_state.wip_prod,
                    exact_date_col=col_tgl_p,
                    fallback_keywords=["finish date", "tanggal", "tgl"]
                ).reset_index(drop=True)

                kept_orig_pos = set()
                if "_orig_pos" in ed_p.columns:
                    for v in ed_p["_orig_pos"].dropna():
                        try:
                            kept_orig_pos.add(int(float(v)))
                        except Exception:
                            pass

                filtered_orig_pos = set(df_p_filtered["_orig_pos"].astype(int).tolist())
                removed_pos = filtered_orig_pos - kept_orig_pos
                if removed_pos:
                    full_p_clean = full_p_clean.drop(index=[i for i in removed_pos if i in full_p_clean.index]).reset_index(drop=True)

                for _, r_ed in ed_p.iterrows():
                    raw_pos = r_ed.get("_orig_pos", None)
                    if pd.notna(raw_pos):
                        pos_int = int(float(raw_pos))
                        if pos_int in full_p_clean.index:
                            for cname in vis_cols_p:
                                if cname in full_p_clean.columns and cname in r_ed.index:
                                    val_new = r_ed[cname]
                                    if cname == col_qty_p:
                                        val_new = float(parse_num_id(pd.Series([val_new])).fillna(0.0).iloc[0])
                                    full_p_clean.at[pos_int, cname] = val_new

                new_rows_df = ed_p[ed_p["_orig_pos"].isna()].drop(columns=["_orig_pos"], errors="ignore")
                if not new_rows_df.empty:
                    new_rows_norm = normalize_tx_wip(
                        new_rows_df,
                        exact_date_col=col_tgl_p,
                        fallback_keywords=["finish date", "tanggal", "tgl"]
                    )
                    full_p_clean = pd.concat([full_p_clean, new_rows_norm], ignore_index=True)

                full_p_clean = normalize_tx_wip(
                    full_p_clean,
                    exact_date_col=col_tgl_p,
                    fallback_keywords=["finish date", "tanggal", "tgl"]
                ).reset_index(drop=True)
                st.session_state.wip_prod = full_p_clean
                save_to_gsheet(full_p_clean, WS_PROD, FILE_PROD)
                st.success("✓ Data Produksi tersimpan ke Google Sheets!")
                st.rerun()
        else:
            st.info("Belum ada data produksi.")

    st.markdown("---")

    # --- 3. Tabel Data PGI / Penjualan (Expander Tanda Panah + Filter Proyek + Atur Kolom) ---
    with st.expander("🚚 Data PGI / Penjualan (Cut Off + Input Manual)", expanded=True):
        if not df_g.empty:
            g_prep = df_g.copy().reset_index(drop=True)
            g_key_s = g_prep[col_so_g].apply(clean_code) + "_" + g_prep[col_mat_g].apply(clean_code) if (col_so_g in g_prep.columns and col_mat_g in g_prep.columns) else pd.Series([""] * len(g_prep), index=g_prep.index)
            g_prep["INT Proyek"] = g_key_s.map(int_proj_map).fillna("")
            if "Nama Proyek" not in g_prep.columns or g_prep["Nama Proyek"].astype(str).str.strip().eq("").all():
                g_prep["Nama Proyek"] = g_key_s.map(nama_proj_map).fillna("")
            else:
                g_prep["Nama Proyek"] = g_prep["Nama Proyek"].where(g_prep["Nama Proyek"].astype(str).str.strip() != "", g_key_s.map(nama_proj_map).fillna(""))
            g_prep["_orig_pos"] = g_prep.index

            candidate_cols_g = [c for c in [col_tgl_g, "INT Proyek", col_so_g, col_mat_g, "Material description", "Nama Proyek", col_qty_g] if c in g_prep.columns]
            default_hide_g = {"Nama Proyek"}

            fg_col, cg_col = st.columns([4, 1])
            with fg_col:
                sel_proj_g = st.multiselect(
                    "🔍 Filter Proyek (Data PGI):",
                    options=all_projects,
                    default=all_projects,
                    key="t3_proj_pgi"
                )
            with cg_col:
                st.write("")
                with st.popover("👁️ Atur Kolom", use_container_width=True):
                    vis_cols_g = [c for c in candidate_cols_g if st.checkbox(c, value=(c not in default_hide_g), key=f"t3_g_col_{c}")]
            if not vis_cols_g:
                vis_cols_g = candidate_cols_g
            if not sel_proj_g:
                sel_proj_g = all_projects

            mask_g = g_prep["INT Proyek"].astype(str).isin(sel_proj_g)
            df_g_filtered = g_prep[mask_g][vis_cols_g + ["_orig_pos"]].copy()

            ed_g = st.data_editor(
                df_g_filtered,
                num_rows="dynamic",
                use_container_width=True,
                key="wip_ed_pgi",
                column_config={"_orig_pos": st.column_config.NumberColumn(disabled=True)},
                column_order=vis_cols_g,
            )
            if st.button("💾 Simpan Perubahan PGI"):
                full_g_clean = normalize_tx_wip(
                    st.session_state.wip_pgi,
                    exact_date_col=col_tgl_g,
                    fallback_keywords=["posting", "tanggal", "tgl"]
                ).reset_index(drop=True)

                kept_orig_pos_g = set()
                if "_orig_pos" in ed_g.columns:
                    for v in ed_g["_orig_pos"].dropna():
                        try:
                            kept_orig_pos_g.add(int(float(v)))
                        except Exception:
                            pass

                filtered_orig_pos_g = set(df_g_filtered["_orig_pos"].astype(int).tolist())
                removed_pos_g = filtered_orig_pos_g - kept_orig_pos_g
                if removed_pos_g:
                    full_g_clean = full_g_clean.drop(index=[i for i in removed_pos_g if i in full_g_clean.index]).reset_index(drop=True)

                for _, r_ed in ed_g.iterrows():
                    raw_pos = r_ed.get("_orig_pos", None)
                    if pd.notna(raw_pos):
                        pos_int = int(float(raw_pos))
                        if pos_int in full_g_clean.index:
                            for cname in vis_cols_g:
                                if cname in full_g_clean.columns and cname in r_ed.index:
                                    val_new = r_ed[cname]
                                    if cname == col_qty_g:
                                        val_new = float(parse_num_id(pd.Series([val_new])).fillna(0.0).iloc[0])
                                    full_g_clean.at[pos_int, cname] = val_new

                new_rows_df_g = ed_g[ed_g["_orig_pos"].isna()].drop(columns=["_orig_pos"], errors="ignore")
                if not new_rows_df_g.empty:
                    new_rows_norm_g = normalize_tx_wip(
                        new_rows_df_g,
                        exact_date_col=col_tgl_g,
                        fallback_keywords=["posting", "tanggal", "tgl"]
                    )
                    full_g_clean = pd.concat([full_g_clean, new_rows_norm_g], ignore_index=True)

                full_g_clean = normalize_tx_wip(
                    full_g_clean,
                    exact_date_col=col_tgl_g,
                    fallback_keywords=["posting", "tanggal", "tgl"]
                ).reset_index(drop=True)
                st.session_state.wip_pgi = full_g_clean
                save_to_gsheet(full_g_clean, WS_PGI, FILE_PGI)
                st.success("✓ Data PGI tersimpan ke Google Sheets!")
                st.rerun()
        else:
            st.info("Belum ada data PGI.")
