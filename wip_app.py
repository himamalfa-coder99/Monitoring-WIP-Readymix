"""
Aplikasi Streamlit Web Terpadu: Operasional Batching Plant (app_web_terpadu_bp.py)
Menggunakan Spreadsheet Google Sheets Saldo WIP yang sudah ada (via st.secrets) + Fallback Cache Lokal (.pkl)
Menghubungkan Input Produksi Harian ke:
  1. Sisa Nilai Kontrak (SNK) — Cut-Off Cepat Bulanan Sep s.d Des 2026
  2. Produksi Bulanan
  3. Saldo WIP (Periode + Saldo WIP Bulanan Bergulir Sep s.d Des 2026)
  4. Evaluasi PPIC (Eva. Ra vs Ri BB + Eva. Ra vs Ri Solar)
  5. Edit Master & Data Sumber (Sinkron ke Google Sheets + Cache Lokal)
"""

import streamlit as st
import pandas as pd
import numpy as np
from datetime import date
import io
import os
import json
import hmac
import calendar
import gspread
from google.oauth2.service_account import Credentials

# ==========================================
# 1. KONFIGURASI HALAMAN & PROTEKSI LOGIN
# ==========================================
st.set_page_config(
    page_title="Operasional Terpadu BP — SNK, WIP & PPIC",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Aktifkan True untuk mode web terproteksi; ubah ke False jika ingin bypass sementara saat tes lokal
ENABLE_PASSWORD = True
DEFAULT_OFFLINE_PASSWORD = "13102026"

def get_active_password():
    try:
        if "APP_PASSWORD" in st.secrets:
            return str(st.secrets["APP_PASSWORD"])
    except Exception:
        pass
    return DEFAULT_OFFLINE_PASSWORD

def check_password():
    if not ENABLE_PASSWORD:
        return True
    if st.session_state.get("terpadu_auth", False):
        return True

    _, col_mid, _ = st.columns([1, 1.4, 1])
    with col_mid:
        st.markdown("### 🔒 Akses Terbatas — Operasional Batching Plant")
        st.caption("Masukkan kata sandi operasional untuk membuka dashboard web.")
        with st.form("login_form_web_terpadu"):
            pwd_in = st.text_input("Kata Sandi", type="password", placeholder="Masukkan password...")
            if st.form_submit_button("🔓 Masuk ke Dashboard", use_container_width=True):
                if hmac.compare_digest(pwd_in, get_active_password()):
                    st.session_state["terpadu_auth"] = True
                    st.rerun()
                else:
                    st.error("❌ Kata sandi salah. Silakan coba lagi.")
    return False

if not check_password():
    st.stop()

REF_EXCEL_FILE = "DB_Intergrasi Operasional BP.xlsx"
DATA_DIR = "saved_data_web_terpadu"

FILE_MASTER_WIP = os.path.join(DATA_DIR, "master_wip.pkl")
FILE_PROD = os.path.join(DATA_DIR, "data_produksi.pkl")
FILE_PGI = os.path.join(DATA_DIR, "data_pgi.pkl")
FILE_STOK_AWAL = os.path.join(DATA_DIR, "stok_awal.pkl")
FILE_MASTER_BB_SOLAR = os.path.join(DATA_DIR, "master_bb_solar.pkl")
FILE_GI = os.path.join(DATA_DIR, "data_pemakaian_bb.pkl")
FILE_SOLAR = os.path.join(DATA_DIR, "data_pemakaian_solar.pkl")
FILE_HARSAT_SOLAR = os.path.join(DATA_DIR, "harsat_solar_bulanan.pkl")

# Memakai nama worksheet yang sudah ada di file Google Sheets Saldo WIP
WS_MASTER_WIP = "Master WIP"
WS_PROD = "Data Produksi"
WS_PGI = "Data PGI"
WS_STOK_AWAL = "Stok Awal"
WS_MASTER_BB_SOLAR = "Master BB Solar"
WS_GI = "Data Pemakaian BB"
WS_SOLAR = "Data Pemakaian Solar"
WS_HARSAT_SOLAR = "Harsat Solar"

GSHEET_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

DEFAULT_HARSAT_SOLAR_RENC = 21671.0
DEFAULT_HARSAT_SOLAR_REAL = 27200.0

BB_SPECS = [
    ("1500000", "Semen Tipe 1", "KG", "Semen Tipe 1 (Kg)", "Harsat Semen Tipe 1"),
    ("1500005", "Pasir 1", "M3", "Pasir 1 (M3)", "Harsat Pasir 1"),
    ("3000000", "Split 1/2", "M3", "Split 1/2 (M3)", "Harsat Split 1/2"),
    ("1500010", "Admixture Tipe D", "L", "Admixture Tipe D (L)", "Harsat Admixture Tipe D"),
    ("1500009", "Admixture Tipe C", "L", "Admixture Tipe C (L)", "Harsat Admixture Tipe C"),
    ("1500018", "Air", "L", "Air (L)", "Harsat Air"),
]

BULAN_INDO = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "Mei", 6: "Jun",
    7: "Jul", 8: "Agu", 9: "Sep", 10: "Okt", 11: "Nov", 12: "Des"
}

EVAL_BAND_COLS = [
    "Selisih Qty", "Selisih Rp", "Status", "Eff/ineff thdp Qty", "Eff/ineff thdp Rp"
]

# ==========================================
# 2. UTILITAS FORMAT, GOOGLE SHEETS & CACHE
# ==========================================
def clean_code(series):
    if series is None:
        return pd.Series(dtype=str)
    return series.fillna("").astype(str).str.replace(r'\.0$', '', regex=True).str.strip()

def clean_code_scalar(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return "" if s.lower() == "nan" else s.strip()

def parse_num_id(series):
    if series is None or len(series) == 0:
        return pd.Series(dtype=float)

    def _conv(v):
        if pd.isna(v):
            return np.nan
        if isinstance(v, (int, float, np.number)):
            return float(v)
        s = str(v).replace("Rp", "").replace("rp", "").replace("\u00a0", "").replace(" ", "").strip()
        if not s or s == "-" or s.lower() == "nan":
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

def save_local(df, filepath):
    os.makedirs(DATA_DIR, exist_ok=True)
    df.to_pickle(filepath)

def load_local(filepath):
    if os.path.exists(filepath):
        try:
            return pd.read_pickle(filepath)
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
                    save_local(df, fallback_pkl)
                    return df
        except Exception:
            pass
    return load_local(fallback_pkl)

def save_to_gsheet(df, ws_name, fallback_pkl):
    save_local(df, fallback_pkl)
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

def format_rupiah(val):
    if pd.isna(val):
        return "-"
    prefix = "-" if val < 0 else ""
    return f"{prefix}Rp {abs(float(val)):,.0f}".replace(",", ".")

def fmt_num_2(val):
    if pd.isna(val):
        return "-"
    prefix = "-" if val < 0 else ""
    formatted = f"{abs(float(val)):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{prefix}{formatted}"

def fmt_num_1(val):
    if pd.isna(val):
        return "-"
    prefix = "-" if val < 0 else ""
    formatted = f"{abs(float(val)):,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{prefix}{formatted}"

fmt_vol_1 = fmt_num_1

def format_volume(val):
    return f"{fmt_num_1(val)} m³"

def fmt_pct(val):
    if pd.isna(val) or np.isinf(val):
        return "-"
    prefix = "-" if val < 0 else ""
    formatted = f"{abs(float(val)):,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{prefix}{formatted}%"

def status_efisiensi_dari_nilai(val, tol=1e-6):
    if pd.isna(val):
        return "-"
    if float(val) < -tol:
        return "effisien"
    return "ineffisien"

def is_efisien_nilai(val, tol=1e-6):
    if pd.isna(val):
        return None
    return bool(float(val) < -tol)

def map_desc_to_bb(desc_val):
    s = str(desc_val or "").strip().lower()
    if not s or s == "nan":
        return ""
    if "semen" in s or "opc" in s or "pcc" in s:
        return "Semen Tipe 1"
    if "pasir" in s or "sand" in s:
        return "Pasir 1"
    if "split" in s or "batu pecah" in s or "agregat kasar" in s or "kerikil" in s:
        return "Split 1/2"
    if "tipe d" in s or "type d" in s or "retarder" in s:
        return "Admixture Tipe D"
    if "tipe c" in s or "type c" in s or "accelerator" in s:
        return "Admixture Tipe C"
    if "admixture" in s:
        return "Admixture Tipe D"
    if "air" in s or "water" in s:
        return "Air"
    return ""

def df_to_tsv(df_in):
    lines = ["\t".join(str(c) for c in df_in.columns)]
    for _, r in df_in.iterrows():
        lines.append("\t".join(str(v) for v in r.values))
    return "\n".join(lines)

def render_copy_button(tsv_text, btn_label="📋 Salin Tabel", key_suffix="tbl"):
    payload = json.dumps(tsv_text)
    uid = f"copy_btn_{key_suffix}"
    html_code = f"""
    <div style="display:flex; align-items:center; gap:8px; margin: 4px 0;">
        <button id="{uid}" onclick="copyTbl_{uid}()" style="
            background-color:#2563EB; color:white; border:none; padding:6px 12px;
            border-radius:6px; font-size:13px; font-weight:600; cursor:pointer;">
            {btn_label}
        </button>
        <span id="msg_{uid}" style="font-size:12px; color:#166534; font-weight:600;"></span>
    </div>
    <script>
    function copyTbl_{uid}() {{
        const txt = {payload};
        const msg = document.getElementById("msg_{uid}");
        if (navigator.clipboard && navigator.clipboard.writeText) {{
            navigator.clipboard.writeText(txt).then(() => {{
                msg.innerText = "✓ Tersalin!";
                setTimeout(() => {{ msg.innerText = ""; }}, 2500);
            }}).catch(() => fallbackCopy_{uid}(txt, msg));
        }} else {{
            fallbackCopy_{uid}(txt, msg);
        }}
    }}
    function fallbackCopy_{uid}(txt, msg) {{
        const ta = document.createElement("textarea");
        ta.value = txt;
        document.body.appendChild(ta);
        ta.select();
        document.execCommand("copy");
        document.body.removeChild(ta);
        msg.innerText = "✓ Tersalin!";
        setTimeout(() => {{ msg.innerText = ""; }}, 2500);
    }}
    </script>
    """
    st.components.v1.html(html_code, height=40)

@st.cache_data(show_spinner=False)
def df_to_png_bytes(df_in, row_types_tuple=None, title_text="Rekapitulasi Tabel", cell_flags_tuple=None):
    try:
        import matplotlib.pyplot as plt
    except ImportError:
        return None

    row_types = list(row_types_tuple) if row_types_tuple is not None else None
    cell_flag_map = {}
    if cell_flags_tuple:
        for r_i, c_n, flg in cell_flags_tuple:
            cell_flag_map[(r_i, c_n)] = flg

    n_rows, n_cols = df_in.shape
    fig_w = max(10, n_cols * 1.45)
    fig_h = max(2.6, (n_rows + 2) * 0.4)

    fig, ax = plt.subplots(figsize=(fig_w, fig_h), dpi=130)
    ax.axis("off")
    ax.set_title(title_text, fontsize=11, fontweight="bold", loc="left", pad=10, color="#0F172A")

    cell_text = df_in.astype(str).values.tolist()
    col_labels = [str(c) for c in df_in.columns]

    cell_colors = []
    for r_idx in range(n_rows):
        rtype = row_types[r_idx] if row_types and r_idx < len(row_types) else "data"
        row_bg = []
        for c_idx, cname in enumerate(col_labels):
            if rtype in ("grandtotal", "total"):
                bg = "#DBEAFE"
            elif rtype == "subtotal":
                bg = "#F1F5F9"
            elif (r_idx, cname) in cell_flag_map:
                flag = cell_flag_map[(r_idx, cname)]
                if flag is True:
                    bg = "#DCFCE7"
                elif flag is False:
                    bg = "#FEE2E2"
                else:
                    bg = "#FFFFFF" if r_idx % 2 == 0 else "#F8FAFC"
            else:
                bg = "#FFFFFF" if r_idx % 2 == 0 else "#F8FAFC"
            row_bg.append(bg)
        cell_colors.append(row_bg)

    tbl = ax.table(
        cellText=cell_text,
        colLabels=col_labels,
        cellColours=cell_colors,
        colColours=["#1E293B"] * n_cols,
        cellLoc="left",
        loc="center"
    )
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(8.2)
    tbl.scale(1.0, 1.3)

    for (r, c), cell in tbl.get_celld().items():
        cell.set_edgecolor("#CBD5E1")
        cell.set_linewidth(0.6)
        if r == 0:
            cell.get_text().set_color("#FFFFFF")
            cell.get_text().set_weight("bold")
        else:
            r_i = r - 1
            cname = col_labels[c] if c < len(col_labels) else ""
            rtype = row_types[r_i] if row_types and r_i < len(row_types) else "data"
            if rtype in ("grandtotal", "total"):
                cell.get_text().set_color("#1E3A8A")
                cell.get_text().set_weight("bold")
            elif rtype == "subtotal":
                cell.get_text().set_color("#0F172A")
                cell.get_text().set_weight("bold")
            elif (r_i, cname) in cell_flag_map:
                flag = cell_flag_map[(r_i, cname)]
                if flag is True:
                    cell.get_text().set_color("#166534")
                    cell.get_text().set_weight("bold")
                elif flag is False:
                    cell.get_text().set_color("#991B1B")
                    cell.get_text().set_weight("bold")
                else:
                    cell.get_text().set_color("#1E293B")
            else:
                cell.get_text().set_color("#1E293B")

    plt.tight_layout()
    out = io.BytesIO()
    plt.savefig(out, format="png", bbox_inches="tight", dpi=130)
    plt.close(fig)
    return out.getvalue()

@st.cache_data(show_spinner=False)
def build_monthly_bar_chart(df_m_raw):
    try:
        import matplotlib.pyplot as plt
    except ImportError:
        return None

    labels = df_m_raw["Bulan_Label"].tolist()
    vols = df_m_raw["Vol_m3"].tolist()
    n_bars = len(labels)
    palette = ["#2563EB", "#10B981", "#F59E0B", "#8B5CF6", "#EC4899", "#06B6D4"]
    colors = [palette[i % len(palette)] for i in range(n_bars)]

    fig, ax = plt.subplots(figsize=(5.4, 2.3), dpi=130)
    bars = ax.bar(labels, vols, color=colors, width=0.45, edgecolor="none", zorder=3)

    ax.set_ylabel("Volume (m³)", fontsize=8.5, fontweight="bold", color="#334155")
    ax.set_title("Grafik Produksi Bulanan (m³)", fontsize=10, fontweight="bold", loc="left", pad=8, color="#0F172A")
    ax.grid(axis="y", linestyle="--", alpha=0.4, color="#CBD5E1", zorder=0)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")
    ax.tick_params(axis="both", labelsize=8, colors="#1E293B")

    max_v = max(vols) if vols else 0.0
    ax.set_ylim(0, max_v * 1.2 if max_v > 0 else 10.0)

    for bar, v in zip(bars, vols):
        ax.text(
            bar.get_x() + bar.get_width() / 2.0,
            bar.get_height() + (max_v * 0.03 if max_v > 0 else 0.2),
            fmt_num_1(v),
            ha="center",
            va="bottom",
            fontsize=8,
            fontweight="bold",
            color="#0F172A"
        )

    plt.tight_layout()
    out = io.BytesIO()
    plt.savefig(out, format="png", bbox_inches="tight", dpi=130)
    plt.close(fig)
    return out.getvalue()

def style_total_rows(rtypes):
    def _style(row):
        rt = rtypes[row.name]
        if rt == "grandtotal":
            return ["background-color: #DBEAFE; font-weight: 700; color: #1E3A8A"] * len(row)
        if rt == "subtotal":
            return ["background-color: #F1F5F9; font-weight: 600; color: #0F172A"] * len(row)
        return [""] * len(row)
    return _style

def read_uploaded_table(uploaded_file, preferred_sheet=None):
    if uploaded_file.name.lower().endswith(".csv"):
        return pd.read_csv(uploaded_file)
    xls = pd.ExcelFile(uploaded_file)
    sheet = preferred_sheet if (preferred_sheet and preferred_sheet in xls.sheet_names) else xls.sheet_names[0]
    return pd.read_excel(uploaded_file, sheet_name=sheet)

# ==========================================
# 3. NORMALISASI DATA
# ==========================================
def normalize_master_wip(df):
    if df is None or df.empty:
        return pd.DataFrame()
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    for c in ["Nama Customer", "INT Proyek", "Nama Proyek", "Mutu Produk", "Kode Material", "Kode Sales Order"]:
        if c in d.columns:
            d[c] = clean_code(d[c])
    num_cols = [
        "No.", "Vol. Kontrak (m3)", "Harga Satuan (Rp)", "Harga Satuan COGM (Rp)",
        "Semen Tipe 1 (Kg)", "Pasir 1 (M3)", "Split 1/2 (M3)",
        "Admixture Tipe D (L)", "Admixture Tipe C (L)", "Admixture Tipe F (L)", "Air (L)",
        "Harsat Semen Tipe 1", "Harsat Pasir 1", "Harsat Split 1/2",
        "Harsat Admixture Tipe D", "Harsat Admixture Tipe C", "Harsat Admixture Tipe F", "Harsat Air"
    ]
    for c in num_cols:
        if c in d.columns:
            d[c] = parse_num_id(d[c])
    if "Kode Material" in d.columns and "Kode Sales Order" in d.columns:
        d = d[d["Kode Material"].ne("") | d["Kode Sales Order"].ne("")].copy()
    if "INT Proyek" in d.columns:
        d["INT Proyek"] = np.where(d["INT Proyek"].eq(""), "UMUM", d["INT Proyek"])
    return d.reset_index(drop=True)

def infer_satuan_solar(unit_no, raw_sat=""):
    s = str(raw_sat or "").strip().lower()
    if "km" in s:
        return "km/l"
    if "jam" in s:
        return "l/jam"
    u = str(unit_no or "").strip().upper()
    if u.startswith("TM"):
        return "km/l"
    return "l/jam"

def infer_tipe_alat(unit_no, raw_tipe=""):
    t = str(raw_tipe or "").strip()
    if t and t.lower() != "nan":
        return t
    u = str(unit_no or "").strip().upper()
    if u.startswith("TM"):
        return "Truck Mixer"
    if u.startswith("EXC"):
        return "Excavator"
    if u.startswith("WL"):
        return "Wheel Loader"
    return "Alat Berat"

def default_koef_by_unit_or_type(unit_no, tipe_alat=""):
    u = str(unit_no or "").strip().upper()
    t = str(tipe_alat or "").strip().lower()
    if u.startswith("TM") or "truck mixer" in t:
        return 1.0 / 0.63
    if u.startswith("EXC") or "excavator" in t:
        return 16.0
    if u.startswith("WL") or "wheel loader" in t:
        return 10.0
    return np.nan

def normalize_master_bb_solar(df):
    if df is None or df.empty:
        return pd.DataFrame(columns=["No. Unit", "Nama Operator", "Koef. Pemakaian solar", "Satuan"])
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    for c in ["No. Unit", "Nama Operator", "Satuan"]:
        if c in d.columns:
            d[c] = clean_code(d[c])
    if "Koef. Pemakaian solar" in d.columns:
        d["Koef. Pemakaian solar"] = parse_num_id(d["Koef. Pemakaian solar"])
    d["Satuan"] = [infer_satuan_solar(u, s) for u, s in zip(d.get("No. Unit", []), d.get("Satuan", []))]
    return d.reset_index(drop=True)

def normalize_stok_awal(df):
    if df is None or df.empty:
        return pd.DataFrame(columns=[
            "Key_SO_MAT", "INT Proyek", "Nama Proyek", "Kode Sales Order",
            "Kode Material", "Mutu Produk", "Stok Awal (m³)"
        ])
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    for c in ["Key_SO_MAT", "INT Proyek", "Nama Proyek", "Kode Sales Order", "Kode Material", "Mutu Produk"]:
        if c in d.columns:
            d[c] = clean_code(d[c])
    if "Stok Awal (m³)" in d.columns:
        d["Stok Awal (m³)"] = parse_num_id(d["Stok Awal (m³)"]).fillna(0.0)
    if "Kode Sales Order" in d.columns and "Kode Material" in d.columns:
        d["Key_SO_MAT"] = d["Kode Sales Order"] + "_" + d["Kode Material"]
    return d.reset_index(drop=True)

def normalize_prod(df):
    if df is None or df.empty:
        return pd.DataFrame(columns=[
            "Plant", "Sales Order", "Material", "Material description",
            "Confirmed Yield Quantity (GMEIN)", "Confirmed finish date", "Nama Proyek"
        ])
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    for c in ["Plant", "Sales Order", "Material", "Material description", "Nama Proyek"]:
        if c in d.columns:
            d[c] = clean_code(d[c])
    if "Confirmed finish date" in d.columns:
        d["Confirmed finish date"] = pd.to_datetime(
            d["Confirmed finish date"], dayfirst=True, format="mixed", errors="coerce"
        ).dt.date
        d = d.dropna(subset=["Confirmed finish date"]).copy()
    if "Confirmed Yield Quantity (GMEIN)" in d.columns:
        d["Confirmed Yield Quantity (GMEIN)"] = parse_num_id(d["Confirmed Yield Quantity (GMEIN)"]).fillna(0.0)
    return d.reset_index(drop=True)

def normalize_pgi(df):
    if df is None or df.empty:
        return pd.DataFrame(columns=[
            "Plant", "Nama Proyek", "Material", "Material description",
            "Posting Date", "Qty in unit of entry", "Sales Order"
        ])
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    for c in ["Plant", "Nama Proyek", "Material", "Material description", "Sales Order"]:
        if c in d.columns:
            d[c] = clean_code(d[c])
    if "Posting Date" in d.columns:
        d["Posting Date"] = pd.to_datetime(
            d["Posting Date"], dayfirst=True, format="mixed", errors="coerce"
        ).dt.date
        d = d.dropna(subset=["Posting Date"]).copy()
    if "Qty in unit of entry" in d.columns:
        d["Qty in unit of entry"] = parse_num_id(d["Qty in unit of entry"]).fillna(0.0)
    return d.reset_index(drop=True)

def normalize_gi_bb(df):
    if df is None or df.empty:
        return pd.DataFrame(columns=[
            "Order", "Plant", "Operation description", "Material", "Material description",
            "Requirement date", "Quantity withdrawn (EINHEIT)",
            "Base Unit of Measure (=EINHEIT)", "Value Withdrawn (WAERS)"
        ])
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    keep_cols = [
        c for c in [
            "Order", "Plant", "Operation description", "Material", "Material description",
            "Requirement date", "Requirement quantity (EINHEIT)",
            "Quantity withdrawn (EINHEIT)", "Base Unit of Measure (=EINHEIT)",
            "Value Withdrawn (WAERS)"
        ] if c in d.columns
    ]
    d = d[keep_cols].copy()
    for c in ["Order", "Plant", "Operation description", "Material", "Material description", "Base Unit of Measure (=EINHEIT)"]:
        if c in d.columns:
            d[c] = clean_code(d[c])
    has_desc = d["Material description"].ne("") if "Material description" in d.columns else pd.Series(False, index=d.index)
    has_mat = d["Material"].ne("") if "Material" in d.columns else pd.Series(False, index=d.index)
    d = d[has_desc | has_mat].copy()
    if "Requirement date" in d.columns:
        d["Requirement date"] = pd.to_datetime(
            d["Requirement date"], dayfirst=True, format="mixed", errors="coerce"
        ).dt.date
    for c in ["Requirement quantity (EINHEIT)", "Quantity withdrawn (EINHEIT)", "Value Withdrawn (WAERS)"]:
        if c in d.columns:
            d[c] = parse_num_id(d[c]).fillna(0.0)
    return d.reset_index(drop=True)

def normalize_data_solar(df):
    if df is None or df.empty:
        return pd.DataFrame(columns=["Tanggal", "No. Unit", "Tipe Alat", "BBM (L)", "Δ KM", "Δ HM (Jam)"])
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]
    if "Tanggal" in d.columns:
        d["Tanggal"] = pd.to_datetime(d["Tanggal"], dayfirst=True, format="mixed", errors="coerce").dt.date
        d = d.dropna(subset=["Tanggal"]).copy()
    for c in ["No. Unit", "Tipe Alat"]:
        if c in d.columns:
            d[c] = clean_code(d[c])
    for c in ["BBM (L)", "Δ KM", "Δ HM (Jam)"]:
        if c in d.columns:
            d[c] = parse_num_id(d[c])
    if "BBM (L)" in d.columns:
        d["BBM (L)"] = d["BBM (L)"].fillna(0.0)
    if "No. Unit" in d.columns:
        d = d[d["No. Unit"].ne("")].copy()
        d["Tipe Alat"] = [infer_tipe_alat(u, t) for u, t in zip(d["No. Unit"], d.get("Tipe Alat", []))]
    return d.reset_index(drop=True)

def load_from_ref_sheet(sheet_name, norm_fn):
    if os.path.exists(REF_EXCEL_FILE):
        try:
            xls = pd.ExcelFile(REF_EXCEL_FILE)
            if sheet_name in xls.sheet_names:
                return norm_fn(pd.read_excel(REF_EXCEL_FILE, sheet_name=sheet_name))
        except Exception:
            pass
    return norm_fn(pd.DataFrame())

def build_default_stok_awal_from_m1(df_m1):
    if df_m1 is None or df_m1.empty:
        return normalize_stok_awal(pd.DataFrame())
    rows = []
    for _, r in df_m1.iterrows():
        so_v = clean_code_scalar(r.get("Kode Sales Order", ""))
        mat_v = clean_code_scalar(r.get("Kode Material", ""))
        rows.append({
            "Key_SO_MAT": f"{so_v}_{mat_v}",
            "INT Proyek": str(r.get("INT Proyek", "")),
            "Nama Proyek": str(r.get("Nama Proyek", "")),
            "Kode Sales Order": so_v,
            "Kode Material": mat_v,
            "Mutu Produk": str(r.get("Mutu Produk", "")),
            "Stok Awal (m³)": 0.0
        })
    return normalize_stok_awal(pd.DataFrame(rows))

def sync_harsat_solar_bulanan(df_ds_cur, df_harsat_cur):
    base_months = [
        ("2026-09", "Sep 2026"),
        ("2026-10", "Okt 2026"),
        ("2026-11", "Nov 2026"),
        ("2026-12", "Des 2026"),
    ]
    found_ym = set(base_months)
    if df_ds_cur is not None and not df_ds_cur.empty and "Tanggal" in df_ds_cur.columns:
        for dt_val in df_ds_cur["Tanggal"].dropna().tolist():
            if isinstance(dt_val, date):
                ym_key = f"{dt_val.year}-{dt_val.month:02d}"
                ym_lbl = f"{BULAN_INDO[dt_val.month]} {dt_val.year}"
                found_ym.add((ym_key, ym_lbl))
    sorted_ym = sorted(list(found_ym), key=lambda x: x[0])

    existing_map = {}
    if df_harsat_cur is not None and not df_harsat_cur.empty and "Kode Bulan" in df_harsat_cur.columns:
        for _, r in df_harsat_cur.iterrows():
            existing_map[str(r["Kode Bulan"]).strip()] = (
                float(parse_num_id(pd.Series([r.get("Harsat Rencana Rp", DEFAULT_HARSAT_SOLAR_RENC)])).fillna(DEFAULT_HARSAT_SOLAR_RENC).iloc[0]),
                float(parse_num_id(pd.Series([r.get("Harsat Realisasi Rp", DEFAULT_HARSAT_SOLAR_REAL)])).fillna(DEFAULT_HARSAT_SOLAR_REAL).iloc[0]),
            )

    rows = []
    for ym_key, ym_lbl in sorted_ym:
        hr_renc, hr_real = existing_map.get(ym_key, (DEFAULT_HARSAT_SOLAR_RENC, DEFAULT_HARSAT_SOLAR_REAL))
        rows.append({
            "Kode Bulan": ym_key,
            "Bulan": ym_lbl,
            "Harsat Rencana Rp": hr_renc,
            "Harsat Realisasi Rp": hr_real,
        })
    return pd.DataFrame(rows)

def init_dataset(st_key, ws_name, fpath, ref_sheet, norm_fn):
    if st_key not in st.session_state:
        df_loaded = norm_fn(load_from_gsheet(ws_name, fpath))
        if df_loaded.empty:
            df_loaded = load_from_ref_sheet(ref_sheet, norm_fn)
            if not df_loaded.empty:
                save_to_gsheet(df_loaded, ws_name, fpath)
        st.session_state[st_key] = df_loaded

init_dataset("df_m1", WS_MASTER_WIP, FILE_MASTER_WIP, "Master Data 1", normalize_master_wip)
init_dataset("df_m2", WS_MASTER_BB_SOLAR, FILE_MASTER_BB_SOLAR, "Master Data 2", normalize_master_bb_solar)
init_dataset("df_sa", WS_STOK_AWAL, FILE_STOK_AWAL, "Stok Awal", normalize_stok_awal)
if st.session_state.df_sa.empty and not st.session_state.df_m1.empty:
    sa_def = build_default_stok_awal_from_m1(st.session_state.df_m1)
    st.session_state.df_sa = sa_def
    save_to_gsheet(sa_def, WS_STOK_AWAL, FILE_STOK_AWAL)

init_dataset("df_pr", WS_PROD, FILE_PROD, "Data Produksi", normalize_prod)
init_dataset("df_pg", WS_PGI, FILE_PGI, "Data PGI", normalize_pgi)
init_dataset("df_gi", WS_GI, FILE_GI, "Data Pemakaian BB", normalize_gi_bb)
init_dataset("df_sl", WS_SOLAR, FILE_SOLAR, "Data Pemakaian Solar", normalize_data_solar)

if "df_harsat_solar" not in st.session_state:
    hs_raw = load_from_gsheet(WS_HARSAT_SOLAR, FILE_HARSAT_SOLAR)
    st.session_state.df_harsat_solar = sync_harsat_solar_bulanan(st.session_state.df_sl, hs_raw)
    save_to_gsheet(st.session_state.df_harsat_solar, WS_HARSAT_SOLAR, FILE_HARSAT_SOLAR)

for fid_k in ["fid_m1", "fid_m2", "fid_sa", "fid_pr", "fid_pg", "fid_gi", "fid_sl"]:
    if fid_k not in st.session_state:
        st.session_state[fid_k] = None

# ==========================================
# 4. SIDEBAR: KONEKSI GOOGLE SHEETS & UPLOAD
# ==========================================
st.sidebar.title("Kontrol Operasional BP")
if has_gsheets_config():
    st.sidebar.success("☁️ Terhubung ke Google Sheets WIP")
else:
    st.sidebar.info("💾 Mode Cache Lokal (.pkl)")

if st.sidebar.button("🔄 Muat Ulang dari Google Sheets", use_container_width=True):
    for k in ["df_m1", "df_m2", "df_sa", "df_pr", "df_pg", "df_gi", "df_sl", "df_harsat_solar"]:
        st.session_state.pop(k, None)
    st.rerun()

with st.sidebar.expander("📤 Upload / Ganti Berkas Excel", expanded=False):
    up_m1 = st.file_uploader("1. Master WIP / Kontrak & BB (.xlsx/.csv)", type=["xlsx", "xls", "csv"], key="up_m1")
    if up_m1 is not None:
        fid = f"{up_m1.name}_{up_m1.size}"
        if st.session_state.fid_m1 != fid:
            df_new = normalize_master_1(read_uploaded_table(up_m1, "Master WIP"))
            st.session_state.df_m1 = df_new
            save_to_gsheet(df_new, WS_MASTER_WIP, FILE_MASTER_WIP)
            st.session_state.fid_m1 = fid
            st.success("✓ Master WIP tersimpan")

    up_m2 = st.file_uploader("2. Master Alat Solar (.xlsx/.csv)", type=["xlsx", "xls", "csv"], key="up_m2")
    if up_m2 is not None:
        fid = f"{up_m2.name}_{up_m2.size}"
        if st.session_state.fid_m2 != fid:
            df_new = normalize_master_bb_solar(read_uploaded_table(up_m2, "Master Data 2"))
            st.session_state.df_m2 = df_new
            save_to_gsheet(df_new, WS_MASTER_BB_SOLAR, FILE_MASTER_BB_SOLAR)
            st.session_state.fid_m2 = fid
            st.success("✓ Master Solar tersimpan")

    mode_up_pr = st.radio("Mode Upload Produksi:", ["Ganti Semua", "Tambah (Akumulasi)"], index=0, key="mode_up_pr")
    up_pr = st.file_uploader("3. Data Produksi (.xlsx/.csv)", type=["xlsx", "xls", "csv"], key="up_pr")
    if up_pr is not None:
        fid = f"{up_pr.name}_{up_pr.size}_{mode_up_pr}"
        if st.session_state.fid_pr != fid:
            df_up = normalize_prod(read_uploaded_table(up_pr, "Data Produksi"))
            df_new = normalize_prod(pd.concat([st.session_state.df_pr, df_up], ignore_index=True)) if mode_up_pr.startswith("Tambah") else df_up
            st.session_state.df_pr = df_new
            save_to_gsheet(df_new, WS_PROD, FILE_PROD)
            st.session_state.fid_pr = fid
            st.success("✓ Data Produksi tersimpan")

    mode_up_pg = st.radio("Mode Upload PGI:", ["Ganti Semua", "Tambah (Akumulasi)"], index=0, key="mode_up_pg")
    up_pg = st.file_uploader("4. Data PGI (.xlsx/.csv)", type=["xlsx", "xls", "csv"], key="up_pg")
    if up_pg is not None:
        fid = f"{up_pg.name}_{up_pg.size}_{mode_up_pg}"
        if st.session_state.fid_pg != fid:
            df_up = normalize_pgi(read_uploaded_table(up_pg, "Data PGI"))
            df_new = normalize_pgi(pd.concat([st.session_state.df_pg, df_up], ignore_index=True)) if mode_up_pg.startswith("Tambah") else df_up
            st.session_state.df_pg = df_new
            save_to_gsheet(df_new, WS_PGI, FILE_PGI)
            st.session_state.fid_pg = fid
            st.success("✓ Data PGI tersimpan")

    up_gi = st.file_uploader("5. Data Pemakaian BB / GI (.xlsx/.csv)", type=["xlsx", "xls", "csv"], key="up_gi")
    if up_gi is not None:
        fid = f"{up_gi.name}_{up_gi.size}_{up_gi.getvalue()[:64].hex()}"
        if st.session_state.fid_gi != fid:
            df_new = normalize_gi_bb(read_uploaded_table(up_gi, "Data Pemakaian BB"))
            st.session_state.df_gi = df_new
            save_to_gsheet(df_new, WS_GI, FILE_GI)
            st.session_state.fid_gi = fid
            st.success("✓ Data Pemakaian BB tersimpan")

    up_sl = st.file_uploader("6. Data Pemakaian Solar (.xlsx/.csv)", type=["xlsx", "xls", "csv"], key="up_sl")
    if up_sl is not None:
        fid = f"{up_sl.name}_{up_sl.size}_{up_sl.getvalue()[:64].hex()}"
        if st.session_state.fid_sl != fid:
            df_new = normalize_data_solar(read_uploaded_table(up_sl, "Data Pemakaian Solar"))
            st.session_state.df_sl = df_new
            save_to_gsheet(df_new, WS_SOLAR, FILE_SOLAR)
            st.session_state.df_harsat_solar = sync_harsat_solar_bulanan(df_new, st.session_state.df_harsat_solar)
            save_to_gsheet(st.session_state.df_harsat_solar, WS_HARSAT_SOLAR, FILE_HARSAT_SOLAR)
            st.session_state.fid_sl = fid
            st.success("✓ Data Pemakaian Solar tersimpan")

if ENABLE_PASSWORD:
    st.sidebar.markdown("---")
    if st.sidebar.button("🚪 Kunci / Keluar Sesi", use_container_width=True):
        st.session_state["terpadu_auth"] = False
        st.rerun()

# ==========================================
# 5. NORMALISASI AKTIF & TRIGGER INTEGRASI
# ==========================================
df_m1 = normalize_master_1(st.session_state.df_m1)
df_m2 = normalize_master_bb_solar(st.session_state.df_m2)
df_sa = normalize_stok_awal(st.session_state.df_sa)
df_pr = normalize_prod(st.session_state.df_pr)
df_pg = normalize_pgi(st.session_state.df_pg)
df_gi = normalize_gi_bb(st.session_state.df_gi)
df_sl = normalize_data_solar(st.session_state.df_sl)

if not df_m1.empty:
    df_m1["Key_SO_MAT"] = df_m1["Kode Sales Order"] + "_" + df_m1["Kode Material"]
    df_m1["Nilai Kontrak (Rp)"] = parse_num_id(df_m1["Vol. Kontrak (m3)"]).fillna(0.0) * parse_num_id(df_m1["Harga Satuan (Rp)"]).fillna(0.0)
    df_m1["Tgl. Mulai"] = date(2026, 1, 1)
    df_m1["Tgl. Selesai"] = date(2027, 12, 31)
    df_m1["TOP (hari)"] = 30

today_date = date.today()
snk_projects = list(dict.fromkeys(
    str(p).strip()
    for p in df_m1.get("INT Proyek", pd.Series(dtype=str)).dropna().tolist()
    if str(p).strip() and str(p).strip().lower() != "nan"
)) if not df_m1.empty else []
all_projects = list(dict.fromkeys(
    snk_projects + (["UMUM"] if not df_pr.empty else [])
))

map_key_to_idx = {r["Key_SO_MAT"]: idx for idx, r in df_m1.iterrows() if r["Key_SO_MAT"] != "_"} if not df_m1.empty else {}
price_map_so_mat = {r["Key_SO_MAT"]: float(r.get("Harga Satuan (Rp)", 0.0) or 0.0) for _, r in df_m1.iterrows()} if not df_m1.empty else {}
proj_map_so_mat = {r["Key_SO_MAT"]: str(r.get("INT Proyek", "UMUM")) for _, r in df_m1.iterrows()} if not df_m1.empty else {}
namaproj_map_so_mat = {r["Key_SO_MAT"]: str(r.get("Nama Proyek", "")) for _, r in df_m1.iterrows()} if not df_m1.empty else {}
cust_map_so_mat = {r["Key_SO_MAT"]: str(r.get("Nama Customer", "")) for _, r in df_m1.iterrows()} if not df_m1.empty else {}
mutu_map_so_mat = {r["Key_SO_MAT"]: str(r.get("Mutu Produk", "")) for _, r in df_m1.iterrows()} if not df_m1.empty else {}

if not df_pr.empty:
    df_pr_enr = df_pr.copy()
    df_pr_enr["Key_SO_MAT"] = df_pr_enr["Sales Order"] + "_" + df_pr_enr["Material"]
    df_pr_enr["Matched_SNK"] = df_pr_enr["Key_SO_MAT"].isin(set(map_key_to_idx.keys()))
    df_pr_enr["INT_Proyek_M"] = df_pr_enr["Key_SO_MAT"].map(proj_map_so_mat).fillna("UMUM")
    df_pr_enr["Nama_Proyek_M"] = np.where(
        df_pr_enr["Nama Proyek"].ne(""),
        df_pr_enr["Nama Proyek"],
        df_pr_enr["Key_SO_MAT"].map(namaproj_map_so_mat).fillna("")
    )
    df_pr_enr["Customer_M"] = df_pr_enr["Key_SO_MAT"].map(cust_map_so_mat).fillna("")
    df_pr_enr["Mutu_M"] = np.where(
        df_pr_enr["Material description"].ne(""),
        df_pr_enr["Material description"],
        df_pr_enr["Key_SO_MAT"].map(mutu_map_so_mat).fillna("")
    )
    df_pr_enr["Harga_Satuan"] = df_pr_enr["Key_SO_MAT"].map(price_map_so_mat).fillna(0.0)
    df_pr_enr["Nilai_Rp"] = df_pr_enr["Confirmed Yield Quantity (GMEIN)"] * df_pr_enr["Harga_Satuan"]
    df_pr_matched = df_pr_enr[df_pr_enr["Matched_SNK"]].copy()
else:
    df_pr_enr = pd.DataFrame()
    df_pr_matched = pd.DataFrame()

if not df_m1.empty:
    m_comp_valid = df_m1.dropna(subset=["Semen Tipe 1 (Kg)"], how="all").drop_duplicates(subset=["Kode Material"], keep="first")
    master_bb_lookup = m_comp_valid.set_index("Kode Material") if not m_comp_valid.empty else pd.DataFrame()
    mat_to_proj_bb = (
        df_m1.groupby("Kode Material")["INT Proyek"]
        .agg(lambda s: next((x for x in s if x and x.lower() != "nan"), "UMUM"))
        .to_dict()
    )
    mat_to_mutu_bb = (
        df_m1.groupby("Kode Material")["Mutu Produk"]
        .agg(lambda s: next((x for x in s if x and x.lower() != "nan"), ""))
        .to_dict()
    )
else:
    master_bb_lookup = pd.DataFrame()
    mat_to_proj_bb = {}
    mat_to_mutu_bb = {}

def compute_eval_bb(p_sub_df):
    if p_sub_df.empty:
        return pd.DataFrame()

    prod_agg = p_sub_df.groupby(["INT_Proyek_BB", "Kode_Mat_BB", "Mutu_BB"], as_index=False).agg(
        Vol_Produksi_m3=("Confirmed Yield Quantity (GMEIN)", "sum"),
        Jml_Baris_Prod=("Confirmed Yield Quantity (GMEIN)", "count")
    )

    rows_out = []
    for _, pr in prod_agg.iterrows():
        k_mat = pr["Kode_Mat_BB"]
        proj = pr["INT_Proyek_BB"]
        mutu = pr["Mutu_BB"]
        vol_m3 = float(pr["Vol_Produksi_m3"])

        has_master = (not master_bb_lookup.empty) and (k_mat in master_bb_lookup.index)
        m_row = master_bb_lookup.loc[k_mat] if has_master else None

        for bb_code, bb_name, bb_unit, comp_col, price_col in BB_SPECS:
            raw_c = m_row[comp_col] if (has_master and comp_col in m_row) else np.nan
            raw_p = m_row[price_col] if (has_master and price_col in m_row) else np.nan
            comp_val = float(parse_num_id(pd.Series([raw_c])).iloc[0]) if pd.notna(raw_c) else np.nan
            harsat_renc = float(parse_num_id(pd.Series([raw_p])).iloc[0]) if pd.notna(raw_p) else np.nan

            renc_qty = (vol_m3 * comp_val) if pd.notna(comp_val) else np.nan
            renc_rp = (renc_qty * harsat_renc) if (pd.notna(renc_qty) and pd.notna(harsat_renc)) else np.nan

            real_qty = 0.0
            real_rp = 0.0
            harsat_real = (real_rp / real_qty) if real_qty != 0 else 0.0
            selisih_qty = (real_qty - renc_qty) if pd.notna(renc_qty) else np.nan
            var_qty_pct = ((selisih_qty / renc_qty) * 100.0) if (pd.notna(renc_qty) and renc_qty != 0) else np.nan
            selisih_rp = (real_rp - renc_rp) if pd.notna(renc_rp) else np.nan
            eff_thdp_qty = (selisih_qty * harsat_renc) if (pd.notna(selisih_qty) and pd.notna(harsat_renc)) else np.nan
            eff_thdp_rp = ((harsat_real - harsat_renc) * real_qty) if pd.notna(harsat_renc) else np.nan

            if not has_master or pd.isna(comp_val):
                status_bb = "⚪ Belum Ada Master BB"
            elif pd.notna(var_qty_pct) and abs(var_qty_pct) > 10:
                status_bb = "🔴 Deviasi > 10%"
            elif pd.notna(var_qty_pct) and abs(var_qty_pct) > 3:
                status_bb = "🟡 Perhatian (3–10%)"
            else:
                status_bb = "🟢 Wajar (≤ 3%)"

            rows_out.append({
                "INT Proyek": proj,
                "Kode Material": k_mat,
                "Mutu Produk": mutu,
                "Vol. Prod (m³)": vol_m3,
                "Bahan Baku": bb_name,
                "Satuan": bb_unit,
                "Komp. / m³": comp_val,
                "Harsat Rencana Rp": harsat_renc,
                "Harsat Realisasi Rp": harsat_real,
                "Rencana Qty": renc_qty,
                "Realisasi Qty": real_qty,
                "Selisih Qty": selisih_qty,
                "Varians (%)": var_qty_pct,
                "Rencana Rp": renc_rp,
                "Realisasi Rp": real_rp,
                "Selisih Rp": selisih_rp,
                "Eff/ineff thdp Qty": eff_thdp_qty,
                "Eff/ineff thdp Rp": eff_thdp_rp,
                "Status": status_bb,
            })

    return pd.DataFrame(rows_out)

def compute_gi_realisasi_by_desc(gi_all_df, d_start, d_end):
    out_map = {bb_name: (0.0, 0.0) for _, bb_name, _, _, _ in BB_SPECS}
    if gi_all_df is None or gi_all_df.empty:
        return out_map

    g = gi_all_df.copy()
    g["BB_Trigger"] = g["Material description"].apply(map_desc_to_bb)
    g = g[g["BB_Trigger"] != ""].copy()
    if g.empty:
        return out_map

    if "Requirement date" in g.columns:
        g = g[
            (g["Requirement date"].notna()) &
            (g["Requirement date"] >= d_start) &
            (g["Requirement date"] <= d_end)
        ].copy()

    if g.empty:
        return out_map

    grp = g.groupby("BB_Trigger", as_index=False).agg(
        Real_Qty=("Quantity withdrawn (EINHEIT)", "sum"),
        Real_Rp=("Value Withdrawn (WAERS)", "sum"),
    )
    for _, r in grp.iterrows():
        out_map[r["BB_Trigger"]] = (float(r["Real_Qty"]), float(r["Real_Rp"]))
    return out_map

def compute_wip_df(d_start_val, d_end_val, stok_awal_map_in):
    if not df_pr.empty:
        p_s = df_pr[(df_pr["Confirmed finish date"] >= d_start_val) & (df_pr["Confirmed finish date"] <= d_end_val)].copy()
        p_s["Key_SO_MAT"] = p_s["Sales Order"] + "_" + p_s["Material"]
        pmap = p_s.groupby("Key_SO_MAT")["Confirmed Yield Quantity (GMEIN)"].sum()
    else:
        pmap = pd.Series(dtype=float)

    if not df_pg.empty:
        g_s = df_pg[(df_pg["Posting Date"] >= d_start_val) & (df_pg["Posting Date"] <= d_end_val)].copy()
        g_s["Key_SO_MAT"] = g_s["Sales Order"] + "_" + g_s["Material"]
        gmap = g_s.groupby("Key_SO_MAT")["Qty in unit of entry"].sum()
    else:
        gmap = pd.Series(dtype=float)

    out = df_m1.copy() if not df_m1.empty else pd.DataFrame()
    if out.empty:
        return out

    out["Stok Awal (m³)"] = out["Key_SO_MAT"].map(stok_awal_map_in).fillna(0.0)
    out["Produksi (m³)"] = out["Key_SO_MAT"].map(pmap).fillna(0.0)
    out["Penjualan (m³)"] = out["Key_SO_MAT"].map(gmap).fillna(0.0)
    out["Saldo WIP (m³)"] = out["Stok Awal (m³)"] + out["Produksi (m³)"] + out["Penjualan (m³)"]

    pu_s = parse_num_id(out["Harga Satuan (Rp)"]).fillna(0.0)
    cogm_s = parse_num_id(out["Harga Satuan COGM (Rp)"]).fillna(0.0)

    out["Prod Rp PU"] = out["Produksi (m³)"] * pu_s
    out["Prod Rp COGM"] = out["Produksi (m³)"] * cogm_s
    out["Penjualan Rp PU"] = out["Penjualan (m³)"] * pu_s
    out["Penjualan Rp COGM"] = out["Penjualan (m³)"] * cogm_s
    out["Saldo WIP Rp PU"] = out["Saldo WIP (m³)"] * pu_s
    out["Saldo WIP Rp COGM"] = out["Saldo WIP (m³)"] * cogm_s
    return out

def status_snk_gabungan(row):
    over_vol = row["SNK Volume (m3)"] < 0
    sisa = row["Sisa_Hari"]
    over_wkt = sisa < 0
    if over_vol and over_wkt:
        return "🔴 OVER VOL & WAKTU"
    if over_vol:
        return "🔴 OVER VOLUME"
    if over_wkt:
        return "🔴 OVER WAKTU"
    if sisa <= 30:
        return "🟡 KRITIS (≤30 HARI)"
    if sisa <= 60:
        return "🟠 PERHATIAN (≤60 HARI)"
    return "🟢 AMAN"

def build_snk_table_with_totals(df_full_totals, df_rows_display=None):
    if df_rows_display is None:
        df_rows_display = df_full_totals

    rows_out, row_types = [], []
    for int_proj, _ in df_full_totals.groupby("INT Proyek", sort=False):
        grp_disp = df_rows_display[df_rows_display["INT Proyek"] == int_proj]
        for _, r in grp_disp.iterrows():
            rows_out.append({
                "INT Proyek": str(r.get("INT Proyek", "")),
                "Nama Customer": str(r.get("Nama Customer", "")),
                "Nama Proyek": str(r.get("Nama Proyek", "")),
                "Kode Sales Order": str(r.get("Kode Sales Order", "")),
                "Kode Material": str(r.get("Kode Material", "")),
                "Mutu Produk": str(r.get("Mutu Produk", "")),
                "Harga Satuan (Rp)": format_rupiah(r["Harga Satuan (Rp)"]),
                "Nilai Kontrak (Rp)": format_rupiah(r["Nilai Kontrak (Rp)"]),
                "Vol. Kontrak (m³)": fmt_num_1(r["Vol. Kontrak (m3)"]),
                "Realisasi (m³)": fmt_num_1(r["Realisasi s.d Cut-Off (m3)"]),
                "SNK (m³)": fmt_num_1(r["SNK Volume (m3)"]),
                "SNK (Rp)": format_rupiah(r["SNK Nilai (Rp)"]),
                "Progress": f"{r['Progress (%)']:.1f}%",
                "Tgl. Selesai": pd.to_datetime(r["Tgl. Selesai"]).strftime("%d/%m/%Y"),
                "Sisa Waktu": f"{int(r['Sisa_Hari'])} Hari" if r["Sisa_Hari"] >= 0 else f"Lewat {abs(int(r['Sisa_Hari']))} Hari",
                "Status": r["Status"],
            })
            row_types.append("data")

        sub_vol_k = grp_disp["Vol. Kontrak (m3)"].sum()
        sub_rp_k = grp_disp["Nilai Kontrak (Rp)"].sum()
        sub_vol_r = grp_disp["Realisasi s.d Cut-Off (m3)"].sum()
        sub_vol_snk = grp_disp["SNK Volume (m3)"].sum()
        sub_rp_snk = grp_disp["SNK Nilai (Rp)"].sum()
        sub_prog = (sub_vol_r / sub_vol_k * 100) if sub_vol_k > 0 else 0.0

        rows_out.append({
            "INT Proyek": f"SUBTOTAL {int_proj}",
            "Nama Customer": "",
            "Nama Proyek": "",
            "Kode Sales Order": "",
            "Kode Material": "",
            "Mutu Produk": f"{len(grp_disp)} Item",
            "Harga Satuan (Rp)": "",
            "Nilai Kontrak (Rp)": format_rupiah(sub_rp_k),
            "Vol. Kontrak (m³)": fmt_num_1(sub_vol_k),
            "Realisasi (m³)": fmt_num_1(sub_vol_r),
            "SNK (m³)": fmt_num_1(sub_vol_snk),
            "SNK (Rp)": format_rupiah(sub_rp_snk),
            "Progress": f"{sub_prog:.1f}%",
            "Tgl. Selesai": "",
            "Sisa Waktu": "",
            "Status": "",
        })
        row_types.append("subtotal")

    gt_vol_k = df_rows_display["Vol. Kontrak (m3)"].sum()
    gt_rp_k = df_rows_display["Nilai Kontrak (Rp)"].sum()
    gt_vol_r = df_rows_display["Realisasi s.d Cut-Off (m3)"].sum()
    gt_vol_snk = df_rows_display["SNK Volume (m3)"].sum()
    gt_rp_snk = df_rows_display["SNK Nilai (Rp)"].sum()
    gt_prog = (gt_vol_r / gt_vol_k * 100) if gt_vol_k > 0 else 0.0

    rows_out.append({
        "INT Proyek": "GRAND TOTAL",
        "Nama Customer": "",
        "Nama Proyek": "",
        "Kode Sales Order": "",
        "Kode Material": "",
        "Mutu Produk": f"{len(df_rows_display)} Item",
        "Harga Satuan (Rp)": "",
        "Nilai Kontrak (Rp)": format_rupiah(gt_rp_k),
        "Vol. Kontrak (m³)": fmt_num_1(gt_vol_k),
        "Realisasi (m³)": fmt_num_1(gt_vol_r),
        "SNK (m³)": fmt_num_1(gt_vol_snk),
        "SNK (Rp)": format_rupiah(gt_rp_snk),
        "Progress": f"{gt_prog:.1f}%",
        "Tgl. Selesai": "",
        "Sisa Waktu": "",
        "Status": "",
    })
    row_types.append("grandtotal")

    return pd.DataFrame(rows_out), row_types

def build_prod_report_with_totals(df_p_src):
    grp_cols = ["INT_Proyek_M", "Customer_M", "Nama_Proyek_M", "Sales Order", "Material", "Mutu_M", "Harga_Satuan"]
    agg = (
        df_p_src.groupby(grp_cols, as_index=False)
        .agg(
            Vol_m3=("Confirmed Yield Quantity (GMEIN)", "sum"),
            Nilai_Rp=("Nilai_Rp", "sum"),
            Jml_Trx=("Confirmed Yield Quantity (GMEIN)", "count")
        )
    )
    total_vol_all = agg["Vol_m3"].sum()
    agg["Kontribusi"] = np.where(total_vol_all > 0, (agg["Vol_m3"] / total_vol_all) * 100, 0.0)

    rows_out, row_types = [], []
    for int_proj, grp in agg.groupby("INT_Proyek_M", sort=False):
        for _, r in grp.iterrows():
            rows_out.append({
                "INT Proyek": str(r["INT_Proyek_M"]),
                "Nama Customer": str(r["Customer_M"]),
                "Nama Proyek": str(r["Nama_Proyek_M"]),
                "Kode Sales Order": str(r["Sales Order"]),
                "Kode Material": str(r["Material"]),
                "Mutu Produk": str(r["Mutu_M"]),
                "Harga Satuan (Rp)": format_rupiah(r["Harga_Satuan"]),
                "Volume (m³)": fmt_num_1(r["Vol_m3"]),
                "Nilai Produksi (Rp)": format_rupiah(r["Nilai_Rp"]),
                "Jumlah Transaksi": int(r["Jml_Trx"]),
                "Kontribusi (%)": f"{r['Kontribusi']:.1f}%",
            })
            row_types.append("data")

        sub_vol = grp["Vol_m3"].sum()
        sub_rp = grp["Nilai_Rp"].sum()
        sub_trx = int(grp["Jml_Trx"].sum())
        sub_kon = (sub_vol / total_vol_all * 100) if total_vol_all > 0 else 0.0

        rows_out.append({
            "INT Proyek": f"SUBTOTAL {int_proj}",
            "Nama Customer": "",
            "Nama Proyek": "",
            "Kode Sales Order": "",
            "Kode Material": "",
            "Mutu Produk": f"{len(grp)} Mutu",
            "Harga Satuan (Rp)": "",
            "Volume (m³)": fmt_num_1(sub_vol),
            "Nilai Produksi (Rp)": format_rupiah(sub_rp),
            "Jumlah Transaksi": sub_trx,
            "Kontribusi (%)": f"{sub_kon:.1f}%",
        })
        row_types.append("subtotal")

    rows_out.append({
        "INT Proyek": "GRAND TOTAL",
        "Nama Customer": "",
        "Nama Proyek": "",
        "Kode Sales Order": "",
        "Kode Material": "",
        "Mutu Produk": f"{len(agg)} Item",
        "Harga Satuan (Rp)": "",
        "Volume (m³)": fmt_num_1(agg["Vol_m3"].sum()),
        "Nilai Produksi (Rp)": format_rupiah(agg["Nilai_Rp"].sum()),
        "Jumlah Transaksi": int(agg["Jml_Trx"].sum()),
        "Kontribusi (%)": "100.0%",
    })
    row_types.append("grandtotal")

    return pd.DataFrame(rows_out), row_types

def build_monthly_summary(df_p_src):
    dt_series = pd.to_datetime(df_p_src["Confirmed finish date"])
    work = df_p_src.copy()
    work["YM"] = dt_series.dt.to_period("M")
    work["Bulan_Label"] = dt_series.dt.strftime("%b %Y")

    agg_m = (
        work.groupby(["YM", "Bulan_Label"], as_index=False)
        .agg(
            Vol_m3=("Confirmed Yield Quantity (GMEIN)", "sum"),
            Nilai_Rp=("Nilai_Rp", "sum"),
            Hari_Aktif=("Confirmed finish date", "nunique"),
            Jml_Trx=("Confirmed Yield Quantity (GMEIN)", "count")
        )
        .sort_values("YM")
        .reset_index(drop=True)
    )
    agg_m["Ritase"] = agg_m["Vol_m3"] / 6.0

    rows_disp = []
    for _, r in agg_m.iterrows():
        rows_disp.append({
            "Bulan": str(r["Bulan_Label"]),
            "Produksi (m³)": fmt_num_1(r["Vol_m3"]),
            "Nilai Produksi (Rp)": format_rupiah(r["Nilai_Rp"]),
            "Hari Aktif Cor": f"{int(r['Hari_Aktif'])} Hari",
            "Est. Ritase (6 m³)": f"{r['Ritase']:,.0f} Rit".replace(",", "."),
            "Jumlah Transaksi": int(r["Jml_Trx"]),
        })

    tot_v = agg_m["Vol_m3"].sum()
    tot_rp = agg_m["Nilai_Rp"].sum()
    tot_hari = int(df_p_src["Confirmed finish date"].nunique())
    tot_rit = tot_v / 6.0
    tot_trx = int(agg_m["Jml_Trx"].sum())

    rows_disp.append({
        "Bulan": "TOTAL PERIODE",
        "Produksi (m³)": fmt_num_1(tot_v),
        "Nilai Produksi (Rp)": format_rupiah(tot_rp),
        "Hari Aktif Cor": f"{tot_hari} Hari",
        "Est. Ritase (6 m³)": f"{tot_rit:,.0f} Rit".replace(",", "."),
        "Jumlah Transaksi": tot_trx,
    })

    return pd.DataFrame(rows_disp), agg_m

def build_wip_table(df_full_grp, df_disp_grp, cols_to_show):
    rows_t, rtypes_t = [], []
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
                "Prod Rp PU": format_rupiah(r["Prod Rp PU"]),
                "Prod Rp COGM": format_rupiah(r["Prod Rp COGM"]),
                "Penjualan (m³)": fmt_vol_1(r["Penjualan (m³)"]),
                "Penjualan Rp PU": format_rupiah(r["Penjualan Rp PU"]),
                "Penjualan Rp COGM": format_rupiah(r["Penjualan Rp COGM"]),
                "Saldo WIP (m³)": fmt_vol_1(r["Saldo WIP (m³)"]),
                "Saldo WIP Rp PU": format_rupiah(r["Saldo WIP Rp PU"]),
                "Saldo WIP Rp COGM": format_rupiah(r["Saldo WIP Rp COGM"]),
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
            "Prod Rp PU": format_rupiah(grp["Prod Rp PU"].sum()),
            "Prod Rp COGM": format_rupiah(grp["Prod Rp COGM"].sum()),
            "Penjualan (m³)": fmt_vol_1(grp["Penjualan (m³)"].sum()),
            "Penjualan Rp PU": format_rupiah(grp["Penjualan Rp PU"].sum()),
            "Penjualan Rp COGM": format_rupiah(grp["Penjualan Rp COGM"].sum()),
            "Saldo WIP (m³)": fmt_vol_1(grp["Saldo WIP (m³)"].sum()),
            "Saldo WIP Rp PU": format_rupiah(grp["Saldo WIP Rp PU"].sum()),
            "Saldo WIP Rp COGM": format_rupiah(grp["Saldo WIP Rp COGM"].sum()),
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
        "Prod Rp PU": format_rupiah(df_disp_grp["Prod Rp PU"].sum()),
        "Prod Rp COGM": format_rupiah(df_disp_grp["Prod Rp COGM"].sum()),
        "Penjualan (m³)": fmt_vol_1(df_disp_grp["Penjualan (m³)"].sum()),
        "Penjualan Rp PU": format_rupiah(df_disp_grp["Penjualan Rp PU"].sum()),
        "Penjualan Rp COGM": format_rupiah(df_disp_grp["Penjualan Rp COGM"].sum()),
        "Saldo WIP (m³)": fmt_vol_1(df_disp_grp["Saldo WIP (m³)"].sum()),
        "Saldo WIP Rp PU": format_rupiah(df_disp_grp["Saldo WIP Rp PU"].sum()),
        "Saldo WIP Rp COGM": format_rupiah(df_disp_grp["Saldo WIP Rp COGM"].sum()),
    })
    rtypes_t.append("grandtotal")

    return pd.DataFrame(rows_t)[cols_to_show], rtypes_t

# ==========================================
# 6. HEADER & TRIGGER INPUT HARIAN TERPADU
# ==========================================
st.markdown("## 🏗️ Operasional Terpadu BP — SNK, Saldo WIP & Evaluasi PPIC")
st.caption(f"Acuan Hari Ini: **{today_date.strftime('%d %B %Y')}**")

item_options = {
    f"[{i + 1}] {r.get('INT Proyek', '')} | {r.get('Mutu Produk', '-')} (SO: {r.get('Kode Sales Order', '-')} | Mat: {r.get('Kode Material', '-')})": i
    for i, r in df_m1.iterrows()
} if not df_m1.empty else {}

with st.expander("🚛 Trigger Input Produksi Harian (Otomatis Update SNK, Saldo WIP & Evaluasi PPIC)", expanded=True):
    if not item_options:
        st.warning("Master WIP kosong.")
    else:
        with st.form("form_trigger_prod_harian_web"):
            tc1, tc2, tc3, tc4 = st.columns([2.4, 1.2, 1.2, 1.2])
            with tc1:
                sel_item_lbl = st.selectbox("Pilih Proyek / Mutu (SO & Material):", list(item_options.keys()))
            with tc2:
                tgl_prod_h = st.date_input("Tanggal Produksi", value=date(2026, 12, 7))
            with tc3:
                vol_prod_h = st.number_input("Volume Produksi (m³)", min_value=0.1, value=24.0, step=6.0)
            with tc4:
                plant_prod_h = st.text_input("Plant", value="3A39")

            if st.form_submit_button("⚡ Simpan Produksi Harian (Update SNK + WIP + PPIC)", use_container_width=True):
                ref_row = df_m1.loc[item_options[sel_item_lbl]]
                new_pr_row = normalize_prod(pd.DataFrame([{
                    "Plant": clean_code_scalar(plant_prod_h) or "3A39",
                    "Sales Order": clean_code_scalar(ref_row.get("Kode Sales Order", "")),
                    "Material": clean_code_scalar(ref_row.get("Kode Material", "")),
                    "Material description": str(ref_row.get("Mutu Produk", "")),
                    "Confirmed Yield Quantity (GMEIN)": float(vol_prod_h),
                    "Confirmed finish date": tgl_prod_h,
                    "Nama Proyek": str(ref_row.get("Nama Proyek", "")),
                }]))
                merged_pr = normalize_prod(pd.concat([st.session_state.df_pr, new_pr_row], ignore_index=True))
                st.session_state.df_pr = merged_pr
                save_to_gsheet(merged_pr, WS_PROD, FILE_PROD)
                st.success("✓ Produksi harian tersimpan ke Google Sheets & memperbarui SNK, Saldo WIP, dan Rencana BB!")
                st.rerun()

with st.expander("➕ Input Tambahan: Addendum Kontrak, PGI & Pemakaian BB (GI)", expanded=False):
    sub_f1, sub_f2, sub_f3 = st.tabs(["📈 Addendum Kontrak", "🚚 Input PGI (Penjualan)", "🧪 Input Pemakaian BB (GI)"])

    with sub_f1:
        if item_options:
            with st.form("form_addendum_web"):
                p_k = st.selectbox("Pilih Item Kontrak:", list(item_options.keys()), key="add_sel_web")
                idx_k = item_options[p_k]
                st.caption(f"Volume kontrak saat ini: **{format_volume(df_m1.at[idx_k, 'Vol. Kontrak (m3)'])}**")
                t_vol = st.number_input("Tambahan Volume Kontrak (m³)", value=100.0, step=50.0)
                if st.form_submit_button("💾 Simpan Addendum"):
                    m1_w = normalize_master_wip(st.session_state.df_m1)
                    v_baru = float(parse_num_id(pd.Series([m1_w.at[idx_k, "Vol. Kontrak (m3)"]])).fillna(0.0).iloc[0]) + float(t_vol)
                    m1_w.at[idx_k, "Vol. Kontrak (m3)"] = v_baru
                    st.session_state.df_m1 = m1_w
                    save_to_gsheet(m1_w, WS_MASTER_WIP, FILE_MASTER_WIP)
                    st.success("✓ Addendum tersimpan!")
                    st.rerun()

    with sub_f2:
        if item_options:
            with st.form("form_manual_pgi_web"):
                p_g = st.selectbox("Pilih Item Proyek / Mutu:", list(item_options.keys()), key="pgi_sel_web")
                ref_g = df_m1.loc[item_options[p_g]]
                tgl_g = st.date_input("Posting Date PGI", value=date(2026, 11, 30), key="pgi_dt_web")
                vol_g = st.number_input("Qty in unit of entry (m³) — negatif untuk keluar", value=-6.0, step=1.0, key="pgi_qty_web")
                if st.form_submit_button("💾 Simpan PGI"):
                    new_g = normalize_pgi(pd.DataFrame([{
                        "Plant": "3A39",
                        "Nama Proyek": str(ref_g.get("Nama Proyek", "")),
                        "Material": clean_code_scalar(ref_g.get("Kode Material", "")),
                        "Material description": str(ref_g.get("Mutu Produk", "")),
                        "Posting Date": tgl_g,
                        "Qty in unit of entry": float(vol_g),
                        "Sales Order": clean_code_scalar(ref_g.get("Kode Sales Order", "")),
                    }]))
                    merged_g = normalize_pgi(pd.concat([st.session_state.df_pg, new_g], ignore_index=True))
                    st.session_state.df_pg = merged_g
                    save_to_gsheet(merged_g, WS_PGI, FILE_PGI)
                    st.success("✓ PGI tersimpan!")
                    st.rerun()

    with sub_f3:
        bb_choices = {f"{code} — {name} ({unit})": (code, name, unit) for code, name, unit, _, _ in BB_SPECS}
        with st.form("form_manual_gi_web"):
            cg1, cg2, cg3 = st.columns(3)
            with cg1:
                ord_gi = st.text_input("No. Order", value="2000056345")
                bb_lbl = st.selectbox("Bahan Baku:", list(bb_choices.keys()))
            with cg2:
                tgl_gi = st.date_input("Requirement date", value=date(2026, 11, 30), key="gi_dt_web")
                qty_gi = st.number_input("Quantity withdrawn (EINHEIT)", min_value=0.0, value=100.0, step=10.0)
            with cg3:
                val_gi = st.number_input("Value Withdrawn (WAERS) Rp", min_value=0.0, value=133000.0, step=1000.0)
            if st.form_submit_button("💾 Simpan Pemakaian BB"):
                b_code, b_name, b_unit = bb_choices[bb_lbl]
                new_gi = normalize_gi_bb(pd.DataFrame([{
                    "Order": clean_code_scalar(ord_gi),
                    "Plant": "3A39",
                    "Operation description": "BP IKN",
                    "Material": b_code,
                    "Material description": b_name.upper(),
                    "Requirement date": tgl_gi,
                    "Quantity withdrawn (EINHEIT)": float(qty_gi),
                    "Base Unit of Measure (=EINHEIT)": b_unit,
                    "Value Withdrawn (WAERS)": float(val_gi),
                }]))
                merged_gi = normalize_gi_bb(pd.concat([st.session_state.df_gi, new_gi], ignore_index=True))
                st.session_state.df_gi = merged_gi
                save_to_gsheet(merged_gi, WS_GI, FILE_GI)
                st.success("✓ Pemakaian BB tersimpan!")
                st.rerun()

# ==========================================
# 7. STRUKTUR TAB TERPADU
# ==========================================
tab_snk, tab_prod_bln, tab_wip, tab_eva_bb, tab_eva_sl, tab_master = st.tabs([
    "📊 1. Sisa Nilai Kontrak (SNK)",
    "📅 2. Produksi Bulanan",
    "📦 3. Saldo WIP",
    "🧪 4. Eva. Ra vs Ri BB",
    "⛽ 5. Eva. Ra vs Ri Solar",
    "📁 6. Edit Master & Data Sumber"
])

min_d_pr = df_pr["Confirmed finish date"].min() if not df_pr.empty else date(2026, 1, 10)
max_d_pr = df_pr["Confirmed finish date"].max() if not df_pr.empty else date(2026, 12, 11)

# ------------------------------------------
# TAB 1: SISA NILAI KONTRAK (SNK)
# ------------------------------------------
with tab_snk:
    if df_m1.empty:
        st.info("Master WIP kosong.")
    else:
        if "t1_end" not in st.session_state:
            st.session_state.t1_end = date(2026, 11, 30)

        snk_month_cutoffs = {
            "Sep 2026": date(2026, 9, 30),
            "Okt 2026": date(2026, 10, 31),
            "Nov 2026": date(2026, 11, 30),
            "Des 2026": date(2026, 12, 31),
        }

        def update_t1_cutoff():
            opt = st.session_state.t1_cutoff_preset
            if opt in snk_month_cutoffs:
                st.session_state.t1_end = snk_month_cutoffs[opt]
            elif opt == "Semua Data Produksi":
                st.session_state.t1_end = max_d_pr

        c_s1, c_s2, c_s3 = st.columns([2.2, 1.4, 1.2])
        with c_s1:
            st.selectbox(
                "Pilihan Cut-Off Cepat (Bulanan Sep s.d Des):",
                ["Sep 2026", "Okt 2026", "Nov 2026", "Des 2026", "Semua Data Produksi", "Kustom"],
                index=2,
                key="t1_cutoff_preset",
                on_change=update_t1_cutoff
            )
        with c_s2:
            snk_cutoff = st.date_input("Cut-Off Realisasi SNK", key="t1_end")

        all_cols_snk = [
            "INT Proyek", "Nama Customer", "Nama Proyek", "Kode Sales Order", "Kode Material", "Mutu Produk",
            "Harga Satuan (Rp)", "Nilai Kontrak (Rp)", "Vol. Kontrak (m³)", "Realisasi (m³)", "SNK (m³)", "SNK (Rp)",
            "Progress", "Tgl. Selesai", "Sisa Waktu", "Status"
        ]
        default_hide_snk = {"Nama Proyek"}
        with c_s3:
            st.write("")
            with st.popover("👁️ Atur Kolom", use_container_width=True):
                vis_cols_snk = [c for c in all_cols_snk if st.checkbox(c, value=(c not in default_hide_snk), key=f"chk_snk_{c}")]
        if not vis_cols_snk:
            vis_cols_snk = ["INT Proyek", "Kode Sales Order", "Kode Material", "Mutu Produk", "Vol. Kontrak (m³)", "Realisasi (m³)", "SNK (m³)", "SNK (Rp)", "Status"]

        sel_proj_snk = st.multiselect("🔍 Filter Proyek SNK:", options=snk_projects, default=snk_projects, key="flt_proj_snk") or snk_projects
        hide_over = st.toggle("🙈 Hide Baris Status OVER", value=False, key="tgl_hide_over")

        df_snk_v = df_m1[df_m1["INT Proyek"].isin(sel_proj_snk)].copy()
        if not df_pr_matched.empty:
            p_cut = df_pr_matched[df_pr_matched["Confirmed finish date"] <= snk_cutoff]
            real_map = p_cut.groupby("Key_SO_MAT")["Confirmed Yield Quantity (GMEIN)"].sum()
        else:
            real_map = pd.Series(dtype=float)

        df_snk_v["Realisasi s.d Cut-Off (m3)"] = df_snk_v["Key_SO_MAT"].map(real_map).fillna(0.0)
        df_snk_v["SNK Volume (m3)"] = df_snk_v["Vol. Kontrak (m3)"] - df_snk_v["Realisasi s.d Cut-Off (m3)"]
        df_snk_v["Realisasi Nilai (Rp)"] = df_snk_v["Realisasi s.d Cut-Off (m3)"] * df_snk_v["Harga Satuan (Rp)"]
        df_snk_v["SNK Nilai (Rp)"] = df_snk_v["SNK Volume (m3)"] * df_snk_v["Harga Satuan (Rp)"]
        df_snk_v["Progress (%)"] = np.where(df_snk_v["Vol. Kontrak (m3)"] > 0, (df_snk_v["Realisasi s.d Cut-Off (m3)"] / df_snk_v["Vol. Kontrak (m3)"]) * 100, 0.0)
        df_snk_v["Sisa_Hari"] = (pd.to_datetime(df_snk_v["Tgl. Selesai"]) - pd.to_datetime(today_date)).dt.days
        df_snk_v["Status"] = df_snk_v.apply(status_snk_gabungan, axis=1)

        df_snk_disp = df_snk_v[~df_snk_v["Status"].str.contains("OVER", na=False)].copy() if hide_over else df_snk_v.copy()

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Total Kontrak", format_volume(df_snk_disp["Vol. Kontrak (m3)"].sum()), format_rupiah(df_snk_disp["Nilai Kontrak (Rp)"].sum()), delta_color="off")
        m2.metric(f"Realisasi s.d {snk_cutoff.strftime('%d/%m/%Y')}", format_volume(df_snk_disp["Realisasi s.d Cut-Off (m3)"].sum()), format_rupiah(df_snk_disp["Realisasi Nilai (Rp)"].sum()))
        m3.metric("Sisa Nilai Kontrak (SNK)", format_volume(df_snk_disp["SNK Volume (m3)"].sum()), format_rupiah(df_snk_disp["SNK Nilai (Rp)"].sum()), delta_color="off")
        min_h = int(df_snk_disp["Sisa_Hari"].min()) if not df_snk_disp.empty else 0
        m4.metric("Sisa Waktu Terdekat", f"{min_h} Hari" if min_h >= 0 else f"Lewat {abs(min_h)} Hari", delta_color="off")

        df_snk_full_tbl, rtypes_snk = build_snk_table_with_totals(df_snk_v, df_snk_disp)
        df_snk_show = df_snk_full_tbl[vis_cols_snk].copy()
        st.dataframe(df_snk_show.style.apply(style_total_rows(rtypes_snk), axis=1), use_container_width=True, hide_index=True)

        sa1, sa2, sa3 = st.columns([1.3, 1.4, 1.6])
        with sa1:
            render_copy_button(df_to_tsv(df_snk_show), btn_label="📋 Salin Tabel SNK", key_suffix="snk_t")
        with sa2:
            png_s = df_to_png_bytes(df_snk_show, tuple(rtypes_snk), f"Rekap SNK (Cut-Off {snk_cutoff})")
            if png_s:
                st.download_button("📸 Unduh Gambar (.PNG)", data=png_s, file_name=f"SNK_{snk_cutoff}.png", mime="image/png", key="dl_png_snk")
        with sa3:
            buf_s = io.BytesIO()
            with pd.ExcelWriter(buf_s, engine="openpyxl") as w:
                df_snk_show.to_excel(w, sheet_name="Rekap_SNK", index=False)
            st.download_button("📥 Unduh Rekap SNK (Excel)", data=buf_s.getvalue(), file_name=f"SNK_{snk_cutoff}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_xlsx_snk")

# ------------------------------------------
# TAB 2: PRODUKSI BULANAN
# ------------------------------------------
with tab_prod_bln:
    st.subheader("📅 Produksi Bulanan")
    if df_pr_matched.empty:
        st.info("Belum ada data produksi yang cocok dengan Master WIP.")
    else:
        if "t2_start" not in st.session_state:
            st.session_state.t2_start = date(2026, 9, 1)
        if "t2_end" not in st.session_state:
            st.session_state.t2_end = date(2026, 12, 31)

        def update_t2_dates():
            p2 = st.session_state.t2_period_preset
            if p2 == "Sep – Des 2026":
                st.session_state.t2_start, st.session_state.t2_end = date(2026, 9, 1), date(2026, 12, 31)
            elif p2 == "Sep 2026":
                st.session_state.t2_start, st.session_state.t2_end = date(2026, 9, 1), date(2026, 9, 30)
            elif p2 == "Okt 2026":
                st.session_state.t2_start, st.session_state.t2_end = date(2026, 10, 1), date(2026, 10, 31)
            elif p2 == "Nov 2026":
                st.session_state.t2_start, st.session_state.t2_end = date(2026, 11, 1), date(2026, 11, 30)
            elif p2 == "Des 2026":
                st.session_state.t2_start, st.session_state.t2_end = date(2026, 12, 1), date(2026, 12, 31)
            elif p2 == "Semua Data":
                st.session_state.t2_start, st.session_state.t2_end = min_d_pr, max_d_pr

        p2_c1, p2_c2, p2_c3, p2_c4 = st.columns([2.0, 1.2, 1.2, 1.0])
        with p2_c1:
            st.selectbox(
                "Pilihan Periode Cepat:",
                ["Sep – Des 2026", "Sep 2026", "Okt 2026", "Nov 2026", "Des 2026", "Semua Data", "Kustom"],
                index=0,
                key="t2_period_preset",
                on_change=update_t2_dates
            )
        with p2_c2:
            t2_d1 = st.date_input("Dari Tanggal", key="t2_start")
        with p2_c3:
            t2_d2 = st.date_input("Sampai Tanggal", key="t2_end")

        all_cols_t2 = [
            "INT Proyek", "Nama Customer", "Nama Proyek", "Kode Sales Order", "Kode Material",
            "Mutu Produk", "Harga Satuan (Rp)", "Volume (m³)", "Nilai Produksi (Rp)",
            "Jumlah Transaksi", "Kontribusi (%)"
        ]
        with p2_c4:
            st.write("")
            with st.popover("👁️ Atur Kolom", use_container_width=True):
                vis_cols_t2 = [c for c in all_cols_t2 if st.checkbox(c, value=(c != "Nama Proyek"), key=f"chk_t2_{c}")]
        if not vis_cols_t2:
            vis_cols_t2 = ["INT Proyek", "Mutu Produk", "Volume (m³)", "Nilai Produksi (Rp)"]

        sel_proj_t2 = st.multiselect("🔍 Filter Proyek Produksi:", options=snk_projects, default=snk_projects, key="flt_proj_t2") or snk_projects

        df_t2 = df_pr_matched[
            (df_pr_matched["Confirmed finish date"] >= t2_d1) &
            (df_pr_matched["Confirmed finish date"] <= t2_d2) &
            (df_pr_matched["INT_Proyek_M"].isin(sel_proj_t2))
        ].copy()

        if df_t2.empty:
            st.info("Tidak ada data produksi pada rentang tanggal & proyek terpilih.")
        else:
            df_m_disp, df_m_raw = build_monthly_summary(df_t2)
            st.dataframe(df_m_disp[["Bulan", "Produksi (m³)", "Nilai Produksi (Rp)"]].style.apply(
                lambda r: ["background-color: #DBEAFE; font-weight: 700; color: #1E3A8A"] * len(r) if str(r.get("Bulan", "")) == "TOTAL PERIODE" else [""] * len(r),
                axis=1
            ), use_container_width=True, hide_index=True)

            chart_png = build_monthly_bar_chart(df_m_raw)
            if chart_png:
                st.image(chart_png, use_container_width=False)

            st.markdown("---")
            df_t2_tbl, rtypes_t2 = build_prod_report_with_totals(df_t2)
            df_t2_show = df_t2_tbl[vis_cols_t2].copy()
            st.dataframe(df_t2_show.style.apply(style_total_rows(rtypes_t2), axis=1), use_container_width=True, hide_index=True)

# ------------------------------------------
# TAB 3: SALDO WIP (PERIODE + BULANAN SEP S.D DES)
# ------------------------------------------
with tab_wip:
    st.subheader("📦 Saldo WIP (Stok Awal + Produksi + Penjualan PGI)")
    if df_m1.empty:
        st.info("Master WIP kosong.")
    else:
        if "wip_d_start" not in st.session_state:
            st.session_state.wip_d_start = date(2026, 9, 30)
        if "wip_d_end" not in st.session_state:
            st.session_state.wip_d_end = date(2026, 12, 31)

        def apply_wip_quick():
            opt = st.session_state.wip_quick
            if opt == "Sejak 30 Sep 2026 s.d. Des 2026":
                st.session_state.wip_d_start, st.session_state.wip_d_end = date(2026, 9, 30), date(2026, 12, 31)
            elif opt == "Sep 2026":
                st.session_state.wip_d_start, st.session_state.wip_d_end = date(2026, 9, 1), date(2026, 9, 30)
            elif opt == "Okt 2026":
                st.session_state.wip_d_start, st.session_state.wip_d_end = date(2026, 10, 1), date(2026, 10, 31)
            elif opt == "Nov 2026":
                st.session_state.wip_d_start, st.session_state.wip_d_end = date(2026, 11, 1), date(2026, 11, 30)
            elif opt == "Des 2026":
                st.session_state.wip_d_start, st.session_state.wip_d_end = date(2026, 12, 1), date(2026, 12, 31)

        w1, w2, w3, w4 = st.columns([2.0, 1.2, 1.2, 1.0])
        with w1:
            st.selectbox(
                "Periode Cepat WIP:",
                ["Sejak 30 Sep 2026 s.d. Des 2026", "Sep 2026", "Okt 2026", "Nov 2026", "Des 2026", "Kustom"],
                index=0,
                key="wip_quick",
                on_change=apply_wip_quick
            )
        with w2:
            wd1 = st.date_input("Dari Tanggal WIP", key="wip_d_start")
        with w3:
            wd2 = st.date_input("Sampai Tanggal WIP", key="wip_d_end")

        all_cols_wip = [
            "INT Proyek", "Nama Proyek", "Kode Sales Order", "Kode Material", "Mutu Produk",
            "Stok Awal (m³)", "Produksi (m³)", "Prod Rp PU", "Prod Rp COGM",
            "Penjualan (m³)", "Penjualan Rp PU", "Penjualan Rp COGM",
            "Saldo WIP (m³)", "Saldo WIP Rp PU", "Saldo WIP Rp COGM"
        ]
        default_hidden_cols_wip = {"Nama Proyek"}
        with w4:
            st.write("")
            with st.popover("👁️ Atur Kolom", use_container_width=True):
                vis_cols_wip = [c for c in all_cols_wip if st.checkbox(c, value=(c not in default_hidden_cols_wip), key=f"chk_wip_{c}")]
        if not vis_cols_wip:
            vis_cols_wip = ["INT Proyek", "Mutu Produk", "Stok Awal (m³)", "Produksi (m³)", "Penjualan (m³)", "Saldo WIP (m³)", "Saldo WIP Rp PU", "Saldo WIP Rp COGM"]

        sel_proj_wip = st.multiselect("🔍 Filter Proyek WIP:", options=snk_projects, default=snk_projects, key="flt_proj_wip") or snk_projects
        hide_wip_zero = st.toggle("🙈 Sembunyikan Saldo WIP = 0", value=False, key="tgl_wip_zero")

        sa_map = df_sa.groupby("Key_SO_MAT")["Stok Awal (m³)"].sum() if not df_sa.empty else pd.Series(dtype=float)
        df_w_all = compute_wip_df(wd1, wd2, sa_map)
        df_w_proj = df_w_all[df_w_all["INT Proyek"].isin(sel_proj_wip)].copy()
        df_w_disp = df_w_proj[df_w_proj["Saldo WIP (m³)"].round(4) != 0.0].copy() if hide_wip_zero else df_w_proj.copy()

        kw1, kw2, kw3, kw4 = st.columns(4)
        kw1.metric("Stok Awal", format_volume(df_w_disp["Stok Awal (m³)"].sum()))
        kw2.metric("Produksi", format_volume(df_w_disp["Produksi (m³)"].sum()), f"PU: {format_rupiah(df_w_disp['Prod Rp PU'].sum())}", delta_color="off")
        kw3.metric("Penjualan (PGI)", format_volume(df_w_disp["Penjualan (m³)"].sum()), f"PU: {format_rupiah(df_w_disp['Penjualan Rp PU'].sum())}", delta_color="off")
        kw4.metric("Saldo WIP", format_volume(df_w_disp["Saldo WIP (m³)"].sum()), f"COGM: {format_rupiah(df_w_disp['Saldo WIP Rp COGM'].sum())}", delta_color="off")

        df_wip_tbl, rtypes_wip = build_wip_table(df_w_proj, df_w_disp, vis_cols_wip)
        st.dataframe(df_wip_tbl.style.apply(style_total_rows(rtypes_wip), axis=1), use_container_width=True, hide_index=True)

        st.markdown("---")
        st.subheader("📅 Sisa Saldo WIP Bulanan (Sep s.d Des 2026)")
        st.caption("Stok awal tiap bulan otomatis mengambil saldo akhir bulan sebelumnya (acuan **0,0 m³** per 30 Sep 2026).")

        bulan_list_wip = [
            ("Sep 2026", date(2026, 9, 1), date(2026, 9, 30)),
            ("Okt 2026", date(2026, 10, 1), date(2026, 10, 31)),
            ("Nov 2026", date(2026, 11, 1), date(2026, 11, 30)),
            ("Des 2026", date(2026, 12, 1), date(2026, 12, 31)),
        ]

        mb1, mb2, mb3 = st.columns([1.5, 2.5, 1.0])
        with mb1:
            pilih_bulan_wip = st.selectbox("Pilih Bulan Rincian WIP:", [b[0] for b in bulan_list_wip], index=2, key="wip_pilih_bulan")
        with mb2:
            sel_proj_mwip = st.multiselect("🔍 Filter Proyek WIP Bulanan:", options=snk_projects, default=snk_projects, key="wip_proj_bulan") or snk_projects
        with mb3:
            st.write("")
            hide_wip_zero_m = st.toggle("🙈 Hide WIP = 0", value=False, key="hide_wip_zero_t2")

        base_sa = df_sa.groupby("Key_SO_MAT")["Stok Awal (m³)"].sum() if not df_sa.empty and "Key_SO_MAT" in df_sa.columns else pd.Series(dtype=float)
        rolling_sa = {k: float(base_sa.get(k, 0.0)) for k in df_m1["Key_SO_MAT"].unique()}

        monthly_wip_results = {}
        summary_wip_rows = []
        for label_b, b_start, b_end in bulan_list_wip:
            df_b = compute_wip_df(b_start, b_end, pd.Series(rolling_sa))
            monthly_wip_results[label_b] = df_b.copy()

            df_b_proj = df_b[df_b["INT Proyek"].isin(sel_proj_mwip)]
            summary_wip_rows.append({
                "Bulan": label_b,
                "Stok Awal (m³)": fmt_vol_1(df_b_proj["Stok Awal (m³)"].sum()),
                "Produksi (m³)": fmt_vol_1(df_b_proj["Produksi (m³)"].sum()),
                "Prod Rp PU": format_rupiah(df_b_proj["Prod Rp PU"].sum()),
                "Prod Rp COGM": format_rupiah(df_b_proj["Prod Rp COGM"].sum()),
                "Penjualan (m³)": fmt_vol_1(df_b_proj["Penjualan (m³)"].sum()),
                "Penjualan Rp PU": format_rupiah(df_b_proj["Penjualan Rp PU"].sum()),
                "Penjualan Rp COGM": format_rupiah(df_b_proj["Penjualan Rp COGM"].sum()),
                "Saldo WIP Akhir (m³)": fmt_vol_1(df_b_proj["Saldo WIP (m³)"].sum()),
                "Saldo WIP Rp PU": format_rupiah(df_b_proj["Saldo WIP Rp PU"].sum()),
                "Saldo WIP Rp COGM": format_rupiah(df_b_proj["Saldo WIP Rp COGM"].sum()),
            })

            next_sa_map = df_b.groupby("Key_SO_MAT")["Saldo WIP (m³)"].sum().to_dict()
            for k in rolling_sa:
                rolling_sa[k] = float(next_sa_map.get(k, rolling_sa[k]))

        st.markdown("**Ringkasan Saldo WIP Bulanan (Sep – Des 2026)**")
        st.dataframe(pd.DataFrame(summary_wip_rows), use_container_width=True, hide_index=True)

        df_cur_mwip_all = monthly_wip_results[pilih_bulan_wip]
        df_cur_mwip_proj = df_cur_mwip_all[df_cur_mwip_all["INT Proyek"].isin(sel_proj_mwip)].copy()
        df_cur_mwip_disp = df_cur_mwip_proj[df_cur_mwip_proj["Saldo WIP (m³)"].round(4) != 0.0].copy() if hide_wip_zero_m else df_cur_mwip_proj.copy()

        st.markdown(f"**Rincian Saldo WIP Bulanan — {pilih_bulan_wip}**")
        df_mwip_tbl, rtypes_mwip = build_wip_table(df_cur_mwip_proj, df_cur_mwip_disp, vis_cols_wip)
        st.dataframe(df_mwip_tbl.style.apply(style_total_rows(rtypes_mwip), axis=1), use_container_width=True, hide_index=True)

# ------------------------------------------
# TAB 4: EVA. RA VS RI BB
# ------------------------------------------
with tab_eva_bb:
    st.subheader("🧪 Eva. Ra vs Ri BB")
    if df_m1.empty or df_pr.empty:
        st.info("Data Master WIP atau Data Produksi belum tersedia.")
    else:
        if "bb_d_start" not in st.session_state:
            st.session_state.bb_d_start = date(2026, 11, 1)
        if "bb_d_end" not in st.session_state:
            st.session_state.bb_d_end = date(2026, 11, 30)

        def sync_bb_quick():
            sel = st.session_state.bb_quick
            if sel == "Sep 2026":
                st.session_state.bb_d_start, st.session_state.bb_d_end = date(2026, 9, 1), date(2026, 9, 30)
            elif sel == "Okt 2026":
                st.session_state.bb_d_start, st.session_state.bb_d_end = date(2026, 10, 1), date(2026, 10, 31)
            elif sel == "Nov 2026":
                st.session_state.bb_d_start, st.session_state.bb_d_end = date(2026, 11, 1), date(2026, 11, 30)
            elif sel == "Des 2026":
                st.session_state.bb_d_start, st.session_state.bb_d_end = date(2026, 12, 1), date(2026, 12, 31)
            elif sel == "Semua Data":
                st.session_state.bb_d_start, st.session_state.bb_d_end = min_d_pr, max_d_pr

        bb1, bb2, bb3 = st.columns([2.0, 1.3, 1.3])
        with bb1:
            st.selectbox(
                "⚡ Filter Cepat Periode BB:",
                ["Sep 2026", "Okt 2026", "Nov 2026", "Des 2026", "Semua Data", "Kustom"],
                index=2,
                key="bb_quick",
                on_change=sync_bb_quick
            )
        with bb2:
            bbd1 = st.date_input("Dari Tanggal Produksi BB", key="bb_d_start")
        with bb3:
            bbd2 = st.date_input("Sampai Tanggal Produksi BB", key="bb_d_end")

        p_bb = df_pr[
            (df_pr["Confirmed finish date"] >= bbd1) &
            (df_pr["Confirmed finish date"] <= bbd2)
        ].copy()
        p_bb["Kode_Mat_BB"] = p_bb["Material"]
        p_bb["INT_Proyek_BB"] = p_bb["Kode_Mat_BB"].map(mat_to_proj_bb).fillna("UMUM")
        p_bb["Mutu_BB"] = np.where(
            p_bb["Kode_Mat_BB"].map(mat_to_mutu_bb).fillna("") != "",
            p_bb["Kode_Mat_BB"].map(mat_to_mutu_bb),
            p_bb["Material description"]
        )

        sel_proj_bb_pp = st.multiselect("🔍 Filter Proyek — Evaluasi Per Proyek:", options=all_projects, default=all_projects, key="flt_proj_bb_pp") or all_projects
        det_bb_pp = compute_eval_bb(p_bb[p_bb["INT_Proyek_BB"].isin(sel_proj_bb_pp)])

        st.markdown("### Evaluasi Pemakaian Bahan Baku Rencana Vs Realisasi Per Proyek")
        if det_bb_pp.empty:
            st.info("Tidak ada data produksi BB pada periode & proyek terpilih.")
        else:
            vol_u = det_bb_pp.drop_duplicates(subset=["INT Proyek", "Kode Material", "Mutu Produk"])["Vol. Prod (m³)"].sum()
            r_rp_pp = det_bb_pp["Rencana Rp"].sum(skipna=True)
            k1, k2, k3 = st.columns(3)
            k1.metric("Vol. Produksi Terevaluasi", format_volume(vol_u))
            k2.metric("Rencana Biaya BB (Rp)", format_rupiah(r_rp_pp))
            k3.metric("Jumlah Baris Evaluasi", f"{len(det_bb_pp)} baris")

            rows_pp, types_pp = [], []
            for (proj, k_mat, mutu), grp in det_bb_pp.groupby(["INT Proyek", "Kode Material", "Mutu Produk"], sort=False):
                for _, r in grp.iterrows():
                    rows_pp.append({
                        "INT Proyek": r["INT Proyek"],
                        "Kode Material": r["Kode Material"],
                        "Mutu Produk": r["Mutu Produk"],
                        "Vol. Prod (m³)": fmt_num_1(r["Vol. Prod (m³)"]),
                        "Bahan Baku": r["Bahan Baku"],
                        "Satuan": r["Satuan"],
                        "Rencana Qty": fmt_num_2(r["Rencana Qty"]),
                        "Rencana Rp": format_rupiah(r["Rencana Rp"]),
                        "Status": r["Status"],
                    })
                    types_pp.append("data")
                rows_pp.append({
                    "INT Proyek": f"SUBTOTAL {proj}",
                    "Kode Material": k_mat,
                    "Mutu Produk": mutu,
                    "Vol. Prod (m³)": fmt_num_1(grp["Vol. Prod (m³)"].iloc[0]),
                    "Bahan Baku": f"{len(grp)} Item BB",
                    "Satuan": "",
                    "Rencana Qty": "",
                    "Rencana Rp": format_rupiah(grp["Rencana Rp"].sum(skipna=True)),
                    "Status": "",
                })
                types_pp.append("subtotal")

            rows_pp.append({
                "INT Proyek": "GRAND TOTAL",
                "Kode Material": "",
                "Mutu Produk": f"{det_bb_pp['Mutu Produk'].nunique()} Mutu",
                "Vol. Prod (m³)": fmt_num_1(vol_u),
                "Bahan Baku": "",
                "Satuan": "",
                "Rencana Qty": "",
                "Rencana Rp": format_rupiah(r_rp_pp),
                "Status": "",
            })
            types_pp.append("grandtotal")
            df_pp_s = pd.DataFrame(rows_pp)
            st.dataframe(df_pp_s.style.apply(style_total_rows(types_pp), axis=1), use_container_width=True, hide_index=True)

        st.markdown("---")
        st.markdown("### Evaluasi Pemakaian Bahan Baku Rencana Vs Realisasi Per Material")
        gi_desc_map = compute_gi_realisasi_by_desc(df_gi, bbd1, bbd2)

        rows_mat, types_mat, mat_flags = [], [], []
        tot_r_rp_m, tot_a_rp_m, tot_eq_m, tot_erp_m = 0.0, 0.0, 0.0, 0.0

        for r_i, (_, bb_name, bb_unit, _, _) in enumerate(BB_SPECS):
            sub_d = det_bb_pp[det_bb_pp["Bahan Baku"] == bb_name] if not det_bb_pp.empty else pd.DataFrame()
            renc_q = float(sub_d["Rencana Qty"].sum(skipna=True)) if not sub_d.empty else 0.0
            renc_rp = float(sub_d["Rencana Rp"].sum(skipna=True)) if not sub_d.empty else 0.0

            desc_q, desc_rp = gi_desc_map.get(bb_name, (0.0, 0.0))
            real_q, real_rp = desc_q, desc_rp

            hr_renc = (renc_rp / renc_q) if renc_q != 0 else 0.0
            hr_real = (real_rp / real_q) if real_q != 0 else 0.0
            sel_q = real_q - renc_q
            sel_rp = real_rp - renc_rp
            eff_q = sel_q * hr_renc
            eff_rp = (hr_real - hr_renc) * real_q

            tot_r_rp_m += renc_rp
            tot_a_rp_m += real_rp
            tot_eq_m += eff_q
            tot_erp_m += eff_rp

            rows_mat.append({
                "Uraian Material": bb_name,
                "Satuan": bb_unit,
                "Rencana Qty": fmt_num_2(renc_q),
                "Realisasi Qty": fmt_num_2(real_q),
                "Harsat Rencana Rp": format_rupiah(hr_renc),
                "Harsat Realisasi Rp": format_rupiah(hr_real),
                "Rencana Rp": format_rupiah(renc_rp),
                "Realisasi Rp": format_rupiah(real_rp),
                "Selisih Qty": fmt_num_2(sel_q),
                "Selisih Rp": format_rupiah(sel_rp),
                "Status": status_efisiensi_dari_nilai(sel_rp),
                "Eff/ineff thdp Qty": format_rupiah(eff_q),
                "Eff/ineff thdp Rp": format_rupiah(eff_rp),
            })
            types_mat.append("data")
            for cname, cval in [("Selisih Qty", sel_q), ("Selisih Rp", sel_rp), ("Status", sel_rp), ("Eff/ineff thdp Qty", eff_q), ("Eff/ineff thdp Rp", eff_rp)]:
                flg = is_efisien_nilai(cval)
                if flg is not None:
                    mat_flags.append((r_i, cname, flg))

        tot_s_rp_m = tot_a_rp_m - tot_r_rp_m
        rows_mat.append({
            "Uraian Material": "TOTAL",
            "Satuan": "",
            "Rencana Qty": "",
            "Realisasi Qty": "",
            "Harsat Rencana Rp": "",
            "Harsat Realisasi Rp": "",
            "Rencana Rp": format_rupiah(tot_r_rp_m),
            "Realisasi Rp": format_rupiah(tot_a_rp_m),
            "Selisih Qty": "",
            "Selisih Rp": format_rupiah(tot_s_rp_m),
            "Status": status_efisiensi_dari_nilai(tot_s_rp_m),
            "Eff/ineff thdp Qty": format_rupiah(tot_eq_m),
            "Eff/ineff thdp Rp": format_rupiah(tot_erp_m),
        })
        types_mat.append("total")

        df_mat_s = pd.DataFrame(rows_mat)
        mat_flg_map = {(r_i, c_n): flg for r_i, c_n, flg in mat_flags}

        def style_mat_cells(df_styler):
            out_s = pd.DataFrame("", index=df_styler.index, columns=df_styler.columns)
            for idx in df_styler.index:
                if types_mat[idx] == "total":
                    out_s.loc[idx, :] = "background-color: #DBEAFE; font-weight: 700; color: #1E3A8A"
                else:
                    for col in EVAL_BAND_COLS:
                        if col in out_s.columns and (idx, col) in mat_flg_map:
                            flg = mat_flg_map[(idx, col)]
                            out_s.loc[idx, col] = "background-color: #DCFCE7; color: #166534; font-weight: 600" if flg else "background-color: #FEE2E2; color: #991B1B; font-weight: 600"
            return out_s

        st.dataframe(df_mat_s.style.apply(style_mat_cells, axis=None), use_container_width=True, hide_index=True)

# ------------------------------------------
# TAB 5: EVA. RA VS RI SOLAR
# ------------------------------------------
with tab_eva_sl:
    st.subheader("⛽ Eva. Ra vs Ri Solar")
    with st.expander("💰 Pengaturan Harsat Solar per Bulan (Editable)", expanded=False):
        df_hs_cur = sync_harsat_solar_bulanan(df_sl, st.session_state.df_harsat_solar)
        ed_hs = st.data_editor(
            df_hs_cur,
            column_config={
                "Kode Bulan": st.column_config.TextColumn("Kode Bulan", disabled=True),
                "Bulan": st.column_config.TextColumn("Bulan", disabled=True),
                "Harsat Rencana Rp": st.column_config.NumberColumn("Harsat Rencana Rp", min_value=0.0, step=100.0, format="%.0f"),
                "Harsat Realisasi Rp": st.column_config.NumberColumn("Harsat Realisasi Rp", min_value=0.0, step=100.0, format="%.0f"),
            },
            hide_index=True,
            use_container_width=True,
            key="ed_hs_web_terpadu"
        )
        if st.button("💾 Simpan Harsat Solar"):
            st.session_state.df_harsat_solar = ed_hs.copy()
            save_to_gsheet(ed_hs, WS_HARSAT_SOLAR, FILE_HARSAT_SOLAR)
            st.success("✓ Harsat Solar tersimpan ke Google Sheets!")
            st.rerun()

    hs_map = {
        str(r["Kode Bulan"]).strip(): (
            float(parse_num_id(pd.Series([r["Harsat Rencana Rp"]])).fillna(DEFAULT_HARSAT_SOLAR_RENC).iloc[0]),
            float(parse_num_id(pd.Series([r["Harsat Realisasi Rp"]])).fillna(DEFAULT_HARSAT_SOLAR_REAL).iloc[0]),
        )
        for _, r in ed_hs.iterrows()
    }

    if df_sl.empty:
        st.info("Data Pemakaian Solar kosong.")
    else:
        min_ds = df_sl["Tanggal"].min()
        max_ds = df_sl["Tanggal"].max()
        sc1, sc2 = st.columns(2)
        with sc1:
            sd1 = st.date_input("Dari Tanggal Solar", value=min_ds, key="sl_d1_web")
        with sc2:
            sd2 = st.date_input("Sampai Tanggal Solar", value=max_ds, key="sl_d2_web")

        sl_f = df_sl[(df_sl["Tanggal"] >= sd1) & (df_sl["Tanggal"] <= sd2)].copy()
        m2_lookup = df_m2.drop_duplicates(subset=["No. Unit"], keep="first").set_index("No. Unit") if not df_m2.empty else pd.DataFrame()

        renc_l, hr_r_l, hr_a_l = [], [], []
        for _, r in sl_f.iterrows():
            u = r["No. Unit"]
            tp = r.get("Tipe Alat", "")
            if not m2_lookup.empty and u in m2_lookup.index:
                sat_u = infer_satuan_solar(u, m2_lookup.loc[u, "Satuan"])
                koef_u = float(m2_lookup.loc[u, "Koef. Pemakaian solar"]) if pd.notna(m2_lookup.loc[u, "Koef. Pemakaian solar"]) else default_koef_by_unit_or_type(u, tp)
            else:
                sat_u = infer_satuan_solar(u, "")
                koef_u = default_koef_by_unit_or_type(u, tp)

            dkm = float(r["Δ KM"]) if pd.notna(r.get("Δ KM", np.nan)) else np.nan
            dhm = float(r["Δ HM (Jam)"]) if pd.notna(r.get("Δ HM (Jam)", np.nan)) else np.nan
            if "km" in sat_u:
                rl = (dkm / koef_u) if (pd.notna(dkm) and pd.notna(koef_u) and koef_u != 0) else np.nan
            else:
                rl = (dhm * koef_u) if (pd.notna(dhm) and pd.notna(koef_u)) else np.nan
            renc_l.append(rl)

            ym_k = f"{r['Tanggal'].year}-{r['Tanggal'].month:02d}"
            hr, ha = hs_map.get(ym_k, (DEFAULT_HARSAT_SOLAR_RENC, DEFAULT_HARSAT_SOLAR_REAL))
            hr_r_l.append(hr)
            hr_a_l.append(ha)

        sl_f["Rencana Qty"] = renc_l
        sl_f["Realisasi Qty"] = sl_f["BBM (L)"]
        sl_f["Harsat Rencana Rp"] = hr_r_l
        sl_f["Harsat Realisasi Rp"] = hr_a_l
        sl_f["Rencana Rp"] = sl_f["Rencana Qty"] * sl_f["Harsat Rencana Rp"]
        sl_f["Realisasi Rp"] = sl_f["Realisasi Qty"] * sl_f["Harsat Realisasi Rp"]
        sl_f["Selisih Qty"] = sl_f["Realisasi Qty"] - sl_f["Rencana Qty"]
        sl_f["Selisih Rp"] = sl_f["Realisasi Rp"] - sl_f["Rencana Rp"]
        sl_f["Eff/ineff thdp Qty"] = sl_f["Selisih Qty"] * sl_f["Harsat Rencana Rp"]
        sl_f["Eff/ineff thdp Rp"] = (sl_f["Harsat Realisasi Rp"] - sl_f["Harsat Rencana Rp"]) * sl_f["Realisasi Qty"]

        sol_rows, sol_types, sol_flags = [], [], []
        for r_i, ((u_c, u_t), grp) in enumerate(sl_f.groupby(["No. Unit", "Tipe Alat"], sort=False)):
            rq = grp["Rencana Qty"].sum(skipna=True)
            aq = grp["Realisasi Qty"].sum(skipna=True)
            rrp = grp["Rencana Rp"].sum(skipna=True)
            arp = grp["Realisasi Rp"].sum(skipna=True)
            hr_avg = (rrp / rq) if (pd.notna(rq) and rq != 0) else float(grp["Harsat Rencana Rp"].iloc[0])
            ha_avg = (arp / aq) if (aq != 0) else float(grp["Harsat Realisasi Rp"].iloc[0])
            sq = aq - rq
            srp = arp - rrp
            eq = sq * hr_avg
            erp = (ha_avg - hr_avg) * aq

            sol_rows.append({
                "Uraian Material": f"{u_c} ({u_t})",
                "Satuan": "Liter",
                "Rencana Qty": fmt_num_2(rq),
                "Realisasi Qty": fmt_num_2(aq),
                "Harsat Rencana Rp": format_rupiah(hr_avg),
                "Harsat Realisasi Rp": format_rupiah(ha_avg),
                "Rencana Rp": format_rupiah(rrp),
                "Realisasi Rp": format_rupiah(arp),
                "Selisih Qty": fmt_num_2(sq),
                "Selisih Rp": format_rupiah(srp),
                "Status": status_efisiensi_dari_nilai(srp),
                "Eff/ineff thdp Qty": format_rupiah(eq),
                "Eff/ineff thdp Rp": format_rupiah(erp),
            })
            sol_types.append("data")
            for cname, cval in [("Selisih Qty", sq), ("Selisih Rp", srp), ("Status", srp), ("Eff/ineff thdp Qty", eq), ("Eff/ineff thdp Rp", erp)]:
                flg = is_efisien_nilai(cval)
                if flg is not None:
                    sol_flags.append((r_i, cname, flg))

        tot_rq = sl_f["Rencana Qty"].sum(skipna=True)
        tot_aq = sl_f["Realisasi Qty"].sum(skipna=True)
        tot_rrp = sl_f["Rencana Rp"].sum(skipna=True)
        tot_arp = sl_f["Realisasi Rp"].sum(skipna=True)
        tot_sq = tot_aq - tot_rq
        tot_srp = tot_arp - tot_rrp
        tot_eq = sl_f["Eff/ineff thdp Qty"].sum(skipna=True)
        tot_erp = sl_f["Eff/ineff thdp Rp"].sum(skipna=True)

        sol_rows.append({
            "Uraian Material": "TOTAL",
            "Satuan": "Liter",
            "Rencana Qty": fmt_num_2(tot_rq),
            "Realisasi Qty": fmt_num_2(tot_aq),
            "Harsat Rencana Rp": "",
            "Harsat Realisasi Rp": "",
            "Rencana Rp": format_rupiah(tot_rrp),
            "Realisasi Rp": format_rupiah(tot_arp),
            "Selisih Qty": fmt_num_2(tot_sq),
            "Selisih Rp": format_rupiah(tot_srp),
            "Status": status_efisiensi_dari_nilai(tot_srp),
            "Eff/ineff thdp Qty": format_rupiah(tot_eq),
            "Eff/ineff thdp Rp": format_rupiah(tot_erp),
        })
        sol_types.append("total")

        df_sol_s = pd.DataFrame(sol_rows)
        sol_flg_map = {(r_i, c_n): flg for r_i, c_n, flg in sol_flags}

        def style_sol_cells(df_styler):
            out_s = pd.DataFrame("", index=df_styler.index, columns=df_styler.columns)
            for idx in df_styler.index:
                if sol_types[idx] == "total":
                    out_s.loc[idx, :] = "background-color: #DBEAFE; font-weight: 700; color: #1E3A8A"
                else:
                    for col in EVAL_BAND_COLS:
                        if col in out_s.columns and (idx, col) in sol_flg_map:
                            flg = sol_flg_map[(idx, col)]
                            out_s.loc[idx, col] = "background-color: #DCFCE7; color: #166534; font-weight: 600" if flg else "background-color: #FEE2E2; color: #991B1B; font-weight: 600"
            return out_s

        st.dataframe(df_sol_s.style.apply(style_sol_cells, axis=None), use_container_width=True, hide_index=True)

# ------------------------------------------
# TAB 6: EDIT MASTER & DATA SUMBER
# ------------------------------------------
with tab_master:
    st.subheader("📁 Edit Master & Data Sumber (Sinkron ke Google Sheets WIP)")

    with st.expander("1. Master WIP (Kontrak, WIP & Komposisi BB)", expanded=False):
        ed_m1 = st.data_editor(df_m1, num_rows="dynamic", use_container_width=True, key="ed_t6_m1_web")
        if st.button("💾 Simpan Master WIP"):
            c_m1 = normalize_master_wip(ed_m1)
            st.session_state.df_m1 = c_m1
            save_to_gsheet(c_m1, WS_MASTER_WIP, FILE_MASTER_WIP)
            st.success("✓ Master WIP tersimpan ke Google Sheets!")
            st.rerun()

    with st.expander("2. Master Alat Solar", expanded=False):
        ed_m2 = st.data_editor(df_m2, num_rows="dynamic", use_container_width=True, key="ed_t6_m2_web")
        if st.button("💾 Simpan Master Solar"):
            c_m2 = normalize_master_bb_solar(ed_m2)
            st.session_state.df_m2 = c_m2
            save_to_gsheet(c_m2, WS_MASTER_BB_SOLAR, FILE_MASTER_BB_SOLAR)
            st.success("✓ Master Solar tersimpan ke Google Sheets!")
            st.rerun()

    with st.expander("3. Stok Awal (m³)", expanded=False):
        ed_sa = st.data_editor(df_sa, num_rows="dynamic", use_container_width=True, key="ed_t6_sa_web")
        if st.button("💾 Simpan Stok Awal"):
            c_sa = normalize_stok_awal(ed_sa)
            st.session_state.df_sa = c_sa
            save_to_gsheet(c_sa, WS_STOK_AWAL, FILE_STOK_AWAL)
            st.success("✓ Stok Awal tersimpan ke Google Sheets!")
            st.rerun()

    with st.expander("4. Data Produksi (Termasuk Input Harian)", expanded=True):
        ed_pr = st.data_editor(df_pr, num_rows="dynamic", use_container_width=True, key="ed_t6_pr_web")
        if st.button("💾 Simpan Data Produksi"):
            c_pr = normalize_prod(ed_pr)
            st.session_state.df_pr = c_pr
            save_to_gsheet(c_pr, WS_PROD, FILE_PROD)
            st.success("✓ Data Produksi tersimpan ke Google Sheets!")
            st.rerun()

    with st.expander("5. Data PGI", expanded=False):
        ed_pg = st.data_editor(df_pg, num_rows="dynamic", use_container_width=True, key="ed_t6_pg_web")
        if st.button("💾 Simpan Data PGI"):
            c_pg = normalize_pgi(ed_pg)
            st.session_state.df_pg = c_pg
            save_to_gsheet(c_pg, WS_PGI, FILE_PGI)
            st.success("✓ Data PGI tersimpan ke Google Sheets!")
            st.rerun()

    with st.expander("6. Data Pemakaian BB (GI — Ringkasan Kolom Utama)", expanded=False):
        gi_view_cols = [c for c in ["Order", "Plant", "Operation description", "Material", "Material description", "Requirement date", "Quantity withdrawn (EINHEIT)", "Base Unit of Measure (=EINHEIT)", "Value Withdrawn (WAERS)"] if c in df_gi.columns]
        st.dataframe(df_gi[gi_view_cols] if gi_view_cols else df_gi, use_container_width=True, hide_index=True)

    with st.expander("7. Data Pemakaian Solar", expanded=False):
        ed_sl = st.data_editor(df_sl, num_rows="dynamic", use_container_width=True, key="ed_t6_sl_web")
        if st.button("💾 Simpan Data Solar"):
            c_sl = normalize_data_solar(ed_sl)
            st.session_state.df_sl = c_sl
            save_to_gsheet(c_sl, WS_SOLAR, FILE_SOLAR)
            st.session_state.df_harsat_solar = sync_harsat_solar_bulanan(c_sl, st.session_state.df_harsat_solar)
            save_to_gsheet(st.session_state.df_harsat_solar, WS_HARSAT_SOLAR, FILE_HARSAT_SOLAR)
            st.success("✓ Data Solar tersimpan ke Google Sheets!")
            st.rerun()
