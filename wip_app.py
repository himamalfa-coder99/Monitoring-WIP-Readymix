import io
import os
import pickle
from datetime import date, datetime

import gspread
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials

# ==============================================================================
# 1. KONFIGURASI HALAMAN & PASSWORD
# ==============================================================================
st.set_page_config(
    page_title="Monitoring Saldo WIP Readymix",
    page_icon="📊",
    layout="wide",
)

APP_PASSWORD = str(st.secrets.get("APP_PASSWORD", "13102026")) if hasattr(st, "secrets") else "13102026"

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    st.title("🔒 Login — Monitoring Saldo WIP Readymix")
    with st.form("login_form_wip"):
        pwd_input = st.text_input("Masukkan Password Akses", type="password")
        submitted = st.form_submit_button("Masuk")
        if submitted:
            if pwd_input == APP_PASSWORD:
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("Password salah. Silakan coba lagi.")
    st.stop()


# ==============================================================================
# 2. KONSTANTA PENYIMPANAN LOKAL & GOOGLE SHEETS
# ==============================================================================
DATA_DIR = "saved_data_wip"
os.makedirs(DATA_DIR, exist_ok=True)

FILE_STOK_AWAL = os.path.join(DATA_DIR, "wip_stok_awal.pkl")
FILE_PROD = os.path.join(DATA_DIR, "wip_prod.pkl")
FILE_PGI = os.path.join(DATA_DIR, "wip_pgi.pkl")

WS_MASTER_WIP = "Master WIP"
WS_DATA_PROD = "Data Produksi"
WS_DATA_PGI = "Data PGI"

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
    return s


def parse_num_series(series):
    s = (
        series.astype(str)
        .str.replace("\u00a0", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.replace(",", ".", regex=False)
        .str.strip()
    )
    return pd.to_numeric(s, errors="coerce").fillna(0.0)


def parse_date_series(series):
    return pd.to_datetime(series, format="mixed", dayfirst=True, errors="coerce").dt.date


def save_pkl(df, path):
    try:
        with open(path, "wb") as f:
            pickle.dump(df, f)
    except Exception as e:
        st.warning(f"Gagal menyimpan cache lokal ({path}): {e}")


def load_pkl(path, default_df=None):
    if os.path.exists(path):
        try:
            with open(path, "rb") as f:
                return pickle.load(f)
        except Exception:
            pass
    return default_df.copy() if default_df is not None else pd.DataFrame()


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


def load_wip_sheet(ws_name, fallback_pkl, default_df=None):
    if has_gsheets_config():
        try:
            sh = get_gsheet_client().open_by_key(st.secrets["SPREADSHEET_ID"])
            ws = sh.worksheet(ws_name)
            values = ws.get_all_values()
            if values and len(values) > 1:
                headers = [str(h).strip() for h in values[0]]
                rows = values[1:]
                norm_rows = [
                    r + [""] * (len(headers) - len(r)) if len(r) < len(headers) else r[: len(headers)]
                    for r in rows
                ]
                df = pd.DataFrame(norm_rows, columns=headers)
                df = df[
                    ~df.apply(lambda row: all(str(x).strip() == "" for x in row), axis=1)
                ].reset_index(drop=True)
                if not df.empty:
                    save_pkl(df, fallback_pkl)
                    return df
        except Exception as e:
            st.warning(f"Gagal baca tab '{ws_name}' dari Google Sheets (pakai cache lokal): {e}")
    return load_pkl(fallback_pkl, default_df)


def save_wip_sheet(df, ws_name, fallback_pkl):
    save_pkl(df, fallback_pkl)
    if has_gsheets_config():
        try:
            sh = get_gsheet_client().open_by_key(st.secrets["SPREADSHEET_ID"])
            ws = sh.worksheet(ws_name)
            d_out = df.copy()
            for c in d_out.columns:
                if pd.api.types.is_datetime64_any_dtype(d_out[c]):
                    d_out[c] = d_out[c].dt.strftime("%Y-%m-%d")
                else:
                    d_out[c] = d_out[c].apply(
                        lambda v: v.isoformat()
                        if hasattr(v, "isoformat")
                        else ("" if pd.isna(v) else v)
                    )
            ws.clear()
            rows = [list(d_out.columns)] + d_out.values.tolist()
            ws.update(rows)
        except Exception as e:
            st.error(f"Gagal simpan ke tab '{ws_name}' di Google Sheets: {e}")


# ==============================================================================
# 3. HELPER NORMALISASI & MASTER DATA
# ==============================================================================
DEFAULT_MASTER = pd.DataFrame(
    columns=[
        "INT Proyek",
        "Nama Proyek",
        "Kode Sales Order",
        "Kode Material",
        "Material description",
        "Stok Awal (m³)",
        "Key_SO_MAT",
    ]
)


def normalize_master_df(df):
    if df is None or df.empty:
        return DEFAULT_MASTER.copy()
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]

    rename_map = {}
    for c in d.columns:
        cl = c.lower()
        if cl in {"int proyek", "proyek", "kode proyek"}:
            rename_map[c] = "INT Proyek"
        elif cl in {"nama proyek", "project name", "deskripsi proyek"}:
            rename_map[c] = "Nama Proyek"
        elif cl in {"kode sales order", "sales order", "so", "kd so"}:
            rename_map[c] = "Kode Sales Order"
        elif cl in {"kode material", "material", "kd material"}:
            rename_map[c] = "Kode Material"
        elif cl in {"material description", "nama material", "deskripsi material", "mutu produk"}:
            rename_map[c] = "Material description"
        elif cl in {"stok awal (m³)", "stok awal", "saldo awal", "awal"}:
            rename_map[c] = "Stok Awal (m³)"
    d = d.rename(columns=rename_map)

    for req in ["INT Proyek", "Nama Proyek", "Kode Sales Order", "Kode Material", "Material description"]:
        if req not in d.columns:
            d[req] = ""
        d[req] = d[req].astype(str).str.strip()

    d["Kode Sales Order"] = d["Kode Sales Order"].apply(clean_code)
    d["Kode Material"] = d["Kode Material"].apply(clean_code)

    if "Stok Awal (m³)" not in d.columns:
        d["Stok Awal (m³)"] = 0.0
    else:
        d["Stok Awal (m³)"] = parse_num_series(d["Stok Awal (m³)"])

    d["Key_SO_MAT"] = d["Kode Sales Order"] + "_" + d["Kode Material"]
    d = d[d["Key_SO_MAT"] != "_"].drop_duplicates(subset=["Key_SO_MAT"], keep="last").reset_index(drop=True)
    return d


def detect_col(df, candidates):
    if df is None or df.empty:
        return None
    cols_lower = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in cols_lower:
            return cols_lower[cand.lower()]
    for cand in candidates:
        for cl, orig in cols_lower.items():
            if cand.lower() in cl:
                return orig
    return None


def normalize_tx_df(df, tx_type="prod"):
    if df is None or df.empty:
        return pd.DataFrame(
            columns=[
                "Tanggal",
                "INT Proyek",
                "Nama Proyek",
                "Kode Sales Order",
                "Kode Material",
                "Material description",
                "Volume (m³)",
            ]
        )
    d = df.copy()
    d.columns = [str(c).strip() for c in d.columns]

    c_tgl = detect_col(d, ["Confirmed finish date", "Posting Date", "Tanggal", "Tgl", "Date"])
    c_so = detect_col(d, ["Sales Order", "Kode Sales Order", "SO"])
    c_mat = detect_col(d, ["Material", "Kode Material"])
    c_desc = detect_col(d, ["Material description", "Nama Material", "Deskripsi"])
    c_qty = detect_col(
        d,
        [
            "Confirmed Yield Quantity (GMEIN)",
            "Quantity",
            "Qty",
            "Volume (m³)",
            "Volume",
            "Jumlah",
        ],
    )
    c_proj = detect_col(d, ["INT Proyek", "Proyek"])
    c_nproj = detect_col(d, ["Nama Proyek"])

    out = pd.DataFrame(index=d.index)
    out["Tanggal"] = parse_date_series(d[c_tgl]) if c_tgl else pd.NaT
    out["INT Proyek"] = d[c_proj].astype(str).str.strip() if c_proj else ""
    out["Nama Proyek"] = d[c_nproj].astype(str).str.strip() if c_nproj else ""
    out["Kode Sales Order"] = d[c_so].apply(clean_code) if c_so else ""
    out["Kode Material"] = d[c_mat].apply(clean_code) if c_mat else ""
    out["Material description"] = d[c_desc].astype(str).str.strip() if c_desc else ""
    vol = parse_num_series(d[c_qty]) if c_qty else pd.Series(0.0, index=d.index)

    if tx_type == "pgi":
        # PGI di laporan sering bernilai negatif (keluar); jadikan positif untuk rumus Saldo = Awal + Prod - PGI
        vol = vol.abs()

    out["Volume (m³)"] = vol
    out = out[(out["Kode Sales Order"] != "") | (out["Kode Material"] != "") | (out["Volume (m³)"] != 0)].reset_index(drop=True)
    return out


def to_excel_bytes(sheets_dict):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet_name, df_s in sheets_dict.items():
            safe_name = str(sheet_name)[:31]
            df_s.to_excel(writer, index=False, sheet_name=safe_name)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# 4. INISIALISASI SESSION STATE DARI GOOGLE SHEETS / CACHE LOKAL
# ==============================================================================
if "wip_master" not in st.session_state:
    raw_m = load_wip_sheet(WS_MASTER_WIP, FILE_STOK_AWAL, DEFAULT_MASTER)
    st.session_state.wip_master = normalize_master_df(raw_m)

if "wip_prod" not in st.session_state:
    raw_p = load_wip_sheet(WS_DATA_PROD, FILE_PROD)
    st.session_state.wip_prod = normalize_tx_df(raw_p, tx_type="prod")

if "wip_pgi" not in st.session_state:
    raw_g = load_wip_sheet(WS_DATA_PGI, FILE_PGI)
    st.session_state.wip_pgi = normalize_tx_df(raw_g, tx_type="pgi")


# ==============================================================================
# 5. SIDEBAR: UPLOAD EXCEL & INPUT MANUAL CEPAT
# ==============================================================================
with st.sidebar:
    st.header("⚙️ Sumber & Input Data WIP")
    if has_gsheets_config():
        st.success("Terhubung ke Google Sheets (Persisten)")
    else:
        st.info("Mode Lokal / Cache (.pkl)")

    with st.expander("📤 Upload Berkas Excel WIP (Opsional)", expanded=False):
        up_master = st.file_uploader("1. Master Data / Stok Awal (.xlsx)", type=["xlsx"], key="up_m_wip")
        up_prod = st.file_uploader("2. Data Produksi Cut Off (.xlsx)", type=["xlsx"], key="up_p_wip")
        up_pgi = st.file_uploader("3. Data PGI / Penjualan Cut Off (.xlsx)", type=["xlsx"], key="up_g_wip")

        if st.button("Terapkan & Simpan ke Google Sheets", use_container_width=True):
            if up_master is not None:
                m_new = normalize_master_df(pd.read_excel(up_master))
                st.session_state.wip_master = m_new
                save_wip_sheet(m_new, WS_MASTER_WIP, FILE_STOK_AWAL)
            if up_prod is not None:
                p_new = normalize_tx_df(pd.read_excel(up_prod), tx_type="prod")
                st.session_state.wip_prod = p_new
                save_wip_sheet(p_new, WS_DATA_PROD, FILE_PROD)
            if up_pgi is not None:
                g_new = normalize_tx_df(pd.read_excel(up_pgi), tx_type="pgi")
                st.session_state.wip_pgi = g_new
                save_wip_sheet(g_new, WS_DATA_PGI, FILE_PGI)
            st.success("Data Excel diterapkan & disimpan!")
            st.rerun()

    st.markdown("---")
    st.subheader("➕ Input Manual Cepat")
    jenis_input = st.radio("Jenis Transaksi:", ["Produksi", "PGI / Penjualan"], horizontal=True)

    master_df = st.session_state.wip_master
    item_options = []
    item_lookup = {}
    for _, r in master_df.iterrows():
        label = f"[{r['INT Proyek']}] {r['Material description']} (SO: {r['Kode Sales Order']} | Mat: {r['Kode Material']})"
        item_options.append(label)
        item_lookup[label] = r

    with st.form("quick_tx_form"):
        if item_options:
            sel_item = st.selectbox("Pilih Item / SO / Material", item_options)
            ref_row = item_lookup[sel_item]
            def_proj = ref_row["INT Proyek"]
            def_nproj = ref_row["Nama Proyek"]
            def_so = ref_row["Kode Sales Order"]
            def_mat = ref_row["Kode Material"]
            def_desc = ref_row["Material description"]
        else:
            def_proj = st.text_input("INT Proyek", value="")
            def_nproj = ""
            def_so = st.text_input("Kode Sales Order", value="")
            def_mat = st.text_input("Kode Material", value="")
            def_desc = st.text_input("Material description", value="")

        tgl_inp = st.date_input("Tanggal Transaksi", value=date.today())
        vol_inp = st.number_input("Volume (m³)", min_value=0.0, value=0.0, step=0.5, format="%.2f")
        btn_add_tx = st.form_submit_button("💾 Simpan Transaksi", use_container_width=True)

        if btn_add_tx and vol_inp > 0:
            new_row = pd.DataFrame(
                [
                    {
                        "Tanggal": tgl_inp,
                        "INT Proyek": def_proj,
                        "Nama Proyek": def_nproj,
                        "Kode Sales Order": clean_code(def_so),
                        "Kode Material": clean_code(def_mat),
                        "Material description": def_desc,
                        "Volume (m³)": float(vol_inp),
                    }
                ]
            )
            if jenis_input == "Produksi":
                updated_p = pd.concat([st.session_state.wip_prod, new_row], ignore_index=True)
                st.session_state.wip_prod = updated_p
                save_wip_sheet(updated_p, WS_DATA_PROD, FILE_PROD)
            else:
                updated_g = pd.concat([st.session_state.wip_pgi, new_row], ignore_index=True)
                st.session_state.wip_pgi = updated_g
                save_wip_sheet(updated_g, WS_DATA_PGI, FILE_PGI)
            st.success(f"✓ {jenis_input} ({vol_inp:.2f} m³) tersimpan!")
            st.rerun()

    st.markdown("---")
    if st.button("🔓 Logout", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()


# ==============================================================================
# 6. PENGOLAHAN DATA WIP (SALDO = STOK AWAL + PRODUKSI - PGI)
# ==============================================================================
df_m = normalize_master_df(st.session_state.wip_master)
df_p = normalize_tx_df(st.session_state.wip_prod, tx_type="prod")
df_g = normalize_tx_df(st.session_state.wip_pgi, tx_type="pgi")

# Lengkapi info proyek & key pada transaksi
for df_tx in (df_p, df_g):
    if not df_tx.empty:
        df_tx["Key_SO_MAT"] = df_tx["Kode Sales Order"] + "_" + df_tx["Kode Material"]
        m_map_proj = dict(zip(df_m["Key_SO_MAT"], df_m["INT Proyek"]))
        m_map_nproj = dict(zip(df_m["Key_SO_MAT"], df_m["Nama Proyek"]))
        m_map_desc = dict(zip(df_m["Key_SO_MAT"], df_m["Material description"]))
        df_tx["INT Proyek"] = np.where(
            df_tx["INT Proyek"].astype(str).str.strip() != "",
            df_tx["INT Proyek"],
            df_tx["Key_SO_MAT"].map(m_map_proj).fillna(""),
        )
        df_tx["Nama Proyek"] = np.where(
            df_tx["Nama Proyek"].astype(str).str.strip() != "",
            df_tx["Nama Proyek"],
            df_tx["Key_SO_MAT"].map(m_map_nproj).fillna(""),
        )
        df_tx["Material description"] = np.where(
            df_tx["Material description"].astype(str).str.strip() != "",
            df_tx["Material description"],
            df_tx["Key_SO_MAT"].map(m_map_desc).fillna(""),
        )

# Kumpulkan daftar periode (YYYY-MM) & proyek
all_periods = sorted(
    set(
        [d.strftime("%Y-%m") for d in df_p["Tanggal"].dropna() if hasattr(d, "strftime")]
        + [d.strftime("%Y-%m") for d in df_g["Tanggal"].dropna() if hasattr(d, "strftime")]
    )
)
all_projects = sorted(
    set(
        [p for p in df_m["INT Proyek"].dropna().astype(str).str.strip() if p]
        + [p for p in df_p["INT Proyek"].dropna().astype(str).str.strip() if p]
        + [p for p in df_g["INT Proyek"].dropna().astype(str).str.strip() if p]
    )
)

st.title("📊 Monitoring Saldo WIP & Produksi Readymix")

f_col1, f_col2 = st.columns([2, 3])
with f_col1:
    sel_periods = st.multiselect(
        "🗓️ Filter Periode (Bulan):",
        options=all_periods,
        default=all_periods,
        key="global_period_filter",
    )
with f_col2:
    sel_projects = st.multiselect(
        "🏗️ Filter Proyek (INT Proyek):",
        options=all_projects,
        default=all_projects,
        key="global_project_filter",
    )

active_periods = sel_periods if sel_periods else all_periods
active_projects = sel_projects if sel_projects else all_projects

p_filt = df_p.copy()
g_filt = df_g.copy()

if not p_filt.empty:
    if active_periods:
        p_per = p_filt["Tanggal"].apply(lambda d: d.strftime("%Y-%m") if hasattr(d, "strftime") else "")
        p_filt = p_filt[p_per.isin(active_periods)]
    if active_projects:
        p_filt = p_filt[p_filt["INT Proyek"].isin(active_projects)]

if not g_filt.empty:
    if active_periods:
        g_per = g_filt["Tanggal"].apply(lambda d: d.strftime("%Y-%m") if hasattr(d, "strftime") else "")
        g_filt = g_filt[g_per.isin(active_periods)]
    if active_projects:
        g_filt = g_filt[g_filt["INT Proyek"].isin(active_projects)]

m_filt = df_m.copy()
if not m_filt.empty and active_projects:
    m_filt = m_filt[m_filt["INT Proyek"].isin(active_projects)]

# Agregasi per Key_SO_MAT
prod_agg = p_filt.groupby("Key_SO_MAT", as_index=False)["Volume (m³)"].sum().rename(columns={"Volume (m³)": "Produksi (m³)"}) if not p_filt.empty else pd.DataFrame(columns=["Key_SO_MAT", "Produksi (m³)"])
pgi_agg = g_filt.groupby("Key_SO_MAT", as_index=False)["Volume (m³)"].sum().rename(columns={"Volume (m³)": "PGI (m³)"}) if not g_filt.empty else pd.DataFrame(columns=["Key_SO_MAT", "PGI (m³)"])

all_keys = sorted(
    set(m_filt["Key_SO_MAT"].tolist() if not m_filt.empty else [])
    | set(prod_agg["Key_SO_MAT"].tolist() if not prod_agg.empty else [])
    | set(pgi_agg["Key_SO_MAT"].tolist() if not pgi_agg.empty else [])
)
all_keys = [k for k in all_keys if k and k != "_"]

base_info = {}
for _, r in df_m.iterrows():
    base_info[r["Key_SO_MAT"]] = {
        "INT Proyek": r["INT Proyek"],
        "Nama Proyek": r["Nama Proyek"],
        "Kode Sales Order": r["Kode Sales Order"],
        "Kode Material": r["Kode Material"],
        "Material description": r["Material description"],
        "Stok Awal (m³)": float(r["Stok Awal (m³)"]),
    }

prod_map = dict(zip(prod_agg["Key_SO_MAT"], prod_agg["Produksi (m³)"]))
pgi_map = dict(zip(pgi_agg["Key_SO_MAT"], pgi_agg["PGI (m³)"]))

summary_rows = []
for k in all_keys:
    info = base_info.get(k, {})
    so_val, mat_val = (k.split("_", 1) + [""])[:2] if "_" in k else (k, "")
    proj_val = info.get("INT Proyek", "")
    if active_projects and proj_val and proj_val not in active_projects:
        continue
    awal_val = float(info.get("Stok Awal (m³)", 0.0))
    pr_val = float(prod_map.get(k, 0.0))
    pg_val = float(pgi_map.get(k, 0.0))
    saldo_val = awal_val + pr_val - pg_val
    summary_rows.append(
        {
            "INT Proyek": proj_val,
            "Nama Proyek": info.get("Nama Proyek", ""),
            "Kode Sales Order": info.get("Kode Sales Order") or so_val,
            "Kode Material": info.get("Kode Material") or mat_val,
            "Material description": info.get("Material description", ""),
            "Stok Awal (m³)": awal_val,
            "Produksi (m³)": pr_val,
            "PGI (m³)": pg_val,
            "Saldo WIP (m³)": saldo_val,
        }
    )

df_wip = pd.DataFrame(summary_rows)
if df_wip.empty:
    df_wip = pd.DataFrame(
        columns=[
            "INT Proyek",
            "Nama Proyek",
            "Kode Sales Order",
            "Kode Material",
            "Material description",
            "Stok Awal (m³)",
            "Produksi (m³)",
            "PGI (m³)",
            "Saldo WIP (m³)",
        ]
    )


# ==============================================================================
# 7. TABS UTAMA (1. SISA SALDO WIP | 2. SALDO WIP BULANAN | 3. EDIT DATA)
# ==============================================================================
tab1, tab2, tab3 = st.tabs(
    ["📊 1. Sisa Saldo WIP", "📅 2. Saldo WIP Bulanan", "✏️ 3. Edit Stok Awal & Data"]
)

with tab1:
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Stok Awal (m³)", f"{df_wip['Stok Awal (m³)'].sum():,.2f}")
    k2.metric("Produksi (m³)", f"{df_wip['Produksi (m³)'].sum():,.2f}")
    k3.metric("PGI / Penjualan (m³)", f"{df_wip['PGI (m³)'].sum():,.2f}")
    k4.metric("Saldo WIP Akhir (m³)", f"{df_wip['Saldo WIP (m³)'].sum():,.2f}")

    st.subheader("Rekap Sisa Saldo WIP per Item")
    all_t1_cols = list(df_wip.columns)
    default_hide_t1 = {"Nama Proyek"}
    c_left, c_right = st.columns([5, 1])
    with c_right:
        with st.popover("👁️ Atur Kolom", use_container_width=True):
            vis_t1 = [
                c
                for c in all_t1_cols
                if st.checkbox(c, value=(c not in default_hide_t1), key=f"t1_col_{c}")
            ]
    if not vis_t1:
        vis_t1 = all_t1_cols

    st.dataframe(df_wip[vis_t1], use_container_width=True, hide_index=True)

    st.download_button(
        label="📥 Unduh Rekap Saldo WIP (Excel)",
        data=to_excel_bytes(
            {
                "Saldo WIP": df_wip,
                "Master WIP": df_m,
                "Data Produksi": df_p,
                "Data PGI": df_g,
            }
        ),
        file_name=f"Monitoring_Saldo_WIP_{date.today()}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

with tab2:
    st.subheader("Rekap Bulanan Produksi, PGI & Pergerakan")
    p_m = p_filt.copy()
    g_m = g_filt.copy()
    p_m["Periode"] = p_m["Tanggal"].apply(lambda d: d.strftime("%Y-%m") if hasattr(d, "strftime") else "") if not p_m.empty else pd.Series(dtype=str)
    g_m["Periode"] = g_m["Tanggal"].apply(lambda d: d.strftime("%Y-%m") if hasattr(d, "strftime") else "") if not g_m.empty else pd.Series(dtype=str)

    s_prod = p_m.groupby("Periode", as_index=False)["Volume (m³)"].sum().rename(columns={"Volume (m³)": "Produksi (m³)"}) if not p_m.empty else pd.DataFrame(columns=["Periode", "Produksi (m³)"])
    s_pgi = g_m.groupby("Periode", as_index=False)["Volume (m³)"].sum().rename(columns={"Volume (m³)": "PGI (m³)"}) if not g_m.empty else pd.DataFrame(columns=["Periode", "PGI (m³)"])

    df_bulanan = pd.merge(s_prod, s_pgi, on="Periode", how="outer").fillna(0.0)
    if not df_bulanan.empty:
        df_bulanan = df_bulanan[df_bulanan["Periode"] != ""].sort_values("Periode").reset_index(drop=True)
        df_bulanan["Neto (Prod - PGI)"] = df_bulanan["Produksi (m³)"] - df_bulanan["PGI (m³)"]

    st.dataframe(df_bulanan, use_container_width=True, hide_index=True)

    if not df_bulanan.empty:
        fig, ax = plt.subplots(figsize=(8, 3.2))
        x = np.arange(len(df_bulanan["Periode"]))
        w = 0.38
        ax.bar(x - w / 2, df_bulanan["Produksi (m³)"], width=w, label="Produksi (m³)")
        ax.bar(x + w / 2, df_bulanan["PGI (m³)"], width=w, label="PGI (m³)")
        ax.set_xticks(x)
        ax.set_xticklabels(df_bulanan["Periode"])
        ax.set_ylabel("Volume (m³)")
        ax.legend()
        ax.grid(axis="y", linestyle="--", alpha=0.4)
        fig.tight_layout()
        st.pyplot(fig)

with tab3:
    # --- 1. Master / Stok Awal Produk (Expander Tanda Panah) ---
    with st.expander("✏️ Edit Master & Stok Awal Produk (m³)", expanded=False):
        ed_sa = st.data_editor(
            df_m,
            num_rows="dynamic",
            use_container_width=True,
            key="wip_ed_sa",
        )
        if st.button("💾 Simpan Master & Stok Awal"):
            ed_sa_clean = normalize_master_df(ed_sa)
            st.session_state.wip_master = ed_sa_clean
            save_wip_sheet(ed_sa_clean, WS_MASTER_WIP, FILE_STOK_AWAL)
            st.success("✓ Master & Stok Awal tersimpan ke Google Sheets!")
            st.rerun()

    st.markdown("---")

    # --- 2. Tabel Data Produksi (Expander Tanda Panah) ---
    with st.expander("📋 Data Produksi (Cut Off + Input Manual)", expanded=True):
        if not df_p.empty:
            p_cols_cand = [
                c
                for c in [
                    "Tanggal",
                    "INT Proyek",
                    "Nama Proyek",
                    "Kode Sales Order",
                    "Kode Material",
                    "Material description",
                    "Volume (m³)",
                ]
                if c in df_p.columns
            ]
            fp_col, cp_col = st.columns([4, 1])
            with fp_col:
                sel_proj_p = st.multiselect(
                    "🔍 Filter Proyek (Data Produksi):",
                    options=all_projects,
                    default=all_projects,
                    key="t3_proj_prod",
                )
            with cp_col:
                st.write("")
                with st.popover("👁️ Atur Kolom", use_container_width=True):
                    vis_cols_p = [
                        c
                        for c in p_cols_cand
                        if st.checkbox(c, value=(c != "Nama Proyek"), key=f"t3_p_col_{c}")
                    ]
            if not vis_cols_p:
                vis_cols_p = p_cols_cand
            active_p_proj = sel_proj_p if sel_proj_p else all_projects

            mask_p = df_p["INT Proyek"].isin(active_p_proj)
            df_p_view = df_p[mask_p][vis_cols_p].copy()

            ed_p = st.data_editor(
                df_p_view,
                num_rows="dynamic",
                use_container_width=True,
                key="wip_ed_prod",
            )
            if st.button("💾 Simpan Perubahan Produksi"):
                full_p = df_p.copy().reset_index(drop=True)
                orig_idx_p = df_p_view.index.tolist()
                ed_p_norm = ed_p.copy()
                if "Tanggal" in ed_p_norm.columns:
                    ed_p_norm["Tanggal"] = parse_date_series(ed_p_norm["Tanggal"])
                if "Volume (m³)" in ed_p_norm.columns:
                    ed_p_norm["Volume (m³)"] = parse_num_series(ed_p_norm["Volume (m³)"])

                for pos, idx_o in enumerate(orig_idx_p):
                    if pos < len(ed_p_norm) and idx_o in full_p.index:
                        for cname in ed_p_norm.columns:
                            if cname in full_p.columns:
                                full_p.at[idx_o, cname] = ed_p_norm.iloc[pos][cname]

                if len(ed_p_norm) > len(orig_idx_p):
                    extra_p = normalize_tx_df(ed_p_norm.iloc[len(orig_idx_p) :], tx_type="prod")
                    full_p = pd.concat([full_p, extra_p], ignore_index=True)
                elif len(ed_p_norm) < len(orig_idx_p):
                    full_p = full_p.drop(index=orig_idx_p[len(ed_p_norm) :]).reset_index(drop=True)

                full_p = normalize_tx_df(full_p, tx_type="prod")
                st.session_state.wip_prod = full_p
                save_wip_sheet(full_p, WS_DATA_PROD, FILE_PROD)
                st.success("✓ Data Produksi tersimpan ke Google Sheets!")
                st.rerun()
        else:
            st.info("Belum ada data produksi.")

    st.markdown("---")

    # --- 3. Tabel Data PGI / Penjualan (Expander Tanda Panah) ---
    with st.expander("🚚 Data PGI / Penjualan (Cut Off + Input Manual)", expanded=True):
        if not df_g.empty:
            g_cols_cand = [
                c
                for c in [
                    "Tanggal",
                    "INT Proyek",
                    "Nama Proyek",
                    "Kode Sales Order",
                    "Kode Material",
                    "Material description",
                    "Volume (m³)",
                ]
                if c in df_g.columns
            ]
            fg_col, cg_col = st.columns([4, 1])
            with fg_col:
                sel_proj_g = st.multiselect(
                    "🔍 Filter Proyek (Data PGI):",
                    options=all_projects,
                    default=all_projects,
                    key="t3_proj_pgi",
                )
            with cg_col:
                st.write("")
                with st.popover("👁️ Atur Kolom", use_container_width=True):
                    vis_cols_g = [
                        c
                        for c in g_cols_cand
                        if st.checkbox(c, value=(c != "Nama Proyek"), key=f"t3_g_col_{c}")
                    ]
            if not vis_cols_g:
                vis_cols_g = g_cols_cand
            active_g_proj = sel_proj_g if sel_proj_g else all_projects

            mask_g = df_g["INT Proyek"].isin(active_g_proj)
            df_g_view = df_g[mask_g][vis_cols_g].copy()

            ed_g = st.data_editor(
                df_g_view,
                num_rows="dynamic",
                use_container_width=True,
                key="wip_ed_pgi",
            )
            if st.button("💾 Simpan Perubahan PGI"):
                full_g = df_g.copy().reset_index(drop=True)
                orig_idx_g = df_g_view.index.tolist()
                ed_g_norm = ed_g.copy()
                if "Tanggal" in ed_g_norm.columns:
                    ed_g_norm["Tanggal"] = parse_date_series(ed_g_norm["Tanggal"])
                if "Volume (m³)" in ed_g_norm.columns:
                    ed_g_norm["Volume (m³)"] = parse_num_series(ed_g_norm["Volume (m³)"])

                for pos, idx_o in enumerate(orig_idx_g):
                    if pos < len(ed_g_norm) and idx_o in full_g.index:
                        for cname in ed_g_norm.columns:
                            if cname in full_g.columns:
                                full_g.at[idx_o, cname] = ed_g_norm.iloc[pos][cname]

                if len(ed_g_norm) > len(orig_idx_g):
                    extra_g = normalize_tx_df(ed_g_norm.iloc[len(orig_idx_g) :], tx_type="pgi")
                    full_g = pd.concat([full_g, extra_g], ignore_index=True)
                elif len(ed_g_norm) < len(orig_idx_g):
                    full_g = full_g.drop(index=orig_idx_g[len(ed_g_norm) :]).reset_index(drop=True)

                full_g = normalize_tx_df(full_g, tx_type="pgi")
                st.session_state.wip_pgi = full_g
                save_wip_sheet(full_g, WS_DATA_PGI, FILE_PGI)
                st.success("✓ Data PGI tersimpan ke Google Sheets!")
                st.rerun()
        else:
            st.info("Belum ada data PGI.")
