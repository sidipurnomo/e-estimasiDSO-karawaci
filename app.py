from __future__ import annotations

import datetime as dt
import io
import os
import re
import urllib.parse
from typing import Dict, List, Optional, Tuple

import pandas as pd
import requests
import streamlit as st

# ==============================================================================
# KONFIGURASI DATABASE (SAMA PERSIS DENGAN APK "Si Boka_1.0.apk")
# ==============================================================================
SPREADSHEET_ID = "1D3IpvDjzjV2nEvhSrtlLiyyL3GghpL7U1wMVu1zwnHk"
APPS_SCRIPT_URL = (
    "https://script.google.com/macros/s/"
    "AKfycbxD3Z9vXZ4Q5OnqYRbj5v0pyY8tcvDoaVUqvq6UU4KPCrLfxn_VfTAzvZecPSJD9qmXBg/exec"
)

SHEET_TIPE = "tipe_kendaraan"   # Sheet 1
SHEET_HARGA = "harga_jasa"      # Sheet 2
SHEET_INFO = "informasi"        # Sheet 3
SHEET_PENGGUNA = "pengguna"     # Sheet 4 (juga dipakai sebagai info_pengguna)
SHEET_UPLOAD = "pemeriksaan"    # Sheet 6

ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")

# 16 Panel Body sesuai urutan & nama aset di APK Si Boka
PANELS: List[Dict[str, str]] = [
    {
        "key": "kap_mesin",
        "label": "KAP MESIN",
        "display": "Kap Mesin",
        "ok_img": "001_kap_mesin_ok-removebg-preview.png",
        "ng_img": "002_kap_mesin_not_ok-removebg-preview.png",
    },
    {
        "key": "bumper_fr",
        "label": "BUMPER DEPAN",
        "display": "Bumper",
        "ok_img": "003_bumper_ok-removebg-preview.png",
        "ng_img": "004_bumper_not_ok-removebg-preview.png",
    },
    {
        "key": "fender_lh",
        "label": "FENDER KIRI",
        "display": "Fender Kiri",
        "ok_img": "005_fender_ok-removebg-preview.png",
        "ng_img": "006_fender_lh_not_ok-removebg-preview.png",
    },
    {
        "key": "pintu_fr_lh",
        "label": "PINTU DEPAN KIRI",
        "display": "Pintu Depan Kiri",
        "ok_img": "007_pintu_depan_lh_ok-removebg-preview.png",
        "ng_img": "008_pintu_depan_lh_not_ok-removebg-preview.png",
    },
    {
        "key": "pintu_rr_lh",
        "label": "PINTU BELAKANG KIRI",
        "display": "Pintu Belakang Kiri",
        "ok_img": "009_pintu_belakang_lh_ok-removebg-preview.png",
        "ng_img": "010_pintu_belakang_lh_not_ok-removebg-preview.png",
    },
    {
        "key": "triplang_lh",
        "label": "TRIPLANG KIRI",
        "display": "Triplang Kiri",
        "ok_img": "011_triplang_lh_ok-removebg-preview.png",
        "ng_img": "012_triplang_lh_not_ok_-removebg-preview.png",
    },
    {
        "key": "quarter_panel_lh",
        "label": "QUARTER KIRI",
        "display": "Quarter Kiri",
        "ok_img": "013_quarter_lh_ok-removebg-preview.png",
        "ng_img": "014_quarter_lh_not_ok-removebg-preview.png",
    },
    {
        "key": "backdoor",
        "label": "PINTU BAGASI",
        "display": "Pintu Bagasi",
        "ok_img": "015_pintu_bagasi_ok-removebg-preview.png",
        "ng_img": "016_pintu_bagasi_not_ok-removebg-preview.png",
    },
    {
        "key": "bumper_rr",
        "label": "BUMPER BELAKANG",
        "display": "Bumper Belakang",
        "ok_img": "017_bumper_belakan_ok-removebg-preview.png",
        "ng_img": "018_bumper_belakang_not_ok-removebg-preview.png",
    },
    {
        "key": "quarter_panel_rh",
        "label": "QUARTER KANAN",
        "display": "Quarter Kanan",
        "ok_img": "019_quarter_rh_ok-removebg-preview.png",
        "ng_img": "020_quarter_rh_not_ok-removebg-preview.png",
    },
    {
        "key": "triplang_rh",
        "label": "TRIPLANG KANAN",
        "display": "Triplang Kanan",
        "ok_img": "021_triplang_rh_ok-removebg-preview.png",
        "ng_img": "022_triplang_rh_not_ok-removebg-preview.png",
    },
    {
        "key": "pintu_rr_rh",
        "label": "PINTU BELAKANG KANAN",
        "display": "Pintu Belakang Kanan",
        "ok_img": "023_pintu_belakang_rh_ok-removebg-preview.png",
        "ng_img": "024_pintu_belakang_rh_not_ok-removebg-preview.png",
    },
    {
        "key": "pintu_fr_rh",
        "label": "PINTU DEPAN KANAN",
        "display": "Pintu Depan Kanan",
        "ok_img": "025_pintu_depan_rh_ok-removebg-preview.png",
        "ng_img": "026_pintu_depan_rh_not_ok-removebg-preview.png",
    },
    {
        "key": "fender_rh",
        "label": "FENDER KANAN",
        "display": "Fender Kanan",
        "ok_img": "027_fender_rh_ok-removebg-preview.png",
        "ng_img": "028_fender_rh_not_ok-removebg-preview.png",
    },
    {
        "key": "roof",
        "label": "ROOF",
        "display": "Roof",
        "ok_img": "029_roof_ok-removebg-preview.png",
        "ng_img": "030_roof_not_ok-removebg-preview.png",
    },
    {
        "key": "side_roof",
        "label": "SIDE ROOF",
        "display": "Side Roof",
        "ok_img": "031_side_roof_ok-removebg-preview.png",
        "ng_img": "032_side_roof_not_ok-removebg-preview.png",
    },
]

# ==============================================================================
# HELPER: KONEKSI GOOGLE SPREADSHEET & APPS SCRIPT
# ==============================================================================
def gviz_csv_url(sheet_name: str, query: Optional[str] = None) -> str:
    base = (
        f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}"
        f"/gviz/tq?tqx=out:csv&sheet={urllib.parse.quote(sheet_name)}"
    )
    if query:
        base += f"&tq={urllib.parse.quote(query)}"
    return base


def encode_spreadsheet_value(val: str) -> str:
    """Encoding khusus seperti Spreadsheet_Extension di APK Kodular."""
    text = str(val)
    replacements = [
        ("&", "and**"),
        ("+", "plus**"),
        ("=", "equal**"),
        ("#", "hastag**"),
        ("%", "percent**"),
    ]
    for old, new in replacements:
        text = text.replace(old, new)
    return text


def format_rp(amount: float) -> str:
    return f"Rp. {int(round(amount)):,}".replace(",", ".")


def parse_number(val: object) -> float:
    if val is None:
        return 0.0
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return 0.0
    # Hapus simbol mata uang & pemisah ribuan umum
    s = re.sub(r"[^\d.,-]", "", s)
    if not s:
        return 0.0
    # Jika format Indonesia seperti 1.250.000
    if s.count(".") > 1 and "," not in s:
        s = s.replace(".", "")
    elif "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s and len(s.split(",")[-1]) in (1, 2):
        s = s.replace(",", ".")
    elif "," in s:
        s = s.replace(",", "")
    elif "." in s and len(s.split(".")[-1]) == 3:
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


@st.cache_data(ttl=300, show_spinner=False)
def load_sheet_df(sheet_name: str, query: Optional[str] = None) -> pd.DataFrame:
    url = gviz_csv_url(sheet_name, query)
    resp = requests.get(url, timeout=20)
    resp.raise_for_status()
    return pd.read_csv(io.StringIO(resp.text), dtype=str).fillna("")


def get_asset_path(filename: str) -> Optional[str]:
    path = os.path.join(ASSETS_DIR, filename)
    return path if os.path.isfile(path) else None


def find_user_by_npk(df_users: pd.DataFrame, npk_input: str) -> Optional[Dict[str, str]]:
    """Cari pengguna berdasarkan NPK (kolom NPK / kolom pertama) seperti info_pengguna$GotQuery."""
    if df_users.empty:
        return None
    target = npk_input.strip().upper()
    cols = list(df_users.columns)

    # Cari kolom NPK atau fallback ke kolom A (indeks 0)
    npk_col = cols[0]
    for c in cols:
        if "npk" in c.lower():
            npk_col = c
            break

    matched = df_users[df_users[npk_col].astype(str).str.strip().str.upper() == target]
    if matched.empty:
        # Fallback: coba cocokkan di kolom mana pun jika header berbeda
        for c in cols[:3]:
            m = df_users[df_users[c].astype(str).str.strip().str.upper() == target]
            if not m.empty:
                matched = m
                break
    if matched.empty:
        return None

    row = matched.iloc[0]
    values = [str(row[c]).strip() for c in cols]
    return {
        "npk": target,
        "raw": values,
        "nama": values[1] if len(values) > 1 else target,
        "cabang": values[2] if len(values) > 2 else "Astra Daihatsu Karawaci",
        "no_wa": values[3] if len(values) > 3 else "",
        "role": values[4] if len(values) > 4 else "",
    }


def extract_vehicle_types(df_tipe: pd.DataFrame) -> List[str]:
    if df_tipe.empty:
        return []
    col = df_tipe.columns[0]
    for c in df_tipe.columns:
        if any(k in c.lower() for k in ["type", "tipe", "kendaraan", "model"]):
            col = c
            break
    items = [str(x).strip() for x in df_tipe[col].tolist()]
    seen = set()
    result = []
    for item in items:
        if item and item.upper() not in seen:
            seen.add(item.upper())
            result.append(item)
    return result


def get_panel_prices_for_type(df_harga: pd.DataFrame, vehicle_type: str) -> Dict[str, float]:
    """Ambil harga perbaikan 16 panel untuk tipe kendaraan dari sheet harga_jasa."""
    prices = {p["key"]: 0.0 for p in PANELS}
    if df_harga.empty:
        return prices

    cols = list(df_harga.columns)
    type_col = cols[0]
    for c in cols:
        if any(k in c.lower() for k in ["type", "tipe", "kendaraan", "model"]):
            type_col = c
            break

    matched = df_harga[
        df_harga[type_col].astype(str).str.strip().str.upper() == vehicle_type.strip().upper()
    ]
    if matched.empty:
        # Fallback partial match
        matched = df_harga[
            df_harga[type_col]
            .astype(str)
            .str.upper()
            .str.contains(re.escape(vehicle_type.strip().upper()), na=False)
        ]
    if matched.empty:
        return prices

    row = matched.iloc[0]

    # Keyword mapping fleksibel untuk mencocokkan nama kolom di Google Sheet
    keyword_map = {
        "kap_mesin": ["kap"],
        "bumper_fr": ["bumper_fr", "bumper fr", "bumper depan", "bumper_depan", "front bumper"],
        "fender_lh": ["fender_lh", "fender lh", "fender kiri", "fender_kiri"],
        "pintu_fr_lh": ["pintu_fr_lh", "fr_lh", "depan kiri", "depan_kiri", "pintu fr lh"],
        "pintu_rr_lh": ["pintu_rr_lh", "rr_lh", "belakang kiri", "belakang_kiri", "pintu rr lh"],
        "triplang_lh": ["triplang_lh", "trisplang_lh", "triplang lh", "triplang kiri", "trisplang kiri"],
        "quarter_panel_lh": ["quarter_panel_lh", "quarter_lh", "quarter lh", "quarter kiri"],
        "backdoor": ["backdoor", "back door", "bagasi"],
        "bumper_rr": ["bumper_rr", "bumper rr", "bumper belakang", "bumper_belakang", "rear bumper"],
        "quarter_panel_rh": ["quarter_panel_rh", "quarter_rh", "quarter rh", "quarter kanan"],
        "triplang_rh": ["triplang_rh", "trisplang_rh", "triplang rh", "triplang kanan", "trisplang kanan"],
        "pintu_rr_rh": ["pintu_rr_rh", "rr_rh", "belakang kanan", "belakang_kanan", "pintu rr rh"],
        "pintu_fr_rh": ["pintu_fr_rh", "fr_rh", "depan kanan", "depan_kanan", "pintu fr rh"],
        "fender_rh": ["fender_rh", "fender rh", "fender kanan", "fender_kanan"],
        "side_roof": ["side_roof", "side roof", "sideroof"],
        "roof": ["roof", "atap"],
    }

    used_cols = set()
    # Prioritas side_roof sebelum roof agar tidak salah cocok
    ordered_keys = [p["key"] for p in PANELS if p["key"] != "roof"] + ["roof"]
    for key in ordered_keys:
        keywords = keyword_map[key]
        found_col = None
        for c in cols:
            if c == type_col or c in used_cols:
                continue
            c_norm = c.strip().lower()
            if any(kw in c_norm for kw in keywords):
                found_col = c
                break
        if found_col is not None:
            prices[key] = parse_number(row[found_col])
            used_cols.add(found_col)

    # Jika nama kolom tidak cocok sama sekali, fallback posisi kolom B..Q (indeks 1..16)
    if all(v == 0.0 for v in prices.values()) and len(cols) >= 17:
        for idx, p in enumerate(PANELS, start=1):
            if idx < len(cols):
                prices[p["key"]] = parse_number(row[cols[idx]])

    return prices


def parse_informasi(df_info: pd.DataFrame) -> Dict[str, str]:
    """Ambil parameter fitur/diskon/pajak/promo/kontak dari sheet informasi."""
    info = {
        "diskon": "0",
        "pajak": "0",
        "promo": "",
        "booking": "",
        "kontak1": "",
        "kontak2": "",
    }
    if df_info.empty:
        return info
    for _, row in df_info.iterrows():
        vals = [str(v).strip() for v in row.tolist()]
        if not vals:
            continue
        key_text = " ".join(vals[:2]).lower()
        val_candidate = vals[2] if len(vals) > 2 and vals[2] else (vals[1] if len(vals) > 1 else "")
        if "diskon" in key_text:
            info["diskon"] = val_candidate
        elif "pajak" in key_text or "ppn" in key_text:
            info["pajak"] = val_candidate
        elif "promo" in key_text:
            info["promo"] = val_candidate
        elif "booking" in key_text:
            info["booking"] = val_candidate
        elif "kontak" in key_text and not info["kontak1"]:
            info["kontak1"] = val_candidate
        elif "kontak" in key_text:
            info["kontak2"] = val_candidate
    return info


def upload_pemeriksaan(payload_list: List[str]) -> Tuple[bool, str]:
    """
    Kirim data hasil pemeriksaan ke sheet 'pemeriksaan' melalui Apps Script
    yang sama persis dengan Spreadsheet_Extension di APK Si Boka.
    """
    encoded_values = [encode_spreadsheet_value(v) for v in payload_list]
    params = {
        "ID": SPREADSHEET_ID,
        "func": "Create",
        "SN": SHEET_UPLOAD,
        "Data": ",".join(encoded_values),
    }
    try:
        resp = requests.get(APPS_SCRIPT_URL, params=params, timeout=25)
        text = resp.text.strip()
        if resp.ok and ("success" in text.lower() or "created" in text.lower() or "ok" in text.lower() or text == ""):
            return True, text or "Upload Succes"
        return False, f"HTTP {resp.status_code}: {text[:250]}"
    except Exception as exc:
        return False, str(exc)


def init_state() -> None:
    defaults = {
        "page": "login",  # login | inspect | result
        "user_info": None,
        "selected_type": "",
        "plat_nomor": "",
        "no_hp": "",
        "nama_pemilik": "",
        "panel_status": {p["key"]: "OK" for p in PANELS},
        "panel_prices": {p["key"]: 0.0 for p in PANELS},
        "upload_status": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


# ==============================================================================
# UI STREAMLIT
# ==============================================================================
def main() -> None:
    st.set_page_config(
        page_title="Estimasi Biaya Perbaikan Body Repair DSO Karawaci",
        page_icon="🚗",
        layout="wide",
        initial_sidebar_state="collapsed",
    )
    init_state()

    st.markdown(
        """
        <style>
        .main-header {
            background: linear-gradient(135deg, #c62828 0%, #8e0000 100%);
            color: white;
            padding: 1.1rem 1.4rem;
            border-radius: 12px;
            margin-bottom: 1.2rem;
        }
        .main-header h2 {
            margin: 0;
            font-size: 1.45rem;
            color: white;
        }
        .main-header p {
            margin: 0.25rem 0 0 0;
            font-size: 0.92rem;
            opacity: 0.92;
        }
        .panel-card {
            border: 1px solid #e0e0e0;
            border-radius: 10px;
            padding: 0.7rem;
            margin-bottom: 0.8rem;
            background: #ffffff;
        }
        .status-ok {
            color: #2e7d32;
            font-weight: 700;
        }
        .status-ng {
            color: #c62828;
            font-weight: 700;
        }
        .summary-box {
            background: #f8f9fa;
            border-left: 4px solid #c62828;
            padding: 0.9rem 1.1rem;
            border-radius: 6px;
            margin-bottom: 1rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    # Header
    logo_path = get_asset_path("daihatsu.png")
    hcol1, hcol2 = st.columns([1, 7])
    with hcol1:
        if logo_path:
            st.image(logo_path, width=90)
        else:
            st.markdown("### 🚗")
    with hcol2:
        st.markdown(
            """
            <div class="main-header">
                <h2>Estimasi Biaya Perbaikan Body Repair</h2>
                <p>Astra Daihatsu Karawaci • Versi Web (Terhubung ke Database Google Sheets)</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    # Muat data master dari Google Sheets (sama persis dengan APK)
    with st.spinner("Memuat database Google Sheets..."):
        try:
            df_tipe = load_sheet_df(SHEET_TIPE)
            df_harga = load_sheet_df(SHEET_HARGA)
            df_info = load_sheet_df(SHEET_INFO)
            df_users = load_sheet_df(SHEET_PENGGUNA)
            db_ok = True
            db_err = ""
        except Exception as exc:
            db_ok = False
            db_err = str(exc)
            df_tipe = pd.DataFrame()
            df_harga = pd.DataFrame()
            df_info = pd.DataFrame()
            df_users = pd.DataFrame()

    # Tombol refresh cache di sidebar
    with st.sidebar:
        st.subheader("Database")
        st.caption(f"Spreadsheet ID:\n`{SPREADSHEET_ID}`")
        if st.button("🔄 Refresh Database"):
            load_sheet_df.clear()
            st.rerun()
        st.markdown("---")
        st.caption("Sheet terhubung:")
        st.write(f"- `{SHEET_TIPE}` ({len(df_tipe)} baris)")
        st.write(f"- `{SHEET_HARGA}` ({len(df_harga)} baris)")
        st.write(f"- `{SHEET_INFO}` ({len(df_info)} baris)")
        st.write(f"- `{SHEET_PENGGUNA}` ({len(df_users)} baris)")
        st.write(f"- `{SHEET_UPLOAD}` (upload via Apps Script)")

    if not db_ok:
        st.error(
            "Gagal terhubung ke Google Spreadsheet. Pastikan spreadsheet dapat diakses "
            f"(Anyone with the link - Viewer) dan koneksi internet aktif.\n\nDetail: {db_err}"
        )
        return

    vehicle_types = extract_vehicle_types(df_tipe)
    info_cfg = parse_informasi(df_info)

    # ==========================================================================
    # HALAMAN 1: LOGIN & INPUT DATA KENDARAAN
    # ==========================================================================
    if st.session_state.page == "login":
        st.subheader("Selamat Datang — Verifikasi Data")
        with st.form("form_login"):
            col1, col2 = st.columns(2)
            with col1:
                npk_input = st.text_input(
                    "Nomor Pokok Karyawan (NPK)",
                    value=(st.session_state.user_info or {}).get("npk", ""),
                    placeholder="Masukkan NPK",
                )
                type_options = ["-- Pilih Type Kendaraan --"] + vehicle_types
                default_idx = 0
                if st.session_state.selected_type in vehicle_types:
                    default_idx = vehicle_types.index(st.session_state.selected_type) + 1
                selected_type = st.selectbox("Type Kendaraan", type_options, index=default_idx)
                plat_nomor = st.text_input(
                    "Plat Nomor",
                    value=st.session_state.plat_nomor,
                    placeholder="Contoh: B 1234 XYZ",
                )
            with col2:
                no_hp = st.text_input(
                    "Nomor HP / WhatsApp",
                    value=st.session_state.no_hp,
                    placeholder="Contoh: 081234567890",
                )
                nama_pemilik = st.text_input(
                    "Nama Pemilik",
                    value=st.session_state.nama_pemilik,
                    placeholder="Masukkan nama pemilik kendaraan",
                )

            submitted = st.form_submit_button("Mulai Pemeriksaan", type="primary", use_container_width=True)

        if submitted:
            errors = []
            if not npk_input.strip():
                errors.append("masukan NPK")
            if selected_type == "-- Pilih Type Kendaraan --":
                errors.append("Pilih Type Kendaraan")
            if not plat_nomor.strip():
                errors.append("Plat nomor Belum dimasukan")
            if not no_hp.strip():
                errors.append("Nomor Hp belum Di masukkan")
            if not nama_pemilik.strip():
                errors.append("Nama Pemilik Belum dimasukan")

            if errors:
                for err in errors:
                    st.warning(err)
            else:
                user_data = find_user_by_npk(df_users, npk_input)
                if not user_data:
                    st.error("Anda tidak memiliki akses aplikasi ini (NPK tidak ditemukan di sheet pengguna).")
                else:
                    st.session_state.user_info = user_data
                    st.session_state.selected_type = selected_type
                    st.session_state.plat_nomor = plat_nomor.strip().upper()
                    st.session_state.no_hp = no_hp.strip()
                    st.session_state.nama_pemilik = nama_pemilik.strip()
                    st.session_state.panel_prices = get_panel_prices_for_type(df_harga, selected_type)
                    st.session_state.upload_status = None
                    st.session_state.page = "inspect"
                    st.rerun()

    # ==========================================================================
    # HALAMAN 2: PEMERIKSAAN 16 PANEL BODY
    # ==========================================================================
    elif st.session_state.page == "inspect":
        u = st.session_state.user_info
        st.markdown(
            f"""
            <div class="summary-box">
                <strong>Nopol:</strong> {st.session_state.plat_nomor} &nbsp;|&nbsp;
                <strong>Tipe:</strong> {st.session_state.selected_type} &nbsp;|&nbsp;
                <strong>Nama:</strong> {st.session_state.nama_pemilik} &nbsp;|&nbsp;
                <strong>No Telp:</strong> {st.session_state.no_hp}<br>
                <strong>Pemeriksa:</strong> {u['nama']} (NPK: {u['npk']}) &nbsp;|&nbsp;
                <strong>Cabang:</strong> {u['cabang']}
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.subheader("Pemeriksaan 16 Panel Body")
        st.caption("Pilih **OK** atau **NOT OK** untuk setiap panel kendaraan.")

        cols_per_row = 2
        for i in range(0, len(PANELS), cols_per_row):
            cols = st.columns(cols_per_row)
            for j, col in enumerate(cols):
                idx = i + j
                if idx >= len(PANELS):
                    break
                p = PANELS[idx]
                key = p["key"]
                current_status = st.session_state.panel_status.get(key, "OK")
                price = st.session_state.panel_prices.get(key, 0.0)

                with col:
                    with st.container(border=True):
                        c_img, c_ctrl = st.columns([1, 2])
                        img_name = p["ok_img"] if current_status == "OK" else p["ng_img"]
                        img_path = get_asset_path(img_name)
                        with c_img:
                            if img_path:
                                st.image(img_path, use_container_width=True)
                            else:
                                st.markdown(
                                    f"### {'✅' if current_status == 'OK' else '❌'}"
                                )
                        with c_ctrl:
                            st.markdown(f"**{idx + 1}. {p['label']}**")
                            choice = st.radio(
                                f"Status {p['display']}",
                                ["OK", "NOT OK"],
                                index=0 if current_status == "OK" else 1,
                                horizontal=True,
                                key=f"radio_{key}",
                                label_visibility="collapsed",
                            )
                            st.session_state.panel_status[key] = choice
                            if choice == "NOT OK":
                                st.markdown(
                                    f"<span class='status-ng'>NOT OK — {format_rp(price)}</span>",
                                    unsafe_allow_html=True,
                                )
                            else:
                                st.markdown(
                                    "<span class='status-ok'>OK — Rp. 0</span>",
                                    unsafe_allow_html=True,
                                )

        total_not_ok = sum(1 for p in PANELS if st.session_state.panel_status[p["key"]] == "NOT OK")
        est_total = sum(
            st.session_state.panel_prices[p["key"]]
            for p in PANELS
            if st.session_state.panel_status[p["key"]] == "NOT OK"
        )

        st.info(f"Total panel **NOT OK**: **{total_not_ok}** panel &nbsp;|&nbsp; Estimasi sementara: **{format_rp(est_total)}**")

        b1, b2 = st.columns(2)
        with b1:
            if st.button("⬅️ Kembali ke Data Kendaraan", use_container_width=True):
                st.session_state.page = "login"
                st.rerun()
        with b2:
            if st.button("Lihat Estimasi Biaya ➡️", type="primary", use_container_width=True):
                st.session_state.page = "result"
                st.rerun()

    # ==========================================================================
    # HALAMAN 3: HASIL ESTIMASI, UPLOAD & BAGIKAN
    # ==========================================================================
    elif st.session_state.page == "result":
        u = st.session_state.user_info
        rows = []
        total_harga = 0.0
        ng_panels_text = []
        for idx, p in enumerate(PANELS, start=1):
            status = st.session_state.panel_status[p["key"]]
            biaya = st.session_state.panel_prices[p["key"]] if status == "NOT OK" else 0.0
            total_harga += biaya
            if status == "NOT OK":
                ng_panels_text.append(f"- {p['display']}: {format_rp(biaya)}")
            rows.append(
                {
                    "No": idx,
                    "Panel": p["label"],
                    "Status": status,
                    "Biaya": format_rp(biaya),
                }
            )

        diskon_persen = parse_number(info_cfg.get("diskon", "0"))
        if diskon_persen > 1:
            biaya_spesial = total_harga * (1 - diskon_persen / 100.0)
        elif 0 < diskon_persen <= 1:
            biaya_spesial = total_harga * (1 - diskon_persen)
        else:
            biaya_spesial = total_harga

        st.subheader("Hasil Estimasi Biaya Perbaikan Body")
        st.markdown(
            f"""
            <div class="summary-box">
                <strong>Nopol      :</strong> {st.session_state.plat_nomor}<br>
                <strong>Tipe       :</strong> {st.session_state.selected_type}<br>
                <strong>Nama       :</strong> {st.session_state.nama_pemilik}<br>
                <strong>No Telp    :</strong> {st.session_state.no_hp}<br>
                <strong>Pemeriksa  :</strong> {u['nama']} ({u['cabang']})
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

        m1, m2 = st.columns(2)
        with m1:
            st.metric("ESTIMASI BIAYA", format_rp(total_harga))
        with m2:
            if diskon_persen > 0:
                st.metric("BIAYA SPESIAL", format_rp(biaya_spesial), f"Diskon {diskon_persen:g}%")
            else:
                st.metric("BIAYA SPESIAL", format_rp(biaya_spesial))

        if info_cfg.get("promo"):
            st.success(f"Promo: {info_cfg['promo']}")

        # Siapkan pesan WhatsApp sesuai gaya APK Si Boka
        panel_summary_wa = "\n".join(ng_panels_text) if ng_panels_text else "Semua panel OK"
        wa_message = (
            f"Sahabat Daihatsu Bapak/Ibu {st.session_state.nama_pemilik} "
            f"saat service di *Astra Daihatsu Karawaci*\n\n"
            f"Nopol : {st.session_state.plat_nomor}\n"
            f"Tipe : {st.session_state.selected_type}\n"
            f"No Telp : {st.session_state.no_hp}\n\n"
            f"Rincian Panel:\n{panel_summary_wa}\n\n"
            f"ESTIMASI BIAYA : {format_rp(total_harga)}\n"
            f"BIAYA SPESIAL : {format_rp(biaya_spesial)}\n\n"
            f"KONSULTASI BIAYA/ PROSES KLAIM {info_cfg.get('kontak1') or ''}\n\n"
            f"*Astra Daihatsu Karawaci*"
        )

        phone_digits = re.sub(r"\D", "", st.session_state.no_hp)
        if phone_digits.startswith("0"):
            phone_digits = "62" + phone_digits[1:]
        wa_url = f"https://wa.me/{phone_digits}?text={urllib.parse.quote(wa_message)}"

        # Susun payload upload sesuai variabel global g$upload_* di APK
        now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        upload_payload = [
            now_str,
            st.session_state.selected_type,
            u["nama"],
            u["cabang"],
            st.session_state.plat_nomor,
            st.session_state.nama_pemilik,
            st.session_state.no_hp,
        ] + [st.session_state.panel_status[p["key"]] for p in PANELS] + [str(int(round(total_harga)))]

        st.markdown("### Aksi")
        a1, a2, a3, a4 = st.columns(4)
        with a1:
            if st.button("☁️ UPLOAD !!!", type="primary", use_container_width=True):
                with st.spinner("Proses Upload data..."):
                    ok, msg = upload_pemeriksaan(upload_payload)
                    st.session_state.upload_status = (ok, msg)
        with a2:
            st.link_button("📲 Kirim WhatsApp", wa_url, use_container_width=True)
        with a3:
            st.download_button(
                "📄 Download Ringkasan",
                data=wa_message.encode("utf-8"),
                file_name=f"estimasi_{st.session_state.plat_nomor.replace(' ', '_')}.txt",
                mime="text/plain",
                use_container_width=True,
            )
        with a4:
            if st.button("🔄 Recheck", use_container_width=True):
                st.session_state.page = "inspect"
                st.rerun()

        if st.session_state.upload_status is not None:
            ok, msg = st.session_state.upload_status
            if ok:
                st.success(f"Upload Succes — Data telah dikirim ke sheet `{SHEET_UPLOAD}`.")
            else:
                st.error(f"Upload Data Gagal: {msg}")

        if st.button("➕ Pemeriksaan Baru"):
            st.session_state.plat_nomor = ""
            st.session_state.no_hp = ""
            st.session_state.nama_pemilik = ""
            st.session_state.panel_status = {p["key"]: "OK" for p in PANELS}
            st.session_state.upload_status = None
            st.session_state.page = "login"
            st.rerun()


if __name__ == "__main__":
    main()
