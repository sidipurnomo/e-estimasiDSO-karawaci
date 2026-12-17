from __future__ import annotations

import base64
import datetime as dt
import html
import io
import json
import os
import re
import textwrap
import urllib.parse
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components

# ==============================================================================
# KONFIGURASI DATABASE (TERHUBUNG KE SPREADSHEET SI BOKA)
# ==============================================================================
DEFAULT_SPREADSHEET_ID = "1D3IpvDjzjV2nEvhSrtlLiyyL3GghpL7U1wMVu1zwnHk"
# Isi URL Web App '/exec' hasil deploy Kode.gs v2 (atau set via st.secrets["APPS_SCRIPT_URL"] / sidebar)
DEFAULT_APPS_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbxD3Z9vXZ4Q5OnqYRbj5v0pyY8tcvDoaVUqvq6UU4KPCrLfxn_VfTAzvZecPSJD9qmXBg/exec"

SHEET_TIPE = "tipe_kendaraan"
SHEET_HARGA = "harga_jasa"
SHEET_INFO = "informasi"
SHEET_PENGGUNA = "pengguna"
SHEET_UPLOAD = "pemeriksaan"

WIB_TZ = dt.timezone(dt.timedelta(hours=7))
ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")

# Tepat 29 kolom (A:AC) sesuai tab 'pemeriksaan'
PEMERIKSAAN_COLUMNS = [
    "Tanggal",
    "Type Kendaraan",
    "Nama Pemeriksa",
    "Cabang",
    "Plat Nomor",
    "Nama Pemilik",
    "No WA",
    "kap_mesin",
    "bumper_fr",
    "fender_lh",
    "pintu_fr_lh",
    "pintu_rr_lh",
    "triplang_lh",
    "quarter_panel_lh",
    "backdoor",
    "bumper_rr",
    "quarter_panel_rh",
    "triplang_rh",
    "pintu_rr_rh",
    "pintu_fr_rh",
    "fender_rh",
    "roof",
    "side_roof",
    "Total Estimasi",
    "Diskon (%)",
    "Nominal Diskon",
    "Biaya Spesial",
    "PPN (%)",
    "Total Akhir",
]

# 16 Panel Body sesuai urutan kolom harga_jasa (B:Q) dan pemeriksaan (H:W)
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
        "display": "Bumper Depan",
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

PANEL_KEYWORD_MAP: Dict[str, List[str]] = {
    "kap_mesin": ["kap_mesin", "kap mesin", "kap"],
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

ACTIVE_STATUS_VALUES = {"AKTIF", "ACTIVE", "YA", "YES", "ON", "TRUE", "1"}


# ==============================================================================
# HELPER: CONFIG, FORMAT, VALIDASI & KONEKSI
# ==============================================================================
def _get_secret(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            val = str(st.secrets.get(key, "")).strip()
            if val:
                return val
    except Exception:
        pass
    return str(default).strip()


def esc(value: object) -> str:
    return html.escape(str(value if value is not None else ""))


def collapse_ws(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip())


def format_rp(amount: float) -> str:
    return f"Rp. {int(round(amount)):,}".replace(",", ".")


def format_num_clean(value: float) -> Any:
    rounded = round(float(value), 2)
    return int(rounded) if rounded.is_integer() else rounded


def extract_branch_city(cabang: str) -> str:
    c = collapse_ws(cabang)
    if not c:
        return "Karawaci"
    if "karawaci" in c.lower():
        return "Karawaci"
    tokens = c.split()
    return tokens[-1] if tokens else "Karawaci"


def parse_number(val: object) -> float:
    if val is None:
        return 0.0
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "-"):
        return 0.0
    s = re.sub(r"[^\d.,-]", "", s)
    if not s or s in ("-", ".", ","):
        return 0.0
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


def parse_percent(raw_val: object) -> Tuple[float, float]:
    """Kembalikan (rasio_0_sd_1, persen_0_sd_100). '10' -> (0.10, 10.0), '1' -> (0.01, 1.0)."""
    text = str(raw_val or "").strip()
    if not text:
        return 0.0, 0.0
    num = parse_number(text)
    if num <= 0:
        return 0.0, 0.0
    if "%" in text:
        pct = min(max(num, 0.0), 100.0)
        return pct / 100.0, pct
    if 0 < num < 1:
        return num, num * 100.0
    pct = min(max(num, 0.0), 100.0)
    return pct / 100.0, pct


def normalize_phone_wa(raw_phone: str) -> str:
    digits = re.sub(r"\D", "", str(raw_phone or ""))
    if not digits:
        return ""
    if digits.startswith("0"):
        digits = "62" + digits[1:]
    elif digits.startswith("8"):
        digits = "62" + digits
    return digits


def normalize_npk(val: object) -> str:
    s = str(val or "").strip().upper()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s


def normalize_plat(plat: str) -> str:
    return re.sub(r"\s+", " ", str(plat or "").strip().upper())


def is_html_response(text: str) -> bool:
    low = (text or "").lstrip().lower()
    return low.startswith("<!doctype html") or low.startswith("<html") or "<body" in low[:500]


def extract_html_error_detail(html_text: str) -> str:
    cleaned = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", html_text or "", flags=re.I | re.S)
    cleaned = re.sub(r"<[^>]+>", " ", cleaned)
    cleaned = html.unescape(collapse_ws(cleaned))
    return cleaned[:220] if cleaned else "Halaman HTML kosong"


def normalize_apps_script_url(url: str) -> Tuple[str, str]:
    raw = str(url or "").strip()
    if not raw:
        return "", "URL Web App Apps Script belum diisi."
    raw = re.sub(r"/macros/u/\d+/s/", "/macros/s/", raw)
    raw = re.sub(r"(/a/macros/[^/]+)/u/\d+/s/", r"\1/s/", raw)
    parts = urllib.parse.urlsplit(raw)
    if parts.scheme not in ("http", "https") or "script.google.com" not in parts.netloc.lower():
        return "", "Domain URL harus menggunakan script.google.com."
    clean_path = re.sub(r"/+$", "", parts.path)
    if clean_path.endswith("/dev"):
        return "", "URL masih berakhiran '/dev'. Gunakan URL deployment produksi berakhiran '/exec'."
    if not re.match(r"^(/a/macros/[^/]+|/macros)/s/[A-Za-z0-9_-]+/exec$", clean_path):
        return "", "Format URL harus '.../macros/s/<ID>/exec'."
    return urllib.parse.urlunsplit(("https", parts.netloc.lower(), clean_path, "", "")), "OK"


def classify_html_error(html_text: str, status_code: int, final_url: str = "") -> str:
    detail = extract_html_error_detail(html_text)
    low = detail.lower()
    url_low = str(final_url or "").lower()
    if (
        status_code == 404
        or "page not found" in low
        or "unable to open the file" in low
        or "tidak dapat membuka file" in low
    ):
        return f"URL Apps Script tidak ditemukan (404 Page Not Found). Periksa URL '/exec' terbaru. [{detail}]"
    if "accounts.google.com" in url_low or "sign in" in low or "login" in low:
        return (
            "Web App Apps Script meminta login Google. Set 'Yang memiliki akses / Who has access' "
            f"ke 'Siapa saja / Anyone', lalu Deploy New Version. [{detail}]"
        )
    if "script function not found" in low:
        return f"Fungsi doPost/doGet belum ditemukan pada versi deployment aktif. Deploy ulang New Version. [{detail}]"
    if re.search(r"\b(typeerror|referenceerror|syntaxerror|exception)\b", low) or re.search(
        r"\b(line|baris)\s+\d+\b", low
    ):
        return f"Error runtime pada Kode.gs: {detail}"
    return f"Respons HTML tak terduga (HTTP {status_code}): {detail}"


def send_apps_script_request(
    method: str,
    url: str,
    params: Optional[Dict[str, str]] = None,
    body_bytes: Optional[bytes] = None,
    headers: Optional[Dict[str, str]] = None,
    timeout: int = 30,
) -> Tuple[requests.Response, str, bool]:
    session = requests.Session()
    if method == "POST":
        res = session.post(
            url, params=params, data=body_bytes, headers=headers, timeout=timeout, allow_redirects=False
        )
    else:
        res = session.get(url, params=params, timeout=timeout, allow_redirects=False)

    hops = 0
    while res.status_code in (301, 302, 303, 307, 308) and hops < 5:
        loc = res.headers.get("Location", "")
        if not loc:
            break
        next_url = urllib.parse.urljoin(res.url, loc)
        if "accounts.google.com" in next_url.lower():
            return res, next_url, True
        if res.status_code in (301, 302, 303) or method == "GET":
            res = session.get(next_url, timeout=timeout, allow_redirects=False)
        else:
            res = session.post(
                next_url, data=body_bytes, headers=headers, timeout=timeout, allow_redirects=False
            )
        hops += 1

    return res, res.url, False


def gviz_csv_url(spreadsheet_id: str, sheet_name: str, query: Optional[str] = None) -> str:
    base = (
        f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}"
        f"/gviz/tq?tqx=out:csv&headers=1&sheet={urllib.parse.quote(sheet_name)}"
    )
    if query:
        base += f"&tq={urllib.parse.quote(query)}"
    return base


@st.cache_data(ttl=180, show_spinner=False)
def load_sheet_df(spreadsheet_id: str, sheet_name: str, query: Optional[str] = None) -> pd.DataFrame:
    url = gviz_csv_url(spreadsheet_id, sheet_name, query)
    resp = requests.get(url, timeout=20)
    resp.raise_for_status()
    text = resp.content.decode("utf-8", errors="replace")
    if is_html_response(text):
        raise PermissionError(
            f"Sheet '{sheet_name}' mengembalikan halaman HTML/login. "
            "Pastikan izin berbagi Google Sheet minimal 'Anyone with the link - Viewer'."
        )
    if not text.strip():
        return pd.DataFrame()
    df = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False).fillna("")
    df.columns = [collapse_ws(c) for c in df.columns]
    return df


def find_column(
    columns: List[str],
    exact_names: Optional[List[str]] = None,
    keywords: Optional[List[str]] = None,
    exclude_keywords: Optional[List[str]] = None,
) -> Optional[str]:
    norm_exact = {c.lower(): c for c in columns}
    if exact_names:
        for name in exact_names:
            target = collapse_ws(name).lower()
            if target in norm_exact:
                return norm_exact[target]
    if keywords:
        excludes = [ex.lower() for ex in (exclude_keywords or [])]
        for c in columns:
            c_low = c.lower()
            if any(ex in c_low for ex in excludes):
                continue
            if any(kw.lower() in c_low for kw in keywords):
                return c
    return None


def clean_table_df(
    df: pd.DataFrame,
    exact_names: Optional[List[str]] = None,
    keywords: Optional[List[str]] = None,
) -> pd.DataFrame:
    """Buang baris kosong akibat tabel Ringkasan di kolom samping."""
    if df.empty:
        return df.copy()
    key_col = find_column(list(df.columns), exact_names=exact_names, keywords=keywords) or df.columns[0]
    cleaned = df[df[key_col].astype(str).str.strip() != ""].copy()
    cleaned.reset_index(drop=True, inplace=True)
    return cleaned


def get_asset_path(filename: str) -> Optional[str]:
    path = os.path.join(ASSETS_DIR, filename)
    return path if os.path.isfile(path) else None


def get_image_data_uri(filename: str) -> str:
    path = get_asset_path(filename)
    if not path:
        return ""
    try:
        with open(path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("ascii")
        return f"data:image/png;base64,{b64}"
    except OSError:
        return ""


# ==============================================================================
# GENERATOR PDF ESTIMASI A4 (PURE PYTHON - TANPA LIBRARY TAMBAHAN)
# ==============================================================================
def _pdf_escape(text: str) -> str:
    replacements = {
        "\u2014": "-",
        "\u2013": "-",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2022": "-",
        "\u00a0": " ",
    }
    out = str(text or "")
    for src, dst in replacements.items():
        out = out.replace(src, dst)
    safe = out.encode("latin-1", "replace").decode("latin-1")
    return safe.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def _pdf_text_width(text: str, font_size: float, bold: bool = False) -> float:
    narrow = set("ijlI.,:;!'|` ")
    medium_narrow = set("ftsr()-/[]")
    wide = set("mwMW%")
    units = 0.0
    for ch in str(text or ""):
        if ch.isdigit():
            units += 0.556
        elif ch in narrow:
            units += 0.278 if not bold else 0.300
        elif ch in medium_narrow:
            units += 0.340 if not bold else 0.370
        elif ch in wide:
            units += 0.860 if not bold else 0.900
        elif ch.isupper():
            units += 0.675 if not bold else 0.715
        else:
            units += 0.525 if not bold else 0.560
    return units * font_size


def _pdf_fit_text(text: str, max_width: float, font_size: float, bold: bool = False) -> str:
    s = collapse_ws(text)
    if _pdf_text_width(s, font_size, bold) <= max_width:
        return s
    while len(s) > 3 and _pdf_text_width(s + "...", font_size, bold) > max_width:
        s = s[:-1]
    return s.rstrip() + "..."


def build_estimasi_pdf(
    *,
    plat_nomor: str,
    vehicle_type: str,
    nama_pemilik: str,
    no_hp: str,
    nama_pemeriksa: str,
    npk_pemeriksa: str,
    cabang: str,
    timestamp_wib: str,
    panel_rows: List[Dict[str, Any]],
    total_harga: float,
    diskon_pct: float,
    nominal_diskon: float,
    biaya_spesial: float,
    include_ppn: bool,
    pajak_pct: float,
    nominal_ppn: float,
    total_akhir: float,
    promo: str = "",
    kontak_text: str = "",
    booking: str = "",
) -> bytes:
    """Bangun file PDF 1.4 ukuran A4 (595 x 842 pt) yang valid tanpa ketergantungan eksternal."""
    cmds: List[str] = []

    def rect_fill(x: float, y: float, w: float, h: float, r: float, g: float, b: float) -> None:
        cmds.append(f"{r:.3f} {g:.3f} {b:.3f} rg {x:.1f} {y:.1f} {w:.1f} {h:.1f} re f")

    def rect_stroke(x: float, y: float, w: float, h: float, r: float, g: float, b: float, lw: float = 0.6) -> None:
        cmds.append(f"{r:.3f} {g:.3f} {b:.3f} RG {lw:.2f} w {x:.1f} {y:.1f} {w:.1f} {h:.1f} re S")

    def line(x1: float, y1: float, x2: float, y2: float, r: float, g: float, b: float, lw: float = 0.5) -> None:
        cmds.append(f"{r:.3f} {g:.3f} {b:.3f} RG {lw:.2f} w {x1:.1f} {y1:.1f} m {x2:.1f} {y2:.1f} l S")

    def draw_text(
        x: float,
        y: float,
        text: str,
        size: float = 9.0,
        bold: bool = False,
        color: Tuple[float, float, float] = (0.07, 0.09, 0.13),
        align: str = "left",
    ) -> None:
        font = "/F2" if bold else "/F1"
        safe_txt = _pdf_escape(text)
        w = _pdf_text_width(text, size, bold)
        draw_x = x
        if align == "right":
            draw_x = x - w
        elif align == "center":
            draw_x = x - (w / 2.0)
        cr, cg, cb = color
        cmds.append(
            f"{cr:.3f} {cg:.3f} {cb:.3f} rg BT {font} {size:.2f} Tf {draw_x:.2f} {y:.2f} Td ({safe_txt}) Tj ET"
        )

    tgl_pendek = timestamp_wib.split(" ")[0] if timestamp_wib else ""
    kota_ttd = extract_branch_city(cabang)

    # 1. Header banner merah Daihatsu
    rect_fill(36, 758, 523, 58, 0.776, 0.157, 0.157)
    rect_fill(36, 754, 523, 4, 0.557, 0.000, 0.000)
    draw_text(48, 792, "SI BOKA - ESTIMASI BIAYA PERBAIKAN BODY", size=13.5, bold=True, color=(1, 1, 1))
    draw_text(48, 773, f"{cabang}  |  Body & Paint Service", size=9.0, color=(0.98, 0.90, 0.90))
    draw_text(547, 794, "LEMBAR ESTIMASI", size=8.5, bold=True, color=(1, 1, 1), align="right")
    draw_text(547, 777, f"Tanggal: {tgl_pendek}", size=8.0, color=(0.98, 0.90, 0.90), align="right")

    # 2. Kotak identitas kendaraan & pemeriksa
    rect_fill(36, 668, 523, 72, 0.973, 0.976, 0.980)
    rect_stroke(36, 668, 523, 72, 0.85, 0.86, 0.88, 0.6)
    rect_fill(36, 668, 3.5, 72, 0.776, 0.157, 0.157)

    gray_lbl = (0.35, 0.38, 0.43)
    dark_val = (0.07, 0.09, 0.13)

    draw_text(48, 721, "Plat Nomor", 8.5, False, gray_lbl)
    draw_text(122, 721, ":", 8.5, False, gray_lbl)
    draw_text(130, 721, _pdf_fit_text(plat_nomor, 165, 8.8, True), 8.8, True, dark_val)

    draw_text(48, 703, "Tipe Kendaraan", 8.5, False, gray_lbl)
    draw_text(122, 703, ":", 8.5, False, gray_lbl)
    draw_text(130, 703, _pdf_fit_text(vehicle_type, 165, 8.5, False), 8.5, False, dark_val)

    draw_text(48, 685, "Pemeriksa (SA)", 8.5, False, gray_lbl)
    draw_text(122, 685, ":", 8.5, False, gray_lbl)
    draw_text(130, 685, _pdf_fit_text(f"{nama_pemeriksa} ({npk_pemeriksa})", 165, 8.3, False), 8.3, False, dark_val)

    draw_text(306, 721, "Nama Pemilik", 8.5, False, gray_lbl)
    draw_text(378, 721, ":", 8.5, False, gray_lbl)
    draw_text(386, 721, _pdf_fit_text(nama_pemilik, 165, 8.8, True), 8.8, True, dark_val)

    draw_text(306, 703, "No. Telp / WA", 8.5, False, gray_lbl)
    draw_text(378, 703, ":", 8.5, False, gray_lbl)
    draw_text(386, 703, _pdf_fit_text(no_hp, 165, 8.5, False), 8.5, False, dark_val)

    draw_text(306, 685, "Cabang", 8.5, False, gray_lbl)
    draw_text(378, 685, ":", 8.5, False, gray_lbl)
    draw_text(386, 685, _pdf_fit_text(cabang, 165, 8.3, False), 8.3, False, dark_val)

    # 3. Judul & header tabel 16 panel
    draw_text(36, 646, "Rincian Pemeriksaan 16 Panel Body", 10.0, True, dark_val)

    rect_fill(36, 618, 523, 20, 0.16, 0.19, 0.24)
    draw_text(52, 624.5, "NO", 8.2, True, (1, 1, 1), align="center")
    draw_text(76, 624.5, "NAMA PANEL", 8.2, True, (1, 1, 1), align="left")
    draw_text(365, 624.5, "STATUS", 8.2, True, (1, 1, 1), align="center")
    draw_text(547, 624.5, "ESTIMASI BIAYA", 8.2, True, (1, 1, 1), align="right")

    ok_cnt = 0
    ng_cnt = 0
    for idx, row in enumerate(panel_rows[:16]):
        y_top = 618 - idx * 20
        y_bot = y_top - 20
        if idx % 2 == 1:
            rect_fill(36, y_bot, 523, 20, 0.976, 0.980, 0.984)
        line(36, y_bot, 559, y_bot, 0.88, 0.89, 0.91, 0.45)

        st_val = str(row.get("Status", "OK"))
        is_ng = st_val.upper() == "NOT OK"
        if is_ng:
            ng_cnt += 1
            st_color = (0.776, 0.157, 0.157)
            biaya_color = dark_val
        else:
            ok_cnt += 1
            st_color = (0.118, 0.490, 0.196)
            biaya_color = (0.42, 0.45, 0.50)

        base_y = y_bot + 6.5
        draw_text(52, base_y, str(row.get("No", idx + 1)), 8.3, False, (0.30, 0.33, 0.38), align="center")
        draw_text(76, base_y, _pdf_fit_text(str(row.get("Panel", "")), 235, 8.3, is_ng), 8.3, is_ng, dark_val)
        draw_text(365, base_y, st_val, 8.0, True, st_color, align="center")
        draw_text(547, base_y, str(row.get("Biaya", "Rp. 0")), 8.3, is_ng, biaya_color, align="right")

    rect_stroke(36, 298, 523, 340, 0.78, 0.80, 0.83, 0.65)

    # 4. Ringkasan kiri (kondisi panel, promo, kontak)
    rect_fill(36, 176, 256, 106, 0.984, 0.986, 0.990)
    rect_stroke(36, 176, 256, 106, 0.85, 0.86, 0.88, 0.6)
    draw_text(46, 265, "Ringkasan Kondisi Panel", 8.5, True, dark_val)
    draw_text(46, 250, f"Panel OK: {ok_cnt}   |   Panel NOT OK: {ng_cnt}", 8.0, False, gray_lbl)
    line(46, 241, 282, 241, 0.86, 0.88, 0.90, 0.5)

    cursor_y = 227.0
    if promo:
        promo_lines = textwrap.wrap(f"Promo: {promo}", width=44)[:2]
        for pl in promo_lines:
            draw_text(46, cursor_y, pl, 7.6, True, (0.776, 0.157, 0.157))
            cursor_y -= 11.0

    kontak_y = min(cursor_y - 3.0, 206.0) if promo else 222.0
    if kontak_text:
        k_lines = textwrap.wrap(f"Konsultasi / Klaim: {kontak_text}", width=44)[:2]
        for kl in k_lines:
            draw_text(46, kontak_y, kl, 7.4, False, gray_lbl)
            kontak_y -= 10.5
    if booking:
        draw_text(46, max(kontak_y, 183.0), _pdf_fit_text(f"Booking Service: {booking}", 236, 7.4, False), 7.4, False, gray_lbl)

    # 5. Rincian total kanan (Estimasi Normal, Diskon, Biaya Spesial, PPN opsional)
    rect_fill(308, 176, 251, 106, 1.0, 1.0, 1.0)
    rect_stroke(308, 176, 251, 106, 0.82, 0.84, 0.87, 0.65)

    draw_text(318, 264, "Total Estimasi Normal", 8.3, False, gray_lbl)
    draw_text(549, 264, format_rp(total_harga), 8.5, False, dark_val, align="right")

    draw_text(318, 247, f"Diskon ({diskon_pct:g}%)", 8.3, False, gray_lbl)
    draw_text(549, 247, f"- {format_rp(nominal_diskon)}", 8.5, False, (0.776, 0.157, 0.157), align="right")

    line(318, 237, 549, 237, 0.84, 0.86, 0.89, 0.6)

    if include_ppn:
        draw_text(318, 223, "Biaya Spesial", 8.5, True, dark_val)
        draw_text(549, 223, format_rp(biaya_spesial), 8.7, True, dark_val, align="right")

        draw_text(318, 206, f"PPN ({pajak_pct:g}%)", 8.3, False, gray_lbl)
        draw_text(549, 206, f"+ {format_rp(nominal_ppn)}", 8.3, False, dark_val, align="right")

        rect_fill(308, 176, 251, 22, 0.776, 0.157, 0.157)
        draw_text(318, 183.5, "TOTAL AKHIR (+PPN)", 9.0, True, (1, 1, 1))
        draw_text(549, 183.5, format_rp(total_akhir), 9.8, True, (1, 1, 1), align="right")
    else:
        rect_fill(308, 202, 251, 28, 0.776, 0.157, 0.157)
        draw_text(318, 212.5, "BIAYA SPESIAL", 9.2, True, (1, 1, 1))
        draw_text(549, 212.5, format_rp(biaya_spesial), 10.2, True, (1, 1, 1), align="right")
        note_ppn = (
            "*Harga setelah diskon, belum termasuk PPN"
            if pajak_pct > 0
            else "*Biaya spesial setelah diskon"
        )
        draw_text(318, 186, note_ppn, 7.2, False, gray_lbl)

    # 6. Catatan & tanda tangan
    draw_text(36, 146, "Catatan:", 8.2, True, dark_val)
    draw_text(36, 133, "1. Estimasi di atas merupakan perkiraan awal berdasarkan pemeriksaan visual.", 7.3, False, gray_lbl)
    draw_text(36, 121, "2. Biaya final dapat berubah sesuai hasil pembongkaran/pengecekan bengkel.", 7.3, False, gray_lbl)
    draw_text(36, 109, "3. Untuk proses klaim asuransi, mohon siapkan STNK, SIM, dan polis aktif.", 7.3, False, gray_lbl)
    draw_text(36, 97, "4. Lembar estimasi ini bukan merupakan kuitansi atau tagihan resmi.", 7.3, False, gray_lbl)

    draw_text(474, 144, f"{kota_ttd}, {tgl_pendek}", 8.0, False, dark_val, align="center")
    draw_text(474, 132, "Service Advisor / Pemeriksa", 7.8, False, gray_lbl, align="center")
    line(405, 92, 543, 92, 0.35, 0.38, 0.43, 0.7)
    draw_text(474, 80, _pdf_fit_text(nama_pemeriksa, 140, 8.2, True), 8.2, True, dark_val, align="center")

    # 7. Footer
    line(36, 52, 559, 52, 0.84, 0.86, 0.89, 0.6)
    draw_text(36, 39, f"Dokumen estimasi otomatis - Si Boka {cabang}", 7.1, False, (0.48, 0.50, 0.55))
    draw_text(559, 39, f"Dicetak: {timestamp_wib} WIB", 7.1, False, (0.48, 0.50, 0.55), align="right")

    stream_bytes = "\n".join(cmds).encode("latin-1")
    objects = [
        b"1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n",
        b"2 0 obj\n<< /Type /Pages /Kids [3 0 R] /Count 1 >>\nendobj\n",
        (
            b"3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
            b"/Resources << /Font << /F1 4 0 R /F2 5 0 R >> >> /Contents 6 0 R >>\nendobj\n"
        ),
        b"4 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>\nendobj\n",
        b"5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>\nendobj\n",
        (
            f"6 0 obj\n<< /Length {len(stream_bytes)} >>\nstream\n".encode("latin-1")
            + stream_bytes
            + b"\nendstream\nendobj\n"
        ),
    ]

    buf = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
    for obj in objects:
        offsets.append(len(buf))
        buf.extend(obj)
    xref_pos = len(buf)
    buf.extend(f"xref\n0 {len(objects) + 1}\n".encode("latin-1"))
    buf.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        buf.extend(f"{off:010d} 00000 n \n".encode("latin-1"))
    buf.extend(
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("latin-1")
    )
    return bytes(buf)


def build_estimasi_html(
    *,
    plat_nomor: str,
    vehicle_type: str,
    nama_pemilik: str,
    no_hp: str,
    nama_pemeriksa: str,
    npk_pemeriksa: str,
    cabang: str,
    timestamp_wib: str,
    panel_rows: List[Dict[str, Any]],
    total_harga: float,
    diskon_pct: float,
    nominal_diskon: float,
    biaya_spesial: float,
    include_ppn: bool,
    pajak_pct: float,
    nominal_ppn: float,
    total_akhir: float,
    promo: str = "",
    kontak_text: str = "",
    booking: str = "",
) -> str:
    tgl_pendek = timestamp_wib.split(" ")[0] if timestamp_wib else ""
    kota_ttd = extract_branch_city(cabang)
    logo_uri = get_image_data_uri("daihatsu.png")
    logo_html = (
        f'<img src="{logo_uri}" alt="Daihatsu" style="height:40px;margin-right:12px;background:#fff;padding:4px;border-radius:6px;">'
        if logo_uri
        else ""
    )

    tr_items = []
    ok_cnt = 0
    ng_cnt = 0
    for r in panel_rows:
        is_ng = str(r["Status"]).upper() == "NOT OK"
        if is_ng:
            ng_cnt += 1
            badge = '<span class="ng">NOT OK</span>'
        else:
            ok_cnt += 1
            badge = '<span class="ok">OK</span>'
        tr_items.append(
            f"<tr>"
            f"<td class='center'>{esc(r['No'])}</td>"
            f"<td>{esc(r['Panel'])}</td>"
            f"<td class='center'>{badge}</td>"
            f"<td class='right'>{esc(r['Biaya'])}</td>"
            f"</tr>"
        )
    rows_html = "\n".join(tr_items)

    if include_ppn:
        ppn_block = (
            f"<div class='sum-row bold'><span>Biaya Spesial</span><span>{esc(format_rp(biaya_spesial))}</span></div>"
            f"<div class='sum-row'><span>PPN ({pajak_pct:g}%)</span><span>+ {esc(format_rp(nominal_ppn))}</span></div>"
            f"<div class='sum-total'><span>TOTAL AKHIR (+PPN)</span><span>{esc(format_rp(total_akhir))}</span></div>"
        )
    else:
        note = "*Harga setelah diskon, belum termasuk PPN" if pajak_pct > 0 else "*Biaya spesial setelah diskon"
        ppn_block = (
            f"<div class='sum-total'><span>BIAYA SPESIAL</span><span>{esc(format_rp(biaya_spesial))}</span></div>"
            f"<div class='note-small'>{esc(note)}</div>"
        )

    promo_html = f"<div class='promo'>Promo: {esc(promo)}</div>" if promo else ""
    kontak_html = f"<div>Konsultasi / Klaim: {esc(kontak_text)}</div>" if kontak_text else ""
    booking_html = f"<div>Booking Service: {esc(booking)}</div>" if booking else ""

    return f"""<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="utf-8">
<style>
  body {{ font-family: Arial, sans-serif; color: #1f2937; margin: 0; padding: 12px; background: #fff; font-size: 12px; }}
  .toolbar {{ text-align: right; margin-bottom: 10px; }}
  .btn-print {{ background: #c62828; color: #fff; border: none; padding: 8px 16px; border-radius: 6px; cursor: pointer; font-weight: bold; font-size: 12px; }}
  .sheet {{ border: 1px solid #d1d5db; padding: 16px; border-radius: 6px; max-width: 780px; margin: 0 auto; }}
  .hdr {{ display: flex; align-items: center; justify-content: space-between; background: #c62828; color: #fff; padding: 12px 16px; border-radius: 6px; border-bottom: 4px solid #8e0000; }}
  .hdr-l {{ display: flex; align-items: center; }}
  .hdr h1 {{ margin: 0; font-size: 16px; }}
  .hdr p {{ margin: 2px 0 0; font-size: 11px; opacity: .92; }}
  .info {{ display: grid; grid-template-columns: 1fr 1fr; gap: 6px 20px; background: #f8f9fa; border: 1px solid #e5e7eb; border-left: 4px solid #c62828; padding: 10px 14px; margin: 12px 0; font-size: 11.5px; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 6px; font-size: 11px; }}
  th {{ background: #29303d; color: #fff; padding: 6px 8px; text-align: left; }}
  td {{ padding: 4px 8px; border-bottom: 1px solid #e5e7eb; }}
  tr:nth-child(even) td {{ background: #f9fafb; }}
  .center {{ text-align: center; }}
  .right {{ text-align: right; }}
  .ok {{ color: #1b5e20; font-weight: bold; }}
  .ng {{ color: #c62828; font-weight: bold; }}
  .grid-sum {{ display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-top: 12px; }}
  .box {{ border: 1px solid #d1d5db; padding: 10px; border-radius: 4px; background: #fafbfc; font-size: 11px; }}
  .promo {{ color: #c62828; font-weight: bold; margin: 6px 0; }}
  .sum-row {{ display: flex; justify-content: space-between; margin-bottom: 5px; }}
  .sum-row.bold {{ font-weight: bold; }}
  .sum-total {{ display: flex; justify-content: space-between; background: #c62828; color: #fff; padding: 7px 10px; font-weight: bold; font-size: 13px; border-radius: 3px; margin-top: 6px; }}
  .note-small {{ font-size: 10px; color: #6b7280; margin-top: 5px; }}
  .bottom {{ display: grid; grid-template-columns: 1.5fr 1fr; gap: 16px; margin-top: 14px; font-size: 10.5px; color: #4b5563; }}
  .sign {{ text-align: center; color: #111827; }}
  .sign-line {{ margin: 38px auto 4px; width: 150px; border-bottom: 1px solid #374151; }}
  @media print {{
    .toolbar {{ display: none; }}
    .sheet {{ border: none; padding: 0; }}
    body {{ padding: 0; }}
  }}
</style>
</head>
<body>
<div class="toolbar">
  <button class="btn-print" onclick="window.print()">Cetak / Save as PDF</button>
</div>
<div class="sheet">
  <div class="hdr">
    <div class="hdr-l">
      {logo_html}
      <div>
        <h1>SI BOKA - ESTIMASI BIAYA PERBAIKAN BODY</h1>
        <p>{esc(cabang)} | Body &amp; Paint Service</p>
      </div>
    </div>
    <div style="text-align:right;font-size:11px;">
      <strong>LEMBAR ESTIMASI</strong><br>Tanggal: {esc(tgl_pendek)}
    </div>
  </div>
  <div class="info">
    <div><strong>Plat Nomor:</strong> {esc(plat_nomor)}</div>
    <div><strong>Nama Pemilik:</strong> {esc(nama_pemilik)}</div>
    <div><strong>Tipe Kendaraan:</strong> {esc(vehicle_type)}</div>
    <div><strong>No. Telp / WA:</strong> {esc(no_hp)}</div>
    <div><strong>Pemeriksa (SA):</strong> {esc(nama_pemeriksa)} ({esc(npk_pemeriksa)})</div>
    <div><strong>Cabang:</strong> {esc(cabang)}</div>
  </div>
  <table>
    <thead>
      <tr>
        <th class="center" style="width:40px;">No</th>
        <th>Nama Panel</th>
        <th class="center" style="width:90px;">Status</th>
        <th class="right" style="width:120px;">Estimasi Biaya</th>
      </tr>
    </thead>
    <tbody>
      {rows_html}
    </tbody>
  </table>
  <div class="grid-sum">
    <div class="box">
      <strong>Ringkasan Kondisi Panel</strong><br>
      Panel OK: {ok_cnt} | Panel NOT OK: {ng_cnt}
      <hr style="border:none;border-top:1px solid #e5e7eb;margin:6px 0;">
      {promo_html}
      {kontak_html}
      {booking_html}
    </div>
    <div class="box" style="background:#fff;">
      <div class="sum-row"><span>Total Estimasi Normal</span><span>{esc(format_rp(total_harga))}</span></div>
      <div class="sum-row"><span>Diskon ({diskon_pct:g}%)</span><span style="color:#c62828;">- {esc(format_rp(nominal_diskon))}</span></div>
      <hr style="border:none;border-top:1px solid #d1d5db;margin:6px 0;">
      {ppn_block}
    </div>
  </div>
  <div class="bottom">
    <div>
      <strong>Catatan:</strong><br>
      1. Estimasi di atas merupakan perkiraan awal berdasarkan inspeksi visual.<br>
      2. Biaya final dapat berubah sesuai hasil pembongkaran / pengecekan bengkel.<br>
      3. Untuk proses klaim asuransi, siapkan STNK, SIM, dan polis aktif.<br>
      4. Lembar ini bukan kuitansi atau tagihan resmi.
    </div>
    <div class="sign">
      {esc(kota_ttd)}, {esc(tgl_pendek)}<br>Service Advisor / Pemeriksa
      <div class="sign-line"></div>
      <strong>{esc(nama_pemeriksa)}</strong>
    </div>
  </div>
</div>
</body>
</html>"""


# ==============================================================================
# LOGIKA DATA MASTER, PERHITUNGAN & UPLOAD
# ==============================================================================
def find_user_by_npk(df_users: pd.DataFrame, npk_input: str) -> Tuple[Optional[Dict[str, str]], str]:
    if df_users.empty:
        return None, "Data pengguna di sheet 'pengguna' masih kosong."

    cols = list(df_users.columns)
    npk_col = find_column(cols, exact_names=["npk"], keywords=["npk"]) or cols[0]
    nama_col = find_column(cols, exact_names=["nama pemeriksa", "nama"], keywords=["nama"])
    cabang_col = find_column(cols, exact_names=["cabang"], keywords=["cabang", "dealer"])
    wa_col = find_column(cols, exact_names=["no wa", "no hp", "whatsapp"], keywords=["wa", "hp", "telp"])
    role_col = find_column(cols, exact_names=["role", "jabatan"], keywords=["role", "jabatan"])
    status_col = find_column(cols, exact_names=["status"], keywords=["status"])

    target = normalize_npk(npk_input)
    if not target:
        return None, "Silakan masukkan NPK terlebih dahulu."

    series_npk = df_users[npk_col].apply(normalize_npk)
    matched = df_users[series_npk == target]

    if matched.empty and target.isdigit():
        target_num = target.lstrip("0") or "0"
        matched = df_users[series_npk.apply(lambda x: x.isdigit() and (x.lstrip("0") or "0") == target_num)]

    if matched.empty:
        return None, "Anda tidak memiliki akses aplikasi ini (NPK tidak ditemukan di sheet pengguna)."

    row = matched.iloc[0]
    status_val = str(row[status_col]).strip() if status_col else "AKTIF"
    if status_col and status_val and status_val.upper() not in ACTIVE_STATUS_VALUES:
        return None, f"Akun NPK {target} berstatus '{status_val}' (tidak aktif). Hubungi Admin."

    return {
        "npk": str(row[npk_col]).strip() or target,
        "nama": str(row[nama_col]).strip() if nama_col else target,
        "cabang": str(row[cabang_col]).strip() if cabang_col else "Astra Daihatsu Karawaci",
        "no_wa": str(row[wa_col]).strip() if wa_col else "",
        "role": str(row[role_col]).strip() if role_col else "",
        "status": status_val or "AKTIF",
    }, ""


def extract_vehicle_types(df_tipe: pd.DataFrame) -> List[str]:
    if df_tipe.empty:
        return []
    col = find_column(
        list(df_tipe.columns),
        exact_names=["type kendaraan", "tipe kendaraan"],
        keywords=["type", "tipe", "kendaraan", "model"],
    ) or df_tipe.columns[0]

    seen = set()
    result: List[str] = []
    for raw in df_tipe[col].tolist():
        item = collapse_ws(raw)
        if item and item.upper() not in seen:
            seen.add(item.upper())
            result.append(item)
    return result


def get_panel_prices_for_type(df_harga: pd.DataFrame, vehicle_type: str) -> Tuple[Dict[str, float], bool]:
    prices = {p["key"]: 0.0 for p in PANELS}
    if df_harga.empty:
        return prices, False

    cols = list(df_harga.columns)
    type_col = find_column(
        cols,
        exact_names=["type kendaraan", "tipe kendaraan"],
        keywords=["type", "tipe", "kendaraan", "model"],
    ) or cols[0]

    target_norm = collapse_ws(vehicle_type).upper()
    col_norm_series = df_harga[type_col].apply(lambda x: collapse_ws(x).upper())

    matched = df_harga[col_norm_series == target_norm]
    if matched.empty:
        partial = df_harga[col_norm_series.str.contains(re.escape(target_norm), na=False)]
        if len(partial) == 1:
            matched = partial
    if matched.empty:
        return prices, False

    row = matched.iloc[0]
    used_cols = {type_col}
    col_lower_map = {c.lower().strip(): c for c in cols if c not in used_cols}
    excludes = ("total", "ringkasan", "nilai", "unnamed")

    for p in PANELS:
        key = p["key"]
        if key in col_lower_map:
            col_name = col_lower_map[key]
            prices[key] = parse_number(row[col_name])
            used_cols.add(col_name)

    ordered_keys = [p["key"] for p in PANELS if p["key"] != "roof"] + ["roof"]
    for key in ordered_keys:
        if any(c.lower().strip() == key for c in used_cols):
            continue
        keywords = PANEL_KEYWORD_MAP[key]
        found_col = None
        for c in cols:
            if c in used_cols:
                continue
            c_low = c.lower().strip()
            if any(ex in c_low for ex in excludes):
                continue
            if any(kw in c_low for kw in keywords):
                found_col = c
                break
        if found_col is not None:
            prices[key] = parse_number(row[found_col])
            used_cols.add(found_col)

    if all(v == 0.0 for v in prices.values()) and len(cols) >= 17:
        for idx, p in enumerate(PANELS, start=1):
            prices[p["key"]] = parse_number(row[cols[idx]])

    return prices, True


def parse_informasi(df_info: pd.DataFrame) -> Dict[str, str]:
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

    cols = list(df_info.columns)
    fitur_col = find_column(cols, exact_names=["fitur", "nama fitur", "parameter"], keywords=["fitur", "param"])
    nilai_col = find_column(cols, exact_names=["nilai", "value"], keywords=["nilai", "value"])
    status_col = find_column(cols, exact_names=["status"], keywords=["status"])

    for _, row in df_info.iterrows():
        vals = [str(v).strip() for v in row.tolist()]
        if not any(vals):
            continue
        status_val = str(row[status_col]).strip() if status_col else "AKTIF"
        if status_col and status_val and status_val.upper() not in ACTIVE_STATUS_VALUES:
            continue

        key_text = (str(row[fitur_col]).strip().lower() if fitur_col else " ".join(vals[:2]).lower())
        val_candidate = (
            str(row[nilai_col]).strip()
            if nilai_col
            else (vals[2] if len(vals) > 2 and vals[2] else (vals[1] if len(vals) > 1 else ""))
        )

        if "diskon" in key_text:
            info["diskon"] = val_candidate
        elif "pajak" in key_text or "ppn" in key_text:
            info["pajak"] = val_candidate
        elif "promo" in key_text:
            info["promo"] = val_candidate
        elif "booking" in key_text:
            info["booking"] = val_candidate
        elif "kontak1" in key_text or ("kontak" in key_text and not info["kontak1"] and "kontak2" not in key_text):
            info["kontak1"] = val_candidate
        elif "kontak2" in key_text or "kontak" in key_text:
            info["kontak2"] = val_candidate
    return info


def calculate_totals(
    panel_status: Dict[str, str],
    panel_prices: Dict[str, float],
    info: Dict[str, str],
    include_ppn: bool,
) -> Dict[str, Any]:
    panel_rows: List[Dict[str, Any]] = []
    ng_items: List[Dict[str, Any]] = []
    total_harga = 0.0
    ok_count = 0
    ng_count = 0

    for idx, p in enumerate(PANELS, start=1):
        key = p["key"]
        status_val = "NOT OK" if str(panel_status.get(key, "OK")).upper() == "NOT OK" else "OK"
        harga_unit = float(panel_prices.get(key, 0.0) or 0.0)
        biaya_panel = harga_unit if status_val == "NOT OK" else 0.0
        if status_val == "NOT OK":
            ng_count += 1
            total_harga += biaya_panel
            ng_items.append({"key": key, "display": p["display"], "biaya": biaya_panel})
        else:
            ok_count += 1
        panel_rows.append(
            {
                "No": idx,
                "Key": key,
                "Panel": p["display"],
                "Status": status_val,
                "BiayaNum": biaya_panel,
                "Biaya": format_rp(biaya_panel),
            }
        )

    diskon_ratio, diskon_pct = parse_percent(info.get("diskon", "0"))
    nominal_diskon = float(round(total_harga * diskon_ratio))
    biaya_spesial = max(total_harga - nominal_diskon, 0.0)

    pajak_ratio, pajak_pct = parse_percent(info.get("pajak", "0"))
    apply_ppn = bool(include_ppn and pajak_pct > 0)
    nominal_ppn = float(round(biaya_spesial * pajak_ratio)) if apply_ppn else 0.0
    total_akhir = biaya_spesial + nominal_ppn

    return {
        "panel_rows": panel_rows,
        "ng_items": ng_items,
        "ok_count": ok_count,
        "ng_count": ng_count,
        "total_harga": total_harga,
        "diskon_pct": diskon_pct,
        "nominal_diskon": nominal_diskon,
        "biaya_spesial": biaya_spesial,
        "include_ppn": apply_ppn,
        "pajak_pct": pajak_pct,
        "nominal_ppn": nominal_ppn,
        "total_akhir": total_akhir,
    }


def build_pemeriksaan_payload(
    *,
    timestamp_wib: str,
    vehicle_type: str,
    user_info: Dict[str, str],
    plat_nomor: str,
    nama_pemilik: str,
    no_hp_wa: str,
    totals: Dict[str, Any],
) -> Tuple[Dict[str, Any], List[Any]]:
    panel_biaya_map = {r["Key"]: format_num_clean(r["BiayaNum"]) for r in totals["panel_rows"]}
    record: Dict[str, Any] = {
        "Tanggal": timestamp_wib,
        "Type Kendaraan": vehicle_type,
        "Nama Pemeriksa": user_info.get("nama", ""),
        "Cabang": user_info.get("cabang", ""),
        "Plat Nomor": plat_nomor,
        "Nama Pemilik": nama_pemilik,
        "No WA": no_hp_wa,
    }
    for p in PANELS:
        record[p["key"]] = panel_biaya_map.get(p["key"], 0)
    record.update(
        {
            "Total Estimasi": format_num_clean(totals["total_harga"]),
            "Diskon (%)": format_num_clean(totals["diskon_pct"]),
            "Nominal Diskon": format_num_clean(totals["nominal_diskon"]),
            "Biaya Spesial": format_num_clean(totals["biaya_spesial"]),
            "PPN (%)": format_num_clean(totals["pajak_pct"] if totals["include_ppn"] else 0),
            "Total Akhir": format_num_clean(totals["total_akhir"]),
        }
    )
    row_values = [record[col] for col in PEMERIKSAAN_COLUMNS]
    return record, row_values


def build_whatsapp_message(
    *,
    plat_nomor: str,
    vehicle_type: str,
    nama_pemilik: str,
    nama_pemeriksa: str,
    cabang: str,
    timestamp_wib: str,
    totals: Dict[str, Any],
    promo: str = "",
    kontak_text: str = "",
    booking: str = "",
) -> str:
    lines = [
        "*ESTIMASI BIAYA PERBAIKAN BODY - SI BOKA*",
        f"{cabang} | Body & Paint Service",
        f"Tanggal: {timestamp_wib} WIB",
        "",
        f"• Nama Pemilik: {nama_pemilik}",
        f"• Plat Nomor: {plat_nomor}",
        f"• Tipe Kendaraan: {vehicle_type}",
        f"• Pemeriksa (SA): {nama_pemeriksa}",
        "",
        f"*Panel Perlu Perbaikan ({totals['ng_count']} Panel):*",
    ]
    if totals["ng_items"]:
        for idx, item in enumerate(totals["ng_items"], start=1):
            lines.append(f"{idx}. {item['display']}: {format_rp(item['biaya'])}")
    else:
        lines.append("- Tidak ada panel NOT OK (seluruh 16 panel kondisi OK).")

    lines.extend(
        [
            "",
            f"Total Estimasi Normal: {format_rp(totals['total_harga'])}",
            f"Diskon ({totals['diskon_pct']:g}%): - {format_rp(totals['nominal_diskon'])}",
            f"*Biaya Spesial: {format_rp(totals['biaya_spesial'])}*",
        ]
    )
    if totals["include_ppn"]:
        lines.append(f"PPN ({totals['pajak_pct']:g}%): + {format_rp(totals['nominal_ppn'])}")
        lines.append(f"*TOTAL AKHIR (+PPN): {format_rp(totals['total_akhir'])}*")
    elif totals["pajak_pct"] > 0:
        lines.append("_(Harga setelah diskon, belum termasuk PPN)_")

    if promo:
        lines.append("")
        lines.append(f"Promo: {promo}")
    if kontak_text:
        lines.append(f"Konsultasi / Klaim: {kontak_text}")
    if booking:
        lines.append(f"Booking Service: {booking}")

    lines.extend(
        [
            "",
            "_Catatan: Estimasi awal berdasarkan inspeksi visual. Biaya final dapat menyesuaikan hasil pengecekan bengkel._",
        ]
    )
    return "\n".join(lines)


def ping_apps_script(apps_script_url: str, spreadsheet_id: str) -> Tuple[bool, str]:
    clean_url, err = normalize_apps_script_url(apps_script_url)
    if not clean_url:
        return False, err
    try:
        res, final_url, redirected_login = send_apps_script_request(
            "GET",
            clean_url,
            params={"action": "ping", "spreadsheetId": spreadsheet_id, "sheetName": SHEET_UPLOAD},
            timeout=20,
        )
    except requests.exceptions.RequestException as exc:
        return False, f"Gagal menghubungi Apps Script: {exc}"

    if redirected_login:
        return False, "Akses dialihkan ke login Google. Pastikan 'Who has access' = 'Anyone / Siapa saja'."
    text = res.text or ""
    if is_html_response(text):
        return False, classify_html_error(text, res.status_code, final_url)
    if res.status_code != 200:
        return False, f"HTTP {res.status_code}: {text[:200]}"
    try:
        data = res.json()
    except ValueError:
        return False, f"Respons bukan JSON valid: {text[:200]}"
    if data.get("success") is True or data.get("status") == "success":
        return True, (
            f"Terhubung! Versi: {data.get('version', '-')} | "
            f"Kolom: {data.get('totalColumns', '-')} | "
            f"Baris berikutnya: {data.get('nextRow', '-')}"
        )
    return False, str(data.get("error") or data.get("message") or data)


def upload_pemeriksaan(
    apps_script_url: str,
    spreadsheet_id: str,
    record: Dict[str, Any],
    row_values: List[Any],
) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
    clean_url, err = normalize_apps_script_url(apps_script_url)
    if not clean_url:
        return False, err, None

    payload = {
        "action": "append_pemeriksaan",
        "spreadsheetId": spreadsheet_id,
        "sheetName": SHEET_UPLOAD,
        "record": record,
        "rowValues": row_values,
    }
    try:
        res, final_url, redirected_login = send_apps_script_request(
            "POST",
            clean_url,
            params={"action": "append_pemeriksaan", "spreadsheetId": spreadsheet_id, "sheetName": SHEET_UPLOAD},
            body_bytes=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
            headers={"Content-Type": "text/plain;charset=utf-8"},
            timeout=30,
        )
    except requests.exceptions.RequestException as exc:
        return False, f"Gagal terhubung ke server Apps Script: {exc}", None

    if redirected_login:
        return (
            False,
            "Akses Web App dialihkan ke halaman login Google. Ubah akses deployment ke 'Anyone / Siapa saja'.",
            None,
        )

    text = res.text or ""
    if is_html_response(text):
        return False, classify_html_error(text, res.status_code, final_url), None
    if res.status_code != 200:
        return False, f"HTTP {res.status_code}: {text[:220]}", None

    try:
        res_json = res.json()
    except ValueError:
        return False, f"Respons Apps Script bukan JSON valid: {text[:220]}", None

    if res_json.get("success") is True or res_json.get("status") == "success":
        return True, str(res_json.get("message") or "Upload sukses."), res_json
    return False, str(res_json.get("error") or res_json.get("message") or res_json), res_json


def init_state() -> None:
    defaults: Dict[str, Any] = {
        "page": "login",
        "spreadsheet_id": _get_secret("SPREADSHEET_ID", DEFAULT_SPREADSHEET_ID),
        "apps_script_url": _get_secret("APPS_SCRIPT_URL", DEFAULT_APPS_SCRIPT_URL),
        "user_info": None,
        "npk_input": "",
        "selected_type": "",
        "plat_nomor": "",
        "no_hp": "",
        "nama_pemilik": "",
        "panel_status": {p["key"]: "OK" for p in PANELS},
        "panel_prices": {p["key"]: 0.0 for p in PANELS},
        "price_row_found": True,
        "include_ppn": False,
        "hasil_timestamp_wib": "",
        "upload_status": None,
        "last_uploaded_sig": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v
    for p in PANELS:
        rk = f"radio_{p['key']}"
        if rk not in st.session_state:
            st.session_state[rk] = st.session_state.panel_status.get(p["key"], "OK")


def set_all_panels_ok() -> None:
    st.session_state.panel_status = {p["key"]: "OK" for p in PANELS}
    for p in PANELS:
        st.session_state[f"radio_{p['key']}"] = "OK"
    st.session_state.upload_status = None
    st.session_state.last_uploaded_sig = None


def reset_inspection() -> None:
    st.session_state.plat_nomor = ""
    st.session_state.no_hp = ""
    st.session_state.nama_pemilik = ""
    set_all_panels_ok()
    st.session_state.include_ppn = False
    st.session_state.price_row_found = True
    st.session_state.hasil_timestamp_wib = ""
    st.session_state.upload_status = None
    st.session_state.last_uploaded_sig = None
    st.session_state.page = "login"


def go_to_page(target_page: str) -> None:
    if target_page == "hasil":
        st.session_state.hasil_timestamp_wib = dt.datetime.now(WIB_TZ).strftime("%Y-%m-%d %H:%M:%S")
    st.session_state.page = target_page


# ==============================================================================
# UI STREAMLIT
# ==============================================================================
def main() -> None:
    st.set_page_config(
        page_title="Si Boka - Estimasi Biaya Perbaikan Body",
        page_icon="🚗",
        layout="wide",
        initial_sidebar_state="collapsed",
    )
    init_state()

    spreadsheet_id = st.session_state.spreadsheet_id
    apps_script_url = st.session_state.apps_script_url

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
        .status-ok { color: #2e7d32; font-weight: 700; }
        .status-ng { color: #c62828; font-weight: 700; }
        .summary-box {
            background: #f8f9fa;
            border-left: 4px solid #c62828;
            padding: 0.9rem 1.1rem;
            border-radius: 6px;
            margin-bottom: 1rem;
            color: #1f2937;
        }
        .panel-badge-ok {
            background: #e8f5e9;
            color: #2e7d32;
            border: 1px solid #a5d6a7;
            border-radius: 8px;
            padding: 0.85rem 0.5rem;
            text-align: center;
            font-weight: 700;
            margin-bottom: 0.45rem;
        }
        .panel-badge-ng {
            background: #ffebee;
            color: #c62828;
            border: 1px solid #ef9a9a;
            border-radius: 8px;
            padding: 0.85rem 0.5rem;
            text-align: center;
            font-weight: 700;
            margin-bottom: 0.45rem;
        }
        .promo-banner {
            background: #fff8e1;
            border: 1px solid #ffe082;
            border-left: 4px solid #f57c00;
            padding: 0.7rem 1rem;
            border-radius: 6px;
            margin-bottom: 1rem;
            color: #4e342e;
            font-weight: 600;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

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
                <h2>Si Boka — Estimasi Biaya Perbaikan Body</h2>
                <p>Astra Daihatsu Karawaci • Terhubung ke Database Google Sheets</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with st.spinner("Memuat database Google Sheets..."):
        try:
            df_tipe_raw = load_sheet_df(spreadsheet_id, SHEET_TIPE)
            df_harga_raw = load_sheet_df(spreadsheet_id, SHEET_HARGA)
            df_info_raw = load_sheet_df(spreadsheet_id, SHEET_INFO)
            df_users_raw = load_sheet_df(spreadsheet_id, SHEET_PENGGUNA)
            df_pemeriksaan_raw = load_sheet_df(spreadsheet_id, SHEET_UPLOAD)
            db_ok = True
            db_err = ""
        except Exception as exc:
            db_ok = False
            db_err = str(exc)
            df_tipe_raw = df_harga_raw = df_info_raw = df_users_raw = df_pemeriksaan_raw = pd.DataFrame()

    df_tipe = clean_table_df(df_tipe_raw, exact_names=["type kendaraan"], keywords=["type", "tipe"])
    df_harga = clean_table_df(df_harga_raw, exact_names=["type kendaraan"], keywords=["type", "tipe"])
    df_info = clean_table_df(df_info_raw, exact_names=["fitur", "kode"], keywords=["fitur"])
    df_users = clean_table_df(df_users_raw, exact_names=["npk"], keywords=["npk"])
    df_pemeriksaan = clean_table_df(
        df_pemeriksaan_raw, exact_names=["tanggal", "plat nomor"], keywords=["tanggal", "plat"]
    )

    info = parse_informasi(df_info)
    kontak_list = [x for x in [info.get("kontak1", ""), info.get("kontak2", "")] if x]
    kontak_text = " / ".join(kontak_list)
    promo_text = info.get("promo", "")
    booking_text = info.get("booking", "")

    vehicle_types = extract_vehicle_types(df_tipe)
    if not vehicle_types and not df_harga.empty:
        vehicle_types = extract_vehicle_types(df_harga)

    # Sidebar status & konfigurasi Apps Script
    with st.sidebar:
        st.subheader("Status Database")
        st.markdown(
            f"[Buka Google Spreadsheet](https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit)"
        )
        if st.button("🔄 Refresh Database", use_container_width=True):
            load_sheet_df.clear()
            st.rerun()

        st.markdown("---")
        st.caption("Ringkasan tab terhubung:")
        st.write(f"- `{SHEET_TIPE}`: {len(df_tipe)} baris")
        st.write(f"- `{SHEET_HARGA}`: {len(df_harga)} baris")
        st.write(f"- `{SHEET_INFO}`: {len(df_info)} baris")
        st.write(f"- `{SHEET_PENGGUNA}`: {len(df_users)} pengguna")
        st.write(f"- `{SHEET_UPLOAD}`: {len(df_pemeriksaan)} riwayat")

        if db_ok:
            st.success("Database Google Sheets aktif.")
        else:
            st.error(f"Gagal memuat database: {db_err}")

        st.markdown("---")
        st.subheader("Koneksi Upload (Apps Script)")
        url_input = st.text_input(
            "URL Web App (/exec)",
            value=apps_script_url,
            placeholder="https://script.google.com/macros/s/.../exec",
            help="Isi URL deployment Web App '/exec' dari Kode.gs v2 atau atur melalui st.secrets['APPS_SCRIPT_URL'].",
        ).strip()
        if url_input != apps_script_url:
            st.session_state.apps_script_url = url_input
            apps_script_url = url_input

        if st.button("🔌 Tes Koneksi Apps Script", use_container_width=True):
            with st.spinner("Menguji koneksi Web App..."):
                ok_ping, msg_ping = ping_apps_script(apps_script_url, spreadsheet_id)
            if ok_ping:
                st.success(msg_ping)
            else:
                st.error(msg_ping)

        if st.session_state.user_info:
            ui = st.session_state.user_info
            st.markdown("---")
            st.caption(f"Login sebagai: **{ui['nama']}** (`{ui['npk']}`)")
            st.button("🚪 Reset / Pemeriksaan Baru", on_click=reset_inspection, use_container_width=True)

    if not db_ok:
        st.error(
            f"Tidak dapat membaca database Google Sheets. Pastikan sheet dibagikan minimal "
            f"'Anyone with the link - Viewer'.\n\nDetail: {db_err}"
        )

    if promo_text:
        st.markdown(
            f'<div class="promo-banner">🎉 Promo Aktif: {esc(promo_text)}</div>',
            unsafe_allow_html=True,
        )

    # Guard bila halaman aktif membutuhkan sesi user_info tetapi kosong
    if st.session_state.page != "login" and not st.session_state.user_info:
        st.session_state.page = "login"

    # ==========================================================================
    # HALAMAN 1: LOGIN & IDENTITAS KENDARAAN
    # ==========================================================================
    if st.session_state.page == "login":
        st.subheader("1. Login Pemeriksa & Data Kendaraan")

        with st.form("form_login_kendaraan", clear_on_submit=False):
            c1, c2 = st.columns(2)
            with c1:
                npk_val = st.text_input(
                    "NPK Pemeriksa *",
                    value=st.session_state.npk_input,
                    placeholder="Contoh: 60211",
                )
                default_type_idx = 0
                if st.session_state.selected_type in vehicle_types:
                    default_type_idx = vehicle_types.index(st.session_state.selected_type)
                type_val = st.selectbox(
                    "Tipe Kendaraan *",
                    options=vehicle_types if vehicle_types else ["-- Data tipe kendaraan kosong --"],
                    index=default_type_idx if vehicle_types else 0,
                    disabled=not bool(vehicle_types),
                )
                plat_val = st.text_input(
                    "Plat Nomor *",
                    value=st.session_state.plat_nomor,
                    placeholder="Contoh: B 1234 XYZ",
                )
            with c2:
                nama_pemilik_val = st.text_input(
                    "Nama Pemilik / Customer *",
                    value=st.session_state.nama_pemilik,
                    placeholder="Contoh: Budi Santoso",
                )
                no_hp_val = st.text_input(
                    "No. Telp / WhatsApp Pemilik *",
                    value=st.session_state.no_hp,
                    placeholder="Contoh: 081234567890",
                )
                st.caption(
                    f"Info Tarif Aktif: Diskon **{parse_percent(info.get('diskon', '0'))[1]:g}%** | "
                    f"PPN **{parse_percent(info.get('pajak', '0'))[1]:g}%**"
                )

            submitted = st.form_submit_button(
                "Lanjut ke Pemeriksaan 16 Panel →",
                type="primary",
                use_container_width=True,
                disabled=not db_ok,
            )

        if submitted:
            st.session_state.npk_input = npk_val.strip()
            user, user_err = find_user_by_npk(df_users, npk_val)
            plat_clean = normalize_plat(plat_val)
            pemilik_clean = collapse_ws(nama_pemilik_val)
            wa_clean = normalize_phone_wa(no_hp_val)

            errors: List[str] = []
            if user is None:
                errors.append(user_err)
            if not vehicle_types or not type_val or type_val.startswith("--"):
                errors.append("Tipe kendaraan belum tersedia atau belum dipilih.")
            if not plat_clean:
                errors.append("Plat nomor wajib diisi.")
            if not pemilik_clean:
                errors.append("Nama pemilik wajib diisi.")
            if len(wa_clean) < 9:
                errors.append("No. Telp / WhatsApp pemilik tidak valid (minimal 9 digit).")

            if errors:
                for e in errors:
                    st.error(e)
            else:
                prices, found_row = get_panel_prices_for_type(df_harga, type_val)
                st.session_state.user_info = user
                st.session_state.selected_type = type_val
                st.session_state.plat_nomor = plat_clean
                st.session_state.nama_pemilik = pemilik_clean
                st.session_state.no_hp = wa_clean
                st.session_state.panel_prices = prices
                st.session_state.price_row_found = found_row
                st.session_state.upload_status = None
                st.session_state.last_uploaded_sig = None
                st.session_state.page = "pemeriksaan"
                st.rerun()

        if not df_pemeriksaan.empty:
            with st.expander(f"Riwayat Pemeriksaan Tersimpan ({len(df_pemeriksaan)} data)"):
                st.dataframe(df_pemeriksaan, use_container_width=True, hide_index=True)

    # ==========================================================================
    # HALAMAN 2: PEMERIKSAAN 16 PANEL BODY
    # ==========================================================================
    elif st.session_state.page == "pemeriksaan":
        user = st.session_state.user_info
        st.subheader("2. Pemeriksaan 16 Panel Body")

        st.markdown(
            f"""
            <div class="summary-box">
                <strong>Pemeriksa:</strong> {esc(user['nama'])} ({esc(user['npk'])}) &nbsp;|&nbsp;
                <strong>Cabang:</strong> {esc(user['cabang'])}<br>
                <strong>Kendaraan:</strong> {esc(st.session_state.selected_type)} &nbsp;|&nbsp;
                <strong>Plat:</strong> {esc(st.session_state.plat_nomor)} &nbsp;|&nbsp;
                <strong>Pemilik:</strong> {esc(st.session_state.nama_pemilik)} ({esc(st.session_state.no_hp)})
            </div>
            """,
            unsafe_allow_html=True,
        )

        if not st.session_state.price_row_found:
            st.warning(
                f"Daftar harga untuk tipe kendaraan **{st.session_state.selected_type}** belum ditemukan di tab "
                f"`{SHEET_HARGA}`. Biaya panel sementara bernilai Rp. 0."
            )

        nav1, nav2, nav3 = st.columns([2, 2, 2])
        with nav1:
            st.button("← Ubah Data Kendaraan", on_click=go_to_page, args=("login",), use_container_width=True)
        with nav2:
            st.button("🔄 Reset Semua Panel OK", on_click=set_all_panels_ok, use_container_width=True)
        with nav3:
            st.button(
                "Hitung & Lihat Estimasi →",
                type="primary",
                on_click=go_to_page,
                args=("hasil",),
                use_container_width=True,
            )

        st.markdown("---")
        cols_per_row = 4
        for start in range(0, len(PANELS), cols_per_row):
            cols = st.columns(cols_per_row)
            for col_idx, panel in enumerate(PANELS[start : start + cols_per_row]):
                key = panel["key"]
                rk = f"radio_{key}"
                if rk not in st.session_state:
                    st.session_state[rk] = st.session_state.panel_status.get(key, "OK")
                cur_status = st.session_state[rk]
                harga_panel = float(st.session_state.panel_prices.get(key, 0.0) or 0.0)

                with cols[col_idx]:
                    with st.container(border=True):
                        st.markdown(f"**{start + col_idx + 1}. {panel['label']}**")
                        img_name = panel["ok_img"] if cur_status == "OK" else panel["ng_img"]
                        img_path = get_asset_path(img_name)
                        if img_path:
                            st.image(img_path, use_container_width=True)
                        else:
                            badge_cls = "panel-badge-ok" if cur_status == "OK" else "panel-badge-ng"
                            badge_txt = "✓ KONDISI OK" if cur_status == "OK" else "✗ NOT OK"
                            st.markdown(
                                f'<div class="{badge_cls}">{badge_txt}</div>',
                                unsafe_allow_html=True,
                            )

                        chosen = st.radio(
                            f"Status {panel['display']}",
                            options=["OK", "NOT OK"],
                            horizontal=True,
                            key=rk,
                            label_visibility="collapsed",
                        )
                        st.session_state.panel_status[key] = chosen

                        if chosen == "NOT OK":
                            st.markdown(
                                f'<span class="status-ng">Biaya: {esc(format_rp(harga_panel))}</span>',
                                unsafe_allow_html=True,
                            )
                        else:
                            st.caption(f"Tarif: {format_rp(harga_panel)}")

        st.markdown("---")
        pajak_pct_avail = parse_percent(info.get("pajak", "0"))[1]
        if pajak_pct_avail > 0:
            st.checkbox(
                f"Sertakan PPN ({pajak_pct_avail:g}%) dalam Total Akhir",
                key="include_ppn",
            )
        else:
            st.session_state.include_ppn = False

        totals = calculate_totals(
            st.session_state.panel_status,
            st.session_state.panel_prices,
            info,
            st.session_state.include_ppn,
        )

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Panel NOT OK", f"{totals['ng_count']} / {len(PANELS)}")
        m2.metric("Estimasi Normal", format_rp(totals["total_harga"]))
        m3.metric(f"Biaya Spesial (-{totals['diskon_pct']:g}%)", format_rp(totals["biaya_spesial"]))
        m4.metric(
            f"Total Akhir{' (+PPN)' if totals['include_ppn'] else ''}",
            format_rp(totals["total_akhir"]),
        )

        st.button(
            "Lihat Hasil Estimasi & Simpan →",
            type="primary",
            on_click=go_to_page,
            args=("hasil",),
            use_container_width=True,
        )

    # ==========================================================================
    # HALAMAN 3: HASIL ESTIMASI, PDF, WHATSAPP & UPLOAD
    # ==========================================================================
    elif st.session_state.page == "hasil":
        user = st.session_state.user_info
        if not st.session_state.hasil_timestamp_wib:
            st.session_state.hasil_timestamp_wib = dt.datetime.now(WIB_TZ).strftime("%Y-%m-%d %H:%M:%S")
        timestamp_wib = st.session_state.hasil_timestamp_wib

        pajak_pct_avail = parse_percent(info.get("pajak", "0"))[1]
        if pajak_pct_avail > 0:
            st.checkbox(
                f"Sertakan PPN ({pajak_pct_avail:g}%) pada dokumen & simpanan",
                key="include_ppn",
            )
        else:
            st.session_state.include_ppn = False

        totals = calculate_totals(
            st.session_state.panel_status,
            st.session_state.panel_prices,
            info,
            st.session_state.include_ppn,
        )

        st.subheader("3. Hasil Estimasi Biaya Perbaikan Body")
        st.markdown(
            f"""
            <div class="summary-box">
                <strong>Plat Nomor:</strong> {esc(st.session_state.plat_nomor)} &nbsp;|&nbsp;
                <strong>Tipe:</strong> {esc(st.session_state.selected_type)} &nbsp;|&nbsp;
                <strong>Pemilik:</strong> {esc(st.session_state.nama_pemilik)} ({esc(st.session_state.no_hp)})<br>
                <strong>Pemeriksa (SA):</strong> {esc(user['nama'])} ({esc(user['npk'])}) &nbsp;|&nbsp;
                <strong>Cabang:</strong> {esc(user['cabang'])} &nbsp;|&nbsp;
                <strong>Waktu:</strong> {esc(timestamp_wib)} WIB
            </div>
            """,
            unsafe_allow_html=True,
        )

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Total Estimasi Normal", format_rp(totals["total_harga"]))
        k2.metric(f"Diskon ({totals['diskon_pct']:g}%)", f"- {format_rp(totals['nominal_diskon'])}")
        k3.metric("Biaya Spesial", format_rp(totals["biaya_spesial"]))
        if totals["include_ppn"]:
            k4.metric(
                f"Total Akhir (+PPN {totals['pajak_pct']:g}%)",
                format_rp(totals["total_akhir"]),
            )
        else:
            k4.metric("Total Akhir (Tanpa PPN)", format_rp(totals["total_akhir"]))

        display_df = pd.DataFrame(
            [
                {
                    "No": r["No"],
                    "Nama Panel": r["Panel"],
                    "Status": r["Status"],
                    "Estimasi Biaya": r["Biaya"],
                }
                for r in totals["panel_rows"]
            ]
        )
        st.dataframe(display_df, use_container_width=True, hide_index=True)

        # Signature untuk mencegah duplikasi upload data yang sama
        upload_sig = (
            st.session_state.plat_nomor,
            st.session_state.selected_type,
            st.session_state.nama_pemilik,
            st.session_state.no_hp,
            tuple((r["Key"], r["Status"], r["BiayaNum"]) for r in totals["panel_rows"]),
            totals["include_ppn"],
            totals["total_akhir"],
        )

        record, row_values = build_pemeriksaan_payload(
            timestamp_wib=timestamp_wib,
            vehicle_type=st.session_state.selected_type,
            user_info=user,
            plat_nomor=st.session_state.plat_nomor,
            nama_pemilik=st.session_state.nama_pemilik,
            no_hp_wa=st.session_state.no_hp,
            totals=totals,
        )

        pdf_bytes = build_estimasi_pdf(
            plat_nomor=st.session_state.plat_nomor,
            vehicle_type=st.session_state.selected_type,
            nama_pemilik=st.session_state.nama_pemilik,
            no_hp=st.session_state.no_hp,
            nama_pemeriksa=user["nama"],
            npk_pemeriksa=user["npk"],
            cabang=user["cabang"],
            timestamp_wib=timestamp_wib,
            panel_rows=totals["panel_rows"],
            total_harga=totals["total_harga"],
            diskon_pct=totals["diskon_pct"],
            nominal_diskon=totals["nominal_diskon"],
            biaya_spesial=totals["biaya_spesial"],
            include_ppn=totals["include_ppn"],
            pajak_pct=totals["pajak_pct"],
            nominal_ppn=totals["nominal_ppn"],
            total_akhir=totals["total_akhir"],
            promo=promo_text,
            kontak_text=kontak_text,
            booking=booking_text,
        )

        html_doc = build_estimasi_html(
            plat_nomor=st.session_state.plat_nomor,
            vehicle_type=st.session_state.selected_type,
            nama_pemilik=st.session_state.nama_pemilik,
            no_hp=st.session_state.no_hp,
            nama_pemeriksa=user["nama"],
            npk_pemeriksa=user["npk"],
            cabang=user["cabang"],
            timestamp_wib=timestamp_wib,
            panel_rows=totals["panel_rows"],
            total_harga=totals["total_harga"],
            diskon_pct=totals["diskon_pct"],
            nominal_diskon=totals["nominal_diskon"],
            biaya_spesial=totals["biaya_spesial"],
            include_ppn=totals["include_ppn"],
            pajak_pct=totals["pajak_pct"],
            nominal_ppn=totals["nominal_ppn"],
            total_akhir=totals["total_akhir"],
            promo=promo_text,
            kontak_text=kontak_text,
            booking=booking_text,
        )

        safe_plat = re.sub(r"[^A-Za-z0-9]+", "_", st.session_state.plat_nomor).strip("_") or "UNIT"
        tgl_file = timestamp_wib.split(" ")[0].replace("-", "")

        wa_msg = build_whatsapp_message(
            plat_nomor=st.session_state.plat_nomor,
            vehicle_type=st.session_state.selected_type,
            nama_pemilik=st.session_state.nama_pemilik,
            nama_pemeriksa=user["nama"],
            cabang=user["cabang"],
            timestamp_wib=timestamp_wib,
            totals=totals,
            promo=promo_text,
            kontak_text=kontak_text,
            booking=booking_text,
        )
        wa_digits = normalize_phone_wa(st.session_state.no_hp)
        wa_url = f"https://wa.me/{wa_digits}?text={urllib.parse.quote(wa_msg)}"

        st.markdown("---")
        act1, act2, act3, act4 = st.columns(4)
        with act1:
            already_uploaded = st.session_state.last_uploaded_sig == upload_sig
            if st.button(
                "✓ Sudah Tersimpan" if already_uploaded else "💾 Simpan ke Google Sheets",
                type="primary",
                disabled=already_uploaded,
                use_container_width=True,
            ):
                if not apps_script_url:
                    st.warning(
                        "URL Web App Apps Script (`/exec`) belum diisi. Silakan isi di sidebar kiri "
                        "atau melalui `st.secrets['APPS_SCRIPT_URL']`."
                    )
                else:
                    with st.spinner("Menyimpan data pemeriksaan ke Google Sheets..."):
                        ok_up, msg_up, _ = upload_pemeriksaan(
                            apps_script_url, spreadsheet_id, record, row_values
                        )
                    st.session_state.upload_status = (ok_up, msg_up)
                    if ok_up:
                        st.session_state.last_uploaded_sig = upload_sig
                        load_sheet_df.clear()
                        st.rerun()
        with act2:
            st.download_button(
                "📄 Download PDF (A4)",
                data=pdf_bytes,
                file_name=f"Estimasi_{safe_plat}_{tgl_file}.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        with act3:
            st.download_button(
                "🌐 Download HTML",
                data=html_doc.encode("utf-8"),
                file_name=f"Estimasi_{safe_plat}_{tgl_file}.html",
                mime="text/html",
                use_container_width=True,
            )
        with act4:
            if wa_digits:
                st.link_button("📲 Kirim via WhatsApp", wa_url, use_container_width=True)
            else:
                st.button("📲 Kirim via WhatsApp", disabled=True, use_container_width=True)

        if st.session_state.upload_status is not None:
            ok_flag, msg_text = st.session_state.upload_status
            if ok_flag:
                st.success(f"Data berhasil disimpan ke tab `{SHEET_UPLOAD}`: {msg_text}")
            else:
                st.error(f"Gagal menyimpan data ke Google Sheets: {msg_text}")

        with st.expander("Preview & Cetak Lembar Estimasi (HTML / Print PDF)"):
            components.html(html_doc, height=840, scrolling=True)

        with st.expander("Salin Teks Ringkasan WhatsApp"):
            st.text_area("Pesan WhatsApp", value=wa_msg, height=240, label_visibility="collapsed")

        st.markdown("---")
        b1, b2 = st.columns(2)
        with b1:
            st.button(
                "← Kembali Edit Panel",
                on_click=go_to_page,
                args=("pemeriksaan",),
                use_container_width=True,
            )
        with b2:
            st.button(
                "🆕 Pemeriksaan Baru",
                on_click=reset_inspection,
                use_container_width=True,
            )


if __name__ == "__main__":
    main()
