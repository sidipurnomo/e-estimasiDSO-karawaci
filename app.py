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
DEFAULT_APPS_SCRIPT_URL = ""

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
    text = resp.text or ""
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

    draw_text(474, 144, f"Karawaci, {tgl_pendek}", 8.0, False, dark_val, align="center")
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

    ppn_block = ""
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
      Karawaci, {esc(tgl_pendek)}<br>Service Advisor / Pemeriksa
      <div class="sign-line"></div>
      <strong>{esc(nama_pemeriksa)}</strong>
    </div>
  </div>
</div>
</body>
</html>"""


# ==============================================================================
# LOGIKA DATA MASTER & UPLOAD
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
        "selected_type": "",
        "plat_nomor": "",
        "no_hp": "",
        "nama_pemilik": "",
        "panel_status": {p["key"]: "OK" for p in PANELS},
        "panel_prices": {p["key"]: 0.0 for p in PANELS},
        "price_row_found": True,
        "include_ppn": False,
        "upload_status": None,
        "last_uploaded_sig": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def set_all_panels_ok() -> None:
    st.session_state.panel_status = {p["key"]: "OK" for p in PANELS}
    for p in PANELS:
        st.session_state[f"radio_{p['key']}"] = "OK"


def reset_inspection() -> None:
    st.session_state.plat_nomor = ""
    st.session_state.no_hp = ""
    st.session_state.nama_pemilik = ""
    set_all_panels_ok()
    st.session_state.upload_status = None
    st.session_state.last_uploaded_sig = None
    st.session_state.include_ppn = False
    st.session_state.price_row_found = True
    st.session_state.page = "login"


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
        st.write(
