import io
import os
import re
import tempfile
from datetime import datetime
from urllib.parse import unquote, urljoin
from concurrent.futures import ThreadPoolExecutor, as_completed
import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from fpdf import FPDF
import streamlit as st
from sklearn.neighbors import BallTree

# ==========================================================
# KONFIGURASI HALAMAN & GOOGLE DRIVE / SPREADSHEET
# ==========================================================
st.set_page_config(
    page_title="GPS → POI Indonesia | Project Analyst Behavior Driver",
    page_icon="📍",
    layout="wide",
    initial_sidebar_state="collapsed",
)

DRIVE_FILE_ID = st.secrets.get("DRIVE_FILE_ID", "1gvDTMiAJ4eBcoPtwxSUlXGRspQRA_55x")
DEFAULT_INTERNAL_POI_CSV = (
    "https://docs.google.com/spreadsheets/d/e/"
    "2PACX-1vSZuQS_ZCM1vq6Lyebs5be14bNRoNUnRlac9A38EyLjTNn9Ecl816SY_HT7Yx_9zVvw-RQFiw-1yySS/"
    "pub?gid=0&single=true&output=csv"
)
INTERNAL_POI_URL = st.secrets.get("INTERNAL_POI_CSV_URL", DEFAULT_INTERNAL_POI_CSV)
DEFAULT_INTERNAL_RADIUS_M = 500.0

CSV_PATH = "poi_indonesia_all.csv"
PARQUET_PATH = "poi_indonesia_all.parquet"
META_PATH = "poi_cols.txt"


# ==========================================================
# CUSTOM CSS (MODERN LOGISTICS COMMAND-CENTER UI)
# ==========================================================
def inject_custom_css():
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

        html, body, [class*="css"] {
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        }

        #MainMenu {visibility: hidden;}
        footer {visibility: hidden;}
        header {background: transparent !important;}

        .block-container {
            padding-top: 1.8rem !important;
            padding-bottom: 3rem !important;
            max-width: 1220px !important;
        }

        .hero-card {
            background: linear-gradient(135deg, rgba(15, 23, 42, 0.96) 0%, rgba(30, 41, 59, 0.92) 55%, rgba(17, 24, 39, 0.98) 100%);
            border: 1px solid rgba(56, 189, 248, 0.25);
            border-radius: 20px;
            padding: 1.9rem 2.2rem;
            margin-bottom: 1.4rem;
            box-shadow: 0 20px 50px -20px rgba(14, 165, 233, 0.22);
            position: relative;
            overflow: hidden;
        }
        .hero-card::before {
            content: "";
            position: absolute;
            top: -40%;
            right: -10%;
            width: 340px;
            height: 340px;
            background: radial-gradient(circle, rgba(56, 189, 248, 0.18) 0%, rgba(99, 102, 241, 0.05) 50%, transparent 70%);
            pointer-events: none;
        }
        .hero-badge-row {
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            margin-bottom: 0.85rem;
        }
        .hero-badge {
            display: inline-flex;
            align-items: center;
            gap: 8px;
            background: rgba(16, 185, 129, 0.14);
            border: 1px solid rgba(16, 185, 129, 0.4);
            color: #6ee7b7;
            padding: 5px 13px;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 600;
            letter-spacing: 0.02em;
        }
        .hero-badge.yellow {
            background: rgba(250, 204, 21, 0.14);
            border-color: rgba(250, 204, 21, 0.45);
            color: #fde047;
        }
        .hero-dot {
            width: 8px;
            height: 8px;
            border-radius: 50%;
            background: #10b981;
            box-shadow: 0 0 10px #10b981;
            display: inline-block;
        }
        .hero-dot.yellow {
            background: #facc15;
            box-shadow: 0 0 10px #facc15;
        }
        .hero-title {
            font-size: 2.1rem;
            font-weight: 800;
            line-height: 1.2;
            margin: 0 0 0.4rem 0;
            background: linear-gradient(90deg, #f8fafc 0%, #bae6fd 60%, #a5b4fc 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }
        .hero-sub {
            color: #cbd5e1;
            font-size: 0.96rem;
            line-height: 1.55;
            margin: 0;
            max-width: 800px;
        }
        .hero-steps {
            display: flex;
            flex-wrap: wrap;
            gap: 10px;
            margin-top: 1.1rem;
        }
        .step-pill {
            background: rgba(255, 255, 255, 0.05);
            border: 1px solid rgba(148, 163, 184, 0.2);
            color: #e2e8f0;
            font-size: 0.8rem;
            font-weight: 500;
            padding: 5px 12px;
            border-radius: 10px;
        }
        .step-pill b { color: #38bdf8; }

        [data-testid="stFileUploaderDropzone"] {
            border: 2px dashed rgba(56, 189, 248, 0.45) !important;
            border-radius: 16px !important;
            background: rgba(15, 23, 42, 0.45) !important;
            padding: 1.35rem 1.2rem !important;
            transition: all 0.2s ease !important;
        }
        [data-testid="stFileUploaderDropzone"]:hover {
            border-color: rgba(56, 189, 248, 0.85) !important;
            background: rgba(30, 41, 59, 0.6) !important;
        }

        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(4, 1fr);
            gap: 14px;
            margin: 1rem 0 1.2rem 0;
        }
        @media (max-width: 768px) {
            .kpi-grid { grid-template-columns: repeat(2, 1fr); }
        }
        .kpi-card {
            background: rgba(15, 23, 42, 0.78);
            border: 1px solid rgba(148, 163, 184, 0.18);
            border-radius: 16px;
            padding: 1.05rem 1.2rem;
        }
        .kpi-card.blue   { border-top: 3px solid #38bdf8; }
        .kpi-card.violet { border-top: 3px solid #818cf8; }
        .kpi-card.green  { border-top: 3px solid #10b981; }
        .kpi-card.yellow { border-top: 3px solid #facc15; }
        .kpi-card.rose   { border-top: 3px solid #f43f5e; }

        .kpi-label {
            color: #94a3b8;
            font-size: 0.76rem;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            margin-bottom: 0.3rem;
        }
        .kpi-value {
            color: #f8fafc;
            font-size: 1.85rem;
            font-weight: 800;
            line-height: 1.15;
            margin-bottom: 0.2rem;
        }
        .kpi-note {
            color: #cbd5e1;
            font-size: 0.77rem;
        }

        .insight-box {
            background: linear-gradient(135deg, rgba(30, 41, 59, 0.85) 0%, rgba(15, 23, 42, 0.92) 100%);
            border: 1px solid rgba(99, 102, 241, 0.35);
            border-left: 4px solid #6366f1;
            border-radius: 14px;
            padding: 1.1rem 1.3rem;
            margin-bottom: 1.2rem;
            color: #e2e8f0;
            font-size: 0.9rem;
            line-height: 1.65;
        }
        .insight-box b { color: #f8fafc; }
        .insight-title {
            font-size: 0.82rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            color: #a5b4fc;
            margin-bottom: 0.45rem;
        }

        .match-wrap {
            background: rgba(15, 23, 42, 0.72);
            border: 1px solid rgba(148, 163, 184, 0.18);
            border-radius: 14px;
            padding: 0.8rem 1.1rem;
            margin-bottom: 1.15rem;
        }
        .match-head {
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-size: 0.84rem;
            color: #e2e8f0;
            margin-bottom: 0.45rem;
        }
        .match-bar-bg {
            width: 100%;
            height: 8px;
            background: rgba(148, 163, 184, 0.2);
            border-radius: 999px;
            overflow: hidden;
        }
        .match-bar-fill {
            height: 100%;
            background: linear-gradient(90deg, #facc15 0%, #10b981 100%);
            border-radius: 999px;
        }

        div[data-testid="stDownloadButton"] > button[kind="primary"] {
            background: linear-gradient(90deg, #0ea5e9 0%, #6366f1 100%) !important;
            color: #ffffff !important;
            border: none !important;
            border-radius: 14px !important;
            padding: 0.82rem 1.3rem !important;
            font-size: 0.96rem !important;
            font-weight: 700 !important;
            box-shadow: 0 12px 28px -10px rgba(99, 102, 241, 0.55) !important;
        }
        div[data-testid="stDownloadButton"] > button[kind="secondary"] {
            background: linear-gradient(90deg, #e11d48 0%, #f97316 100%) !important;
            color: #ffffff !important;
            border: none !important;
            border-radius: 14px !important;
            padding: 0.82rem 1.3rem !important;
            font-size: 0.96rem !important;
            font-weight: 700 !important;
            box-shadow: 0 12px 28px -10px rgba(225, 29, 72, 0.45) !important;
        }

        .app-footer {
            text-align: center;
            color: #64748b;
            font-size: 0.78rem;
            margin-top: 2.5rem;
            padding-top: 1rem;
            border-top: 1px solid rgba(148, 163, 184, 0.12);
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


inject_custom_css()


# ==========================================================
# HELPER: TEKS AMAN LATIN-1 UNTUK PDF, KOORDINAT, DMS, DURASI
# ==========================================================
def safe_pdf_text(text, max_len=None):
    if text is None or (isinstance(text, float) and np.isnan(text)):
        s = "-"
    else:
        s = str(text)
    s = s.replace("\u2013", "-").replace("\u2014", "-").replace("\u2192", "->")
    s = s.encode("latin-1", "replace").decode("latin-1")
    if max_len and len(s) > max_len:
        s = s[: max_len - 3] + "..."
    return s


def detect_poi_columns(columns):
    cols_lower = {str(c).strip().lower(): c for c in columns}
    lat_col = next((cols_lower[k] for k in cols_lower if k in ["lat", "latitude", "y", "lintang"]), None)
    lon_col = next((cols_lower[k] for k in cols_lower if k in ["lon", "lng", "long", "longitude", "x", "bujur"]), None)
    name_col = next((cols_lower[k] for k in cols_lower if any(w in k for w in ["name", "nama", "poi", "label", "title"])), None)
    if not lat_col:
        lat_col = next((c for c in columns if "lat" in str(c).lower()), None)
    if not lon_col:
        lon_col = next((c for c in columns if any(w in str(c).lower() for w in ["lon", "lng", "long"])), None)
    if not name_col:
        name_col = next(
            (c for c in columns if any(w in str(c).lower() for w in ["amenity", "shop", "place", "alamat", "desc"])),
            columns[0] if len(columns) > 0 else None,
        )

    extra_cols = [
        c for c in columns
        if c not in [lat_col, lon_col, name_col]
        and any(
            k in str(c).strip().lower()
            for k in ["cat", "kat", "type", "jenis", "amenity", "addr", "alamat", "city", "kota", "kab", "prov", "class", "sub"]
        )
    ][:3]
    return lat_col, lon_col, name_col, extra_cols


def extract_latlon(val):
    if val is None:
        return None, None
    s_raw = str(val).strip()
    if not s_raw or s_raw.lower() == "nan":
        return None, None
    # Decode URL-encoding (contoh: %2C -> koma, %40 -> @, continue=...)
    s = unquote(unquote(s_raw))

    patterns = [
        r"!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)",
        r"@(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)",
        r"[?&](?:query|q|viewpoint|ll|sll|center|destination)=(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)",
        r"/search/(-?\d+\.\d+)\s*,\s*\+?(-?\d+\.\d+)",
        r"^(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)$",
    ]
    for pattern in patterns:
        m = re.search(pattern, s)
        if m:
            lat, lon = float(m.group(1)), float(m.group(2))
            if -12.0 <= lat <= 8.0 and 94.0 <= lon <= 142.0:
                return lat, lon

    # Format DMS, contoh: 6°12'10.4"S 106°26'13.4"E
    dms_pat = re.compile(
        r"(\d{1,3})\s*[°º]\s*(\d{1,2})\s*['’′]\s*(\d{1,2}(?:\.\d+)?)\s*[\x22”″]?\s*([NSns])"
        r"[\s,;]+"
        r"(\d{1,3})\s*[°º]\s*(\d{1,2})\s*['’′]\s*(\d{1,2}(?:\.\d+)?)\s*[\x22”″]?\s*([EWew])"
    )
    m_dms = dms_pat.search(s)
    if m_dms:
        lat = int(m_dms.group(1)) + int(m_dms.group(2)) / 60.0 + float(m_dms.group(3)) / 3600.0
        if m_dms.group(4).upper() == "S":
            lat = -lat
        lon = int(m_dms.group(5)) + int(m_dms.group(6)) / 60.0 + float(m_dms.group(7)) / 3600.0
        if m_dms.group(8).upper() == "W":
            lon = -lon
        if -12.0 <= lat <= 8.0 and 94.0 <= lon <= 142.0:
            return lat, lon

    return None, None


@st.cache_data(ttl=86400, show_spinner=False)
def resolve_short_maps_url(url: str):
    """Mengikuti hop redirect HTTP Location secara cepat (tanpa download HTML berat) untuk maps.app.goo.gl / goo.gl / share.google."""
    import requests
    if not url:
        return None, None
    cur = str(url).strip()
    if not cur.startswith("http"):
        return None, None
    lat, lon = extract_latlon(cur)
    if lat is not None:
        return lat, lon

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0 Safari/537.36",
        "Accept-Language": "id-ID,id;q=0.9,en;q=0.8",
    }
    session = requests.Session()
    session.headers.update(headers)

    try:
        # 1. Ikuti redirect hop-by-hop (hanya baca header Location -> sangat cepat!)
        for _ in range(7):
            resp = session.get(cur, allow_redirects=False, timeout=8, stream=True)
            loc = resp.headers.get("Location") or resp.headers.get("location")
            resp.close()
            if not loc:
                break
            next_url = urljoin(cur, loc)
            lat, lon = extract_latlon(next_url)
            if lat is not None:
                return lat, lon
            # Jika diarahkan ke halaman consent.google.com, ambil parameter continue=
            if "continue=" in next_url:
                m_cont = re.search(r"[?&]continue=([^&]+)", next_url)
                if m_cont:
                    cont_url = unquote(m_cont.group(1))
                    lat, lon = extract_latlon(cont_url)
                    if lat is not None:
                        return lat, lon
                    next_url = cont_url
            cur = next_url

        # 2. Fallback: cek isi HTML ringkas dari URL terakhir (mis. meta og:url / og:image staticmap / share.google)
        resp2 = session.get(cur, allow_redirects=True, timeout=10)
        lat, lon = extract_latlon(resp2.url)
        if lat is not None:
            return lat, lon
        body = unquote(resp2.text[:120000])
        for pat in [
            r"!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)",
            r"@(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)",
            r"center=(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)",
            r"[?&](?:q|query|ll)=(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)",
            r"\[null,null,(-?\d+\.\d+),(-?\d+\.\d+)\]",
        ]:
            m = re.search(pat, body)
            if m:
                lt, ln = float(m.group(1)), float(m.group(2))
                if -12.0 <= lt <= 8.0 and 94.0 <= ln <= 142.0:
                    return lt, ln
    except Exception:
        pass
    return None, None

def haversine_meters_vec(lat1, lon1, lats2, lons2):
    """Hitung jarak Haversine (meter) dari 1 titik ke seluruh array titik POI Internal."""
    r_earth = 6371000.0
    p1 = np.radians(lat1)
    p2 = np.radians(lats2)
    dp = p2 - p1
    dl = np.radians(lons2 - lon1)
    a = np.sin(dp / 2.0) ** 2 + np.cos(p1) * np.cos(p2) * np.sin(dl / 2.0) ** 2
    return 2.0 * r_earth * np.arcsin(np.sqrt(np.clip(a, 0.0, 1.0)))


def parse_duration_minutes(val):
    if val is None:
        return np.nan
    if isinstance(val, (int, float)):
        return float(val) if not np.isnan(val) else np.nan
    s = str(val).strip().lower()
    if not s or s == "nan":
        return np.nan

    if re.search(r"[dhjms]", s):
        total_sec = 0.0
        matched = False
        for unit, mult in [("d", 86400), ("h", 3600), ("j", 3600), ("m", 60), ("s", 1)]:
            m = re.search(rf"(\d+(?:\.\d+)?)\s*{unit}", s)
            if m:
                total_sec += float(m.group(1)) * mult
                matched = True
        if matched:
            return round(total_sec / 60.0, 2)

    if ":" in s:
        parts = s.split(":")
        try:
            nums = [float(p) for p in parts]
            if len(nums) == 3:
                return round(nums[0] * 60 + nums[1] + nums[2] / 60.0, 2)
            if len(nums) == 2:
                return round(nums[0] + nums[1] / 60.0, 2)
        except ValueError:
            pass

    try:
        return float(s.replace(",", "."))
    except ValueError:
        return np.nan


def classify_risk(minutes):
    if pd.isna(minutes):
        return "Tidak Diketahui"
    if minutes >= 30:
        return "Tinggi (>30 mnt)"
    if minutes >= 20:
        return "Sedang (20-30 mnt)"
    return "Ringan (<20 mnt)"


def get_shift_label(hour):
    if pd.isna(hour):
        return "Tidak Diketahui"
    h = int(hour)
    if 0 <= h < 6:
        return "Dini Hari (00-06)"
    if 6 <= h < 12:
        return "Pagi (06-12)"
    if 12 <= h < 18:
        return "Siang/Sore (12-18)"
    return "Malam (18-24)"


# ==========================================================
# LOAD DATABASE POI NASIONAL (PRIORITAS 2)
# ==========================================================
@st.cache_resource(show_spinner="Menyiapkan database POI Indonesia (hanya sekali di awal)...")
def load_poi_index(file_id: str):
    import gdown

    if not os.path.exists(PARQUET_PATH) or not os.path.exists(META_PATH):
        if not os.path.exists(CSV_PATH):
            gdown.download(id=file_id, output=CSV_PATH, quiet=False)

        df_head = pd.read_csv(CSV_PATH, nrows=5, low_memory=False)
        lat_col, lon_col, name_col, extra_cols = detect_poi_columns(list(df_head.columns))

        if not lat_col or not lon_col or not name_col:
            raise ValueError(
                f"Tidak dapat mendeteksi kolom lat/lon/nama secara otomatis. "
                f"Kolom tersedia: {list(df_head.columns)}"
            )

        usecols = [lat_col, lon_col, name_col] + extra_cols
        df_poi = pd.read_csv(CSV_PATH, usecols=usecols, low_memory=False)
        df_poi[lat_col] = pd.to_numeric(df_poi[lat_col], errors="coerce").astype("float32")
        df_poi[lon_col] = pd.to_numeric(df_poi[lon_col], errors="coerce").astype("float32")
        df_poi = df_poi.dropna(subset=[lat_col, lon_col]).reset_index(drop=True)

        mask_id = (
            (df_poi[lat_col] >= -12.0)
            & (df_poi[lat_col] <= 8.0)
            & (df_poi[lon_col] >= 94.0)
            & (df_poi[lon_col] <= 142.0)
        )
        df_poi = df_poi[mask_id].reset_index(drop=True)

        for col in [name_col] + extra_cols:
            df_poi[col] = df_poi[col].fillna("").astype(str)

        df_poi.to_parquet(PARQUET_PATH, index=False)
        with open(META_PATH, "w", encoding="utf-8") as f:
            f.write("\n".join([lat_col, lon_col, name_col, "|".join(extra_cols)]))

        if os.path.exists(CSV_PATH):
            os.remove(CSV_PATH)
    else:
        df_poi = pd.read_parquet(PARQUET_PATH)
        with open(META_PATH, "r", encoding="utf-8") as f:
            lines = f.read().splitlines()
        lat_col, lon_col, name_col = lines[0], lines[1], lines[2]
        extra_cols = [x for x in lines[3].split("|") if x] if len(lines) > 3 else []

    poi_rad = np.radians(df_poi[[lat_col, lon_col]].to_numpy(dtype=np.float64))
    tree = BallTree(poi_rad, metric="haversine")
    return df_poi, tree, lat_col, lon_col, name_col, extra_cols


# ==========================================================
# LOAD POI INTERNAL LANGSUNG DARI GOOGLE SHEETS (PRIORITAS 1)
# Urutan baris dipertahankan: BARIS PALING ATAS = PRIORITAS #1
# ==========================================================
@st.cache_data(ttl=60, show_spinner="Membaca data POI prioritas dari Google Sheets...")
def load_internal_poi_from_gsheet(csv_url: str, default_radius_m: float = 500.0):
    if not csv_url or not csv_url.strip():
        return pd.DataFrame(), 0, []

    df_raw = pd.read_csv(csv_url.strip())
    if df_raw.empty:
        return pd.DataFrame(), 0, []

    cols_lower = {str(c).strip().lower(): c for c in df_raw.columns}
    name_col = next(
        (cols_lower[k] for k in cols_lower if any(w in k for w in ["nama poi baru", "nama poi", "nama area", "nama", "poi", "area"])),
        df_raw.columns[0],
    )
    coord_col = next(
        (cols_lower[k] for k in cols_lower if any(w in k for w in ["longlat", "latlong", "koordinat"])),
        None,
    )
    link_col = next(
        (cols_lower[k] for k in cols_lower if any(w in k for w in ["titik google maps", "google maps", "link maps", "link", "gmap", "map", "url"])),
        None,
    )
    if not link_col:
        for c in df_raw.columns:
            sample_vals = df_raw[c].dropna().astype(str).head(20).tolist()
            if any(("maps.app.goo.gl" in v or "goo.gl/maps" in v or "share.google" in v or "google.com/maps" in v) for v in sample_vals):
                link_col = c
                break

    cat_col = next(
        (cols_lower[k] for k in cols_lower if any(w in k for w in ["kategori", "category", "kat", "jenis", "type"])),
        None,
    )
    rad_col = next(
        (cols_lower[k] for k in cols_lower if "radius" in k),
        None,
    )

    # Kumpulkan baris Spreadsheet dulu, lalu resolve link pendek secara paralel (8 thread)
    pending = []
    for row_idx, (_, row) in enumerate(df_raw.iterrows()):
        nm = str(row.get(name_col, "")).strip()
        if not nm or nm.lower() == "nan":
            continue

        lat, lon = None, None
        if coord_col:
            lat, lon = extract_latlon(row.get(coord_col))

        raw_link = ""
        if lat is None and link_col:
            val_link = row.get(link_col)
            if val_link is not None and str(val_link).strip().lower() != "nan":
                raw_link = str(val_link).strip()
                lat, lon = extract_latlon(raw_link)

        kat = ""
        if cat_col and not pd.isna(row.get(cat_col)):
            kat = str(row.get(cat_col)).strip()
        if not kat or kat.lower() == "nan":
            kat = "POI Internal"

        rad_m = float(default_radius_m)
        if rad_col and not pd.isna(row.get(rad_col)):
            try:
                rv = float(str(row.get(rad_col)).replace(",", ".").strip())
                if rv > 0:
                    rad_m = rv
            except ValueError:
                pass

        pending.append({
            "row_idx": row_idx,
            "nama": nm,
            "lat": lat,
            "lon": lon,
            "raw_link": raw_link,
            "kategori": kat,
            "radius_m": rad_m,
        })

    # Resolve semua link pendek secara paralel agar cepat & tidak timeout
    to_resolve = [p for p in pending if p["lat"] is None and p["raw_link"].startswith("http")]
    if to_resolve:
        with ThreadPoolExecutor(max_workers=8) as ex:
            future_map = {ex.submit(resolve_short_maps_url, p["raw_link"]): p for p in to_resolve}
            for fut in as_completed(future_map):
                p = future_map[fut]
                try:
                    lt, ln = fut.result()
                    if lt is not None and ln is not None:
                        p["lat"], p["lon"] = float(lt), float(ln)
                except Exception:
                    pass

    # Urutkan kembali sesuai urutan baris asli di Spreadsheet (BARIS PALING ATAS = PRIORITAS #1)
    pending.sort(key=lambda x: x["row_idx"])
    records = []
    failed_items = []
    for p in pending:
        if p["lat"] is not None and p["lon"] is not None:
            records.append({
                "nama": p["nama"],
                "lat": float(p["lat"]),
                "lon": float(p["lon"]),
                "kategori": p["kategori"],
                "radius_m": p["radius_m"],
            })
        else:
            failed_items.append({"Nama POI": p["nama"], "Link": p["raw_link"] or "(Kosong)"})

    df_int = pd.DataFrame(records) if records else pd.DataFrame(columns=["nama", "lat", "lon", "kategori", "radius_m"])
    return df_int, len(pending), failed_items


# ==========================================================
# ANALISA PERILAKU DRIVER (TERMASUK NAMA POI & KATEGORI POI)
# ==========================================================
def build_behavior_analytics(df: pd.DataFrame):
    cols_map = {str(c).strip().lower(): c for c in df.columns}
    area_col = cols_map.get("area")
    alert_col = cols_map.get("alert")
    dur_col = cols_map.get("duration") or cols_map.get("durasi")
    time_col = cols_map.get("device time") or cols_map.get("waktu") or cols_map.get("time") or cols_map.get("tanggal")
    poi_col = cols_map.get("poi terdekat")
    kat_col = cols_map.get("kategori poi")
    src_col = cols_map.get("sumber poi")

    work = df.copy()
    if dur_col:
        work["_dur_min"] = work[dur_col].apply(parse_duration_minutes)
    elif "Durasi (Menit)" in work.columns:
        work["_dur_min"] = pd.to_numeric(work["Durasi (Menit)"], errors="coerce")
    else:
        work["_dur_min"] = np.nan

    work["_risiko"] = work["_dur_min"].apply(classify_risk)

    if time_col:
        dt = pd.to_datetime(work[time_col], errors="coerce")
        work["_hour"] = dt.dt.hour
        work["_shift"] = work["_hour"].apply(get_shift_label)
    else:
        work["_hour"] = np.nan
        work["_shift"] = "Tidak Diketahui"

    total_events = len(work)
    valid_dur = work["_dur_min"].dropna()
    total_min = float(valid_dur.sum()) if not valid_dur.empty else 0.0
    avg_min = float(valid_dur.mean()) if not valid_dur.empty else 0.0
    max_min = float(valid_dur.max()) if not valid_dur.empty else 0.0
    high_risk_count = int((work["_risiko"] == "Tinggi (>30 mnt)").sum())

    if area_col:
        by_area = (
            work.groupby(area_col, dropna=False)
            .agg(
                Jumlah_Kejadian=("_risiko", "count"),
                Total_Menit=("_dur_min", "sum"),
                Rata_Rata_Menit=("_dur_min", "mean"),
                Risiko_Tinggi=("_risiko", lambda s: (s == "Tinggi (>30 mnt)").sum()),
            )
            .reset_index()
            .rename(columns={area_col: "Area"})
            .sort_values(["Total_Menit", "Jumlah_Kejadian"], ascending=False)
        )
        by_area["Area"] = by_area["Area"].fillna("(Kosong)").astype(str)
        by_area["Total_Menit"] = by_area["Total_Menit"].round(1)
        by_area["Rata_Rata_Menit"] = by_area["Rata_Rata_Menit"].round(1)
    else:
        by_area = pd.DataFrame()

    # Rekap per Kategori POI
    if kat_col:
        work["_kat"] = work[kat_col].fillna("POI Umum (Lainnya)").astype(str).str.strip()
        work.loc[work["_kat"] == "", "_kat"] = "POI Umum (Lainnya)"
        by_kat = (
            work.groupby("_kat")
            .agg(
                Jumlah_Kejadian=("_risiko", "count"),
                Total_Menit=("_dur_min", "sum"),
                Rata_Rata_Menit=("_dur_min", "mean"),
                Risiko_Tinggi=("_risiko", lambda s: (s == "Tinggi (>30 mnt)").sum()),
            )
            .reset_index()
            .rename(columns={"_kat": "Kategori POI"})
            .sort_values(["Total_Menit", "Jumlah_Kejadian"], ascending=False)
        )
        by_kat["Total_Menit"] = by_kat["Total_Menit"].round(1)
        by_kat["Rata_Rata_Menit"] = by_kat["Rata_Rata_Menit"].round(1)
    else:
        by_kat = pd.DataFrame()

    # Rekap Sumber POI
    if src_col:
        by_src = (
            work.groupby(src_col, dropna=False)
            .agg(Jumlah_Kejadian=("_risiko", "count"), Total_Menit=("_dur_min", "sum"))
            .reset_index()
            .rename(columns={src_col: "Sumber POI"})
            .sort_values("Jumlah_Kejadian", ascending=False)
        )
        by_src["Sumber POI"] = by_src["Sumber POI"].fillna("(Kosong)").astype(str)
        by_src["Total_Menit"] = by_src["Total_Menit"].round(1)
    else:
        by_src = pd.DataFrame()

    if alert_col:
        by_alert = (
            work.groupby(alert_col, dropna=False)
            .agg(Jumlah_Kejadian=("_risiko", "count"), Total_Menit=("_dur_min", "sum"))
            .reset_index()
            .rename(columns={alert_col: "Jenis Alert"})
            .sort_values("Jumlah_Kejadian", ascending=False)
        )
        by_alert["Jenis Alert"] = by_alert["Jenis Alert"].fillna("(Kosong)").astype(str)
        by_alert["Total_Menit"] = by_alert["Total_Menit"].round(1)
    else:
        by_alert = pd.DataFrame()

    # Top 10 POI Hotspot (lengkap dengan Kategori POI)
    if poi_col:
        poi_valid = work[
            work[poi_col].notna()
            & (work[poi_col].astype(str).str.strip() != "")
            & (work[poi_col].astype(str) != "Di luar radius")
        ].copy()
        if kat_col:
            poi_valid["_kat_poi"] = poi_valid[kat_col].fillna("POI Umum").astype(str)
        else:
            poi_valid["_kat_poi"] = "-"
        by_poi = (
            poi_valid.groupby([poi_col, "_kat_poi"])
            .agg(
                Jumlah_Kejadian=("_risiko", "count"),
                Total_Menit=("_dur_min", "sum"),
                Rata_Rata_Menit=("_dur_min", "mean"),
            )
            .reset_index()
            .rename(columns={poi_col: "POI Terdekat", "_kat_poi": "Kategori POI"})
            .sort_values(["Total_Menit", "Jumlah_Kejadian"], ascending=False)
            .head(10)
        )
        by_poi["Total_Menit"] = by_poi["Total_Menit"].round(1)
        by_poi["Rata_Rata_Menit"] = by_poi["Rata_Rata_Menit"].round(1)
    else:
        by_poi = pd.DataFrame()

    hour_valid = work["_hour"].dropna()
    if not hour_valid.empty:
        by_hour = (
            work.dropna(subset=["_hour"])
            .groupby("_hour")
            .size()
            .reindex(range(24), fill_value=0)
            .reset_index()
        )
        by_hour.columns = ["Jam", "Jumlah Kejadian"]
        by_hour["Label Jam"] = by_hour["Jam"].apply(lambda h: f"{int(h):02d}:00")
        peak_row = by_hour.loc[by_hour["Jumlah Kejadian"].idxmax()]
        peak_hour = f"{int(peak_row['Jam']):02d}:00-{int(peak_row['Jam']):02d}:59 ({int(peak_row['Jumlah Kejadian'])} kejadian)"

        by_shift = (
            work.groupby("_shift")
            .agg(Jumlah_Kejadian=("_risiko", "count"), Total_Menit=("_dur_min", "sum"))
            .reset_index()
            .rename(columns={"_shift": "Waktu / Shift"})
            .sort_values("Jumlah_Kejadian", ascending=False)
        )
        by_shift["Total_Menit"] = by_shift["Total_Menit"].round(1)
    else:
        by_hour = pd.DataFrame()
        by_shift = pd.DataFrame()
        peak_hour = "-"

    risk_order = ["Tinggi (>30 mnt)", "Sedang (20-30 mnt)", "Ringan (<20 mnt)", "Tidak Diketahui"]
    by_risk = (
        work.groupby("_risiko")
        .agg(Jumlah_Kejadian=("_risiko", "count"), Total_Menit=("_dur_min", "sum"))
        .reindex(risk_order)
        .dropna(how="all")
        .fillna(0)
        .reset_index()
        .rename(columns={"_risiko": "Tingkat Risiko"})
    )
    by_risk["Jumlah_Kejadian"] = by_risk["Jumlah_Kejadian"].astype(int)
    by_risk["Total_Menit"] = by_risk["Total_Menit"].round(1)

    return {
        "total_events": total_events,
        "total_min": round(total_min, 1),
        "avg_min": round(avg_min, 1),
        "max_min": round(max_min, 1),
        "high_risk_count": high_risk_count,
        "peak_hour": peak_hour,
        "by_area": by_area,
        "by_kat": by_kat,
        "by_src": by_src,
        "by_alert": by_alert,
        "by_poi": by_poi,
        "by_hour": by_hour,
        "by_shift": by_shift,
        "by_risk": by_risk,
        "col_area": area_col,
        "col_alert": alert_col,
        "col_time": time_col,
        "col_poi": poi_col,
        "col_kat": kat_col,
        "col_src": src_col,
    }


# ==========================================================
# GENERATOR GRAFIK MATPLOTLIB (DARK UNTUK WEB, LIGHT UNTUK PDF)
# ==========================================================
def build_charts(an, dark=True):
    bg = "#0f172a" if dark else "#ffffff"
    fg = "#e2e8f0" if dark else "#0f172a"
    sub_fg = "#94a3b8" if dark else "#475569"
    grid_c = "#1e293b" if dark else "#e2e8f0"

    figs = {}

    # 1. Total Durasi per Area
    if not an["by_area"].empty:
        fig, ax = plt.subplots(figsize=(6.4, 3.6), dpi=160)
        fig.patch.set_facecolor(bg)
        ax.set_facecolor(bg)
        d = an["by_area"].head(8).sort_values("Total_Menit", ascending=True)
        labels = [safe_pdf_text(x, 26) for x in d["Area"]]
        bars = ax.barh(labels, d["Total_Menit"], color="#0ea5e9", height=0.58)
        for b, cnt in zip(bars, d["Jumlah_Kejadian"]):
            ax.text(
                b.get_width() + max(d["Total_Menit"].max() * 0.015, 0.5),
                b.get_y() + b.get_height() / 2,
                f"{b.get_width():.0f} mnt ({cnt})",
                va="center", color=fg, fontsize=7.8, fontweight="bold",
            )
        ax.set_title("Total Durasi Alert per Area (Menit)", color=fg, fontsize=10.5, fontweight="bold", pad=10)
        ax.set_xlim(0, d["Total_Menit"].max() * 1.32 + 1)
        ax.tick_params(colors=fg, labelsize=8)
        ax.xaxis.grid(True, linestyle="--", alpha=0.5, color=grid_c)
        ax.set_axisbelow(True)
        for spine in ["top", "right"]:
            ax.spines[spine].set_visible(False)
        ax.spines["left"].set_color(grid_c)
        ax.spines["bottom"].set_color(grid_c)
        plt.tight_layout()
        figs["area"] = fig

    # 2. Distribusi Tingkat Risiko Durasi (Donut)
    if not an["by_risk"].empty:
        d = an["by_risk"][an["by_risk"]["Jumlah_Kejadian"] > 0]
        if not d.empty:
            color_map = {
                "Tinggi (>30 mnt)": "#f43f5e",
                "Sedang (20-30 mnt)": "#f59e0b",
                "Ringan (<20 mnt)": "#10b981",
                "Tidak Diketahui": "#64748b",
            }
            colors = [color_map.get(r, "#38bdf8") for r in d["Tingkat Risiko"]]
            fig, ax = plt.subplots(figsize=(5.4, 3.6), dpi=160)
            fig.patch.set_facecolor(bg)
            ax.set_facecolor(bg)
            wedges, _, _ = ax.pie(
                d["Jumlah_Kejadian"],
                colors=colors,
                autopct=lambda p: f"{p:.0f}%" if p >= 5 else "",
                startangle=140,
                wedgeprops=dict(width=0.45, edgecolor=bg, linewidth=2),
                textprops=dict(color="#ffffff", fontsize=8.5, fontweight="bold"),
            )
            ax.text(0, 0, f"{an['total_events']}\nKejadian", ha="center", va="center", color=fg, fontsize=10, fontweight="bold")
            ax.legend(
                wedges,
                [f"{r} ({c})" for r, c in zip(d["Tingkat Risiko"], d["Jumlah_Kejadian"])],
                loc="lower center", bbox_to_anchor=(0.5, -0.14), ncol=2,
                frameon=False, fontsize=7.8, labelcolor=fg,
            )
            ax.set_title("Proporsi Tingkat Risiko Durasi", color=fg, fontsize=10.5, fontweight="bold", pad=8)
            plt.tight_layout()
            figs["risk"] = fig

    # 3. Jam Rawan Kejadian 00-23
    if not an["by_hour"].empty:
        fig, ax = plt.subplots(figsize=(6.4, 3.3), dpi=160)
        fig.patch.set_facecolor(bg)
        ax.set_facecolor(bg)
        d = an["by_hour"]
        max_val = d["Jumlah Kejadian"].max()
        bar_colors = ["#f43f5e" if v == max_val and v > 0 else "#6366f1" for v in d["Jumlah Kejadian"]]
        ax.bar(d["Jam"], d["Jumlah Kejadian"], color=bar_colors, width=0.72)
        ax.set_xticks(range(0, 24, 2))
        ax.set_xticklabels([f"{h:02d}" for h in range(0, 24, 2)], fontsize=8, color=fg)
        ax.set_title("Distribusi Jam Rawan Kejadian (00:00 - 23:00)", color=fg, fontsize=10.5, fontweight="bold", pad=10)
        ax.set_ylabel("Jumlah Kejadian", color=sub_fg, fontsize=8)
        ax.tick_params(axis="y", colors=fg, labelsize=8)
        ax.yaxis.grid(True, linestyle="--", alpha=0.5, color=grid_c)
        ax.set_axisbelow(True)
        for spine in ["top", "right"]:
            ax.spines[spine].set_visible(False)
        ax.spines["left"].set_color(grid_c)
        ax.spines["bottom"].set_color(grid_c)
        plt.tight_layout()
        figs["hour"] = fig

    # 4. Total Durasi per Kategori POI
    if not an["by_kat"].empty:
        fig, ax = plt.subplots(figsize=(6.4, 3.4), dpi=160)
        fig.patch.set_facecolor(bg)
        ax.set_facecolor(bg)
        d = an["by_kat"].head(8).sort_values("Total_Menit", ascending=True)
        labels = [safe_pdf_text(x, 26) for x in d["Kategori POI"]]
        bar_cols = ["#facc15" if "umum" not in x.lower() else "#64748b" for x in d["Kategori POI"]]
        bars = ax.barh(labels, d["Total_Menit"], color=bar_cols, height=0.58)
        for b, cnt in zip(bars, d["Jumlah_Kejadian"]):
            ax.text(
                b.get_width() + max(d["Total_Menit"].max() * 0.015, 0.5),
                b.get_y() + b.get_height() / 2,
                f"{b.get_width():.0f} mnt ({cnt}x)",
                va="center", color=fg, fontsize=7.6, fontweight="bold",
            )
        ax.set_title("Total Durasi per Kategori POI (Kuning = Internal)", color=fg, fontsize=10.2, fontweight="bold", pad=10)
        ax.set_xlim(0, d["Total_Menit"].max() * 1.32 + 1)
        ax.tick_params(colors=fg, labelsize=8)
        ax.xaxis.grid(True, linestyle="--", alpha=0.5, color=grid_c)
        ax.set_axisbelow(True)
        for spine in ["top", "right"]:
            ax.spines[spine].set_visible(False)
        ax.spines["left"].set_color(grid_c)
        ax.spines["bottom"].set_color(grid_c)
        plt.tight_layout()
        figs["kat"] = fig

    # 5. Top 10 POI Hotspot
    if not an["by_poi"].empty:
        fig, ax = plt.subplots(figsize=(6.4, 3.6), dpi=160)
        fig.patch.set_facecolor(bg)
        ax.set_facecolor(bg)
        d = an["by_poi"].head(10).sort_values("Total_Menit", ascending=True)
        labels = [safe_pdf_text(f"{x} [{k}]" if k and k != "-" else x, 36) for x, k in zip(d["POI Terdekat"], d["Kategori POI"])]
        bars = ax.barh(labels, d["Total_Menit"], color="#14b8a6", height=0.6)
        for b, cnt in zip(bars, d["Jumlah_Kejadian"]):
            ax.text(
                b.get_width() + max(d["Total_Menit"].max() * 0.015, 0.5),
                b.get_y() + b.get_height() / 2,
                f"{b.get_width():.0f} mnt ({cnt}x)",
                va="center", color=fg, fontsize=7.5, fontweight="bold",
            )
        ax.set_title("Top POI Hotspot (Nama & Kategori)", color=fg, fontsize=10.5, fontweight="bold", pad=10)
        ax.set_xlim(0, d["Total_Menit"].max() * 1.32 + 1)
        ax.tick_params(colors=fg, labelsize=7.2)
        ax.xaxis.grid(True, linestyle="--", alpha=0.5, color=grid_c)
        ax.set_axisbelow(True)
        for spine in ["top", "right"]:
            ax.spines[spine].set_visible(False)
        ax.spines["left"].set_color(grid_c)
        ax.spines["bottom"].set_color(grid_c)
        plt.tight_layout()
        figs["poi"] = fig

    return figs


# ==========================================================
# GENERATOR LAPORAN PDF DETAIL (FPDF2 + EMBEDDED CHARTS)
# ==========================================================
class ReportPDF(FPDF):
    def header(self):
        if self.page_no() > 1:
            self.set_font("Helvetica", "I", 8)
            self.set_text_color(100, 116, 139)
            self.cell(0, 6, "Laporan Analisa Perilaku Driver & Pemetaan POI Indonesia", align="L")
            self.cell(0, 6, f"Halaman {self.page_no()}", align="R", new_x="LMARGIN", new_y="NEXT")
            self.set_draw_color(226, 232, 240)
            self.line(12, 16, 198, 16)
            self.ln(4)

    def footer(self):
        self.set_y(-12)
        self.set_font("Helvetica", "", 7.5)
        self.set_text_color(148, 163, 184)
        self.cell(0, 6, "Ydalvia - Quality Business Analyst - Python Project Idea", align="C")


def generate_pdf_report(source_filename, df_detail, stats, an):
    pdf = ReportPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_margins(12, 12, 12)
    pdf.add_page()

    # Header Banner Halaman 1
    pdf.set_fill_color(15, 23, 42)
    pdf.rect(0, 0, 210, 34, style="F")
    pdf.set_xy(12, 8)
    pdf.set_font("Helvetica", "B", 16)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(0, 8, "LAPORAN ANALISA PERILAKU DRIVER", new_x="LMARGIN", new_y="NEXT")
    pdf.set_x(12)
    pdf.set_font("Helvetica", "", 9.2)
    pdf.set_text_color(186, 230, 253)
    now_str = datetime.now().strftime("%d %B %Y %H:%M")
    pdf.cell(0, 6, safe_pdf_text(f"GPS -> POI & Behavior Analysis  |  File: {source_filename}  |  Dicetak: {now_str}"))
    pdf.set_y(40)

    # KPI Summary Boxes
    kpis = [
        ("TOTAL KEJADIAN", f"{stats['total']:,}", f"{stats['filled_from_link']} dari link GPS", (14, 165, 233)),
        ("POI INTERNAL", f"{stats.get('matched_internal', 0):,} data", "Sesuai radius Spreadsheet", (234, 179, 8)),
        ("TOTAL DURASI", f"{an['total_min']:,.0f} mnt", f"({an['total_min']/60:.1f} jam) | Rata2 {an['avg_min']:.1f}", (99, 102, 241)),
        ("RISIKO TINGGI", f"{an['high_risk_count']:,} data", f"Terlama: {an['max_min']:.0f} mnt", (225, 29, 72)),
    ]
    box_w = 44
    gap = 3.3
    y_kpi = pdf.get_y()
    for i, (lbl, val, note, rgb) in enumerate(kpis):
        x = 12 + i * (box_w + gap)
        pdf.set_fill_color(248, 250, 252)
        pdf.set_draw_color(226, 232, 240)
        pdf.rect(x, y_kpi, box_w, 22, style="DF")
        pdf.set_fill_color(*rgb)
        pdf.rect(x, y_kpi, box_w, 2, style="F")
        pdf.set_xy(x + 2, y_kpi + 4)
        pdf.set_font("Helvetica", "B", 6.8)
        pdf.set_text_color(100, 116, 139)
        pdf.cell(box_w - 4, 4, lbl)
        pdf.set_xy(x + 2, y_kpi + 9)
        pdf.set_font("Helvetica", "B", 12)
        pdf.set_text_color(15, 23, 42)
        pdf.cell(box_w - 4, 6, safe_pdf_text(val))
        pdf.set_xy(x + 2, y_kpi + 16)
        pdf.set_font("Helvetica", "", 6.5)
        pdf.set_text_color(71, 85, 105)
        pdf.cell(box_w - 4, 4, safe_pdf_text(note))
    pdf.set_y(y_kpi + 28)

    # Ringkasan Eksekutif & Rekomendasi
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(15, 23, 42)
    pdf.cell(0, 7, "1. Ringkasan Eksekutif & Rekomendasi Evaluasi", new_x="LMARGIN", new_y="NEXT")

    top_area_s = "-"
    if not an["by_area"].empty:
        r0 = an["by_area"].iloc[0]
        top_area_s = f"{r0['Area']} ({int(r0['Jumlah_Kejadian'])} kejadian, total {r0['Total_Menit']} menit)"
    top_kat_s = "-"
    if not an["by_kat"].empty:
        k0 = an["by_kat"].iloc[0]
        top_kat_s = f"{k0['Kategori POI']} ({int(k0['Jumlah_Kejadian'])} kejadian, {k0['Total_Menit']} menit)"
    top_poi_s = "-"
    if not an["by_poi"].empty:
        p0 = an["by_poi"].iloc[0]
        top_poi_s = f"{p0['POI Terdekat']} [{p0['Kategori POI']}] ({int(p0['Jumlah_Kejadian'])} kejadian, {p0['Total_Menit']} menit)"

    findings = [
        f"- Sumber POI: {stats.get('matched_internal', 0)} kejadian di dalam radius POI Internal (ditandai kuning di Excel) & {max(0, stats['matched'] - stats.get('matched_internal', 0))} kejadian di POI Indonesia umum.",
        f"- Kategori POI tertinggi: {top_kat_s}.",
        f"- Area prioritas evaluasi: {top_area_s}.",
        f"- Titik POI hotspot utama: {top_poi_s}.",
        f"- Jam paling rawan terjadi alert: {an['peak_hour']}.",
        f"- Kejadian risiko tinggi (>30 menit): {an['high_risk_count']} kejadian. Disarankan verifikasi langsung ke driver dan tim operasional lapangan.",
    ]
    pdf.set_font("Helvetica", "", 8.6)
    pdf.set_text_color(51, 65, 85)
    for line in findings:
        pdf.multi_cell(0, 4.7, safe_pdf_text(line), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)

    # Embedded Charts
    light_figs = build_charts(an, dark=False)
    tmp_paths = []
    try:
        for key, fig in light_figs.items():
            tf = tempfile.NamedTemporaryFile(suffix=".png", delete=False)
            fig.savefig(tf.name, format="png", dpi=170, facecolor="#ffffff", bbox_inches="tight")
            plt.close(fig)
            tmp_paths.append((key, tf.name))
        path_map = dict(tmp_paths)

        pdf.set_font("Helvetica", "B", 11)
        pdf.set_text_color(15, 23, 42)
        pdf.cell(0, 7, "2. Visualisasi Grafik Perilaku Driver & Kategori POI", new_x="LMARGIN", new_y="NEXT")

        y_img1 = pdf.get_y()
        if "area" in path_map:
            pdf.image(path_map["area"], x=12, y=y_img1, w=93)
        if "risk" in path_map:
            pdf.image(path_map["risk"], x=107, y=y_img1, w=88)
        pdf.set_y(y_img1 + 58)

        y_img2 = pdf.get_y()
        if y_img2 > 220:
            pdf.add_page()
            y_img2 = pdf.get_y()
        if "kat" in path_map:
            pdf.image(path_map["kat"], x=12, y=y_img2, w=93)
        if "hour" in path_map:
            pdf.image(path_map["hour"], x=107, y=y_img2, w=90)
        pdf.set_y(y_img2 + 56)

        if "poi" in path_map:
            if pdf.get_y() > 215:
                pdf.add_page()
            pdf.image(path_map["poi"], x=12, y=pdf.get_y(), w=140)
            pdf.set_y(pdf.get_y() + 80)
    finally:
        for _, p in tmp_paths:
            if os.path.exists(p):
                os.remove(p)

    # Helper tabel PDF (mendukung highlight kuning untuk baris POI Internal)
    def pdf_table(title, df_tbl, col_widths, highlight_col=None):
        if df_tbl.empty:
            return
        if pdf.get_y() > 245:
            pdf.add_page()
        pdf.ln(2)
        pdf.set_font("Helvetica", "B", 10.2)
        pdf.set_text_color(15, 23, 42)
        pdf.cell(0, 6.2, safe_pdf_text(title), new_x="LMARGIN", new_y="NEXT")

        pdf.set_fill_color(30, 41, 59)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 7.4)
        for cname, w in zip(df_tbl.columns, col_widths):
            pdf.cell(w, 5.8, safe_pdf_text(cname, 30), border=0, fill=True)
        pdf.ln()

        pdf.set_font("Helvetica", "", 7.2)
        pdf.set_text_color(30, 41, 59)
        for idx, (_, row) in enumerate(df_tbl.iterrows()):
            if pdf.get_y() > 272:
                pdf.add_page()
                pdf.set_fill_color(30, 41, 59)
                pdf.set_text_color(255, 255, 255)
                pdf.set_font("Helvetica", "B", 7.4)
                for cname, w in zip(df_tbl.columns, col_widths):
                    pdf.cell(w, 5.8, safe_pdf_text(cname, 30), border=0, fill=True)
                pdf.ln()
                pdf.set_font("Helvetica", "", 7.2)
                pdf.set_text_color(30, 41, 59)

            is_internal = bool(highlight_col and "Internal" in str(row.get(highlight_col, "")))
            if is_internal:
                pdf.set_fill_color(254, 240, 138)  # Kuning lembut penanda POI Internal
                fill = True
            elif idx % 2 == 1:
                pdf.set_fill_color(241, 245, 249)
                fill = True
            else:
                fill = False

            for val, w in zip(row.tolist(), col_widths):
                max_ch = max(5, int(w * 0.56))
                pdf.cell(w, 5.3, safe_pdf_text(val, max_ch), border=0, fill=fill)
            pdf.ln()

    pdf.add_page()
    pdf_table("3. Rekapitulasi per Kategori POI", an["by_kat"], [76, 26, 28, 30, 26])
    pdf_table("4. Rekapitulasi per Sumber POI", an["by_src"], [96, 45, 45])
    pdf_table("5. Rekapitulasi per Area", an["by_area"], [76, 26, 28, 30, 26])
    pdf_table("6. Top 10 POI Hotspot (Nama & Kategori)", an["by_poi"], [68, 42, 24, 26, 26])
    pdf_table("7. Distribusi Tingkat Risiko Durasi", an["by_risk"], [76, 55, 55])
    pdf_table("8. Sebaran Kejadian per Waktu / Shift", an["by_shift"], [76, 55, 55])

    # Lampiran Detail (highlight kuning untuk baris POI Internal)
    area_c = an["col_area"]
    time_c = an["col_time"]
    poi_c = an["col_poi"]
    kat_c = an["col_kat"]
    src_c = an["col_src"]
    det_rows = []
    for i, (_, row) in enumerate(df_detail.head(200).iterrows(), start=1):
        det_rows.append({
            "No": i,
            "Area": row.get(area_c, "-") if area_c else "-",
            "Waktu": str(row.get(time_c, "-"))[:16] if time_c else "-",
            "Dur": row.get("Durasi (Menit)", "-"),
            "Kategori": row.get(kat_c, "-") if kat_c else "-",
            "POI Terdekat": row.get(poi_c, "-") if poi_c else "-",
            "Sumber": "Internal" if (src_c and "Internal" in str(row.get(src_c, ""))) else "Umum",
            "Jrk": row.get("Jarak (meter)", "-"),
        })
    det_df = pd.DataFrame(det_rows)
    title_det = f"9. Lampiran Detail Kejadian ({len(det_df)} dari {len(df_detail)} baris; kuning = POI Internal)"
    pdf_table(title_det, det_df, [8, 35, 25, 11, 28, 51, 15, 13], highlight_col="Sumber")

    return bytes(pdf.output())


# ==========================================================
# HELPER EXCEL
# ==========================================================
def write_table_to_ws(ws, start_row, title, df_tbl):
    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    title_font = Font(bold=True, color="0F172A", size=11)

    ws.cell(start_row, 1, title).font = title_font
    r = start_row + 1
    for c_idx, col_name in enumerate(df_tbl.columns, start=1):
        cell = ws.cell(r, c_idx, col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")
    r += 1
    for _, row in df_tbl.iterrows():
        for c_idx, val in enumerate(row.tolist(), start=1):
            ws.cell(r, c_idx, val)
        r += 1
    return r + 2


def process_excel(
    file_bytes: bytes,
    file_name: str,
    df_poi,
    tree,
    name_col,
    extra_cols,
    max_radius_m: float,
    df_int: pd.DataFrame = None,
):
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)
    ws = wb.active

    headers = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(1, c).value
        if val is not None:
            headers[str(val).strip().lower()] = c

    longlat_col = headers.get("longlat") or headers.get("latlong") or headers.get("koordinat")
    gmap_col = headers.get("google maps") or headers.get("gmap") or headers.get("google map")
    sv_col = headers.get("streetview") or headers.get("street view")
    dur_col = headers.get("duration") or headers.get("durasi")

    if not longlat_col:
        longlat_col = ws.max_column + 1
        ws.cell(1, longlat_col).value = "LONGLAT"

    start_col = ws.max_column + 1
    ws.cell(1, start_col).value = "POI Terdekat"
    ws.cell(1, start_col + 1).value = "Kategori POI"
    ws.cell(1, start_col + 2).value = "Jarak (meter)"
    ws.cell(1, start_col + 3).value = "Sumber POI"
    ws.cell(1, start_col + 4).value = "Durasi (Menit)"
    ws.cell(1, start_col + 5).value = "Tingkat Risiko"
    for i, ec in enumerate(extra_cols):
        ws.cell(1, start_col + 6 + i).value = f"POI {ec}"

    total_out_cols = start_col + 5 + len(extra_cols)
    yellow_fill = PatternFill(start_color="FEF08A", end_color="FEF08A", fill_type="solid")

    coords_to_query = []
    row_indices = []
    filled_from_link = 0
    already_had_longlat = 0
    missing_rows = 0

    for r in range(2, ws.max_row + 1):
        if dur_col:
            d_min = parse_duration_minutes(ws.cell(r, dur_col).value)
            ws.cell(r, start_col + 4).value = None if pd.isna(d_min) else round(float(d_min), 1)
            ws.cell(r, start_col + 5).value = classify_risk(d_min)

        lat, lon = extract_latlon(ws.cell(r, longlat_col).value)
        if lat is not None:
            already_had_longlat += 1

        if lat is None and gmap_col:
            cell = ws.cell(r, gmap_col)
            url = cell.hyperlink.target if cell.hyperlink else cell.value
            lat, lon = extract_latlon(url)
            if lat is not None:
                filled_from_link += 1

        if lat is None and sv_col:
            cell = ws.cell(r, sv_col)
            url = cell.hyperlink.target if cell.hyperlink else cell.value
            lat, lon = extract_latlon(url)
            if lat is not None:
                filled_from_link += 1

        if lat is not None and lon is not None:
            ws.cell(r, longlat_col).value = f"{lat:.6f},{lon:.6f}"
            coords_to_query.append([lat, lon])
            row_indices.append(r)
        else:
            missing_rows += 1

    matched_within_radius = 0
    matched_internal = 0

    # Siapkan array numpy untuk pencocokan prioritas baris paling atas
    has_int = df_int is not None and not df_int.empty
    if has_int:
        int_lats = df_int["lat"].to_numpy(dtype=np.float64)
        int_lons = df_int["lon"].to_numpy(dtype=np.float64)
        int_rads = df_int["radius_m"].to_numpy(dtype=np.float64)
        int_names = df_int["nama"].tolist()
        int_kats = df_int["kategori"].tolist()

    if coords_to_query:
        q_rad = np.radians(np.array(coords_to_query, dtype=np.float64))
        dists, idxs = tree.query(q_rad, k=1)
        dists_m = dists[:, 0] * 6371000.0
        matched_idx = idxs[:, 0]

        for pos, (row_num, (qlat, qlon), d_m, p_idx) in enumerate(
            zip(row_indices, coords_to_query, dists_m, matched_idx)
        ):
            hit_internal = None
            if has_int:
                d_int = haversine_meters_vec(qlat, qlon, int_lats, int_lons)
                within = np.where(d_int <= int_rads)[0]
                if len(within) > 0:
                    # Baris paling atas di Spreadsheet selalu menjadi prioritas utama!
                    hit_internal = int(within[0])

            if hit_internal is not None:
                ws.cell(row_num, start_col).value = int_names[hit_internal]
                ws.cell(row_num, start_col + 1).value = int_kats[hit_internal]
                ws.cell(row_num, start_col + 2).value = round(float(d_int[hit_internal]), 1)
                ws.cell(row_num, start_col + 3).value = "POI Internal"
                # Beri warna kuning penuh pada baris yang masuk radius POI Internal
                for cc in range(1, total_out_cols + 1):
                    ws.cell(row_num, cc).fill = yellow_fill
                matched_within_radius += 1
                matched_internal += 1
            else:
                d_val = round(float(d_m), 1)
                if max_radius_m == 0 or d_val <= max_radius_m:
                    ws.cell(row_num, start_col).value = df_poi.at[p_idx, name_col]
                    # Ambil kategori dari extra_cols jika ada, else "POI Umum (Lainnya)"
                    umum_kat = "POI Umum (Lainnya)"
                    for ec in extra_cols:
                        if any(k in str(ec).lower() for k in ["cat", "kat", "type", "jenis", "amenity", "class"]):
                            v_ec = str(df_poi.at[p_idx, ec]).strip()
                            if v_ec:
                                umum_kat = v_ec
                                break
                    ws.cell(row_num, start_col + 1).value = umum_kat
                    ws.cell(row_num, start_col + 2).value = d_val
                    ws.cell(row_num, start_col + 3).value = "POI Indonesia (Umum)"
                    for i, ec in enumerate(extra_cols):
                        ws.cell(row_num, start_col + 6 + i).value = df_poi.at[p_idx, ec]
                    matched_within_radius += 1
                else:
                    ws.cell(row_num, start_col).value = "Di luar radius"
                    ws.cell(row_num, start_col + 1).value = "Di luar radius"
                    ws.cell(row_num, start_col + 2).value = d_val
                    ws.cell(row_num, start_col + 3).value = "Di luar radius"

    temp_buf = io.BytesIO()
    wb.save(temp_buf)
    temp_buf.seek(0)
    preview_df = pd.read_excel(io.BytesIO(temp_buf.getvalue()), sheet_name=ws.title)
    analytics = build_behavior_analytics(preview_df)

    # Sheet Analisa Perilaku di Excel
    if "Analisa Perilaku" in wb.sheetnames:
        del wb["Analisa Perilaku"]
    ws_an = wb.create_sheet("Analisa Perilaku")
    ws_an.views.sheetView[0].showGridLines = True
    ws_an.cell(1, 1, "RINGKASAN ANALISA PERILAKU DRIVER").font = Font(bold=True, size=14, color="0F172A")
    summary_df = pd.DataFrame([
        ("Total Kejadian Alert", analytics["total_events"]),
        ("Cocok POI Internal (ditandai kuning)", matched_internal),
        ("Cocok POI Indonesia Umum", max(0, matched_within_radius - matched_internal)),
        ("Total Durasi (Menit)", analytics["total_min"]),
        ("Total Durasi (Jam)", round(analytics["total_min"] / 60.0, 2)),
        ("Rata-rata Durasi per Kejadian (Menit)", analytics["avg_min"]),
        ("Durasi Terlama (Menit)", analytics["max_min"]),
        ("Kejadian Risiko Tinggi (>30 mnt)", analytics["high_risk_count"]),
        ("Jam Paling Rawan", analytics["peak_hour"]),
    ], columns=["Indikator", "Nilai"])

    next_r = write_table_to_ws(ws_an, 3, "1. Indikator Utama", summary_df)
    if not analytics["by_kat"].empty:
        next_r = write_table_to_ws(ws_an, next_r, "2. Rekap per Kategori POI", analytics["by_kat"])
    if not analytics["by_src"].empty:
        next_r = write_table_to_ws(ws_an, next_r, "3. Rekap per Sumber POI", analytics["by_src"])
    if not analytics["by_risk"].empty:
        next_r = write_table_to_ws(ws_an, next_r, "4. Distribusi Tingkat Risiko Durasi", analytics["by_risk"])
    if not analytics["by_area"].empty:
        next_r = write_table_to_ws(ws_an, next_r, "5. Rekap Kejadian per Area", analytics["by_area"])
    if not analytics["by_poi"].empty:
        next_r = write_table_to_ws(ws_an, next_r, "6. Top 10 POI Hotspot (Nama & Kategori)", analytics["by_poi"])
    if not analytics["by_shift"].empty:
        next_r = write_table_to_ws(ws_an, next_r, "7. Sebaran Waktu / Shift", analytics["by_shift"])
    if not analytics["by_alert"].empty:
        write_table_to_ws(ws_an, next_r, "8. Rekap per Jenis Alert", analytics["by_alert"])

    for col_idx, w in {1: 42, 2: 28, 3: 20, 4: 20, 5: 18}.items():
        ws_an.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w

    out_buffer = io.BytesIO()
    wb.save(out_buffer)
    out_buffer.seek(0)

    map_df = pd.DataFrame(coords_to_query, columns=["lat", "lon"]) if coords_to_query else pd.DataFrame(columns=["lat", "lon"])
    stats = {
        "total": max(0, ws.max_row - 1),
        "already_had": already_had_longlat,
        "filled_from_link": filled_from_link,
        "matched": matched_within_radius,
        "matched_internal": matched_internal,
        "missing": missing_rows,
    }
    pdf_bytes = generate_pdf_report(file_name, preview_df, stats, analytics)
    return out_buffer, pdf_bytes, preview_df, map_df, stats, analytics


# ==========================================================
# LOAD DATA & HERO HEADER
# ==========================================================
try:
    df_poi, tree, lat_col, lon_col, name_col, extra_cols = load_poi_index(DRIVE_FILE_ID)
except Exception as e:
    st.error(f"Gagal memuat database POI Indonesia dari Google Drive: {e}")
    st.info("Pastikan file **poi_indonesia_all.csv** di Google Drive diatur aksesnya ke **Anyone with the link (Viewer)**.")
    st.stop()

df_int, int_total_rows, int_failed = load_internal_poi_from_gsheet(INTERNAL_POI_URL, DEFAULT_INTERNAL_RADIUS_M)

st.markdown(
    f"""
    <div class="hero-card">
        <div class="hero-badge-row">
            <div class="hero-badge yellow">
                <span class="hero-dot yellow"></span>
                Prioritas 1: {len(df_int):,} POI Internal (Spreadsheet Live)
            </div>
            <div class="hero-badge">
                <span class="hero-dot"></span>
                Prioritas 2: {len(df_poi):,} Titik POI Indonesia
            </div>
        </div>
        <h1 class="hero-title">GPS → POI &amp; Project Behavior Driver Analysis</h1>
        <p class="hero-sub">
            Upload data GPS unit untuk mengisi <b>LONGLAT</b> otomatis dari hyperlink <b>Google Maps / StreetView</b>,
            mencocokkan <b>POI Internal Spreadsheet</b> sebagai prioritas utama (<b>ditandai kuning di Excel</b>),
            lalu melengkapi sisanya dari database nasional beserta <b>dashboard grafik &amp; laporan PDF detail</b>.
        </p>
        <div class="hero-steps">
            <div class="step-pill"><b>1.</b> Upload Excel (.xlsx)</div>
            <div class="step-pill"><b>2.</b> Prioritas POI Spreadsheet + Highlight Kuning</div>
            <div class="step-pill"><b>3.</b> Analisa Nama &amp; Kategori POI + PDF</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.expander("⚙️ Pengaturan & Status POI Spreadsheet (Opsional)"):
    col_set1, col_set2 = st.columns([2, 1])
    with col_set1:
        max_radius = st.number_input(
            "Batas radius maksimal POI Umum Indonesia dalam meter (isi 0 agar selalu mengambil terdekat)",
            min_value=0,
            max_value=50000,
            value=0,
            step=100,
        )
        if st.button("🔄 Refresh Data POI dari Spreadsheet Sekarang"):
            st.cache_data.clear()
            st.rerun()
    with col_set2:
        st.caption(
            f"**POI Internal Aktif:** `{len(df_int):,}` / `{int_total_rows:,}` baris terbaca  \n"
            f"**Default Radius Kosong:** `{int(DEFAULT_INTERNAL_RADIUS_M)} m`  \n"
            f"**POI Indonesia:** `{name_col}` (`{lat_col}`, `{lon_col}`)"
        )
    if int_failed:
        st.warning(
            f"**{len(int_failed)} baris** di Spreadsheet belum terbaca koordinatnya "
            f"(misalnya link `share.google` atau redirect yang tidak mengandung koordinat). "
            f"Cukup isi kolom **`LONGLAT`** pada baris tersebut lalu klik **Refresh Data POI**."
        )
        st.dataframe(pd.DataFrame(int_failed), use_container_width=True, hide_index=True, height=200)

uploaded_file = st.file_uploader(
    "Seret & lepas file Excel GPS kamu di sini (.xlsx)",
    type=["xlsx"],
    help="Mendukung format Excel dengan kolom AREA, Alert, Duration, Device Time, LONGLAT, dan hyperlink Google Maps / StreetView.",
)

# ==========================================================
# DASHBOARD & DOWNLOAD EXCEL + PDF
# ==========================================================
if uploaded_file is not None:
    with st.spinner("Memproses POI Internal & Nasional, membangun grafik, dan menyusun laporan PDF..."):
        out_buffer, pdf_bytes, preview_df, map_df, stats, an = process_excel(
            uploaded_file.getvalue(),
            uploaded_file.name,
            df_poi,
            tree,
            name_col,
            extra_cols,
            max_radius,
            df_int=df_int,
        )

    total = stats["total"]
    match_pct = (stats["matched"] / total * 100) if total > 0 else 0.0
    int_cnt = stats.get("matched_internal", 0)
    umum_cnt = max(0, stats["matched"] - int_cnt)
    base_name = os.path.splitext(uploaded_file.name)[0]

    # KPI Row
    st.markdown(
        f"""
        <div class="kpi-grid">
            <div class="kpi-card blue">
                <div class="kpi-label">Total Kejadian</div>
                <div class="kpi-value">{stats['total']:,}</div>
                <div class="kpi-note">{stats['filled_from_link']:,} LONGLAT diisi dari link</div>
            </div>
            <div class="kpi-card yellow">
                <div class="kpi-label">Cocok POI Internal</div>
                <div class="kpi-value">{int_cnt:,}</div>
                <div class="kpi-note">Ditandai kuning • {umum_cnt:,} di POI Umum</div>
            </div>
            <div class="kpi-card violet">
                <div class="kpi-label">Total Durasi Alert</div>
                <div class="kpi-value">{an['total_min']:,.0f} mnt</div>
                <div class="kpi-note">Rata-rata {an['avg_min']:,.1f} mnt / kejadian</div>
            </div>
            <div class="kpi-card rose">
                <div class="kpi-label">Risiko Tinggi (&gt;30 mnt)</div>
                <div class="kpi-value">{an['high_risk_count']:,}</div>
                <div class="kpi-note">Terlama: {an['max_min']:,.0f} menit</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        f"""
        <div class="match-wrap">
            <div class="match-head">
                <span>Tingkat Keberhasilan Pemetaan POI</span>
                <span><b>{match_pct:.1f}%</b> ({stats['matched']:,} / {total:,} baris • <b>{int_cnt:,}</b> POI Internal)</span>
            </div>
            <div class="match-bar-bg">
                <div class="match-bar-fill" style="width: {min(100, match_pct):.1f}%;"></div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Tombol Download
    col_dl1, col_dl2 = st.columns(2)
    with col_dl1:
        st.download_button(
            label="⬇️  Download Excel Hasil (Highlight Kuning + Analisa)",
            data=out_buffer,
            file_name=f"HASIL_{uploaded_file.name}",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
    with col_dl2:
        st.download_button(
            label="📄  Download Laporan PDF Detail",
            data=pdf_bytes,
            file_name=f"LAPORAN_{base_name}.pdf",
            mime="application/pdf",
            type="secondary",
            use_container_width=True,
        )

    st.write("")

    tab_an, tab_table, tab_map = st.tabs([
        "📊 Dashboard Grafik & Analisa",
        "📋 Pratinjau Tabel Data",
        "🗺️ Peta Titik GPS",
    ])

    with tab_an:
        top_area_txt = "-"
        if not an["by_area"].empty:
            r0 = an["by_area"].iloc[0]
            top_area_txt = f"<b>{r0['Area']}</b> ({int(r0['Jumlah_Kejadian'])} kejadian, total {r0['Total_Menit']} menit)"

        top_kat_txt = "-"
        if not an["by_kat"].empty:
            k0 = an["by_kat"].iloc[0]
            top_kat_txt = f"<b>{k0['Kategori POI']}</b> ({int(k0['Jumlah_Kejadian'])} kejadian, {k0['Total_Menit']} menit)"

        top_poi_txt = "-"
        if not an["by_poi"].empty:
            p0 = an["by_poi"].iloc[0]
            top_poi_txt = f"<b>{p0['POI Terdekat']}</b> [{p0['Kategori POI']}] ({int(p0['Jumlah_Kejadian'])} kejadian, {p0['Total_Menit']} menit)"

        st.markdown(
            f"""
            <div class="insight-box">
                <div class="insight-title">🔎 Ringkasan Temuan &amp; Prioritas Evaluasi</div>
- <b>{int_cnt:,} kejadian</b> berada di dalam radius <b>POI Internal Spreadsheet</b> (otomatis ditandai kuning di Excel) &amp; <b>{umum_cnt:,} kejadian</b> di POI Indonesia umum.<br>
- Kategori POI dengan durasi tertinggi: {top_kat_txt}.<br>
- Area dengan total durasi kejadian tertinggi: {top_area_txt}.<br>
- Titik POI hotspot utama: {top_poi_txt}.<br>
- Jam paling rawan terjadinya alert: <b>{an['peak_hour']}</b>.<br>
- Terdapat <b>{an['high_risk_count']} kejadian berisiko tinggi (&gt;30 menit)</b> yang disarankan segera diverifikasi ke driver / tim operasional lapangan.
            </div>
            """,
            unsafe_allow_html=True,
        )

        # Grafik Dark-Mode Matplotlib
        dark_figs = build_charts(an, dark=True)
        c_row1_l, c_row1_r = st.columns([1.2, 1])
        with c_row1_l:
            if "area" in dark_figs:
                st.pyplot(dark_figs["area"], use_container_width=True)
                plt.close(dark_figs["area"])
        with c_row1_r:
            if "risk" in dark_figs:
                st.pyplot(dark_figs["risk"], use_container_width=True)
                plt.close(dark_figs["risk"])

        c_row2_l, c_row2_r = st.columns(2)
        with c_row2_l:
            if "kat" in dark_figs:
                st.pyplot(dark_figs["kat"], use_container_width=True)
                plt.close(dark_figs["kat"])
        with c_row2_r:
            if "hour" in dark_figs:
                st.pyplot(dark_figs["hour"], use_container_width=True)
                plt.close(dark_figs["hour"])

        if "poi" in dark_figs:
            st.pyplot(dark_figs["poi"], use_container_width=True)
            plt.close(dark_figs["poi"])

        # Tabel Rekap
        col_t1, col_t2 = st.columns(2)
        with col_t1:
            st.subheader("Rekap per Kategori POI")
            if not an["by_kat"].empty:
                st.dataframe(an["by_kat"], use_container_width=True, hide_index=True)
        with col_t2:
            st.subheader("Rekap per Sumber POI")
            if not an["by_src"].empty:
                st.dataframe(an["by_src"], use_container_width=True, hide_index=True)

        col_t3, col_t4 = st.columns(2)
        with col_t3:
            st.subheader("Rekap per Area")
            if not an["by_area"].empty:
                st.dataframe(an["by_area"], use_container_width=True, hide_index=True)
        with col_t4:
            st.subheader("Sebaran Waktu / Shift")
            if not an["by_shift"].empty:
                st.dataframe(an["by_shift"], use_container_width=True, hide_index=True)

        st.subheader("Top 10 POI Hotspot (Nama & Kategori)")
        if not an["by_poi"].empty:
            st.dataframe(an["by_poi"], use_container_width=True, hide_index=True)

    with tab_table:
        search_q = st.text_input(
            "Filter cepat",
            placeholder="Ketik kata kunci (misal: area, nama POI, kategori, POI Internal, atau risiko tinggi)...",
            label_visibility="collapsed",
        )
        display_df = preview_df
        if search_q.strip():
            mask = display_df.astype(str).apply(
                lambda col: col.str.contains(search_q.strip(), case=False, na=False)
            ).any(axis=1)
            display_df = display_df[mask]
            st.caption(f"Menampilkan **{len(display_df):,}** baris yang cocok dengan `\"{search_q.strip()}\"`")

        # Highlight kuning di pratinjau tabel web juga untuk baris POI Internal
        def highlight_internal_row(row):
            if "Sumber POI" in row.index and "Internal" in str(row["Sumber POI"]):
                return ["background-color: rgba(250, 204, 21, 0.25);"] * len(row)
            return [""] * len(row)

        st.dataframe(
            display_df.style.apply(highlight_internal_row, axis=1),
            use_container_width=True,
            hide_index=True,
            height=440,
        )

    with tab_map:
        if not map_df.empty:
            st.caption(f"Sebaran **{len(map_df):,}** titik GPS kejadian di Indonesia.")
            st.map(map_df, latitude="lat", longitude="lon", size=40, color="#38bdf8")
        else:
            st.info("Tidak ada koordinat valid yang dapat ditampilkan di peta.")
else:
    st.markdown(
        """
        <div style="text-align:center; padding: 1.5rem 1rem; color: #94a3b8; font-size: 0.9rem;">
            Belum ada file yang di-upload. Unggah file <b>.xlsx</b> di atas untuk melihat dashboard grafik, analisa per kategori &amp; nama POI, peta lokasi, serta download laporan Excel &amp; PDF detail.
        </div>
        """,
        unsafe_allow_html=True,
    )

st.markdown(
    '<div class="app-footer">Ydalvia - Quality Business Analyst - Python Project Idea</div>',
    unsafe_allow_html=True,
)
