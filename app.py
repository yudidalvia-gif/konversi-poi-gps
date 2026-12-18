import io
import os
import re
import numpy as np
import pandas as pd
import openpyxl
import streamlit as st
from sklearn.neighbors import BallTree

# ==========================================================
# KONFIGURASI HALAMAN & GOOGLE DRIVE
# ==========================================================
st.set_page_config(
    page_title="GPS → POI Indonesia | Operational Tool",
    page_icon="📍",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# File ID dari Google Drive poi_indonesia_all.csv
DRIVE_FILE_ID = st.secrets.get("DRIVE_FILE_ID", "1gvDTMiAJ4eBcoPtwxSUlXGRspQRA_55x")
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

        /* Sembunyikan chrome default yang tidak perlu */
        #MainMenu {visibility: hidden;}
        footer {visibility: hidden;}
        header {background: transparent !important;}

        .block-container {
            padding-top: 2rem !important;
            padding-bottom: 3rem !important;
            max-width: 1180px !important;
        }

        /* Hero Banner */
        .hero-card {
            background: linear-gradient(135deg, rgba(15, 23, 42, 0.96) 0%, rgba(30, 41, 59, 0.92) 55%, rgba(17, 24, 39, 0.98) 100%);
            border: 1px solid rgba(56, 189, 248, 0.25);
            border-radius: 20px;
            padding: 2rem 2.2rem;
            margin-bottom: 1.5rem;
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
            margin-bottom: 0.9rem;
        }
        .hero-dot {
            width: 8px;
            height: 8px;
            border-radius: 50%;
            background: #10b981;
            box-shadow: 0 0 10px #10b981;
            display: inline-block;
        }
        .hero-title {
            font-size: 2.15rem;
            font-weight: 800;
            line-height: 1.2;
            margin: 0 0 0.45rem 0;
            background: linear-gradient(90deg, #f8fafc 0%, #bae6fd 60%, #a5b4fc 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }
        .hero-sub {
            color: #cbd5e1;
            font-size: 0.98rem;
            line-height: 1.55;
            margin: 0;
            max-width: 720px;
        }
        .hero-steps {
            display: flex;
            flex-wrap: wrap;
            gap: 10px;
            margin-top: 1.2rem;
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
        .step-pill b {
            color: #38bdf8;
        }

        /* Upload Area Styling */
        [data-testid="stFileUploaderDropzone"] {
            border: 2px dashed rgba(56, 189, 248, 0.45) !important;
            border-radius: 16px !important;
            background: rgba(15, 23, 42, 0.45) !important;
            padding: 1.4rem 1.2rem !important;
            transition: all 0.2s ease !important;
        }
        [data-testid="stFileUploaderDropzone"]:hover {
            border-color: rgba(56, 189, 248, 0.85) !important;
            background: rgba(30, 41, 59, 0.6) !important;
        }

        /* KPI Cards */
        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(4, 1fr);
            gap: 14px;
            margin: 1.1rem 0 1.3rem 0;
        }
        @media (max-width: 768px) {
            .kpi-grid {
                grid-template-columns: repeat(2, 1fr);
            }
        }
        .kpi-card {
            background: rgba(15, 23, 42, 0.78);
            border: 1px solid rgba(148, 163, 184, 0.18);
            border-radius: 16px;
            padding: 1.1rem 1.25rem;
            position: relative;
            overflow: hidden;
        }
        .kpi-card.blue   { border-top: 3px solid #38bdf8; }
        .kpi-card.violet { border-top: 3px solid #818cf8; }
        .kpi-card.green  { border-top: 3px solid #10b981; }
        .kpi-card.amber  { border-top: 3px solid #f59e0b; }

        .kpi-label {
            color: #94a3b8;
            font-size: 0.78rem;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            margin-bottom: 0.35rem;
        }
        .kpi-value {
            color: #f8fafc;
            font-size: 1.95rem;
            font-weight: 800;
            line-height: 1.1;
            margin-bottom: 0.25rem;
        }
        .kpi-note {
            color: #cbd5e1;
            font-size: 0.78rem;
        }

        /* Match Progress Bar */
        .match-wrap {
            background: rgba(15, 23, 42, 0.72);
            border: 1px solid rgba(148, 163, 184, 0.18);
            border-radius: 14px;
            padding: 0.85rem 1.15rem;
            margin-bottom: 1.2rem;
        }
        .match-head {
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-size: 0.85rem;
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
            background: linear-gradient(90deg, #06b6d4 0%, #10b981 100%);
            border-radius: 999px;
        }

        /* Primary Download Button */
        div[data-testid="stDownloadButton"] > button {
            background: linear-gradient(90deg, #0ea5e9 0%, #6366f1 100%) !important;
            color: #ffffff !important;
            border: none !important;
            border-radius: 14px !important;
            padding: 0.85rem 1.4rem !important;
            font-size: 1rem !important;
            font-weight: 700 !important;
            letter-spacing: 0.01em !important;
            box-shadow: 0 12px 28px -10px rgba(99, 102, 241, 0.55) !important;
            transition: transform 0.15s ease, box-shadow 0.15s ease !important;
        }
        div[data-testid="stDownloadButton"] > button:hover {
            transform: translateY(-1px) !important;
            box-shadow: 0 16px 32px -10px rgba(14, 165, 233, 0.65) !important;
        }

        /* Footer */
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
# HELPER: DETEKSI KOLOM & EKSTRAK KOORDINAT
# ==========================================================
def detect_poi_columns(columns):
    cols_lower = {str(c).strip().lower(): c for c in columns}
    lat_col = next(
        (cols_lower[k] for k in cols_lower if k in ["lat", "latitude", "y", "lintang"]),
        None,
    )
    lon_col = next(
        (cols_lower[k] for k in cols_lower if k in ["lon", "lng", "long", "longitude", "x", "bujur"]),
        None,
    )
    name_col = next(
        (cols_lower[k] for k in cols_lower if any(w in k for w in ["name", "nama", "poi", "label", "title"])),
        None,
    )
    if not lat_col:
        lat_col = next((c for c in columns if "lat" in str(c).lower()), None)
    if not lon_col:
        lon_col = next(
            (c for c in columns if any(w in str(c).lower() for w in ["lon", "lng", "long"])),
            None,
        )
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
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return None, None

    patterns = [
        r"[?&](?:query|q|viewpoint)=(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)",
        r"@(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)",
        r"!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)",
        r"^(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)$",
    ]
    for pattern in patterns:
        m = re.search(pattern, s)
        if m:
            lat, lon = float(m.group(1)), float(m.group(2))
            if -12.0 <= lat <= 8.0 and 94.0 <= lon <= 142.0:
                return lat, lon
    return None, None


# ==========================================================
# LOAD DATABASE POI SEKALI SAJA (CACHED DI RAM SERVER)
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
# PROSES FILE EXCEL GPS YANG DI-UPLOAD
# ==========================================================
def process_excel(file_bytes: bytes, df_poi, tree, name_col, extra_cols, max_radius_m: float):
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

    if not longlat_col:
        longlat_col = ws.max_column + 1
        ws.cell(1, longlat_col).value = "LONGLAT"

    start_col = ws.max_column + 1
    ws.cell(1, start_col).value = "POI Terdekat"
    ws.cell(1, start_col + 1).value = "Jarak (meter)"
    for i, ec in enumerate(extra_cols):
        ws.cell(1, start_col + 2 + i).value = f"POI {ec}"

    coords_to_query = []
    row_indices = []
    filled_from_link = 0
    already_had_longlat = 0
    missing_rows = 0

    for r in range(2, ws.max_row + 1):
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
    if coords_to_query:
        q_rad = np.radians(np.array(coords_to_query, dtype=np.float64))
        dists, idxs = tree.query(q_rad, k=1)
        dists_m = dists[:, 0] * 6371000.0
        matched_idx = idxs[:, 0]

        for row_num, d_m, p_idx in zip(row_indices, dists_m, matched_idx):
            d_val = round(float(d_m), 1)
            if max_radius_m == 0 or d_val <= max_radius_m:
                ws.cell(row_num, start_col).value = df_poi.at[p_idx, name_col]
                ws.cell(row_num, start_col + 1).value = d_val
                for i, ec in enumerate(extra_cols):
                    ws.cell(row_num, start_col + 2 + i).value = df_poi.at[p_idx, ec]
                matched_within_radius += 1
            else:
                ws.cell(row_num, start_col).value = "Di luar radius"
                ws.cell(row_num, start_col + 1).value = d_val

    out_buffer = io.BytesIO()
    wb.save(out_buffer)
    out_buffer.seek(0)

    preview_df = pd.read_excel(io.BytesIO(out_buffer.getvalue()))
    map_df = pd.DataFrame(coords_to_query, columns=["lat", "lon"]) if coords_to_query else pd.DataFrame(columns=["lat", "lon"])

    stats = {
        "total": max(0, ws.max_row - 1),
        "already_had": already_had_longlat,
        "filled_from_link": filled_from_link,
        "matched": matched_within_radius,
        "missing": missing_rows,
    }
    return out_buffer, preview_df, map_df, stats


# ==========================================================
# LOAD DATA & HERO HEADER
# ==========================================================
try:
    df_poi, tree, lat_col, lon_col, name_col, extra_cols = load_poi_index(DRIVE_FILE_ID)
except Exception as e:
    st.error(f"Gagal memuat database POI dari Google Drive: {e}")
    st.info(
        "Pastikan file **poi_indonesia_all.csv** di Google Drive diatur aksesnya ke "
        "**Anyone with the link (Viewer)**."
    )
    st.stop()

st.markdown(
    f"""
    <div class="hero-card">
        <div class="hero-badge">
            <span class="hero-dot"></span>
            {len(df_poi):,} Titik POI Indonesia Aktif
        </div>
        <h1 class="hero-title">GPS → POI Indonesia</h1>
        <p class="hero-sub">
            Ubah data koordinat GPS unit menjadi nama lokasi <b>Point of Interest (POI)</b> Indonesia secara instan.
            Hyperlink <b>Google Maps</b> dan <b>StreetView</b> yang belum punya <code>LONGLAT</code> langsung diekstrak otomatis.
        </p>
        <div class="hero-steps">
            <div class="step-pill"><b>1.</b> Upload Excel (.xlsx)</div>
            <div class="step-pill"><b>2.</b> Otomatis Ekstrak Link &amp; Cocokkan POI</div>
            <div class="step-pill"><b>3.</b> Cek Peta &amp; Download Hasil</div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# ==========================================================
# PENGATURAN OPSIONAL & UPLOAD FILE
# ==========================================================
with st.expander("⚙️ Pengaturan Pencocokan (Opsional)"):
    col_set1, col_set2 = st.columns([2, 1])
    with col_set1:
        max_radius = st.number_input(
            "Batas radius maksimal POI dalam meter (isi 0 agar selalu mengambil POI terdekat)",
            min_value=0,
            max_value=50000,
            value=0,
            step=100,
        )
    with col_set2:
        st.caption(
            f"**Skema Database POI**\n\n"
            f"Nama POI: `{name_col}`  \n"
            f"Koordinat: `{lat_col}`, `{lon_col}`"
        )

uploaded_file = st.file_uploader(
    "Seret & lepas file Excel GPS kamu di sini (.xlsx)",
    type=["xlsx"],
    help="Mendukung format Excel dengan kolom LONGLAT dan/atau hyperlink Google Maps / StreetView.",
)

# ==========================================================
# HASIL PROSES
# ==========================================================
if uploaded_file is not None:
    with st.spinner("Sedang mengekstrak koordinat & mencocokkan POI terdekat..."):
        out_buffer, preview_df, map_df, stats = process_excel(
            uploaded_file.getvalue(), df_poi, tree, name_col, extra_cols, max_radius
        )

    total = stats["total"]
    match_pct = (stats["matched"] / total * 100) if total > 0 else 0.0

    # KPI Cards
    st.markdown(
        f"""
        <div class="kpi-grid">
            <div class="kpi-card blue">
                <div class="kpi-label">Total Baris</div>
                <div class="kpi-value">{stats['total']:,}</div>
                <div class="kpi-note">Data dari {uploaded_file.name}</div>
            </div>
            <div class="kpi-card violet">
                <div class="kpi-label">LONGLAT dari Link</div>
                <div class="kpi-value">{stats['filled_from_link']:,}</div>
                <div class="kpi-note">Diekstrak dari GMap / StreetView</div>
            </div>
            <div class="kpi-card green">
                <div class="kpi-label">Cocok POI</div>
                <div class="kpi-value">{stats['matched']:,}</div>
                <div class="kpi-note">{match_pct:.1f}% berhasil dipetakan</div>
            </div>
            <div class="kpi-card amber">
                <div class="kpi-label">Koordinat Kosong</div>
                <div class="kpi-value">{stats['missing']:,}</div>
                <div class="kpi-note">Baris tanpa data lokasi valid</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Progress Bar Akurasi Pemetaan
    st.markdown(
        f"""
        <div class="match-wrap">
            <div class="match-head">
                <span>Tingkat Keberhasilan Pemetaan POI</span>
                <span><b>{match_pct:.1f}%</b> ({stats['matched']:,} / {total:,} baris)</span>
            </div>
            <div class="match-bar-bg">
                <div class="match-bar-fill" style="width: {min(100, match_pct):.1f}%;"></div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Download Button
    st.download_button(
        label="⬇️  Download Excel Hasil POI",
        data=out_buffer,
        file_name=f"HASIL_{uploaded_file.name}",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    st.write("")

    # Tab Pratinjau Tabel & Peta
    tab_table, tab_map = st.tabs(["📋 Pratinjau Tabel", "🗺️ Peta Titik GPS"])

    with tab_table:
        search_q = st.text_input(
            "Filter cepat",
            placeholder="Ketik kata kunci (misal: area, nama POI, atau tanggal)...",
            label_visibility="collapsed",
        )
        display_df = preview_df
        if search_q.strip():
            mask = display_df.astype(str).apply(
                lambda col: col.str.contains(search_q.strip(), case=False, na=False)
            ).any(axis=1)
            display_df = display_df[mask]
            st.caption(f"Menampilkan **{len(display_df):,}** baris yang cocok dengan `\"{search_q.strip()}\"`")

        st.dataframe(display_df, use_container_width=True, hide_index=True, height=440)

    with tab_map:
        if not map_df.empty:
            st.caption(f"Sebaran **{len(map_df):,}** titik GPS yang berhasil diekstrak di Indonesia.")
            st.map(map_df, latitude="lat", longitude="lon", size=40, color="#38bdf8")
        else:
            st.info("Tidak ada koordinat valid yang dapat ditampilkan di peta.")
else:
    st.markdown(
        """
        <div style="text-align:center; padding: 1.5rem 1rem; color: #94a3b8; font-size: 0.9rem;">
            Belum ada file yang di-upload. Unggah file <b>.xlsx</b> di atas untuk melihat ringkasan, pratinjau tabel, dan peta lokasi.
        </div>
        """,
        unsafe_allow_html=True,
    )

st.markdown(
    '<div class="app-footer">GPS → POI Indonesia • Pencocokan Spasial BallTree (Haversine) • Siap Pakai untuk Tim Operasional</div>',
    unsafe_allow_html=True,
)
