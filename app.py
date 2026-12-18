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
    page_title="Konversi GPS ke POI Indonesia",
    page_icon="📍",
    layout="wide",
)

# File ID dari Google Drive poi_indonesia_all.csv
DRIVE_FILE_ID = st.secrets.get("DRIVE_FILE_ID", "1gvDTMiAJ4eBcoPtwxSUlXGRspQRA_55x")
CSV_PATH = "poi_indonesia_all.csv"
PARQUET_PATH = "poi_indonesia_all.parquet"
META_PATH = "poi_cols.txt"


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
            # Validasi kasar wilayah Indonesia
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

        # Baca header saja untuk deteksi kolom hemat RAM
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

        # Hapus koordinat di luar Indonesia untuk akurasi & hemat memori
        mask_id = (
            (df_poi[lat_col] >= -12.0)
            & (df_poi[lat_col] <= 8.0)
            & (df_poi[lon_col] >= 94.0)
            & (df_poi[lon_col] <= 142.0)
        )
        df_poi = df_poi[mask_id].reset_index(drop=True)

        # Pastikan kolom teks disimpan rapi
        for col in [name_col] + extra_cols:
            df_poi[col] = df_poi[col].fillna("").astype(str)

        df_poi.to_parquet(PARQUET_PATH, index=False)
        with open(META_PATH, "w", encoding="utf-8") as f:
            f.write("\n".join([lat_col, lon_col, name_col, "|".join(extra_cols)]))

        # Hapus CSV mentah jika sudah jadi Parquet untuk hemat ruang server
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

    # Cari indeks kolom (tidak sensitif huruf besar/kecil & spasi awal/akhir)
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

    # Buat DataFrame preview untuk ditampilkan langsung di halaman web
    preview_df = pd.read_excel(io.BytesIO(out_buffer.getvalue()))
    stats = {
        "total": max(0, ws.max_row - 1),
        "already_had": already_had_longlat,
        "filled_from_link": filled_from_link,
        "matched": matched_within_radius,
        "missing": missing_rows,
    }
    return out_buffer, preview_df, stats


# ==========================================================
# TAMPILAN UTAMA (WEB APP UNTUK TIM)
# ==========================================================
st.title("📍 Konversi Data GPS ke POI Indonesia")
st.write(
    "Upload file Excel GPS unit (seperti **Convert POI.xlsx**). "
    "Sistem otomatis mengisi **LONGLAT** yang kosong dari hyperlink **Google Maps / StreetView** "
    "dan mencocokkan **POI terdekat di Indonesia**."
)

try:
    df_poi, tree, lat_col, lon_col, name_col, extra_cols = load_poi_index(DRIVE_FILE_ID)
    st.caption(
        f"Database POI aktif: **{len(df_poi):,}** titik lokasi di Indonesia "
        f"(kolom: `{name_col}` | koordinat: `{lat_col}`, `{lon_col}`)."
    )
except Exception as e:
    st.error(f"Gagal memuat database POI dari Google Drive: {e}")
    st.info(
        "Pastikan file **poi_indonesia_all.csv** di Google Drive diatur aksesnya ke "
        "**Anyone with the link (Viewer)**."
    )
    st.stop()

with st.expander("Pengaturan Opsional"):
    max_radius = st.number_input(
        "Batas radius maksimal POI dalam meter (isi 0 jika selalu ambil POI terdekat)",
        min_value=0,
        max_value=50000,
        value=0,
        step=100,
    )

uploaded_file = st.file_uploader(
    "Upload File Excel GPS (.xlsx)",
    type=["xlsx"],
    help="Mendukung format Excel dengan kolom LONGLAT dan/atau hyperlink Google Maps / StreetView.",
)

if uploaded_file is not None:
    with st.spinner("Memproses koordinat dan mencocokkan POI..."):
        out_buffer, preview_df, stats = process_excel(
            uploaded_file.getvalue(), df_poi, tree, name_col, extra_cols, max_radius
        )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Baris", f"{stats['total']:,}")
    c2.metric("LONGLAT Terisi dari Link", f"{stats['filled_from_link']:,}")
    c3.metric("Cocok POI", f"{stats['matched']:,}")
    c4.metric("Koordinat Kosong", f"{stats['missing']:,}")

    st.download_button(
        label="⬇️ Download Excel Hasil POI",
        data=out_buffer,
        file_name=f"HASIL_{uploaded_file.name}",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

    st.subheader("Pratinjau Hasil")
    st.dataframe(preview_df, use_container_width=True, hide_index=True)