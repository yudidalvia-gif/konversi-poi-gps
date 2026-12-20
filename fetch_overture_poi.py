#!/usr/bin/env python3
"""
Menarik POI Indonesia terbaru langsung dari Overture Maps (S3 GeoParquet publik)
menggunakan DuckDB, lalu menyimpan ke poi_slim.csv.gz (lat,lon,name,cat).

Dipakai otomatis oleh GitHub Actions (.github/workflows/update_poi.yml)
atau bisa dijalankan manual:
    pip install duckdb
    python fetch_overture_poi.py
"""
import csv
import gzip
import json
import os
import sys
import urllib.request

import duckdb

OUTPUT_FILE = "poi_slim.csv.gz"
STAC_CATALOG_URL = "https://stac.overturemaps.org/catalog.json"

# Default batas confidence (0.0 - 1.0) untuk menjaga ukuran poi_slim.csv.gz tetap ringan (< 100 MB GitHub)
MIN_CONFIDENCE = float(os.environ.get("MIN_CONFIDENCE", "0.4"))


def get_latest_release():
    with urllib.request.urlopen(STAC_CATALOG_URL, timeout=20) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    release = data.get("latest")
    if not release:
        raise RuntimeError(f"Tidak menemukan field 'latest' di {STAC_CATALOG_URL}")
    return release


def main():
    release = get_latest_release()
    s3_path = f"s3://overturemaps-us-west-2/release/{release}/theme=places/type=place/*"
    print(f"Overture Maps release terbaru: {release}")
    print(f"Filter confidence >= {MIN_CONFIDENCE}")
    print("Menjalankan query DuckDB ke S3 (area Indonesia: lon 94..142, lat -12..8)...")

    con = duckdb.connect()
    con.execute("INSTALL httpfs; LOAD httpfs;")
    con.execute("SET s3_region='us-west-2';")

    # Deteksi otomatis kolom kategori (taxonomy.primary di rilis baru, fallback ke categories.primary)
    schema_cols = [
        r[0]
        for r in con.execute(f"DESCRIBE SELECT * FROM read_parquet('{s3_path}', hive_partitioning=1) LIMIT 1").fetchall()
    ]
    if "taxonomy" in schema_cols:
        cat_expr = "COALESCE(taxonomy.primary, '')"
    elif "categories" in schema_cols:
        cat_expr = "COALESCE(categories.primary, '')"
    else:
        cat_expr = "''"

    query = f"""
        SELECT
            ROUND(bbox.ymin, 5) AS lat,
            ROUND(bbox.xmin, 5) AS lon,
            TRIM(names.primary) AS name,
            TRIM({cat_expr}) AS cat
        FROM read_parquet('{s3_path}', hive_partitioning=1)
        WHERE bbox.xmin BETWEEN 94.0 AND 142.0
          AND bbox.ymin BETWEEN -12.0 AND 8.0
          AND names.primary IS NOT NULL
          AND TRIM(names.primary) != ''
          AND (confidence IS NULL OR confidence >= {MIN_CONFIDENCE})
          AND (
              addresses IS NULL
              OR len(addresses) = 0
              OR addresses[1].country IS NULL
              OR addresses[1].country = 'ID'
          )
    """

    cur = con.execute(query)
    kept = 0
    with gzip.open(OUTPUT_FILE, "wt", encoding="utf-8", newline="", compresslevel=9) as fout:
        writer = csv.writer(fout, lineterminator="\n")
        writer.writerow(["lat", "lon", "name", "cat"])
        while True:
            batch = cur.fetchmany(50000)
            if not batch:
                break
            writer.writerows(batch)
            kept += len(batch)
            if kept % 200000 == 0:
                print(f"  ...{kept:,} titik ditulis")

    size_mb = os.path.getsize(OUTPUT_FILE) / (1024 * 1024)
    print(f"\nSELESAI! Release: {release}")
    print(f"  Total POI Indonesia : {kept:,} titik")
    print(f"  Ukuran file         : {size_mb:.1f} MB ({OUTPUT_FILE})")

    if size_mb >= 95:
        print(
            "[ERROR] Ukuran file mendekati/melebihi batas 100 MB GitHub! "
            "Naikkan MIN_CONFIDENCE (mis. 0.6 atau 0.7) lalu jalankan ulang.",
            file=sys.stderr,
        )
        sys.exit(2)


if __name__ == "__main__":
    main()