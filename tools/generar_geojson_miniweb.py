#!/usr/bin/env python3
"""Genera GeoJSON y miniweb V2 desde el GeoPackage maestro."""

from __future__ import annotations

import argparse
import json
import sqlite3
import sys
from pathlib import Path

TOOLS_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(TOOLS_DIR))

from generar_gee_v2_desde_gpkg import buffer_left_geometry, gpkg_geometry


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("gpkg", type=Path)
    parser.add_argument("--output-dir", type=Path, default=Path(__file__).resolve().parent)
    args = parser.parse_args()
    out = args.output_dir
    (out / "data").mkdir(parents=True, exist_ok=True)

    con = sqlite3.connect(args.gpkg)
    con.row_factory = sqlite3.Row
    table = con.execute("SELECT table_name FROM gpkg_contents WHERE data_type='features'").fetchone()[0]
    rows = con.execute(
        f'''SELECT fid,id,departamento,localidad,longitud_m,orden_costero,geom
            FROM "{table}" ORDER BY orden_costero'''
    ).fetchall()
    features = []
    for row in rows:
        kind, line = gpkg_geometry(row["geom"])
        if kind != 2:
            raise ValueError(f"FID {row['fid']} no es LINESTRING")
        geom_type, coords, _, polygon = buffer_left_geometry(line)
        if not polygon.is_valid:
            raise ValueError(f"Búfer inválido para id={row['id']}")
        features.append({
            "type": "Feature",
            "geometry": {"type": geom_type, "coordinates": coords},
            "properties": {
                "fid": row["fid"], "id": row["id"],
                "departamento": row["departamento"], "localidad": row["localidad"],
                "longitud_m": row["longitud_m"], "orden_costero": row["orden_costero"],
                "buffer_m": 45, "lado": "continental"
            }
        })
    con.close()
    geo = {"type": "FeatureCollection", "name": "tramos_v2_buffers_continentales", "features": features}
    compact = json.dumps(geo, ensure_ascii=False, separators=(",", ":"))
    # El visor solo necesita estos cuatro atributos. La capa GeoJSON publicada
    # conserva el resto, pero se evita duplicarlos dentro del HTML autocontenido.
    web_geo = {
        "type": "FeatureCollection",
        "features": [
            {
                "type": "Feature",
                "geometry": feature["geometry"],
                "properties": {
                    key: feature["properties"][key]
                    for key in ("id", "departamento", "localidad", "longitud_m")
                },
            }
            for feature in features
        ],
    }
    compact_web = json.dumps(web_geo, ensure_ascii=False, separators=(",", ":"))
    pretty_path = out / "data" / "tramos_v2_buffers_continentales.geojson"
    pretty_path.write_text(compact, encoding="utf-8")
    template = (out / "index.template.html").read_text(encoding="utf-8")
    (out / "index.html").write_text(template.replace("__GEOJSON__", compact_web), encoding="utf-8")
    print(f"{len(features)} geometrías: {pretty_path}")
    print(out / "index.html")


if __name__ == "__main__":
    main()
