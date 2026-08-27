#!/usr/bin/env python3
"""Genera un script GEE autocontenido desde los tramos KPI en GeoPackage.

El lector de GeoPackage no requiere GDAL; Shapely se utiliza para construir y
validar la franja unilateral de 45 m. En la capa KPI normalizada, el lado
izquierdo de cada línea corresponde al continente.
"""

from __future__ import annotations

import json
import math
import sqlite3
import struct
import sys
from pathlib import Path

from shapely.geometry import LineString, MultiPolygon, Polygon
from shapely.validation import explain_validity


BUFFER_M = 45.0
EARTH_R = 6_378_137.0


def gpkg_geometry(blob: bytes) -> tuple[int, list[tuple[float, float]]]:
    if blob[:2] != b"GP":
        raise ValueError("Geometría sin cabecera GeoPackage")
    envelope_code = (blob[3] >> 1) & 7
    envelope_bytes = {0: 0, 1: 32, 2: 48, 3: 48, 4: 64}[envelope_code]
    offset = 8 + envelope_bytes
    endian = "<" if blob[offset] == 1 else ">"
    geom_type = struct.unpack_from(endian + "I", blob, offset + 1)[0]
    base_type = geom_type % 1000
    has_z = 1000 <= geom_type < 2000 or 3000 <= geom_type < 4000
    has_m = 2000 <= geom_type < 3000 or 3000 <= geom_type < 4000
    dims = 2 + int(has_z) + int(has_m)
    if base_type == 1:
        values = struct.unpack_from(endian + "d" * dims, blob, offset + 5)
        return base_type, [(values[0], values[1])]
    if base_type == 2:
        n = struct.unpack_from(endian + "I", blob, offset + 5)[0]
        values = struct.unpack_from(endian + "d" * (dims * n), blob, offset + 9)
        return base_type, [
            (values[i * dims], values[i * dims + 1]) for i in range(n)
        ]
    raise ValueError(f"Tipo WKB no admitido: {geom_type}")


def projectors(points: list[tuple[float, float]]):
    lon0 = sum(p[0] for p in points) / len(points)
    lat0 = sum(p[1] for p in points) / len(points)
    cos_lat = math.cos(math.radians(lat0))

    def forward(p):
        return (
            math.radians(p[0] - lon0) * EARTH_R * cos_lat,
            math.radians(p[1] - lat0) * EARTH_R,
        )

    def inverse(p):
        return (
            lon0 + math.degrees(p[0] / (EARTH_R * cos_lat)),
            lat0 + math.degrees(p[1] / EARTH_R),
        )

    return forward, inverse


def clean_points(points, tolerance=0.05):
    forward, _ = projectors(points)
    cleaned = [points[0]]
    last_xy = forward(points[0])
    for point in points[1:]:
        point_xy = forward(point)
        if math.hypot(point_xy[0] - last_xy[0], point_xy[1] - last_xy[1]) >= tolerance:
            cleaned.append(point)
            last_xy = point_xy
    if len(cleaned) < 2:
        raise ValueError("Línea degenerada después de eliminar duplicados")
    return cleaned


def cross(a, b):
    return a[0] * b[1] - a[1] * b[0]


def offset_left_ring(points, width=BUFFER_M, miter_limit=4.0):
    points = clean_points(points)
    forward, inverse = projectors(points)
    xy = [forward(p) for p in points]
    dirs = []
    normals = []
    for a, b in zip(xy, xy[1:]):
        dx, dy = b[0] - a[0], b[1] - a[1]
        length = math.hypot(dx, dy)
        ux, uy = dx / length, dy / length
        dirs.append((ux, uy))
        normals.append((-uy, ux))

    offset = [
        (xy[0][0] + width * normals[0][0], xy[0][1] + width * normals[0][1])
    ]
    for i in range(1, len(xy) - 1):
        p = xy[i]
        d1, d2 = dirs[i - 1], dirs[i]
        n1, n2 = normals[i - 1], normals[i]
        q1 = (p[0] + width * n1[0], p[1] + width * n1[1])
        q2 = (p[0] + width * n2[0], p[1] + width * n2[1])
        denominator = cross(d1, d2)
        if abs(denominator) < 1e-10:
            offset.append(q1)
            continue
        delta = (q2[0] - q1[0], q2[1] - q1[1])
        t = cross(delta, d2) / denominator
        intersection = (q1[0] + t * d1[0], q1[1] + t * d1[1])
        miter = math.hypot(intersection[0] - p[0], intersection[1] - p[1])
        if miter <= width * miter_limit:
            offset.append(intersection)
        else:
            # Unión biselada para evitar picos extremos en quiebres muy agudos.
            offset.extend((q1, q2))
    offset.append(
        (xy[-1][0] + width * normals[-1][0], xy[-1][1] + width * normals[-1][1])
    )

    ring_xy = xy + list(reversed(offset)) + [xy[0]]
    ring = [inverse(p) for p in ring_xy]
    return ring, xy, offset


def polygon_area(points):
    return abs(
        sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(points, points[1:]))
    ) / 2.0


def line_length(points):
    return sum(
        math.hypot(b[0] - a[0], b[1] - a[1]) for a, b in zip(points, points[1:])
    )


def orientation(a, b, c):
    return cross((b[0] - a[0], b[1] - a[1]), (c[0] - a[0], c[1] - a[1]))


def proper_intersection(a, b, c, d, eps=1e-7):
    o1, o2 = orientation(a, b, c), orientation(a, b, d)
    o3, o4 = orientation(c, d, a), orientation(c, d, b)
    return (o1 * o2 < -eps) and (o3 * o4 < -eps)


def self_intersections(ring_xy):
    segments = list(zip(ring_xy, ring_xy[1:]))
    hits = []
    n = len(segments)
    for i, (a, b) in enumerate(segments):
        for j in range(i + 1, n):
            if j in (i - 1, i, i + 1) or (i == 0 and j == n - 1):
                continue
            c, d = segments[j]
            if proper_intersection(a, b, c, d):
                hits.append((i, j))
    return hits


def js_number(value):
    if value is None:
        return "null"
    if isinstance(value, float):
        return f"{value:.3f}".rstrip("0").rstrip(".")
    return str(value)


def buffer_left_geometry(points, width=BUFFER_M):
    points = clean_points(points)
    forward, inverse = projectors(points)
    line_xy = LineString([forward(p) for p in points])
    buffer_xy = line_xy.buffer(
        width,
        quad_segs=8,
        cap_style="flat",
        join_style="round",
        mitre_limit=5.0,
        single_sided=True,
    )
    # Una tolerancia de 50 cm reduce el literal de GEE sin incidencia material
    # frente al píxel Sentinel-2 de 10 m; se conserva la topología.
    buffer_xy = buffer_xy.simplify(0.50, preserve_topology=True)
    if buffer_xy.is_empty or not buffer_xy.is_valid:
        raise ValueError(f"Búfer inválido: {explain_validity(buffer_xy)}")

    def ring_lonlat(ring):
        return [inverse((x, y)) for x, y in ring.coords]

    def polygon_lonlat(poly):
        return [ring_lonlat(poly.exterior)] + [
            ring_lonlat(hole) for hole in poly.interiors
        ]

    if isinstance(buffer_xy, Polygon):
        coords = polygon_lonlat(buffer_xy)
        gee_type = "Polygon"
    elif isinstance(buffer_xy, MultiPolygon):
        coords = [polygon_lonlat(poly) for poly in buffer_xy.geoms]
        gee_type = "MultiPolygon"
    else:
        raise TypeError(f"Resultado de búfer inesperado: {buffer_xy.geom_type}")
    return gee_type, coords, line_xy, buffer_xy


def js_nested_coords(value):
    if isinstance(value, (list, tuple)) and value and isinstance(value[0], (int, float)):
        return f"[{value[0]:.6f},{value[1]:.6f}]"
    return "[" + ",".join(js_nested_coords(item) for item in value) + "]"


def main():
    if len(sys.argv) != 3:
        raise SystemExit(
            "Uso: generar_gee_v2_desde_gpkg.py TRAMOS.gpkg SALIDA.js"
        )
    gpkg = Path(sys.argv[1])
    output = Path(sys.argv[2])
    con = sqlite3.connect(gpkg)
    con.row_factory = sqlite3.Row
    table = con.execute(
        "SELECT table_name FROM gpkg_contents WHERE data_type='features'"
    ).fetchone()[0]
    rows = con.execute(
        f'''SELECT fid, id, departamento, localidad, longitud_m,
                   orden_costero, sentido_invertido, geom
            FROM "{table}" ORDER BY orden_costero'''
    ).fetchall()

    feature_lines = []
    ratios = []
    invalid = []
    for row in rows:
        geom_type, coords = gpkg_geometry(row["geom"])
        if geom_type != 2:
            raise ValueError(f"FID {row['fid']}: se esperaba LINESTRING")
        try:
            gee_type, polygon_coords, line_xy, polygon_xy = buffer_left_geometry(coords)
        except Exception as exc:
            invalid.append((row["id"], str(exc)))
            continue
        expected = line_xy.length * BUFFER_M
        ratios.append(polygon_xy.area / expected if expected else float("nan"))
        props = {
            "fid": row["fid"],
            "id": row["id"],
            "departamento": row["departamento"],
            "localidad": row["localidad"],
            "longitud_m": row["longitud_m"],
            "orden_costero": row["orden_costero"],
            "lado_buffer": "izquierdo_continental",
        }
        feature_lines.append(
            "ee.Feature(ee.Geometry."
            + gee_type
            + "("
            + js_nested_coords(polygon_coords)
            + ", null, false),"
            + json.dumps(props, ensure_ascii=False, separators=(",", ":"))
            + ")"
        )
    con.close()

    if invalid:
        raise RuntimeError(f"Polígonos con auto-intersecciones: {invalid[:20]}")

    years = list(range(2017, 2025))
    selectors_base = [
        "id", "fid", "orden_costero", "departamento", "localidad", "longitud_m"
    ]

    header = f"""// ============================================================================
// NDVI ANUAL MEDIANO POR TRAMO COSTERO — KPI AbE Uruguay
// Generado desde: {gpkg.name}
// Tramos: {len(rows)} | años: 2017–2024 | franja: 45 m solo hacia continente
//
// Control geométrico:
// - La capa está ordenada Nueva Palmira → Barra del Chuy.
// - Las 302 normales IMFIA apuntan al agua y validan que el continente queda
//   a la izquierda de la línea digitalizada (diferencia angular mediana 2,2°).
// - Los polígonos siguientes ya son franjas unilaterales: no se aplica buffer()
//   dentro de Earth Engine.
//
// Periodo:
// - Año calendario. 2017 es parcial desde el inicio de Sentinel-2 SR
//   (28-03-2017); los demás años abarcan enero–diciembre.
// - Cada píxel requiere al menos MIN_VALID_DAYS fechas despejadas distintas.
//
// Salida:
// - Un CSV independiente por año, con una fila por tramo. Separar las tareas
//   evita encadenar ocho reducciones pesadas en un único grafo de cómputo.
// - NDVI_AAAA: mediana espacial del compuesto temporal mediano del año.
// - *_sd: desviación espacial; *_npix: píxeles de 10 m aceptados.
// - *_ndias_med/min: mediana y mínimo de fechas válidas por píxel aceptado.
// ============================================================================

var ANOS = {json.dumps(years)};
var MIN_VALID_DAYS = 5;       // parámetro explícito de suficiencia temporal
var MAX_SCENE_CLOUD = 80;     // prefiltro; la máscara principal es por píxel
var CLEAR_THRESHOLD = 0.60;   // Cloud Score+: rango recomendado 0,50–0,65
var SCALE_M = 10;
var EXPORT_PREFIX = 'KPI_NDVI_continente45m_';
var FOLDER_DRIVE = 'KPI_Costa_DINABISE';

// Caja ajustada al corredor de los tramos. La versión anterior alcanzaba
// latitud -30 y cargaba teselas de casi todo Uruguay innecesariamente.
var ZONA_COSTERA = ee.Geometry.Rectangle(
  [-58.45, -35.02, -53.32, -33.70], null, false
);

// Franjas de 45 m al lado continental, calculadas previamente en plano local.
var tramosTierra = ee.FeatureCollection([
"""

    body = ",\n".join(feature_lines)

    footer = f"""
]);

print('Tramos cargados:', tramosTierra.size());
print('Superficie total de las franjas (km²):',
      tramosTierra.geometry().area(1).divide(1e6));

function prepararImagen(img) {{
  var scl = img.select('SCL');
  var mascaraSCL = scl.neq(1)   // saturado o defectuoso
    .and(scl.neq(3))            // sombra de nube
    .and(scl.neq(8))            // nube, probabilidad media
    .and(scl.neq(9))            // nube, probabilidad alta
    .and(scl.neq(10))           // cirrus
    .and(scl.neq(11));          // nieve/hielo
  var mascaraClara = img.select('cs_cdf').gte(CLEAR_THRESHOLD);
  var ndvi = img.normalizedDifference(['B8', 'B4']).rename('NDVI');
  return ndvi
    .updateMask(mascaraSCL)
    .updateMask(mascaraClara)
    .set('fecha', img.date().format('YYYY-MM-dd'))
    .copyProperties(img, ['system:time_start']);
}}

// Una imagen por fecha: evita contar dos teselas solapadas del mismo día como
// dos observaciones independientes.
function coleccionDiaria(anio) {{
  var inicio = ee.Date.fromYMD(anio, 1, 1);
  var fin = inicio.advance(1, 'year');
  var escenasBase = ee.ImageCollection('COPERNICUS/S2_SR_HARMONIZED')
    .filterDate(inicio, fin)
    .filterBounds(ZONA_COSTERA)
    .filter(ee.Filter.lt('CLOUDY_PIXEL_PERCENTAGE', MAX_SCENE_CLOUD))
    .select(['B4', 'B8', 'SCL']);
  var scores = ee.ImageCollection(
      'GOOGLE/CLOUD_SCORE_PLUS/V1/S2_HARMONIZED'
    )
    .filterDate(inicio, fin)
    .filterBounds(ZONA_COSTERA)
    .select(['cs_cdf']);
  var escenas = escenasBase
    .linkCollection(scores, ['cs_cdf'])
    .map(prepararImagen);

  // Agrupación por fecha mediante saveAll. Evita volver a filtrar toda la
  // colección para cada fecha, que era el principal cuello de memoria.
  var fechasUnicas = escenas.distinct(['fecha']);
  var grupos = ee.Join.saveAll('escenas_del_dia').apply({{
    primary: fechasUnicas,
    secondary: escenas,
    condition: ee.Filter.equals({{leftField: 'fecha', rightField: 'fecha'}})
  }});
  return ee.ImageCollection(grupos).map(function(representante) {{
    var fecha = ee.String(representante.get('fecha'));
    var imagenes = ee.ImageCollection.fromImages(
      ee.List(representante.get('escenas_del_dia'))
    );
    return imagenes.mosaic()
      .rename('NDVI')
      .set('fecha', fecha)
      .set('system:time_start', ee.Date(fecha).millis());
  }});
}}

function paqueteAnual(anio) {{
  var diaria = coleccionDiaria(anio);
  var nDias = diaria.select('NDVI').count().rename('n_dias');
  var suficiente = nDias.gte(MIN_VALID_DAYS);
  var ndvi = diaria.select('NDVI').median().rename('NDVI');
  return ndvi.updateMask(suficiente)
    .addBands(nDias.updateMask(suficiente))
    .set('anio', anio);
}}

var reducerQA = ee.Reducer.median()
  .combine({{reducer2: ee.Reducer.stdDev(), sharedInputs: true}})
  .combine({{reducer2: ee.Reducer.count(), sharedInputs: true}})
  .combine({{reducer2: ee.Reducer.min(), sharedInputs: true}});

var SELECTORES_BASE = {json.dumps(selectors_base, ensure_ascii=False)};

ANOS.forEach(function(anio) {{
  var paquete = paqueteAnual(anio);
  var stats = paquete.reduceRegions({{
    collection: tramosTierra,
    reducer: reducerQA,
    scale: SCALE_M,
    tileScale: 8
  }});

  var resultadoAnual = stats.map(function(f) {{
    return ee.Feature(f)
      .set('NDVI_' + anio, f.get('NDVI_median'))
      .set('NDVI_' + anio + '_sd', f.get('NDVI_stdDev'))
      .set('NDVI_' + anio + '_npix', f.get('NDVI_count'))
      .set('NDVI_' + anio + '_ndias_med', f.get('n_dias_median'))
      .set('NDVI_' + anio + '_ndias_min', f.get('n_dias_min'));
  }});

  var selectores = SELECTORES_BASE.concat([
    'NDVI_' + anio,
    'NDVI_' + anio + '_sd',
    'NDVI_' + anio + '_npix',
    'NDVI_' + anio + '_ndias_med',
    'NDVI_' + anio + '_ndias_min'
  ]);

  Export.table.toDrive({{
    collection: resultadoAnual.select(selectores),
    description: EXPORT_PREFIX + anio,
    folder: FOLDER_DRIVE,
    fileNamePrefix: EXPORT_PREFIX + anio,
    fileFormat: 'CSV',
    selectors: selectores
  }});
}});

print('Se crearon ' + ANOS.length + ' tareas independientes.');
print('Ejecútalas desde Tasks; luego combina los CSV por id.');

Map.setCenter(-55.7, -34.5, 8);
Map.addLayer(
  tramosTierra.style({{color: '00a651', fillColor: '00a65155', width: 3}}),
  {{}},
  'Franjas continentales de 45 m'
);
"""

    output.write_text(header + body + footer, encoding="utf-8")
    ratios_sorted = sorted(ratios)
    print(f"Generado: {output}")
    print(f"Tramos: {len(rows)}")
    print(
        "Área/(longitud×45 m): "
        f"min={ratios_sorted[0]:.6f}, "
        f"mediana={ratios_sorted[len(ratios_sorted)//2]:.6f}, "
        f"max={ratios_sorted[-1]:.6f}"
    )
    print("Auto-intersecciones: 0")


if __name__ == "__main__":
    main()
