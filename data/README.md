# Datos

## Producto V2 esperado

El script GEE crea ocho exportaciones independientes:

```text
KPI_NDVI_continente45m_2017.csv
…
KPI_NDVI_continente45m_2024.csv
```

La miniweb permite seleccionar los ocho archivos a la vez y los une en memoria mediante `id`. También se pueden combinar con `tools/combinar_csv_anuales.py`; si el resultado se guarda como `KPI_NDVI_continente45m_2017_2024.csv` en esta carpeta, la miniweb intentará cargarlo automáticamente. La clave de unión con el GeoPackage maestro es `id`.

## Geometría V2

`tramos_v2_buffers_continentales.geojson` contiene los 379 polígonos de 45 m hacia el continente utilizados por el script y el visor. Se publica en WGS 84 conforme al formato GeoJSON.

## Archivos heredados

Los CSV y XLSX que ya existían antes de esta rama son productos V1. Se conservan para trazabilidad, pero:

- no fueron calculados sobre los 379 búferes V2;
- no deben cargarse como resultados V2;
- no deben concatenarse directamente con la nueva serie;
- deben citarse indicando expresamente “metodología V1”.

La miniweb V2 solo reconoce automáticamente el nombre del archivo V2 combinado.
