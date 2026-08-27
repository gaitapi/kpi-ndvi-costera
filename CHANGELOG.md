# Registro de cambios

## Versión 2 — propuesta

### Geometría

- Se sustituye el conjunto anterior por 379 tramos identificados mediante `id` y `orden_costero`.
- Se reemplaza el búfer bilateral de 45 m por una franja unilateral de 45 m hacia el continente.
- Se valida el sentido de digitalización mediante 302 normales IMFIA.
- Se incorporan geometrías válidas y sin auto-intersecciones en el script GEE y en GeoJSON.

### Periodo temporal

- Se adopta el año calendario como unidad de composición.
- El año 2017 se trata explícitamente como parcial desde el inicio de Sentinel-2 SR Harmonized, el 28 de marzo.
- Se abandona la denominación estival porque no permitía reproducir los valores de 2017 presentes en la serie histórica.

### Calidad de las observaciones

- Se añade Cloud Score+ con `cs_cdf ≥ 0,60`.
- Se mantiene una exclusión complementaria de píxeles SCL saturados, con sombra, nube, cirrus o nieve.
- Se mosaican teselas por fecha.
- Se exige un mínimo configurable de cinco fechas válidas por píxel.
- Se exportan métricas de fechas válidas y píxeles aceptados.
- Se limita la búsqueda de imágenes al corredor costero y se filtra también Cloud Score+ por año y zona.
- Se sustituye la agrupación diaria iterativa por una unión `saveAll`.
- Se crean ocho tareas anuales independientes para evitar superar la memoria de Earth Engine.

### Productos

- Nuevo script `gee/kpi_ndvi_tramos_v2_continente45m.js`.
- Nuevo GeoJSON de búferes continentales.
- Nueva miniweb V2 con Esri World Imagery, trazos reforzados y carga conjunta de CSV anuales.
- Nueva herramienta para combinar las ocho exportaciones anuales por `id`.
- Nueva documentación metodológica y de datos.
- Los CSV preexistentes se declaran productos V1 y no se reinterpretan.

## Versión 1 — legado

La versión original se conserva en el historial de `main` y en los archivos heredados. Sus resultados siguen siendo válidos como producto histórico bajo su propia definición espacial y temporal, pero no deben concatenarse directamente con V2 sin un análisis de sensibilidad.
