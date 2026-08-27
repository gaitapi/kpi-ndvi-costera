# KPI de vegetación costera de Uruguay — versión 2

Indicador espacial de condición de la vegetación costera basado en **NDVI anual mediano**, calculado sobre **379 tramos** de la costa uruguaya y dentro de una franja de **45 m situada únicamente hacia el continente**.

La versión 2 actualiza la geometría de los tramos, hace explícito el control de calidad temporal y corrige ambigüedades metodológicas de la primera versión. Los resultados de ambas versiones deben conservarse como series diferentes hasta completar una evaluación de comparabilidad.

## Miniweb

- **Visor publicado actualmente:** <https://gaitapi.github.io/kpi-ndvi-costera/>
- **Visor V2:** `index.html` en esta rama. Sustituirá la dirección anterior cuando la V2 se incorpore a `main`.

El visor V2 utiliza por defecto **Esri World Imagery**, contornos gruesos y una leyenda de alta legibilidad. Representa los 379 búferes continentales y permite cargar simultáneamente los CSV anuales exportados por Google Earth Engine o un único CSV ya combinado. Mientras no existan datos V2, muestra las geometrías y la metodología, pero no reutiliza valores V1 como si fueran nuevos resultados.

## Descripción

El indicador sintetiza la condición espectral de la vegetación en la franja costera inmediata. Para cada año y cada píxel Sentinel-2 de 10 m se calcula la mediana temporal del NDVI; posteriormente se obtiene la mediana espacial dentro de la franja continental asociada a cada tramo.

La unidad de análisis es el tramo identificado por `id`. Earth Engine genera una tarea independiente por año para no exceder la memoria; los ocho archivos pueden cargarse juntos en el visor o combinarse en formato ancho mediante la herramienta incluida.

## Cambios principales respecto a la V1

| Componente | V1 | V2 |
|---|---|---|
| Universo espacial | Aproximadamente 357–360 geometrías según archivo | 379 tramos con `id` estable |
| Área de cálculo | `buffer(45)`, 45 m a ambos lados de la línea | 45 m exclusivamente hacia el continente |
| Orientación | No documentada mediante control externo | Verificada con 302 normales IMFIA |
| Periodo anual | Documentado como verano, con una asignación de 2017 no reproducible mediante Sentinel-2 SR | Año calendario; 2017 se reconoce como parcial desde el 28/03/2017 |
| Nubes | SCL y prefiltro de escena | SCL + Cloud Score+ (`cs_cdf ≥ 0,60`) |
| Observaciones | Sin mínimo temporal explícito | Mínimo de 5 fechas despejadas distintas por píxel |
| Teselas del mismo día | Podían contabilizarse como escenas separadas | Se mosaican por fecha antes del recuento |
| Salida | Una fila por tramo y año | Una fila por tramo, lista para unir por `id` |
| Control de calidad | Mediana, desviación y número de píxeles | Lo anterior más mínimo y mediana de fechas válidas |

Las razones y consecuencias de estos cambios se desarrollan en [`docs/metodologia_v2.md`](docs/metodologia_v2.md) y en [`CHANGELOG.md`](CHANGELOG.md).

## Metodología resumida

1. Se parte de la línea de tramos KPI, ordenada desde Nueva Palmira hasta Barra del Chuy.
2. Se construye un búfer unilateral positivo de 45 m al lado izquierdo de cada línea. Dada la orientación normalizada, ese lado corresponde al continente.
3. La orientación se contrasta con 302 normales IMFIA. Las normales apuntan al agua y coinciden con el lado derecho de los tramos, con una diferencia angular mediana de 2,2°.
4. Se utiliza `COPERNICUS/S2_SR_HARMONIZED` a 10 m.
5. Las imágenes se enlazan con `GOOGLE/CLOUD_SCORE_PLUS/V1/S2_HARMONIZED` y se complementan con la clasificación SCL.
6. Las teselas de una misma fecha se convierten en un único mosaico diario.
7. Solo se aceptan píxeles con al menos cinco fechas válidas en el año.
8. Se calcula el compuesto anual mediano del NDVI y, después, la mediana espacial por tramo.
9. Se exportan valores y métricas de suficiencia temporal para auditar cada resultado.

## Índices utilizados

| Índice | Fórmula | Estado en V2 | Uso |
|---|---|---|---|
| **NDVI** | `(NIR − Rojo) / (NIR + Rojo)` | Principal | Condición y vigor espectral de la vegetación |
| **DVR** | Fracción de píxeles con `NDVI > 0,2` | Heredado, no recalculado todavía | Proporción de vegetación activa |
| **NDSSI** | `(Verde − NIR) / (Verde + NIR)` | Legado | Aproximación histórica al suelo desnudo |
| **BSI** | `((SWIR + Rojo) − (NIR + Azul)) / ((SWIR + Rojo) + (NIR + Azul))` | Complementario futuro | Discriminación de suelo desnudo con NIR y SWIR |

La publicación inicial de la V2 recalcula únicamente el NDVI. Los archivos DVR, NDSSI y tendencias presentes en `data/` pertenecen a la V1 hasta que se indique expresamente lo contrario.

## Clasificación e identificación de tramos

La capa fuente contiene, entre otros, los siguientes atributos:

- `id`: identificador estable para uniones;
- `orden_costero`: secuencia Nueva Palmira → Barra del Chuy;
- `departamento` y `localidad`;
- `longitud_m`;
- `form_vegetal` y `prioridad_2019`;
- atributos del KPI AbE y de acciones de restauración.

El script GEE incorpora los campos indispensables para el cálculo y la unión. Los demás atributos permanecen en el GeoPackage maestro y deben recuperarse mediante `id`, evitando duplicar versiones divergentes de la tabla temática.

La clasificación temática de la nueva capa se resume así:

| Criterio | Clases y número de tramos |
|---|---|
| Departamento | Colonia 69; San José 37; Montevideo 58; Canelones 47; Maldonado 64; Rocha 104 |
| Formación vegetal de referencia | Herbazal psamófilo 230; agua 56; matorral y bosque psamófilo 26; herbazal halófito 20; campo natural 16; herbazal hidrófilo 13; herbazal rupícola 10; matorral psamófilo 4; bosque psamófilo hidrófilo 2; bosque psamófilo 2 |
| Prioridad 2019 | Restaurar (urbano) 214; restaurar (rural) 130; conservar 24; restaurar (sin urbano) 11 |
| Tipo de indicador AbE | `Desempeño — Outcome (estable)` 333; `Desempeño — Outcome (positivo)` 23; sin clase 23 |

Estas clases describen los tramos y no modifican el cálculo espectral del NDVI.

## Estructura del repositorio

```text
kpi-ndvi-costera/
├── README.md
├── CHANGELOG.md
├── CITATION.cff
├── index.html
├── index.template.html
├── docs/
│   └── metodologia_v2.md
├── gee/
│   └── kpi_ndvi_tramos_v2_continente45m.js
├── data/
│   ├── README.md
│   ├── tramos_v2_buffers_continentales.geojson
│   └── [archivos V1 heredados]
├── tools/
│   ├── generar_gee_v2_desde_gpkg.py
│   ├── generar_geojson_miniweb.py
│   └── combinar_csv_anuales.py
├── requirements.txt
└── LICENSE
```

## Ejecución en Google Earth Engine

1. Abrir `gee/kpi_ndvi_tramos_v2_continente45m.js` en el editor de Earth Engine.
2. Ejecutar el script.
3. En **Tasks**, ejecutar las ocho tareas `KPI_NDVI_continente45m_AAAA`. Son independientes; pueden iniciarse y diagnosticarse una por una.
4. Descargar los ocho CSV desde `KPI_Costa_DINABISE` en Google Drive.
5. Seleccionarlos juntos en la miniweb, o combinarlos con:

```bash
python tools/combinar_csv_anuales.py KPI_NDVI_continente45m_*.csv \
  -o data/KPI_NDVI_continente45m_2017_2024.csv
```

6. Unir los resultados al GeoPackage maestro mediante `id`.

Para reconstruir el script GEE, el GeoJSON y la miniweb a partir de una nueva
versión del GeoPackage:

```bash
pip install -r requirements.txt
python tools/generar_gee_v2_desde_gpkg.py TRAMOS.gpkg \
  gee/kpi_ndvi_tramos_v2_continente45m.js
python tools/generar_geojson_miniweb.py TRAMOS.gpkg --output-dir .
```

## Campos de salida

Para cada año `AAAA`:

- `NDVI_AAAA`: mediana espacial del compuesto anual mediano;
- `NDVI_AAAA_sd`: desviación estándar espacial;
- `NDVI_AAAA_npix`: número de píxeles aceptados;
- `NDVI_AAAA_ndias_med`: mediana de fechas válidas por píxel;
- `NDVI_AAAA_ndias_min`: mínimo de fechas válidas entre los píxeles aceptados.

## Fuentes y créditos

- **Tramos y atributos del KPI AbE:** División Gestión Costera y Marina, DINABISE, Ministerio de Ambiente, Uruguay.
- **Línea y normales costeras de referencia:** IMFIA, Universidad de la República.
- **Imágenes:** Sentinel-2 Level-2A Surface Reflectance Harmonized, Copernicus/ESA.
- **Control de nubes:** Cloud Score+ S2 Harmonized, Google.
- **Procesamiento:** Google Earth Engine y Python/Shapely.
- **Autor y mantenimiento:** Gustavo Piñeiro — [`@gaitapi`](https://github.com/gaitapi), 2025–2026.

Antecedentes de código y procedimiento:

- <https://github.com/gaitapi/kpi-ndvi-costera> — primera versión del KPI;
- <https://github.com/gaitapi/ndssi_indice_suelo_desnudo> — antecedente del procesamiento de índices espectrales;
- <https://github.com/gaitapi/linea-costa-solis-chico> — antecedente del tratamiento de la línea de costa.

## Referencias metodológicas

- Latella, M. et al. (2021). *Satellite Image Processing for the Coarse-Scale Investigation of Sandy Coastal Areas*. Remote Sensing, 13, 4613. <https://doi.org/10.3390/rs13224613>
- Google Earth Engine. Sentinel-2 SR Harmonized. <https://developers.google.com/earth-engine/datasets/catalog/COPERNICUS_S2_SR_HARMONIZED>
- Google Earth Engine. Cloud Score+ S2 Harmonized. <https://developers.google.com/earth-engine/datasets/catalog/GOOGLE_CLOUD_SCORE_PLUS_V1_S2_HARMONIZED>

## Licencia

El código conserva la licencia **GNU Lesser General Public License 2.1** incluida en [`LICENSE`](LICENSE). La licencia del código no sustituye las condiciones de uso y atribución de los datos de terceros.
