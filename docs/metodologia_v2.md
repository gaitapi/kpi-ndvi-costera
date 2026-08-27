# Metodología del KPI NDVI costero — versión 2

## 1. Objetivo

Obtener una medida anual reproducible de la condición espectral de la vegetación en la franja costera inmediata de Uruguay, con trazabilidad espacial y control explícito de suficiencia temporal.

El indicador no identifica especies ni sustituye un relevamiento de cobertura. Resume la distribución del NDVI observado por Sentinel-2 dentro de una unidad espacial de análisis estable.

## 2. Unidad espacial

La V2 utiliza 379 tramos de línea de costa, ordenados mediante `orden_costero` desde Nueva Palmira hasta Barra del Chuy. El campo `id` constituye la clave de unión con el GeoPackage maestro.

### 2.1. Franja continental

Para cada tramo se construye un búfer unilateral de 45 m al lado izquierdo de la geometría. No se utiliza `geometry.buffer(45)` en Earth Engine porque esa operación crea 45 m a ambos lados de la línea e incorpora píxeles acuáticos o intermareales del lado marino.

La franja se calcula previamente en un plano métrico local mediante Shapely, con uniones redondeadas y cierre plano en los extremos. Después se transforma nuevamente a WGS 84 y se incorpora como polígono al script GEE.

### 2.2. Control de orientación

Las 302 referencias del archivo de normales IMFIA contienen un punto costero y el azimut `PerpCosta`, orientado hacia el agua. Al comparar cada normal con el segmento KPI más próximo se obtiene:

- diferencia angular mediana con el lado derecho: 2,2°;
- 301 de 302 normales dentro de 30°;
- las 302 dentro de 33°;
- ninguna referencia marina incluida en la franja continental durante el control geométrico.

Dos pruebas terrestres situadas exactamente en extremos de tramo quedaron fuera por 0,05 y 0,35 m debido al cierre plano. No representan inversión de orientación.

Las 379 geometrías finales son válidas y no presentan auto-intersecciones.

## 3. Fuente satelital

Se emplea `COPERNICUS/S2_SR_HARMONIZED`, correspondiente a Sentinel-2 Level-2A Surface Reflectance Harmonized. Las bandas utilizadas son:

- `B4`: rojo, 10 m;
- `B8`: infrarrojo cercano, 10 m;
- `SCL`: clasificación de escena, 20 m.

La colección comienza el 28 de marzo de 2017. La documentación de Earth Engine advierte, además, que la cobertura Level-2A de 2017–2018 no era todavía global. Por ese motivo, `NDVI_2017` debe interpretarse como un compuesto anual parcial y acompañarse siempre por sus métricas de observación.

## 4. Periodo de composición

Cada campo `NDVI_AAAA` representa el año calendario `AAAA`.

Esta decisión responde a tres motivos:

1. es la interpretación directa de los nombres de campo existentes;
2. permite reproducir un resultado para 2017 con el periodo efectivamente disponible;
3. los antecedentes sobre análisis de vegetación en costas arenosas señalan que reunir imágenes de todo el año reduce la influencia de ruido y píxeles de baja calidad cuando el objetivo es caracterizar extensión o condición general y no una fenofase específica.

Latella et al. (2021) reconocen que una ventana estacional puede preservar mejor la fenología, pero adoptan imágenes de todo el año para una caracterización costera general y transferible. La V2 sigue ese criterio. Una futura variante estacional deberá publicarse con nombres de campo y versión propios.

## 5. Máscara de calidad

### 5.1. Prefiltro de escena

Se excluyen escenas con `CLOUDY_PIXEL_PERCENTAGE ≥ 80`. Es un prefiltro de eficiencia, no la decisión principal de calidad.

### 5.2. Cloud Score+

Las imágenes se enlazan con `GOOGLE/CLOUD_SCORE_PLUS/V1/S2_HARMONIZED`. Se acepta un píxel cuando `cs_cdf ≥ 0,60`. La documentación oficial indica que valores entre 0,50 y 0,65 suelen funcionar adecuadamente; 0,60 constituye un punto intermedio reproducible.

### 5.3. SCL

También se excluyen las clases:

- 1: saturado o defectuoso;
- 3: sombra de nube;
- 8 y 9: nube de probabilidad media o alta;
- 10: cirrus;
- 11: nieve o hielo.

No se elimina automáticamente la clase agua dentro de la franja continental: su presencia puede ser una condición real de humedales, desembocaduras o inundación. La exclusión del mar se resuelve geométricamente mediante el búfer unilateral.

## 6. Observaciones diarias y suficiencia temporal

Las teselas Sentinel-2 coincidentes en una misma fecha se mosaican antes de contar observaciones. Así, una zona situada en el solape entre teselas no recibe artificialmente dos observaciones para un mismo día.

Para cada píxel se calcula `n_dias`, número de fechas válidas distintas. Solo intervienen en el compuesto los píxeles con:

```text
n_dias ≥ MIN_VALID_DAYS
```

El valor predeterminado es cinco. No se presenta como un umbral universal: es una regla conservadora, explícita y modificable que evita considerar robusta una mediana basada en una o dos fechas. La salida conserva `ndias_med` y `ndias_min` para que el usuario pueda auditar la decisión o repetir el cálculo con otro umbral.

## 7. Cálculo del NDVI

Para cada observación válida:

```text
NDVI = (B8 − B4) / (B8 + B4)
```

El compuesto anual se calcula por píxel mediante la mediana temporal:

```text
NDVI_anual(x, y) = mediana_t [NDVI(x, y, t)]
```

Para cada tramo se calcula después la mediana espacial dentro de la franja continental:

```text
NDVI_tramo,año = mediana_(x,y ∈ franja) [NDVI_anual(x, y)]
```

Esta doble reducción distingue la variabilidad temporal de la heterogeneidad espacial.

## 8. Salida, memoria y control de calidad

El script crea una tarea de exportación independiente por año. Esta separación evita encadenar ocho composiciones y ocho reducciones regionales en un único grafo, que excedía el límite de memoria de Earth Engine. Además, la búsqueda de escenas se restringe al corredor costero y la agrupación diaria utiliza una unión `saveAll` en lugar de filtrar nuevamente toda la colección por cada fecha.

Cada CSV anual contiene una fila por tramo. Los archivos pueden cargarse juntos en el visor o combinarse mediante `tools/combinar_csv_anuales.py`. Para cada año se exportan:

| Campo | Definición |
|---|---|
| `NDVI_AAAA` | Mediana espacial del compuesto anual mediano |
| `NDVI_AAAA_sd` | Desviación estándar espacial |
| `NDVI_AAAA_npix` | Número de píxeles de 10 m aceptados |
| `NDVI_AAAA_ndias_med` | Mediana del número de fechas válidas |
| `NDVI_AAAA_ndias_min` | Mínimo de fechas válidas entre píxeles aceptados |

Los campos de fechas y píxeles no son accesorios: forman parte de la evidencia necesaria para decidir si el valor anual puede compararse con otros años.

La consola interactiva no fuerza el cálculo de los compuestos ni agrega capas raster pesadas. El cálculo se realiza en las tareas por lotes, que deben ejecutarse desde la pestaña **Tasks**.

## 9. Comparabilidad con V1

La V2 modifica simultáneamente geometría, periodo y máscara. Por ello, una diferencia V1–V2 no representa necesariamente un cambio ambiental. Antes de sustituir una serie oficial se recomienda:

1. ejecutar V2 para 2017–2024;
2. comparar V1 y V2 por tramo y año;
3. calcular sesgo, dispersión y cambios de signo de tendencia;
4. documentar los tramos sensibles a la inclusión del lado marino;
5. establecer una fecha formal de corte metodológico.

## 10. Referencias

- Latella, M. et al. (2021). *Satellite Image Processing for the Coarse-Scale Investigation of Sandy Coastal Areas*. Remote Sensing, 13, 4613. <https://doi.org/10.3390/rs13224613>
- Google Earth Engine. *Harmonized Sentinel-2 MSI: MultiSpectral Instrument, Level-2A*. <https://developers.google.com/earth-engine/datasets/catalog/COPERNICUS_S2_SR_HARMONIZED>
- Google Earth Engine. *Cloud Score+ S2 Harmonized V1*. <https://developers.google.com/earth-engine/datasets/catalog/GOOGLE_CLOUD_SCORE_PLUS_V1_S2_HARMONIZED>
