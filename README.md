<<<<<<< Updated upstream
# UC_AFG2
Repositorio actividad final de graduacion 2
=======
# UC_AFG2 — Actividad Final de Graduación 2

Proyecto AFG1 / AFG-II: modelamiento del riesgo de incendios forestales en la Región de Valparaíso mediante clasificación binaria a nivel comuna–mes.

El punto de entrada [main.py](main.py) ejecuta el EDA y el modelamiento sobre una base ya preparada. La unificación INE-CONAF y la descarga e integración climática de NASA se mantienen como utilidades independientes en `utils/`; no se repiten al entrenar.

## 1. Requisitos y ejecución

Se recomienda Python 3.10 o superior y un entorno virtual. Instalar las dependencias desde la raíz:

Desde la raíz del repositorio, en macOS/Linux:

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r AFG1_pipeline/requirements.txt
```

En Windows, activar el entorno con `.venv\\Scripts\\activate`. Si las bases ya están preparadas en `unificado/`, ejecutar EDA y modelos con:

```bash
python main.py
```

Para seleccionar otra configuración: `python main.py --config ruta/a/configuracion.json`.
Para reconstruir las bases antes del análisis, ejecutar manualmente las utilidades descritas en la sección 4. La descarga NASA requiere conexión a internet.

## 2. Estructura

```text
UC_AFG2/
├── main.py
├── README.md
├── BDS/
│   ├── 3.- Ocurrencia y Daño de Incendios de Magnitud, 1985 - 2024_octubre.xls
│   ├── dimensión-aire---factor-estado.xlsx
│   ├── dimensión-agua---factor-estado.xlsx
│   ├── dimensión-tierras-y-suelos---factor-estado.xlsx
│   └── dimensión-agua---factor-respuesta (1).xlsx
├── utils/
│   ├── unificacion.py
│   ├── nasa.py
│   └── actualizar_afg1_clima_valparaiso.py
├── unificado/
│   ├── AFG1_INE_LEFT_JOIN_CONAF_3_ESTADO_1985_2024.xlsx
│   ├── clima_valparaiso_variables_nasa_completas.xlsx
│   ├── AFG1_ACTUALIZADO_CLIMA_NASA_VALIDADO.xlsx
│   └── AFG1_reporte_imputacion_NASA.csv
└── AFG1_pipeline/
    ├── pipeline_afg1.py
    ├── configuracion.json
    ├── requirements.txt
    ├── README.md
    └── resultados/
```

Los archivos de salida se generan durante la ejecución; no se requieren copias previas. Mantener los nombres exactos de los cinco archivos fuente de BDS. El Excel original de comparación no es una entrada del proceso.

## 3. Secuencia de ejecución

| Etapa | Script / función | Resultado |
| --- | --- | --- |
| 1 | `utils/unificacion.py` — `main([])` | INE-CONAF nacional, 1985–2024 |
| 2 | `utils/nasa.py` — `descargar_todas_variables_nasa_valparaiso('20150101', '20241231')` | Clima diario NASA, 2015–2024 |
| 3 | `utils/actualizar_afg1_clima_valparaiso.py` — `ejecutar()` | Base de modelamiento mensual de Valparaíso |
| 4 | `main.py` → `AFG1_pipeline/pipeline_afg1.py` | EDA, validación temporal, métricas y modelo entrenado |

Las etapas 1–3 son utilidades de preparación y la etapa 4 es el análisis. `main.py` ejecuta únicamente EDA y modelamiento, leyendo la ruta configurada en `AFG1_pipeline/configuracion.json`. Ejecutar las utilidades solo cuando se necesite crear o actualizar la base.

### Etapa 1 — INE y CONAF

Se construye la base maestra con llaves año, mes, región y comuna; se homologan códigos RPC y estaciones y se realiza LEFT JOIN con los conteos CONAF. Agua–Respuesta aporta cobertura anual comunal, replicada a los doce meses, sin incorporar predictores adicionales.

Salida: `unificado/AFG1_INE_LEFT_JOIN_CONAF_3_ESTADO_1985_2024.xlsx`, hoja `INE_LEFT_JOIN_CONAF`.

Control histórico confirmado en una ejecución local: 42.078 filas, 125 variables generadas, 94 variables INE integradas, 35 pendientes, 564 filas positivas y 803 incendios coincidentes. Se esperan 131 columnas.

### Etapa 2 — NASA POWER

Descarga diaria para las 38 comunas configuradas, del 1 de enero de 2015 al 31 de diciembre de 2024. La descarga verifica fechas completas y ausencia de duplicados por comuna y día.

Salida: `unificado/clima_valparaiso_variables_nasa_completas.xlsx`.

### Etapa 3 — Integración climática

Lee los dos Excel anteriores, filtra Valparaíso y 2015–2024, agrega NASA por comuna–mes y completa únicamente valores INE faltantes. Excluye los valores de relleno -999 y -999000. Conserva llaves, variable objetivo, cantidad de incendios y valores INE existentes.

| Variable | Agregación mensual |
| --- | --- |
| Temperatura máxima absoluta | Máximo |
| Temperatura mínima absoluta | Mínimo |
| Temperatura media, máxima media y mínima media | Promedio |
| Humedad relativa y radiación | Promedio |
| Agua caída | Suma |

Salidas: `unificado/AFG1_ACTUALIZADO_CLIMA_NASA_VALIDADO.xlsx` (hoja `INE_CONAF_NASA`) y `unificado/AFG1_reporte_imputacion_NASA.csv`.

Referencia histórica esperada: 2.975 filas, 131 columnas y 44 positivos; la equivalencia completa de la nueva integración todavía requiere comprobación.

### Etapa 4 — Machine Learning

El archivo VALIDADO se lee directamente desde Excel, sin CSV intermedio:

1. Ejecutar `python main.py` desde la raíz del repositorio; la configuración por defecto se resuelve respecto a la ubicación del script.
2. `AFG1_pipeline/configuracion.json` define:
   ```json
   {
     "datos_excel": "../unificado/AFG1_ACTUALIZADO_CLIMA_NASA_VALIDADO.xlsx",
     "hoja_excel": "INE_CONAF_NASA"
   }
   ```
3. En `pipeline_afg1.py`, `cargar_preparar(cfg, salida)` resuelve la ruta relativa al archivo JSON y ejecuta `pd.read_excel(ruta, sheet_name=cfg['hoja_excel'], engine='openpyxl')`.

La configuración actual usa split cronológico 70/30, Walk-Forward de cuatro folds solicitados, baseline, Regresión Logística, Random Forest y XGBoost; selecciona por PR-AUC media. El test queda reservado y se exporta sin evaluarlo. Ver [documentación del modelo](AFG1_pipeline/README.md).

## 4. Ejecución independiente

Desde la raíz, respetando las dependencias de cada etapa:

```bash
python utils/unificacion.py
python -c "from utils.nasa import descargar_todas_variables_nasa_valparaiso as descargar; descargar('20150101','20241231')"
python utils/actualizar_afg1_clima_valparaiso.py
python main.py
```

Las tres primeras órdenes reconstruyen los datos; la última ejecuta EDA y modelos. Para repetir solo el análisis, basta `python main.py` si ya existe el Excel VALIDADO en `unificado/`.

## 5. Reproducibilidad y limitaciones

- CONAF: el código verifica el SHA-256 del XLS y utiliza conteos precalculados incorporados; queda pendiente leer directamente sus registros y auditar la distinción entre cero incendios y falta de cobertura.
- NASA: una descarga futura puede cambiar por revisiones del proveedor. Conservar el Excel diario y su hash para repetir el mismo experimento.
- Registrar el commit, los hashes de fuentes y las versiones exactas del entorno con `python -m pip freeze > versiones_entorno.txt`.
- No confundir coincidencia de conteos generales con igualdad celda por celda. La comparación con los resultados históricos es una prueba independiente, no un insumo.
- La selección supervisada de variables se realiza sobre todo TRAIN antes de los folds; puede introducir optimismo en la validación interna. Debe revisarse en una iteración metodológica separada.
- Los archivos antiguos de Excel en la raíz o en AFG1_pipeline no son consumidos por el análisis.
>>>>>>> Stashed changes
