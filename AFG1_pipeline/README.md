# AFG1 — Pipeline de Machine Learning

Clasificación binaria de ocurrencia de incendios forestales por comuna–mes en Valparaíso, 2015–2024. La preparación de fuentes y la ejecución integral se documentan en el [README principal](../README.md).

## Entrada y ejecución

Desde la raíz del repositorio, ejecutar todo con:

```bash
python main.py
```

Para ejecutar únicamente el modelamiento después de generar la base climática:

```bash
python -m pip install -r AFG1_pipeline/requirements.txt
python AFG1_pipeline/pipeline_afg1.py --config AFG1_pipeline/configuracion.json
```

La entrada es `../unificado/AFG1_ACTUALIZADO_CLIMA_NASA_VALIDADO.xlsx` respecto de `configuracion.json`, hoja `INE_CONAF_NASA`. Se carga en `cargar_preparar()` mediante pandas y openpyxl; no se utiliza CSV de entrada. La referencia histórica es de 2.975 registros, 131 columnas y 44 positivos; debe verificarse tras la regeneración.

## Configuración vigente

| Parámetro | Valor |
| --- | --- |
| Objetivo | ocurrencia_incendio |
| Partición temporal | 70 % TRAIN / 30 % TEST, por meses completos |
| Validación | expanding_meses, 4 folds solicitados, 50 % inicial de meses de TRAIN |
| Modelos | baseline, logistica, random_forest, xgboost |
| Imputación | mediana |
| Estacionalidad | habilitada |
| Comuna como predictor categórico | habilitada |
| SelectKBest opcional | deshabilitado (seleccion_k = 0) |
| Umbral | 0.675 |
| Semilla | 42 |
| Salida | resultados/ |

Los hiperparámetros y grillas están definidos en configuracion.json. La lista variables_climaticas contiene las ocho fuentes climáticas del modelo de referencia. Se generan lag1/2/3 y media de los tres meses anteriores (32), más seno/coseno (2) y comuna (1): 35 predictores antes de OneHotEncoder.

## Metodología implementada

1. Leer el Excel, validar llaves temporales y objetivo, construir fecha y ordenar por comuna y mes.
2. Separar cronológicamente TEST y exportarlo a dataset_test_aislado.csv. No se evalúa en esta versión.
3. Convertir a numéricas las ocho fuentes climáticas; sin descarte global basado en estadísticas.
4. Crear lag1/2/3 y media3 de meses anteriores por comuna, completando el calendario sin usar TEST. Incluir estacionalidad seno/coseno y comuna.
5. Construir folds Walk-Forward en TRAIN por meses completos. Se omiten folds que no tengan ambas clases en entrenamiento y validación; se exigen al menos dos folds válidos.
6. Antes del ajuste de cada fold, ejecutar selección mixta sobre su entrenamiento exclusivamente. Repetir en TRAIN completo para ajustar el modelo final. El contrato de los 35 predictores permanece fijo.
7. Ajustar los pipelines de cada modelo por fold y elegir hiperparámetros por PR-AUC media; reportar ROC-AUC, precisión, recall, F1, Brier, balanced accuracy y matrices de confusión.
8. Elegir el mejor modelo no-baseline por PR-AUC CV, reentrenarlo en todo TRAIN y guardar el modelo. TEST permanece reservado.

## Salidas

En `AFG1_pipeline/resultados/`:

| Archivo | Contenido |
| --- | --- |
| dataset_test_aislado.csv | Test cronológico reservado |
| diagnostico_datos.json | Diagnóstico y partición |
| reglas_limpieza_features.json | Columnas descartadas |
| reporte_seleccion_variables.csv | Reporte heredado ANOVA/RF descriptivo post-CV (no selecciona) |
| reporte_seleccion_mixta_por_fold.csv | Decisiones de filtro y alcance por fold |
| reporte_seleccion_mixta_train_final.csv | Decisiones del ajuste final |
| resumen_seleccion_mixta.json | Conteos de candidatas, descartes y excepciones |
| metricas_por_fold.csv | Métricas de validación |
| tabla_matriz_confusion.csv | TP, FN, FP, TN y porcentajes |
| tabla_metricas_modelos.csv | Comparación por métricas |
| comparacion_modelos_cv_completa.csv | Resultados consolidados e hiperparámetros |
| modelo_ganador_train.joblib | Pipeline ganador ajustado en TRAIN |
| ejecucion.log | Registro de ejecución |
| 01_positivos_por_ano.png a 05_metricas_clave_comparacion.png | Gráficos de distribución y evaluación |

Cargar archivos joblib únicamente desde fuentes confiables. El modelo serializado no sustituye las reglas previas de limpieza e ingeniería de características.

## Limitaciones y controles pendientes

- ANOVA se ajusta con el entrenamiento de cada fold. La lista fija procede de experimentos anteriores; los folds no constituyen una validación independiente de su elección histórica.
- Ni la ocurrencia ni la cantidad de incendios ingresan como predictor. Auditar disponibilidad histórica/publicación de variables INE adicionales antes de admitirlas en un modelo futuro.
- La variable objetivo depende de cobertura CONAF y de conteos precalculados; validar ausencias frente a falta de información.
- La clase positiva es escasa. Interpretar métricas por fold y no asumir desempeño operativo.
- Los resultados de experimentos anteriores no se presentan como resultados de esta versión. Regenerar las tablas y comparar bajo el mismo conjunto de datos y configuración.
- Registrar versiones exactas de dependencias, commit, configuración y hashes de fuentes para reproducibilidad.


## Selección mixta ANOVA + criterio de conservación (AFG III)

Rama experimental basada en main 258a01ac09d28b8d77af81c9f2276061ac15e6d1.
No se modifica configuración, grillas, particiones, semillas, escalado, modelos,
umbral ni la matriz predictiva original.

- Universo: 34 numéricas protegidas, comuna y las columnas INE adicionales con
  identificador E seguido de ocho dígitos y guion bajo, derivadas con lag1/2/3
  y media3 de los meses anteriores por comuna. El prefijo candidata__ separa
  las variables exploratorias de las de referencia. No se incluyen llaves,
  ocurrencia ni cantidad de incendios en el filtro numérico.
- Filtro: descartar candidatas no protegidas totalmente nulas, constantes, sin
  p-valor válido o con p > 0.05. Se imputa mediana exclusivamente dentro del
  entrenamiento del fold, y se calcula f_classif (ANOVA univariado).
- Conservación: las 35 variables del contrato anterior se mantienen incluso
  si ANOVA no las respalda; comuna es categórica y ANOVA numérico no aplica.
- Alcance: las candidatas adicionales con p <= 0.05 se reportan como
  significativas nominalmente, pero no se incorporan en esta versión. Se
  distinguen los descartes por filtro de los descartes por alcance.
- El reporte post-CV ANOVA/RF previo sigue existiendo por compatibilidad;
  no decide los predictores. Los tres nuevos reportes son los que documentan
  la selección mixta.
- ANOVA es exploratorio: los p-valores nominales no se interpretan como
  confirmación inferencial, por pruebas múltiples, desbalance, imputación,
  dependencia espacial/temporal y posible disponibilidad tardía de fuentes
  INE. No es un modelo estadístico de efectos mixtos ni demuestra que ANOVA
  por sí solo haya descubierto los predictores vigentes.

La invariancia de predictores es obligatoria en código: se comprueba identidad
y orden de la lista original en cada fold y ajuste final. La igualdad de
métricas debe comprobarse ejecutando ambas ramas con el mismo Excel (mismo
hash), versiones de dependencias y configuración. No regenerar NASA entre
ejecuciones. Comparar metricas_por_fold.csv, tabla_matriz_confusion.csv,
tabla_metricas_modelos.csv y comparacion_modelos_cv_completa.csv; deben ser
iguales. No se ha efectuado esa ejecución integral como parte de este cambio.

Pruebas unitarias locales (datos sintéticos, sin regenerar Excel ni NASA):

    python -m unittest discover -s AFG1_pipeline -p "test_seleccion_mixta.py"

