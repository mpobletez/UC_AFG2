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
| Comuna como predictor categórico | deshabilitada |
| SelectKBest opcional | deshabilitado (seleccion_k = 0) |
| Umbral | 0.5 |
| Semilla | 42 |
| Salida | resultados/ |

Los hiperparámetros y grillas están definidos en configuracion.json. La lista variables_climaticas permanece en la configuración, pero la preparación actual genera rezagos dinámicos de las columnas numéricas elegibles, no solo de esa lista.

## Metodología implementada

1. Leer el Excel, validar llaves temporales y objetivo, construir fecha y ordenar por comuna y mes.
2. Separar cronológicamente TEST y exportarlo a dataset_test_aislado.csv. No se evalúa en esta versión.
3. Limpiar TRAIN: convertir variables a numéricas y eliminar columnas totalmente nulas o constantes.
4. Crear rezagos de un mes por comuna, únicamente cuando los meses sean consecutivos, e incluir estacionalidad mediante seno y coseno.
5. Selección supervisada global de TRAIN mediante ANOVA e importancia Random Forest: eliminar si p-value > 0.05 **y** importancia RF < 0.005.
6. Construir folds Walk-Forward en TRAIN por meses completos. Se omiten folds que no tengan ambas clases en entrenamiento y validación; se exigen al menos dos folds válidos.
7. Ajustar los pipelines de cada modelo por fold y elegir hiperparámetros por PR-AUC media; reportar ROC-AUC, precisión, recall, F1, Brier, balanced accuracy y matrices de confusión.
8. Elegir el mejor modelo no-baseline por PR-AUC CV, reentrenarlo en todo TRAIN y guardar el modelo. TEST permanece reservado.

## Salidas

En `AFG1_pipeline/resultados/`:

| Archivo | Contenido |
| --- | --- |
| dataset_test_aislado.csv | Test cronológico reservado |
| diagnostico_datos.json | Diagnóstico y partición |
| reglas_limpieza_features.json | Columnas descartadas |
| reporte_seleccion_variables.csv | ANOVA e importancia RF |
| metricas_por_fold.csv | Métricas de validación |
| tabla_matriz_confusion.csv | TP, FN, FP, TN y porcentajes |
| tabla_metricas_modelos.csv | Comparación por métricas |
| comparacion_modelos_cv_completa.csv | Resultados consolidados e hiperparámetros |
| modelo_ganador_train.joblib | Pipeline ganador ajustado en TRAIN |
| ejecucion.log | Registro de ejecución |
| 01_positivos_por_ano.png a 05_metricas_clave_comparacion.png | Gráficos de distribución y evaluación |

Cargar archivos joblib únicamente desde fuentes confiables. El modelo serializado no sustituye las reglas previas de limpieza e ingeniería de características.

## Limitaciones y controles pendientes

- La selección supervisada y parte de la limpieza se aplican sobre TRAIN completo antes de los folds; corregir en una iteración separada para evitar sesgo optimista interno.
- La exclusión de la cantidad contemporánea de incendios se logra mediante rezagos; el código actual puede incluir cantidad_incendios_lag1. Auditar disponibilidad temporal de todos los predictores, especialmente variables anuales.
- La variable objetivo depende de cobertura CONAF y de conteos precalculados; validar ausencias frente a falta de información.
- La clase positiva es escasa. Interpretar métricas por fold y no asumir desempeño operativo.
- Los resultados de experimentos anteriores no se presentan como resultados de esta versión. Regenerar las tablas y comparar bajo el mismo conjunto de datos y configuración.
- Registrar versiones exactas de dependencias, commit, configuración y hashes de fuentes para reproducibilidad.
