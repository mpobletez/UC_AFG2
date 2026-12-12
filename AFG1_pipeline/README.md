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

Los hiperparámetros y grillas están definidos en configuracion.json. La clave variables_climaticas se elimina del JSON. La ingeniería recibe las fuentes devueltas por seleccionar_fuentes_anova() para cada fold y para el ajuste final.

## Metodología implementada

1. Leer el Excel, validar llaves temporales y objetivo, construir fecha y ordenar por comuna y mes.
2. Separar cronológicamente TEST y exportarlo a dataset_test_aislado.csv. No se evalúa en esta versión.
3. Construir folds Walk-Forward en TRAIN por meses completos. Se omiten folds que no tengan ambas clases en entrenamiento y validación; se exigen al menos dos folds válidos.
4. Aplicar selección ANOVA mixta exclusivamente sobre el entrenamiento de cada fold. Evaluar el rezago calendario de un mes de las fuentes ambientales INE/NASA; aplicar mediana solo con ese entrenamiento.
5. A partir de la lista devuelta por el selector, construir lag1/2/3 y media3 de las ocho fuentes, más seno/coseno y comuna, respetando el orden original.
6. Construir la matriz del fold usando solo su historia hasta el final de validación y sin datos contemporáneos ni futuros en los rezagos. Reajustar el selector sobre TRAIN completo después de CV.
7. Ajustar los pipelines de cada modelo por fold y elegir hiperparámetros por PR-AUC media; reportar ROC-AUC, precisión, recall, F1, Brier, balanced accuracy y matrices de confusión.
8. Elegir el mejor modelo no-baseline por PR-AUC CV, reentrenarlo en todo TRAIN y guardar el modelo. TEST permanece reservado.

## Salidas

En `AFG1_pipeline/resultados/`:

| Archivo | Contenido |
| --- | --- |
| dataset_test_aislado.csv | Test cronológico reservado |
| diagnostico_datos.json | Diagnóstico y partición |
| reglas_limpieza_features.json | Columnas descartadas |
| reporte_seleccion_variables.csv | Reporte heredado descriptivo de derivadas ANOVA/RF; no decide el modelo |
| reporte_anova_por_fold.csv | Selección de fuentes y motivos por fold |
| reporte_anova_train_final.csv | Selección de fuentes en TRAIN final |
| variables_seleccionadas_anova.json | Salida efectiva del selector y resumen por etapa |
| metricas_por_fold.csv | Métricas de validación |
| tabla_matriz_confusion.csv | TP, FN, FP, TN y porcentajes |
| tabla_metricas_modelos.csv | Comparación por métricas |
| comparacion_modelos_cv_completa.csv | Resultados consolidados e hiperparámetros |
| modelo_ganador_train.joblib | Pipeline ganador ajustado en TRAIN |
| ejecucion.log | Registro de ejecución |
| 01_positivos_por_ano.png a 05_metricas_clave_comparacion.png | Gráficos de distribución y evaluación |

Cargar archivos joblib únicamente desde fuentes confiables. El modelo serializado no sustituye las reglas previas de limpieza e ingeniería de características.

## Limitaciones y controles pendientes

- El ANOVA se ajusta dentro de cada entrenamiento temporal; el criterio experto procede de experimentos previos y su elección histórica no tiene validación independiente en estos mismos folds.
- Ni ocurrencia ni cantidad de incendios son candidatas. Auditar disponibilidad histórica de las fuentes ambientales adicionales antes de incorporarlas al modelo.
- La variable objetivo depende de cobertura CONAF y de conteos precalculados; validar ausencias frente a falta de información.
- La clase positiva es escasa. Interpretar métricas por fold y no asumir desempeño operativo.
- Los resultados de experimentos anteriores no se presentan como resultados de esta versión. Regenerar las tablas y comparar bajo el mismo conjunto de datos y configuración.
- Registrar versiones exactas de dependencias, commit, configuración y hashes de fuentes para reproducibilidad.


## AFG III — selección mixta ANOVA (fix-anova-michel)

Base: main 258a01ac09d28b8d77af81c9f2276061ac15e6d1.

El selector evalúa las columnas ambientales con prefijo E + ocho dígitos + guion
bajo, además de las ocho fuentes protegidas explícitas. Calcula f_classif
sobre lag1 por comuna y calendario; excluye del cálculo las fuentes nulas
o constantes, y utiliza imputación mediana en el entrenamiento del fold.
El umbral nominal es p <= 0.05, sin calibración usando validación ni TEST.
Los p-valores son exploratorios, no pruebas inferenciales confirmatorias
(dependencia temporal/espacial, desbalance, múltiples pruebas e imputación).

El criterio experto protege las ocho fuentes del experimento anterior, incluso
si no superan ANOVA. Las candidatas adicionales que superen el filtro se
registran por separado como fuera del alcance del modelo congelado; las demás
se descartan por el filtro estadístico o por falta de variación/datos.
El modelo consume la salida de la tabla de decisiones, no una lista del JSON.
La protección se define de forma explícita en FUENTES_CLIMATICAS_PROTEGIDAS.
No se afirma que ANOVA, por sí solo, descubra esas ocho fuentes: su capacidad
de cambiar la matriz predictiva se restringe deliberadamente para preservar
el experimento de referencia. No es un modelo de efectos mixtos.

Se conserva la ingeniería temporal original (32 derivadas, 2 estacionales,
comuna), la semilla 42, el umbral 0.675, las grillas y los modelos.
Los resultados deben comprobarse con el mismo Excel, entorno y configuración
equivalente, sin regenerar NASA entre ejecuciones. Comparar los cuatro CSV
de métricas con main; no se ha ejecutado el modelo integral en esta modificación.

Pruebas locales:

    python -m unittest discover -s AFG1_pipeline -p "test_anova_michel.py"

