# AFG-1 — Predicción de incendios forestales (Valparaíso)

<<<<<<< Updated upstream
Experimento reproducible de clasificación binaria **comuna-mes**, basado en la metodología de *Clase 2 ¿Cómo elegir modelos?* (Esteban Villalobos, 20-10-2026). Se integraron CONAF, INE y NASA en una base derivada CSV de 2.975 registros, 39 comunas, 2015–2024.

## Ejecutar
=======
Clasificación binaria de ocurrencia de incendios forestales por comuna–mes en Valparaíso, 2015–2024. La preparación de fuentes se realiza por separado mediante las utilidades descritas en el [README principal](../README.md). Este pipeline se encarga del EDA, la preparación analítica y el modelamiento.

## Entrada y ejecución

Desde la raíz del repositorio, ejecutar el EDA y modelamiento sobre la base preparada con:
>>>>>>> Stashed changes

```bash
python -m venv .venv
source .venv/bin/activate  # Windows: .venv\\Scripts\\activate
pip install -r requirements.txt
python pipeline_afg1.py --config configuracion.json
```

<<<<<<< Updated upstream
La base `AFG1_datos_modelado.csv` se incluye para reproducibilidad local; `.gitignore` evita subirla accidentalmente a GitHub. Confirmar licencias, permisos y política de publicación antes de versionar datos. El Excel completo original tiene otras hojas descriptivas no incluidas en el CSV.

## Configuración
=======
Para ejecutar el EDA y el modelamiento después de generar la base climática:

```bash
python -m pip install -r AFG1_pipeline/requirements.txt
python main.py --config AFG1_pipeline/configuracion.json
```
>>>>>>> Stashed changes

Editar **`configuracion.json`**. Campos útiles:
- `variables_climaticas`: columnas originales que se transformarán a rezagos de un mes por comuna. Evitar variables contemporáneas al evento en una predicción anticipada.
- `test_desde`: primer mes del test futuro (por defecto enero de 2023).
- `anios_validacion`: años con ventanas *expanding* para validación interna.
- `modelos`: baseline, logistica, random_forest, xgboost.
- `grid_*`: búsqueda exhaustiva de conjuntos pequeños de hiperparámetros vía CV cronológica. El profesor ofrece RandomizedSearchCV como alternativa más eficiente para búsquedas grandes; aquí se usa búsqueda manual temporal para mantener grupos de comunas en cada fold.
- `seleccion_k`: 0 desactiva selección; >0 habilita SelectKBest dentro del Pipeline (verificar que no exceda el número de columnas transformadas).
- `imputacion_numerica`, `incluir_comuna`, `incluir_estacionalidad`, `umbral`, `semilla`.

## Flujo experimental

1. Verificar llaves, período, objetivo y duplicados. Abortamos si `ocurrencia_incendio` tiene faltantes.
2. Ordenar por comuna y fecha; generar solo rezagos climáticos del mes anterior y validar adyacencia exacta entre meses. NO usar `cantidad_incendios` contemporánea.
3. Separar TEST cronológico. Ninguna métrica del test sirve para elegir modelo ni hiperparámetros.
4. Aplicar en cada fold: imputación → escalado → codificación categórica opcional → selección opcional → clasificador; los transformadores se ajustan solo sobre el train de ese fold.
5. Optimizar cada modelo por **PR-AUC media** sobre los folds de validación; reportar también ROC-AUC, precisión, recall, F1, Brier y balanced accuracy.
6. Elegir el mejor modelo no-baseline por PR-AUC CV, reentrenar en todo train y evaluar **una sola vez** en test.
7. Generar CSV de métricas por fold y comparación, JSON de QA y test, log, PNG y modelo `.joblib`.

## Resultados obtenidos (ejecución inicial)

| Modelo | PR-AUC CV | Recall CV | Precision CV |
|---|---:|---:|---:|
| Baseline | 0.0141 | 0.0000 | 0.0000 |
| Logística | **0.2326** | **0.8125** | 0.0471 |
| Random Forest | 0.1348 | 0.5521 | 0.0436 |
| XGBoost | 0.1427 | 0.3646 | **0.0681** |

Train 2015-2022: 2483 filas y 42 positivos; test 2023-2024: 492 filas y **solo 2 positivos**. En test la logística obtiene 2 TP, 145 FP, 0 FN, 345 TN y PR-AUC 0.0309. Estas cifras son exploratorias y no avalan uso operativo.

## Brechas prioritarias

- **G01 — cobertura comunal:** 2.975 registros versus 39 × 120 = 4.680 celdas posibles; examinar por qué faltan comunas-meses y si los ausentes significan 0 o dato no observado.
- **G02 — calidad del target:** contrastar la lógica de CONAF y fuente de casos; 44 positivos en diez años es llamativamente bajo. Confirmar que los 0 no son faltantes ocultos.
- **G03 — tamaño de test:** dos incendios positivos no permiten evaluación sólida; conservar evaluación de test como exploratoria y diseñar una evaluación prospectiva futura.
- **G04 — disponibilidad del clima:** las variables de NASA mes anterior deben estar publicadas antes del momento real de predicción; verificar fechas y cobertura por comuna.
- **G05 — sesgo espacial:** algunas variables parecen homogéneas por comuna; verificar medición por estación y posibles extrapolaciones artificiales.
- **G06 — atributos INE de suelo:** no se incluyen por defecto hasta verificar su fecha efectiva de levantamiento y evitar usar información posterior al mes objetivo.
- **G07 — selección/umbral/calibración:** 0.5 es un umbral fijo no optimizado. Seleccionar umbral y calibrar SOLO con predicciones out-of-fold en TRAIN, sin volver a mirar test.
- **G08 — selección de features:** demasiadas variables correlacionadas; comparar un conjunto mínimo físico y selección dentro de CV.
- **G09 — inestabilidad/varianza:** informar por fold y con intervalos de confianza apropiados; investigar validación espacial y temporal.
- **G10 — falsos positivos:** el ganador produjo 145 alarmas falsas en test; acordar costo de FN vs FP con contexto operacional.

## Archivos de salida

`resultados/`: `diagnostico_datos.json`, `distribucion_anual.csv`, `metricas_por_fold.csv`, `comparacion_modelos_cv.csv`, `resumen_experimento.json`, `predicciones_test_ganador.csv`, `ejecucion.log`, `modelo_ganador.joblib` y PNG de gráficos.

**Advertencia:** `modelo_ganador.joblib` se debe cargar solo desde fuentes confiables. Para reproducibilidad se requiere registrar versiones exactas de paquetes y snapshot del dataset (generar `pip freeze > versiones_entorno.txt` en cada ambiente).
