# AFG1 — Experimentos de mejora de PR-AUC (rama de evaluación)

> Estado: **exploratorio**. Esta rama NO modifica `pipeline_afg1.py` ni el modelo usado en `main`.

## Reproducción

Desde `AFG1_pipeline/` (instalar previamente las dependencias):

```bash
python afg1_comparacion_real.py --config configuracion.json --salida resultados_experimentos
```

Lee `AFG1_ACTUALIZADO_CLIMA_NASA_VALIDADO.xlsx`, hoja `INE_CONAF_NASA`. Se usa la partición cronológica 70/30 del JSON, sin consultar el conjunto test al seleccionar el ganador. Genera `comparacion_general.csv`, `metricas_por_fold.csv`, `predicciones_validacion.csv` y `metodologia_y_variables.json` en la carpeta de salida.

## Resultado observado en ejecución local (22 nov 2026)

- Datos: 2.975 registros, 44 positivos. Corte de TEST: 2021-06-01.
- Train: 2.087 registros, 38 positivos. Test reservado: 888 registros, 6 positivos.
- Validación: cuatro bloques cronológicos expansivos; 1.044 predicciones de validación, 13 positivos (varían entre 2 y 4 por fold).
- Referencia de presentación: Random Forest, PR-AUC = **0,1848**, obtenida con un procedimiento anterior (la comparación **no es idéntica**).
- Mejor candidato exploratorio: **regresión logística**, variables `clima_lag123_media3` con `comuna=True`, **PR-AUC macro CV 0,4632**, desviación entre folds 0,0921; ROC-AUC promedio 0,9227.
- Configuración: `LogisticRegression(C=0.1,class_weight='balanced',max_iter=2000,random_state=42)`; imputación mediana, RobustScaler, OneHotEncoder de comuna, ajustados por fold.
- Variables: ocho atributos climáticos definidos en `configuracion.json`; para cada uno, lag1/lag2/lag3 y media móvil de los **tres meses anteriores**, más seno/coseno estacionales (34 numéricas + comuna).
- Fold 1: AP 0,4083, 4 positivos; fold 2: AP 0,5556, 2 positivos; fold 3: AP 0,3633, 3 positivos; fold 4: AP 0,5256, 4 positivos.
- AP sobre predicciones concatenadas: **0,3277**, diferente del promedio macro 0,4632.
- Umbral 0,5 sobre las validaciones concatenadas: TP=12, FP=227, FN=1, TN=804; precision=0,0502, recall=0,9231.

| Grupo | Comuna | Modelo | AP CV promedio |
|---|---|---|---:|
| clima_lag123_media3 | Sí | logística | **0,4632** |
| clima_lag123 | Sí | logística | 0,4395 |
| clima_lag1 | Sí | logística | 0,4121 |
| clima_lag123_media3 | No | logística | 0,3920 |
| clima_lag123 | Sí | Random Forest | 0,3069 |
| clima_lag1_suelo | Sí | Random Forest | 0,2773 |
| clima_lag123_media3 | Sí | Random Forest | 0,2529 |

## Precauciones

1. La mejor configuración se eligió entre muchas alternativas con los **mismos** cuatro folds; la estimación 0,4632 puede estar sesgada al alza por selección múltiple. Confirmar con validación temporal anidada u otro esquema independiente antes de sustituir el resultado oficial.
2. Solo 13 positivos en validación; la varianza es considerable. El alto recall a 0,5 implica **227 falsas alarmas**.
3. Los escenarios con `E301`/otras variables INE requieren auditoría de fechas efectivas y disponibilidad histórica. El grupo climático ganador **no usa** dichas variables.
4. Los lags respetan meses calendario y no usan el mes objetivo. Se debe comprobar disponibilidad temporal real de NASA para pronósticos mensuales.
5. El test futuro permanece reservado: no usarlo para elegir modelos o umbrales.
6. El resultado 0,1848 de la presentación no se reprodujo bajo este mismo pipeline; es una referencia orientativa, no comparación causal.
7. Investigar calidad del target CONAF y cobertura incompleta de comunas-meses.

**No fusionar a `main` sin revisión metodológica y reproducibilidad.**
