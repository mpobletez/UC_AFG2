# Registro de avances AFG-1

## 2026-10-24 — Pipeline metodológico v0.1
- Fuente `AFG1_ACTUALIZADO_CLIMA_NASA_VALIDADO(2).xlsx`, hoja `INE_CONAF_NASA`, convertida en CSV sin modificar los datos.
- Revisada clase profesor Esteban Villalobos (20 octubre, metodología split / CV / Pipeline / hiperparámetros / evaluación).
- Separación cronológica train hasta 2022, test desde 2023.
- Baseline, Regresión logística con pesos, Random Forest y XGBoost.
- Validación expanding 2019–2022 y búsqueda de parámetros únicamente con train.
- Rezagos climáticos mensuales para objetivo prospectivo, sin uso de variables contemporáneas de CONAF.
- Métricas por fold, reporte de CV, test solo ganador, gráficos, QA y serialización.
- Ganador CV: regresión logística C=0.1; PR-AUC CV 0.2326. Test PR-AUC 0.03085, 2 TP, 145 FP.
- Pendiente: auditar 44 positivos y cobertura de panel incompleto; precaución por test con 2 positivos.
