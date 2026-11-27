# UC_AFG2
Repositorio actividad final de graduacion 2

## Pipeline completo AFG1

Desde la raíz del repositorio, con los cinco archivos fuente de BDS disponibles:
```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r AFG1_pipeline/requirements.txt
python main.py
```

1. INE-CONAF: genera `unificado/AFG1_INE_LEFT_JOIN_CONAF_3_ESTADO_1985_2024.xlsx`.
2. NASA POWER: descarga 2015–2024 a `unificado/clima_valparaiso_variables_nasa_completas.xlsx` (requiere internet).
3. Integración: filtra Valparaíso 2015–2024, agrega NASA diaria a mensual y completa exclusivamente faltantes; genera `unificado/AFG1_ACTUALIZADO_CLIMA_NASA_VALIDADO.xlsx`, hoja `INE_CONAF_NASA`, y reporte CSV.
4. Modelamiento: usa `AFG1_pipeline/configuracion.json` y escribe resultados en `AFG1_pipeline/resultados/`. Conserva el test aislado.

Las rutas se resuelven desde los archivos del repositorio, no desde el directorio de ejecución. Las etapas se detienen ante errores. Las copias antiguas de Excel no se usan en el flujo. El script CONAF aún usa conteos precalculados y verifica el SHA-256 del XLS fuente; la lectura directa del XLS queda pendiente. El histórico NASA puede cambiar si el proveedor revisa sus datos. Para registrar el entorno, usar `python -m pip freeze`.
