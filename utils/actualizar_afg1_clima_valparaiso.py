"""Integra NASA mensual con INE-CONAF, solo Valparaíso continental 2015-2024.
Conserva las llaves, el objetivo y los valores INE existentes; solo completa nulos.
"""
from pathlib import Path
import unicodedata
import re
import pandas as pd

RUTA = Path(__file__).resolve().parents[1] / "unificado"
BASE = RUTA / "AFG1_INE_LEFT_JOIN_CONAF_3_ESTADO_1985_2024.xlsx"
CLIMA = RUTA / "clima_valparaiso_variables_nasa_completas.xlsx"
DESTINO = RUTA / "AFG1_ACTUALIZADO_CLIMA_NASA_VALIDADO.xlsx"
REPORTE = RUTA / "AFG1_reporte_imputacion_NASA.csv"

# Nombre exacto de origen, nombre exacto de destino, agregación, unidad.
MAPEO = [
    ("E10000001_Temperatura_maxima_absoluta (°C)", "E10000001_Temperatura_maxima_absoluta", "max", "°C"),
    ("E10000002_Temperatura_minima_absoluta (°C)", "E10000002_Temperatura_minima_absoluta", "min", "°C"),
    ("E10000003_Temperatura_media (°C)", "E10000003_Temperatura_media", "mean", "°C"),
    ("E10000004_Temperatura_maxima_media (°C)", "E10000004_Temperatura_maxima_media", "mean", "°C"),
    ("E10000005_Temperatura_minima_media (°C)", "E10000005_Temperatura_minima_media", "mean", "°C"),
    ("E10000006_Humedad_relativa_media (%)", "E10000006_Humedad_relativa_media", "mean", "%"),
    ("E10000007_Radiacion_global_media (Wh/m²)", "E10000007_Radiacion_global_media__Wh_m", "mean", "Wh/m²/día"),
    ("E20105001_Cantidad_de_agua_caida (mm)", "E20105001_Cantidad_de_agua_caida", "sum", "mm/mes"),
]


def nombre_normalizado(v):
    v = unicodedata.normalize("NFKD", str(v or "").lower())
    return re.sub(r"[^a-z0-9]+", " ", "".join(c for c in v if not unicodedata.combining(c))).strip()


# Alcance territorial del modelo: se excluyen las dos comunas insulares.
# Los alias son explícitos; la normalización existente absorbe tildes,
# mayúsculas, espacios y signos. Juan Fernadez es una variante histórica.
COMUNAS_INSULARES = frozenset({
    "isla de pascua", "isla pascua", "rapa nui",
    "juan fernandez", "juan fernadez",
})


def ejecutar():
    for ruta in (BASE, CLIMA):
        if not ruta.is_file():
            raise FileNotFoundError(f"Archivo requerido: {ruta}")
    base = pd.read_excel(BASE, sheet_name="INE_LEFT_JOIN_CONAF", engine="openpyxl")
    nasa = pd.read_excel(CLIMA, sheet_name="Variables NASA Valparaíso", engine="openpyxl")
    llaves = ["año", "mes", "region", "comuna"]
    objetivo = ["ocurrencia_incendio", "cantidad_incendios"]
    requeridas = llaves + objetivo + [dst for _, dst, _, _ in MAPEO]
    faltantes = set(requeridas) - set(base.columns)
    if faltantes:
        raise ValueError(f"Columnas faltantes INE-CONAF: {sorted(faltantes)}")
    faltantes = {"Comuna", "Año", "Mes", "Día"} | {src for src, _, _, _ in MAPEO}
    faltantes -= set(nasa.columns)
    if faltantes:
        raise ValueError(f"Columnas faltantes NASA: {sorted(faltantes)}")

    base = base.loc[base["region"].map(nombre_normalizado).isin(["valparaiso", "region de valparaiso"])
                    & base["año"].between(2015, 2024)].copy().reset_index(drop=True)
    excluidas = base["comuna"].map(nombre_normalizado).isin(COMUNAS_INSULARES)
    detalle = base.loc[excluidas, "comuna"].value_counts().to_dict()
    print(f"Exclusión territorial (comunas insulares): {int(excluidas.sum())} filas | {detalle}")
    base = base.loc[~excluidas].copy().reset_index(drop=True)
    if base.empty or base[llaves + objetivo].isna().any().any() or base.duplicated(llaves).any():
        raise ValueError("Base Valparaíso vacía, llaves duplicadas o llaves/objetivo nulos")
    original = base.copy(deep=True)
    nasa = nasa.rename(columns={"Año": "año", "Mes": "mes"})
    nasa["_comuna"] = nasa["Comuna"].map(nombre_normalizado)
    if nasa.duplicated(["año", "mes", "Día", "_comuna"]).any():
        raise ValueError("NASA contiene registros diarios duplicados")
    for src, _, _, _ in MAPEO:
        v = pd.to_numeric(nasa[src], errors="coerce")
        # NASA POWER usa -999 como valor de relleno; radiación se convierte a Wh.
        nasa[src] = v.mask(v.isin([-999, -999000]))
    claves = ["año", "mes", "_comuna"]
    grupos = nasa.groupby(claves, sort=False)
    indice = pd.MultiIndex.from_arrays([base["año"], base["mes"], base["comuna"].map(nombre_normalizado)], names=claves)
    reporte = []
    for src, dst, op, unidad in MAPEO:
        g = grupos[src]
        mensual = g.sum(min_count=1) if op == "sum" else g.agg(op)
        candidatos = pd.Series(mensual.reindex(indice).to_numpy(), index=base.index)
        completar = base[dst].isna() & candidatos.notna()
        base.loc[completar, dst] = candidatos.loc[completar].round(6)
        reporte.append({"Variable NASA": src, "Variable AFG1": dst, "Agregación mensual": op,
                        "Unidad": unidad, "Celdas llenadas": int(completar.sum())})
    if not base[llaves + objetivo].equals(original[llaves + objetivo]):
        raise ValueError("La integración NASA alteró llaves o variable objetivo")
    for col in original.columns:
        existentes = original[col].notna()
        if not base.loc[existentes, col].equals(original.loc[existentes, col]):
            raise ValueError(f"Se alteraron valores originales: {col}")
    total = sum(r["Celdas llenadas"] for r in reporte)
    reporte.append({"Variable NASA": "TOTAL", "Celdas llenadas": total})
    RUTA.mkdir(parents=True, exist_ok=True)
    temporal = DESTINO.with_name(DESTINO.stem + ".tmp.xlsx")
    try:
        base.to_excel(temporal, sheet_name="INE_CONAF_NASA", index=False, engine="openpyxl")
        temporal.replace(DESTINO)
    finally:
        temporal.unlink(missing_ok=True)
    pd.DataFrame(reporte).to_csv(REPORTE, sep=";", index=False, encoding="utf-8-sig")
    print(f"Clima integrado: {DESTINO} | filas: {len(base)} | columnas: {len(base.columns)} | "
          f"positivos: {int(base['ocurrencia_incendio'].sum())} | celdas completadas: {total}")
    return DESTINO


if __name__ == "__main__":
    ejecutar()
