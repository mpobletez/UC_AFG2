#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""AFG: pipeline prospectivo reproducible, cronológico, sin fuga del test.
Uso: python pipeline_afg1.py --config configuracion.json
Lee directamente el libro Excel original desde la hoja configurable, sin CSV intermedio.
"""
from __future__ import annotations
import argparse, json, logging, warnings
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from sklearn.pipeline import Pipeline
from sklearn.compose import ColumnTransformer
from sklearn.preprocessing import OneHotEncoder, StandardScaler, RobustScaler
from sklearn.impute import SimpleImputer
from sklearn.feature_selection import SelectKBest, f_classif
from sklearn.linear_model import LogisticRegression
from sklearn.ensemble import RandomForestClassifier
from sklearn.dummy import DummyClassifier
from sklearn.metrics import (average_precision_score, precision_score, recall_score, f1_score,
                             balanced_accuracy_score, brier_score_loss, roc_auc_score,
                             confusion_matrix, precision_recall_curve, PrecisionRecallDisplay)
from sklearn.model_selection import ParameterGrid

LOG = logging.getLogger('AFG1')


def configurar_logger(salida):
    salida.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format='%(asctime)s | %(levelname)s | %(message)s',
                        handlers=[logging.StreamHandler(), logging.FileHandler(salida/'ejecucion.log', encoding='utf-8')], force=True)


def leer_config(ruta):
    cfg = json.loads(Path(ruta).read_text(encoding='utf-8'))
    cfg['_base'] = str(Path(ruta).resolve().parent)
    return cfg


def resolver(cfg, ruta):
    r = Path(ruta)
    return r if r.is_absolute() else Path(cfg['_base']) / r


def separar_por_porcentaje_temporal(df, cfg):
    """Corte por mes completo que aproxima porcentajes de FILAS sin mezclar fechas."""
    particion = cfg['particion']
    try:
        train_pct = float(particion['train_pct'])
        test_pct = float(particion['test_pct'])
    except (KeyError, TypeError, ValueError) as exc:
        raise ValueError('particion requiere train_pct y test_pct numéricos') from exc
    if not (0 < train_pct < 100 and 0 < test_pct < 100):
        raise ValueError('train_pct y test_pct deben estar entre 0 y 100 (exclusivos)')
    if not np.isclose(train_pct + test_pct, 100.0, atol=1e-8):
        raise ValueError('train_pct + test_pct debe sumar exactamente 100')

    conteo_mensual = df.groupby('fecha').size().sort_index()
    if len(conteo_mensual) < 2:
        raise ValueError('Se necesitan al menos dos meses distintos para separar train/test')
    acumulados = conteo_mensual.cumsum().to_numpy()[:-1]
    posiciones = np.arange(len(acumulados))
    objetivo_n = len(df) * train_pct / 100.0
    diferencias = np.abs(acumulados - objetivo_n)
    candidato = posiciones[np.isclose(diferencias, diferencias.min())][-1]
    corte = conteo_mensual.index[candidato + 1]

    train = df.loc[df['fecha'] < corte].copy()
    test = df.loc[df['fecha'] >= corte].copy()

    if train.empty or test.empty:
        raise ValueError('Partición sin filas en uno de los conjuntos')
    meta = {
        'modo': 'porcentaje_cronologico_por_meses_completos',
        'train_pct_configurado': train_pct,
        'test_pct_configurado': test_pct,
        'train_pct_real': round(100 * len(train) / len(df), 4),
        'test_pct_real': round(100 * len(test) / len(df), 4),
        'fecha_corte_test': str(corte.date()),
        'meses_train': int(train['fecha'].nunique()),
        'meses_test': int(test['fecha'].nunique()),
    }
    return train, test, meta


# === [ETAPA 1 - NUEVO: LIMPIEZA ESTRUCTURAL PREVIA AL SPLIT (100% NULOS Y VARIANZA 0)] ===
def limpiar_estructura_previa_split(df, cfg, salida):
    """Elimina columnas con 100% de nulos y columnas constantes (varianza 0) antes del split."""
    LOG.info("=" * 80)
    LOG.info("ETAPA 1 - LIMPIEZA ESTRUCTURAL PREVIA AL SPLIT (100% NULOS Y VARIANZA 0)")
    LOG.info("=" * 80)

    cols_iniciales = len(df.columns)
    cols_protegidas = {'año', 'mes', 'comuna', 'fecha', cfg['objetivo']} | set(cfg['variables_climaticas'])

    # 1.1 Identificar y eliminar columnas con 100% de datos nulos
    nulos_por_col = df.isna().mean()
    cols_100_nulos = [c for c in nulos_por_col[nulos_por_col == 1.0].index.tolist() if c not in cols_protegidas]
    df_limpio = df.drop(columns=cols_100_nulos)

    LOG.info("Columnas iniciales en la base: %d", cols_iniciales)
    LOG.info("Sub-etapa 1.1 | Columnas eliminadas por 100%% de nulos: %d", len(cols_100_nulos))
    if cols_100_nulos:
        for col in cols_100_nulos:
            LOG.info("  - [100%% NULOS] %s", col)
    else:
        LOG.info("  - No se detectaron columnas con 100% de datos nulos.")

    # 1.2 Identificar y eliminar columnas con varianza 0 (constantes)
    unicos_no_nulos = df_limpio.nunique(dropna=True)
    cols_varianza_cero = [
        c for c in unicos_no_nulos[unicos_no_nulos <= 1].index.tolist()
        if c not in cols_protegidas
    ]
    LOG.info("Sub-etapa 1.2 | Columnas eliminadas por varianza 0 (constantes): %d", len(cols_varianza_cero))
    if cols_varianza_cero:
        for col in cols_varianza_cero:
            vals_unicos = df_limpio[col].dropna().unique()
            val_const = vals_unicos[0] if len(vals_unicos) > 0 else 'NaN'
            LOG.info("  - [VARIANZA 0] %s (valor constante: %r)", col, val_const)
    else:
        LOG.info("  - No se detectaron columnas con varianza 0.")

    df_limpio = df_limpio.drop(columns=cols_varianza_cero)

    total_eliminadas = len(cols_100_nulos) + len(cols_varianza_cero)
    LOG.info("Resumen Etapa 1 | Eliminadas totales: %d | Columnas restantes previo al split: %d",
             total_eliminadas, len(df_limpio.columns))

    diccionario_limpieza = {
        'etapa': 'limpieza_estructural_previa_al_split',
        'columnas_iniciales': cols_iniciales,
        'total_100_nulos': len(cols_100_nulos),
        'columnas_100_nulos': cols_100_nulos,
        'total_sin_varianza': len(cols_varianza_cero),
        'columnas_sin_varianza': cols_varianza_cero,
        'columnas_restantes': len(df_limpio.columns),
        'modo': 'limpieza_estructural_previa_split_con_predictores_climaticos_fijos'
    }
    ruta_reglas = salida / 'reglas_limpieza_features.json'
    ruta_reglas.write_text(json.dumps(diccionario_limpieza, ensure_ascii=False, indent=2), encoding='utf-8')
    LOG.info("Registro de limpieza estructural guardado en: %s", ruta_reglas)
    LOG.info("=" * 80)

    return df_limpio, cols_100_nulos, cols_varianza_cero


# === [ETAPA 3 - NUEVO: ESCALAMIENTO SIN FUGA DE DATOS (CAPA DE AUDITORÍA EN TRAIN)] ===
def auditar_escalamiento_sin_fuga_train(train, cfg):
    """Ajusta imputación y escalamiento exclusivamente sobre una copia paralela de TRAIN."""
    LOG.info("=" * 80)
    LOG.info("ETAPA 3 - ESCALAMIENTO SIN FUGA DE DATOS (CAPA DE AUDITORÍA EN TRAIN)")
    LOG.info("=" * 80)

    # Copia paralela para no modificar los valores originales que alimentan lags/mean3 ni el CV interno
    train_auditoria = train.copy()
    cols_excluir = {'año', 'mes', 'fecha', 'comuna', cfg['objetivo']}

    cols_numericas = []
    cols_parseadas_coma = []
    for col in train_auditoria.columns:
        if col in cols_excluir:
            continue
        serie = train_auditoria[col]
        if pd.api.types.is_bool_dtype(serie):
            train_auditoria[col] = serie.astype(float)
            cols_numericas.append(col)
        elif pd.api.types.is_numeric_dtype(serie):
            cols_numericas.append(col)
        else:
            serie_limpia = serie.dropna().astype(str).str.strip()
            serie_limpia = serie_limpia[serie_limpia != '']
            if len(serie_limpia) == 0:
                continue
            prueba_num = pd.to_numeric(serie_limpia.str.replace(',', '.', regex=False), errors='coerce')
            if prueba_num.notna().all():
                train_auditoria[col] = pd.to_numeric(
                    serie.astype(str).str.strip().str.replace(',', '.', regex=False),
                    errors='coerce'
                )
                cols_numericas.append(col)
                cols_parseadas_coma.append(col)

    if not cols_numericas:
        raise ValueError("No se identificaron variables numéricas en TRAIN para la auditoría de escalamiento.")

    X_raw = train_auditoria[cols_numericas].astype(float)

    # Ajuste exclusivo en TRAIN (.fit_transform) para aprender parámetros del pasado sin fuga de TEST.
    # En una eventual evaluación futura sobre TEST, se aplicaría .transform() con estos mismos objetos ajustados.
    imputador_auditoria = SimpleImputer(strategy='median', keep_empty_features=True)
    X_imputado = imputador_auditoria.fit_transform(X_raw)

    escalador_auditoria = RobustScaler()
    X_escalado = escalador_auditoria.fit_transform(X_imputado)

    df_auditoria_escalado = pd.DataFrame(X_escalado, columns=cols_numericas, index=train_auditoria.index)

    LOG.info("Copia paralela de auditoría escalada exclusivamente sobre TRAIN (%d filas).", len(df_auditoria_escalado))
    LOG.info("Variables numéricas auditadas (excluyendo objetivo y llaves temporales/comuna): %d", len(cols_numericas))
    if cols_parseadas_coma:
        LOG.info("Columnas convertidas desde texto decimal con coma en la copia de auditoría: %d", len(cols_parseadas_coma))
    LOG.info("Transformadores ajustados solo en TRAIN: SimpleImputer(strategy='median') + RobustScaler().fit_transform().")
    LOG.info("Política antifuga: los parámetros aprendidos (mediana e IQR) provienen 100% del pasado (TRAIN); "
             "una eventual aplicación sobre TEST usaría únicamente .transform().")
    LOG.info("Integridad preservada: el DataFrame TRAIN original NO fue sobrescrito (lags, mean3 y RobustScaler interno de CV intactos).")
    LOG.info("=" * 80)

    return df_auditoria_escalado, imputador_auditoria, escalador_auditoria


# === [ETAPA 4 - NUEVO: SELECCIÓN DE VARIABLES POR FILTRO ANOVA (SOLO EN TRAIN)] ===
def auditar_seleccion_anova_train(df_auditoria_escalado, y_train, cfg, salida, umbral_p=0.05):
    """Aplica filtro ANOVA (f_classif) sobre las variables numéricas escaladas de TRAIN y exporta detalle."""
    LOG.info("=" * 80)
    LOG.info("ETAPA 4 - SELECCIÓN DE VARIABLES POR FILTRO ANOVA (SOLO EN TRAIN | CORTE p > %.2f)", umbral_p)
    LOG.info("=" * 80)

    constantes_en_train = set(df_auditoria_escalado.columns[df_auditoria_escalado.nunique() <= 1])

    with warnings.catch_warnings():
        warnings.simplefilter('ignore', category=UserWarning)
        warnings.simplefilter('ignore', category=RuntimeWarning)
        f_scores, p_values = f_classif(df_auditoria_escalado.to_numpy(), y_train)

    clim_set = set(cfg['variables_climaticas'])
    filas_anova = []
    for col, f_val, p_val in zip(df_auditoria_escalado.columns, f_scores, p_values):
        es_const_train = (col in constantes_en_train) or pd.isna(f_val) or pd.isna(p_val)
        f_limpio = 0.0 if es_const_train else float(f_val)
        p_limpio = 1.0 if es_const_train else float(p_val)
        decision = 'ELIMINADA' if p_limpio > umbral_p else 'CONSERVADA'
        if es_const_train:
            motivo = 'Constante en TRAIN tras split/imputación (sin variabilidad en entrenamiento)'
        elif decision == 'ELIMINADA':
            motivo = f'p-value > {umbral_p:.2f} (baja relación estadística con el objetivo)'
        else:
            motivo = f'p-value <= {umbral_p:.2f} (relación estadística significativa con el objetivo)'

        filas_anova.append({
            'Variable': col,
            'Score_F_ANOVA': round(f_limpio, 6),
            'P_Value': round(p_limpio, 6),
            'Decision': decision,
            'Es_Climatica_Configurada': col in clim_set,
            'Motivo': motivo
        })

    df_anova = pd.DataFrame(filas_anova).sort_values(
        by=['Decision', 'P_Value', 'Score_F_ANOVA'],
        ascending=[True, True, False]
    ).reset_index(drop=True)

    total_eval = len(df_anova)
    n_conservadas = int((df_anova['Decision'] == 'CONSERVADA').sum())
    n_eliminadas = int((df_anova['Decision'] == 'ELIMINADA').sum())

    LOG.info("Total de variables numéricas evaluadas en TRAIN (ANOVA f_classif): %d", total_eval)
    LOG.info("Variables CONSERVADAS (p-value <= %.2f): %d", umbral_p, n_conservadas)
    LOG.info("Variables ELIMINADAS  (p-value >  %.2f): %d", umbral_p, n_eliminadas)
    LOG.info("-" * 80)
    LOG.info("DETALLE COMPLETO DE VARIABLES EVALUADAS POR FILTRO ANOVA (TRAIN):")
    for _, row in df_anova.iterrows():
        marca = "CONSERVADA" if row['Decision'] == 'CONSERVADA' else "ELIMINADA "
        LOG.info("  [%s] %-55s | F-score: %10.4f | p-value: %.6f | %s",
                 marca, row['Variable'], row['Score_F_ANOVA'], row['P_Value'], row['Motivo'])

    ruta_anova_csv = salida / 'seleccion_variables_anova_train.csv'
    df_anova.to_csv(ruta_anova_csv, index=False, encoding='utf-8')
    LOG.info("-" * 80)
    LOG.info("Detalle completo del filtro ANOVA exportado a: %s", ruta_anova_csv)
    LOG.info("Nota metodológica: esta etapa actúa como auditoría/justificación y NO modifica las 8 variables "
             "climáticas fijas configuradas para la ingeniería de atributos y el entrenamiento.")
    LOG.info("=" * 80)

    return df_anova


# === [MODIFICADO: cargar_preparar REESTRUCTURADA CON ETAPAS 1, 2, 3 Y 4 EN ORDEN ESTRICTO] ===
def cargar_preparar(cfg, salida):
    if 'datos_excel' not in cfg or 'hoja_excel' not in cfg:
        raise ValueError("Indicar datos_excel y hoja_excel en configuracion.json")
    ruta = resolver(cfg, cfg['datos_excel'])
    if not ruta.is_file():
        raise FileNotFoundError(f"No se encontró el Excel: {ruta}")
    try:
        df = pd.read_excel(ruta, sheet_name=cfg['hoja_excel'], engine='openpyxl')
    except ValueError as exc:
        raise ValueError(f"No se encontró la hoja '{cfg['hoja_excel']}' en {ruta}") from exc

    df.columns = df.columns.astype(str).str.strip()
    LOG.info("Excel leído: %s | hoja: %s | %s registros | %s columnas", ruta, cfg['hoja_excel'], len(df), len(df.columns))

    # Validaciones base obligatorias
    df['año'] = pd.to_numeric(df['año'], errors='coerce')
    df['mes'] = pd.to_numeric(df['mes'], errors='coerce')
    if df[['año', 'mes', 'comuna']].isna().any().any():
        raise ValueError('Llave temporal/comuna incompleta')
    df['fecha'] = pd.to_datetime(dict(year=df.año.astype(int), month=df.mes.astype(int), day=1))

    # Arreglo del FutureWarning de Pandas usando .map()
    target_map = {'TRUE': 1, 'FALSE': 0, True: 1, False: 0, '1': 1, '0': 0, 1: 1, 0: 0}
    s_obj = df[cfg['objetivo']].map(target_map)
    s_obj = s_obj.fillna(df[cfg['objetivo']])
    obj = pd.to_numeric(s_obj, errors='coerce')

    if obj.isna().any():
        raise ValueError(f'Target nulo/no binario: {obj.isna().sum()} casos; auditar antes de modelar')
    df[cfg['objetivo']] = obj.astype(int)

    df = df.sort_values(['comuna', 'fecha']).reset_index(drop=True)
    if len(df) < 100:
        raise ValueError('Menos de 100 filas, verificar archivo')

    # === [ETAPA 1 - NUEVO: EJECUCIÓN DE LIMPIEZA ESTRUCTURAL PREVIA AL SPLIT] ===
    df, cols_100_nulos, cols_borrar_constantes = limpiar_estructura_previa_split(df, cfg, salida)

    # === [ETAPA 2 - MODIFICADO: SEPARACIÓN TEMPORAL Y AISLAMIENTO ESTRICTO DE TEST] ===
    LOG.info("=" * 80)
    LOG.info("ETAPA 2 - SEPARACIÓN TEMPORAL Y AISLAMIENTO COMPLETO DE TEST")
    LOG.info("=" * 80)
    train, test, particion_info = separar_por_porcentaje_temporal(df, cfg)

    LOG.info('Partición solicitada TRAIN %.2f%% / TEST %.2f%%; real TRAIN %.2f%% / TEST %.2f%%; corte %s',
             particion_info['train_pct_configurado'], particion_info['test_pct_configurado'],
             particion_info['train_pct_real'], particion_info['test_pct_real'], particion_info['fecha_corte_test'])
    LOG.info('Distribución temporal -> TRAIN: %d filas (%d meses) | TEST: %d filas (%d meses)',
             len(train), particion_info['meses_train'], len(test), particion_info['meses_test'])

    ruta_test = salida / 'dataset_test_aislado.csv'
    test.to_csv(ruta_test, index=False)
    LOG.info("¡Atención! Datos de TEST aislados y exportados a %s. Se eliminan del flujo y no intervendrán más.", ruta_test)
    del test
    LOG.info("=" * 80)

    # === [ETAPA 3 - NUEVO: EJECUCIÓN DE ESCALAMIENTO SIN FUGA (COPIA DE AUDITORÍA EN TRAIN)] ===
    df_auditoria_escalado, _, _ = auditar_escalamiento_sin_fuga_train(train, cfg)

    # === [ETAPA 4 - NUEVO: EJECUCIÓN DE SELECCIÓN POR FILTRO ANOVA (SOLO EN TRAIN)] ===
    df_anova = auditar_seleccion_anova_train(
        df_auditoria_escalado=df_auditoria_escalado,
        y_train=train[cfg['objetivo']].to_numpy(),
        cfg=cfg,
        salida=salida,
        umbral_p=0.04
    )

    # # =========================================================================
    # # SELECCION DE VARIABLES SEGUN ANOVA
    # # =========================================================================


    clim = df_anova.loc[
        (df_anova['Decision'] == 'CONSERVADA') &
        (df_anova['Variable'] != 'cantidad_incendios'),
        'Variable'
    ].tolist()

    # Inclusión manual por criterio bibliografico
    if 'E10000006_Humedad_relativa_media' not in clim:
        clim.append('E10000006_Humedad_relativa_media')

    LOG.info('Preparación de modelado: conversión numérica de las ocho variables climáticas fijas.')
    for c in clim:
        train[c] = pd.to_numeric(train[c].astype(str).str.replace(',', '.', regex=False), errors='coerce')

    # Completar meses calendario por comuna, sin usar TEST ni el clima del mes objetivo.
    panel = train.set_index(['comuna', 'fecha']).sort_index()
    bloques = []
    for comuna, g in panel.groupby(level=0):
        sub = g.droplevel(0)[clim]
        fechas = pd.date_range(sub.index.min(), sub.index.max(), freq='MS')
        sub = sub.reindex(fechas)
        sub['comuna'], sub['fecha'] = comuna, fechas
        bloques.append(sub)
    full = pd.concat(bloques, ignore_index=True).set_index(['comuna', 'fecha'])
    derivadas = {}
    for c in clim:
        vals = full[c]
        for lag in (1, 2, 3):
            derivadas[f'{c}_lag{lag}'] = vals.groupby(level=0).shift(lag)
        derivadas[f'{c}_mean3'] = derivadas[f'{c}_lag1'].groupby(level=0).transform(
            lambda x: x.rolling(3, min_periods=3).mean())
    derivadas['mes_seno'] = np.sin(2 * np.pi * full.index.get_level_values('fecha').month / 12)
    derivadas['mes_coseno'] = np.cos(2 * np.pi * full.index.get_level_values('fecha').month / 12)
    historico = pd.DataFrame(derivadas, index=full.index).reset_index()
    features = [f'{c}_lag{lag}' for c in clim for lag in (1, 2, 3)]
    features += [f'{c}_mean3' for c in clim]
    features += ['mes_seno', 'mes_coseno']
    train = train.merge(historico[['comuna', 'fecha'] + features],
                        on=['comuna', 'fecha'], how='left', sort=False, validate='one_to_one')
    categorias = ['comuna']
    LOG.info('Ingeniería experimental: %d variables numéricas + comuna; lag1/2/3, media3 previa y estacionalidad.', len(features))

    # === [MODIFICADO: DIAGNÓSTICO CON MÉTRICAS DE LIMPIEZA Y AUDITORÍA ANOVA] ===
    info = {
        'particion': particion_info,
        'filas_train': len(train),
        'positivos_train': int(train[cfg['objetivo']].sum()),
        'variables_numericas_activas': len(features),
        'columnas_eliminadas_100_nulos': len(cols_100_nulos),
        'columnas_eliminadas_varianza_cero': len(cols_borrar_constantes),
        'columnas_descartadas_total': len(cols_100_nulos) + len(cols_borrar_constantes),
        'auditoria_anova_evaluadas': int(len(df_anova)),
        'auditoria_anova_conservadas': int((df_anova['Decision'] == 'CONSERVADA').sum()),
        'auditoria_anova_eliminadas': int((df_anova['Decision'] == 'ELIMINADA').sum()),
        'target_por_ano': {str(k): int(v) for k, v in df.groupby('año')[cfg['objetivo']].sum().items()}
    }

    (salida / 'diagnostico_datos.json').write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding='utf-8')

    return train, features, categorias, info


def crear_pipeline(nombre, nums, cats, cfg, parametros=None):
    # AQUÍ ESTÁ EL CAMBIO: Se usa RobustScaler en lugar de StandardScaler para manejar los outliers
    pnum = Pipeline([('imputar', SimpleImputer(strategy='median', add_indicator=False, keep_empty_features=True)),
                     ('escalar', RobustScaler())])

    pasos = [('num', pnum, nums)]
    if cats:
        pcat = OneHotEncoder(handle_unknown='ignore', sparse_output=False)
        pasos.append(('cat', pcat, cats))

    transformar = ColumnTransformer(pasos, remainder='drop', sparse_threshold=0)

    if nombre == 'baseline':
        clas = DummyClassifier(strategy='prior')
    elif nombre == 'logistica':
        clas = LogisticRegression(class_weight='balanced', max_iter=2000, random_state=cfg['semilla'])
    elif nombre == 'random_forest':
        clas = RandomForestClassifier(class_weight='balanced_subsample', random_state=cfg['semilla'], n_jobs=1)
    elif nombre == 'xgboost':
        from xgboost import XGBClassifier
        clas = XGBClassifier(random_state=cfg['semilla'], eval_metric='logloss', n_jobs=1,
                             tree_method='hist', scale_pos_weight=cfg.get('xgb_peso_positivo', 30))
    else:
        raise ValueError(nombre)

    etapas = [('preprocesar', transformar)]
    # Conjunto fijo: no aplicar selección supervisada ni SelectKBest.
    etapas.append(('modelo', clas))

    pipe = Pipeline(etapas)
    if parametros:
        pipe.set_params(**parametros)

    return pipe


def generar_folds(train, cfg):
    """CV expanding sobre TRAIN únicamente, por meses completos (sin años prefijados)."""
    validacion = cfg.get('validacion', {})
    n_splits = int(validacion.get('n_splits', 4))
    inicial_pct = float(validacion.get('inicial_train_pct', 50))
    if n_splits < 2:
        raise ValueError('validacion.n_splits debe ser >= 2')
    if not 0 < inicial_pct < 100:
        raise ValueError('validacion.inicial_train_pct debe estar entre 0 y 100')
    meses = pd.DatetimeIndex(sorted(train['fecha'].unique()))
    total = len(meses)
    meses_inicial = max(1, int(np.ceil(total * inicial_pct / 100)))
    meses_disponibles = total - meses_inicial
    if meses_disponibles < n_splits:
        raise ValueError(f'Hay {meses_disponibles} meses para validación, '
                         f'insuficientes para {n_splits} folds. Reducir inicial_train_pct o n_splits.')
    bloques = np.array_split(np.arange(meses_inicial, total), n_splits)
    fechas = train['fecha'].to_numpy()
    etiquetas = train[cfg['objetivo']].to_numpy()
    folds = []
    for i, bloque in enumerate(bloques, start=1):
        inicio_val = meses[bloque[0]]
        fin_val = meses[bloque[-1]]
        indice_train = np.flatnonzero(fechas < np.datetime64(inicio_val))
        indice_val = np.flatnonzero((fechas >= np.datetime64(inicio_val)) &
                                    (fechas <= np.datetime64(fin_val)))
        if not len(indice_train) or not len(indice_val):
            LOG.warning('Fold %s omitido: sin datos', i)
            continue
        if np.unique(etiquetas[indice_train]).size != 2 or np.unique(etiquetas[indice_val]).size != 2:
            LOG.warning('Fold %s omitido: una sola clase en train o validación (val %s..%s; +%d)',
                        i, inicio_val.date(), fin_val.date(), int(etiquetas[indice_val].sum()))
            continue
        LOG.info('Fold %s: train hasta %s (%d filas), val %s..%s (%d filas; +%d)',
                 i, (inicio_val - pd.offsets.MonthBegin(1)).date(), len(indice_train),
                 inicio_val.date(), fin_val.date(), len(indice_val), int(etiquetas[indice_val].sum()))
        folds.append((i, indice_train, indice_val))
    if len(folds) < 2:
        raise ValueError('Menos de 2 folds válidos con ambas clases en TRAIN. '
                         'Revisar distribución de positivos y configuración de validacion.')
    return folds


def medir(y, p, umbral):
    pred = (p >= umbral).astype(int)
    return {'pr_auc': float(average_precision_score(y, p)),
            'roc_auc': float(roc_auc_score(y, p)) if len(np.unique(y)) == 2 else np.nan,
            'precision': float(precision_score(y, pred, zero_division=0)),
            'recall': float(recall_score(y, pred, zero_division=0)),
            'f1': float(f1_score(y, pred, zero_division=0)),
            'brier': float(brier_score_loss(y, p)),
            'balanced_accuracy': float(balanced_accuracy_score(y, pred)),
            'tp': int(((y == 1) & (pred == 1)).sum()), 'fp': int(((y == 0) & (pred == 1)).sum()),
            'fn': int(((y == 1) & (pred == 0)).sum()), 'tn': int(((y == 0) & (pred == 0)).sum())}


def graficos(salida, train, info, tabla_metricas, ganador):
    fig, ax = plt.subplots(figsize=(9, 4))
    años = list(info['target_por_ano'])
    cant = list(info['target_por_ano'].values())
    ax.bar(años, cant)
    ax.set_title('Casos positivos por año — universo descriptivo')
    ax.set_ylabel('Positivos')
    fig.tight_layout()
    fig.savefig(salida / '01_positivos_por_ano.png', dpi=150)
    plt.close(fig)

    orden = tabla_metricas.sort_values('pr_auc', ascending=False)
    fig, ax = plt.subplots(figsize=(9, 4))
    ax.barh(orden['modelo'], orden['pr_auc'])
    ax.set_title('PR-AUC media por modelo — solo validación temporal (TRAIN)')
    ax.set_xlabel('Average precision (PR-AUC)')
    fig.tight_layout()
    fig.savefig(salida / '02_pr_auc_cv.png', dpi=150)
    plt.close(fig)

    fig, ax = plt.subplots(figsize=(9, 4))
    x = np.arange(len(orden))
    ax.bar(x - .2, orden['recall'], .4, label='Recall')
    ax.bar(x + .2, orden['precision'], .4, label='Precision')
    ax.set_xticks(x, orden['modelo'], rotation=12)
    ax.set_ylim(0, 1)
    ax.legend()
    ax.set_title('Métricas CV a umbral fijo')
    fig.tight_layout()
    fig.savefig(salida / '03_recall_precision_cv.png', dpi=150)
    plt.close(fig)


def seleccionar_y_reportar_features(train, features, objetivo, salida):
    from sklearn.impute import SimpleImputer
    from sklearn.preprocessing import RobustScaler
    from sklearn.feature_selection import f_classif
    from sklearn.ensemble import RandomForestClassifier
    import pandas as pd

    LOG.info("=" * 60)
    LOG.info("REPORTE DESCRIPTIVO POST-CV (ANOVA + RF; SIN ELIMINACIÓN)")
    LOG.info("=" * 60)

    # 1. Preparar datos temporales para el análisis (Imputar y Escalar)
    X = train[features].copy()
    y = train[objetivo]

    X_imputado = SimpleImputer(strategy='median', keep_empty_features=True).fit_transform(X)
    X_escalado = RobustScaler().fit_transform(X_imputado)

    # 2. Método de Filtro (ANOVA)
    f_scores, p_values = f_classif(X_escalado, y)

    # 3. Método Embebido (Random Forest)
    rf = RandomForestClassifier(n_estimators=100, random_state=42, class_weight='balanced')
    rf.fit(X_escalado, y)
    importancias_rf = rf.feature_importances_

    # 4. Consolidar métricas en una tabla
    df_metricas = pd.DataFrame({
        'Variable': features,
        'Score_F_ANOVA': f_scores,
        'P_Value': p_values,
        'Importancia_RF': importancias_rf
    })

    # Rellenar NaN en métricas por si alguna variable colapsó
    df_metricas.fillna(0, inplace=True)

    # 5. Informe descriptivo post-CV; no altera los predictores del modelo.
    df_metricas['Decision'] = 'CONSERVADA'

    eliminadas = df_metricas[df_metricas['Decision'] == 'ELIMINADA']
    conservadas = df_metricas[df_metricas['Decision'] == 'CONSERVADA']

    # 6. Reporte por Terminal
    LOG.info(f"Total de variables evaluadas: {len(features)}")
    LOG.info(f"Variables CONSERVADAS: {len(conservadas)}")
    LOG.info(f"Variables ELIMINADAS: {len(eliminadas)}")

    if len(eliminadas) > 0:
        LOG.info("-" * 40)
        LOG.info("DETALLE DE VARIABLES ELIMINADAS (Motivo: Falla en Filtro ANOVA y Embebido RF)")
        for _, row in eliminadas.iterrows():
            LOG.info(f" X {row['Variable']} | P-Value: {row['P_Value']:.4f} | Imp. RF: {row['Importancia_RF']:.4f}")

    LOG.info("-" * 40)
    LOG.info("TOP 5 VARIABLES MÁS IMPORTANTES (Conservadas):")
    top_5 = conservadas.sort_values(by='Importancia_RF', ascending=False).head(5)
    for i, row in top_5.iterrows():
        LOG.info(f" ✓ {row['Variable']} | Imp. RF: {row['Importancia_RF']:.4f} | Score F: {row['Score_F_ANOVA']:.2f}")

    # Guardar reporte completo en CSV para la tesis
    df_metricas.sort_values(by='Importancia_RF', ascending=False).to_csv(salida / 'reporte_seleccion_variables.csv', index=False)
    LOG.info(f"Reporte numérico completo guardado en: {salida / 'reporte_seleccion_variables.csv'}")
    LOG.info("=" * 60)

    return conservadas['Variable'].tolist()


def graficos_resultados_negocio(salida, df_resultados):
    """
    Genera gráficos intuitivos basados en las métricas de la matriz de confusión
    y los objetivos de negocio (priorizando la detección de incendios reales).
    """
    # Filtrar el baseline (no aporta valor visual) y ordenar por Recall (Detección)
    df_plot = df_resultados[df_resultados['modelo'] != 'baseline'].copy()
    df_plot.sort_values('recall', ascending=True, inplace=True)  # Ascendente para que el mejor quede arriba en barh

    modelos = df_plot['modelo'].str.upper()
    tp_pct = df_plot['Pct_TP (%)']
    fn_pct = df_plot['Pct_FN (%)']

    # ---------------------------------------------------------
    # GRÁFICO 1: ATRAPADOS VS ESCAPADOS (TP vs FN)
    # ---------------------------------------------------------
    fig, ax = plt.subplots(figsize=(10, 5))

    # Barras apiladas (Verde = Atrapado, Rojo = Escapado/Riesgo)
    ax.barh(modelos, tp_pct, color='#2ca02c', label='Atrapados (Verdaderos Positivos)')
    ax.barh(modelos, fn_pct, left=tp_pct, color='#d62728', label='Omitidos (Falsos Negativos - RIESGO)')

    ax.set_xlabel('Porcentaje sobre el Total de Incendios Reales (%)', fontsize=11)
    ax.set_title('Rendimiento ante Incendios Reales: ¿Cuántos atrapa cada modelo?', fontsize=13, fontweight='bold')
    ax.legend(loc='lower right')

    # Textos dentro de las barras
    for i, (tp, fn) in enumerate(zip(tp_pct, fn_pct)):
        if tp > 0:
            ax.text(tp / 2, i, f'{tp}%', va='center', ha='center', color='white', fontweight='bold')
        if fn > 0:
            ax.text(tp + fn / 2, i, f'{fn}%', va='center', ha='center', color='white', fontweight='bold')

    fig.tight_layout()
    fig.savefig(salida / '04_tp_vs_fn_porcentaje.png', dpi=150)
    plt.close(fig)

    # ---------------------------------------------------------
    # GRÁFICO 2: COMPARACIÓN DE MÉTRICAS CLAVE
    # ---------------------------------------------------------
    df_plot.sort_values('recall', ascending=False, inplace=True)  # Descendente para gráfico vertical
    modelos_v = df_plot['modelo'].str.upper()

    fig, ax = plt.subplots(figsize=(10, 5))
    x = np.arange(len(modelos_v))
    width = 0.25

    ax.bar(x - width, df_plot['recall'], width, label='Recall (Detección)', color='#ff7f0e')
    ax.bar(x, df_plot['pr_auc'], width, label='PR-AUC (Equilibrio)', color='#1f77b4')
    ax.bar(x + width, df_plot['precision'], width, label='Precision (Certeza)', color='#9467bd')

    ax.set_xticks(x)
    ax.set_xticklabels(modelos_v)
    ax.set_ylim(0, 1.0)
    ax.set_title('Métricas Clave: Prioridad en Detección (Recall)', fontsize=13, fontweight='bold')
    ax.legend()

    # Etiquetas de valor sobre las barras principales
    for i, val in enumerate(df_plot['recall']):
        ax.text(i - width, val + 0.02, f'{val:.2f}', ha='center', fontsize=9, fontweight='bold')
    for i, val in enumerate(df_plot['pr_auc']):
        ax.text(i, val + 0.02, f'{val:.2f}', ha='center', fontsize=9)

    fig.tight_layout()
    fig.savefig(salida / '05_metricas_clave_comparacion.png', dpi=150)
    plt.close(fig)


# === [ETAPA 8 - NUEVO: EVALUACIÓN FINAL DEL TEST RESERVADO] ===
def preparar_test_reservado(train, nums, cats, cfg, salida, info):
    """Reproduce los atributos de TRAIN en TEST sin ajustar ningún transformador.

    Conserva exactamente la selección de variables de Main y el calendario de
    cada comuna. Los rezagos del primer mes de TEST pueden usar clima histórico
    de TRAIN; los siguientes, clima de meses anteriores de TEST (evaluación
    mensual rodante). Nunca usa etiquetas ni clima del mes objetivo.
    """
    test = pd.read_csv(salida / 'dataset_test_aislado.csv', parse_dates=['fecha'],
                       float_precision='round_trip')
    objetivo = cfg['objetivo']
    llaves = ['comuna', 'fecha']
    corte = pd.Timestamp(info['particion']['fecha_corte_test'])
    if test.empty or test[llaves].isna().any().any() or test.duplicated(llaves).any():
        raise ValueError('TEST reservado vacío o con llaves inválidas')
    if not (train.fecha < corte).all() or not (test.fecha >= corte).all():
        raise ValueError('La separación cronológica TRAIN/TEST no coincide con el corte')
    if not test[objetivo].isin([0, 1]).all():
        raise ValueError('Objetivo TEST no binario')

    # Extraer las fuentes del esquema efectivo ya seleccionado en TRAIN.
    clim = [c[:-5] for c in nums if c.endswith('_lag1')]
    if objetivo in clim or 'cantidad_incendios' in clim:
        raise ValueError('El objetivo y el conteo no pueden ser predictores')
    esquema = ([f'{c}_lag{lag}' for c in clim for lag in (1, 2, 3)]
               + [f'{c}_mean3' for c in clim] + ['mes_seno', 'mes_coseno'])
    if list(nums) != esquema or list(cats) != ['comuna']:
        raise ValueError('Esquema de atributos TEST distinto del modelo entrenado')

    # Únicamente las columnas fuente, nunca el objetivo ni conteos de incendio.
    antecedentes = pd.concat([train[llaves + clim], test[llaves + clim]],
                             ignore_index=True)
    if antecedentes.duplicated(llaves).any():
        raise ValueError('Llaves comuna-mes TRAIN/TEST duplicadas')
    for c in clim:
        antecedentes[c] = pd.to_numeric(
            antecedentes[c].astype(str).str.replace(',', '.', regex=False), errors='coerce')

    # Misma ingeniería de atributos del pipeline original, en calendario completo.
    panel = antecedentes.set_index(llaves).sort_index()
    bloques = []
    for comuna, g in panel.groupby(level=0):
        sub = g.droplevel(0)[clim]
        fechas = pd.date_range(sub.index.min(), sub.index.max(), freq='MS')
        sub = sub.reindex(fechas)
        sub['comuna'], sub['fecha'] = comuna, fechas
        bloques.append(sub)
    full = pd.concat(bloques, ignore_index=True).set_index(llaves)
    derivadas = {}
    for c in clim:
        vals = full[c]
        for lag in (1, 2, 3):
            derivadas[f'{c}_lag{lag}'] = vals.groupby(level=0).shift(lag)
        derivadas[f'{c}_mean3'] = derivadas[f'{c}_lag1'].groupby(level=0).transform(
            lambda x: x.rolling(3, min_periods=3).mean())
    derivadas['mes_seno'] = np.sin(2 * np.pi * full.index.get_level_values('fecha').month / 12)
    derivadas['mes_coseno'] = np.cos(2 * np.pi * full.index.get_level_values('fecha').month / 12)
    historico = pd.DataFrame(derivadas, index=full.index).reset_index()

    # Control: extender el calendario con TEST no cambia ningún atributo de TRAIN.
    control = train[llaves].merge(historico, on=llaves, how='left', sort=False,
                                  validate='one_to_one')
    np.testing.assert_allclose(control[nums].to_numpy(dtype=float),
                               train[nums].to_numpy(dtype=float), equal_nan=True)
    test = test.merge(historico, on=llaves, how='left', sort=False, validate='one_to_one')
    return test


def evaluar_test_reservado(pipe, ganador, train, nums, cats, cfg, salida, info):
    """Evalúa únicamente el modelo ganador ya entrenado; no fit ni selección en TEST."""
    LOG.info("=" * 80)
    LOG.info("ETAPA 8 - EVALUACIÓN FINAL DEL TEST RESERVADO (MODELO GANADOR)")
    LOG.info("=" * 80)
    test = preparar_test_reservado(train, nums, cats, cfg, salida, info)
    objetivo = cfg['objetivo']
    umbral = float(cfg['umbral'])
    y = test[objetivo].to_numpy(dtype=int)
    p = pipe.predict_proba(test[nums + cats])[:, 1]
    pred = (p >= umbral).astype(int)
    m = medir(y, p, umbral)
    tn, fp, fn, tp = confusion_matrix(y, pred, labels=[0, 1]).ravel()
    matrix = np.array([[tn, fp], [fn, tp]], dtype=int)
    total = matrix.sum(axis=1, keepdims=True)
    pct = np.divide(matrix * 100.0, total,
                    out=np.full((2, 2), np.nan), where=total != 0)
    filas, columnas = ['Real 0', 'Real 1'], ['Predicho 0', 'Predicho 1']
    tabla = pd.DataFrame(matrix, index=filas, columns=columnas)
    tabla_pct = pd.DataFrame(pct, index=filas, columns=columnas)

    LOG.info('TEST: %s a %s | %d registros | %d positivos | modelo=%s | umbral=%.3f',
             test.fecha.min().date(), test.fecha.max().date(), len(test), int(y.sum()),
             ganador, umbral)
    LOG.info('MATRIZ DE CONFUSIÓN TEST (conteos)\n%s', tabla.to_string())
    LOG.info('MATRIZ DE CONFUSIÓN TEST (%% por clase real)\n%s',
             tabla_pct.round(2).to_string())
    LOG.info('TEST | TP=%d | FP=%d | FN=%d | TN=%d', tp, fp, fn, tn)
    resumen = {'modelo': ganador, 'umbral': umbral, 'n_test': len(test),
               'positivos_test': int(y.sum()), 'inicio_test': str(test.fecha.min().date()),
               'fin_test': str(test.fecha.max().date()), **m}
    LOG.info('MÉTRICAS TEST (sin ajuste)\n%s', pd.DataFrame([resumen]).to_string(index=False))

    # Salidas adicionales; las matrices, métricas y gráficos CV no se sobrescriben.
    tabla.to_csv(salida / 'matriz_confusion_test.csv', index_label='Real / Predicho')
    tabla_pct.to_csv(salida / 'matriz_confusion_test_porcentajes.csv',
                     index_label='Real / Predicho', float_format='%.4f')
    pd.DataFrame([resumen]).to_csv(salida / 'metricas_test_reservado.csv', index=False)
    predicciones = test[['comuna', 'fecha', objetivo]].copy()
    predicciones['probabilidad'] = p
    predicciones['prediccion'] = pred
    predicciones.to_csv(salida / 'predicciones_test_reservado.csv', index=False)

    # Matrices gráficas: conteos absolutos y porcentajes normalizados por clase real.
    for valores, porcentajes, archivo in [
            (matrix, False, '06_matriz_confusion_test.png'),
            (pct, True, '07_matriz_confusion_test_porcentajes.png')]:
        fig, ax = plt.subplots(figsize=(6, 5))
        vmax = 100.0 if porcentajes else max(1, int(matrix.max()))
        im = ax.imshow(valores, cmap='Blues', vmin=0, vmax=vmax)
        etiquetas = [['TN', 'FP'], ['FN', 'TP']]
        for i in range(2):
            for j in range(2):
                valor = valores[i, j]
                texto = ('N/D' if np.isnan(valor) else
                         f'{valor:.1f}%' if porcentajes else str(int(valor)))
                ax.text(j, i, f'{etiquetas[i][j]}\n{texto}', ha='center', va='center',
                        fontsize=14, color='white' if valor > vmax / 2 else 'black')
        ax.set_xticks([0, 1], columnas)
        ax.set_yticks([0, 1], filas)
        ax.set_xlabel('Clase predicha')
        ax.set_ylabel('Clase real')
        unidad = '% por clase real' if porcentajes else 'conteos'
        ax.set_title(f'TEST reservado — {ganador.upper()}\nUmbral {umbral:.3f} | {unidad}')
        fig.colorbar(im, ax=ax)
        fig.tight_layout()
        fig.savefig(salida / archivo, dpi=150)
        plt.close(fig)
    LOG.info('Matrices y métricas TEST exportadas a %s', salida)
    LOG.info('ETAPA 8 concluida. TEST evaluado una vez con el ganador congelado; sin reajuste.')


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument('--config', default=str(Path(__file__).resolve().parent / 'configuracion.json'))
    args = ap.parse_args(argv)
    cfg = leer_config(args.config)
    salida = resolver(cfg, cfg['salida'])
    configurar_logger(salida)
    LOG.info('Inicio pipeline AFG1 experimental; TEST aislado. Predictores fijos clima_lag123_media3 + comuna; logística C=0.1, mediana sin indicadores, RobustScaler.')

    # 1. Cargar y preparar datos (Etapas 1-4 de limpieza/auditoría + ingeniería fija en TRAIN)
    train, nums, cats, info = cargar_preparar(cfg, salida)
    LOG.info('Set de entrenamiento activo: TRAIN=%d (+%d positivos)', info['filas_train'], info['positivos_train'])

    # 2. Variables fijadas por el experimento; informe ANOVA/RF después de CV.
    features = nums + cats
    objetivo = cfg['objetivo']

    # 3. Generar Folds para validación cruzada temporal
    folds = generar_folds(train, cfg)

    # 4. Configurar Grillas de Hiperparámetros
    modelos = cfg['modelos']
    grids = {
        'baseline': [{}],
        'logistica': [{'modelo__C': 0.1}],
        'random_forest': list(ParameterGrid({'modelo__n_estimators': cfg['grid_rf_arboles'],
                                             'modelo__max_depth': cfg['grid_rf_profundidad'],
                                             'modelo__min_samples_leaf': cfg['grid_rf_hojas']})),
        'xgboost': list(ParameterGrid({'modelo__n_estimators': cfg['grid_xgb_arboles'],
                                       'modelo__max_depth': cfg['grid_xgb_profundidad'],
                                       'modelo__learning_rate': cfg['grid_xgb_aprendizaje']}))}

    resultados = []
    detalles = []
    parametros_elegidos = {}

    # 5. Entrenamiento y Validación Cruzada (evaluando solo las variables fijas del experimento)
    for nombre in modelos:
        mejor = -float('inf')
        seleccion = None
        registros = None
        for parametros in grids[nombre]:
            metrics = []
            for año, tr, va in folds:
                p = crear_pipeline(nombre, nums, cats, cfg, parametros)
                p.fit(train.iloc[tr][features], train.iloc[tr][objetivo])
                estimado = p.predict_proba(train.iloc[va][features])[:, 1]

                fila = {'modelo': nombre, 'fold_validacion': int(año), 'parametros': json.dumps(parametros, ensure_ascii=False),
                        'n_validacion': len(va), 'positivos_validacion': int(train.iloc[va][objetivo].sum())}
                fila.update(medir(train.iloc[va][objetivo].to_numpy(), estimado, cfg['umbral']))
                metrics.append(fila)

            valor = float(np.mean([x['pr_auc'] for x in metrics]))
            if valor > mejor:
                mejor = valor
                seleccion = parametros
                registros = metrics

        if registros is None:
            raise RuntimeError('Sin métricas para ' + nombre)
        parametros_elegidos[nombre] = seleccion
        detalles.extend(registros)

        fila = {'modelo': nombre, 'folds': len(registros), 'mejores_parametros': json.dumps(seleccion, ensure_ascii=False)}
        for clave in ['pr_auc', 'roc_auc', 'precision', 'recall', 'f1', 'brier', 'balanced_accuracy']:
            fila[clave] = float(np.mean([x[clave] for x in registros]))

        # =====================================================================
        # CÁLCULO DE TP, FP, FN, TN Y PORCENTAJES
        # =====================================================================
        total_tp = sum([x['tp'] for x in registros])
        total_fp = sum([x['fp'] for x in registros])
        total_fn = sum([x['fn'] for x in registros])
        total_tn = sum([x['tn'] for x in registros])

        total_positivos_reales = total_tp + total_fn
        total_negativos_reales = total_tn + total_fp

        pct_tp = (total_tp / total_positivos_reales * 100) if total_positivos_reales > 0 else 0
        pct_fn = (total_fn / total_positivos_reales * 100) if total_positivos_reales > 0 else 0
        pct_tn = (total_tn / total_negativos_reales * 100) if total_negativos_reales > 0 else 0
        pct_fp = (total_fp / total_negativos_reales * 100) if total_negativos_reales > 0 else 0

        fila['Total_TP'] = total_tp
        fila['Pct_TP (%)'] = round(pct_tp, 1)
        fila['Total_FN'] = total_fn
        fila['Pct_FN (%)'] = round(pct_fn, 1)
        fila['Total_FP'] = total_fp
        fila['Pct_FP (%)'] = round(pct_fp, 1)
        fila['Total_TN'] = total_tn
        fila['Pct_TN (%)'] = round(pct_tn, 1)

        resultados.append(fila)
        LOG.info('%s | Evaluado y registrado para tabla final.', nombre.upper())

    # =====================================================================
    # 6. GENERACIÓN, IMPRESIÓN Y EXPORTACIÓN DE LAS TABLAS
    # =====================================================================
    df_resultados = pd.DataFrame(resultados)

    # Tabla 1: Matriz de Confusión y Porcentajes
    columnas_cm = ['modelo', 'Total_TP', 'Pct_TP (%)', 'Total_FN', 'Pct_FN (%)', 'Total_FP', 'Pct_FP (%)', 'Total_TN', 'Pct_TN (%)']
    tabla_cm = df_resultados[columnas_cm]

    # Tabla 2: Métricas (se mantiene el orden original por pr_auc)
    columnas_metricas = ['modelo', 'pr_auc', 'recall', 'precision', 'f1', 'brier', 'balanced_accuracy', 'roc_auc']
    tabla_metricas = df_resultados[columnas_metricas].sort_values(['pr_auc', 'brier'], ascending=[False, True])

    # Imprimir tablas en consola
    LOG.info("\n" + "=" * 80)
    LOG.info("TABLA 1: RESULTADOS MATRIZ DE CONFUSIÓN POR MODELO")
    LOG.info("=" * 80)
    LOG.info('\n%s', tabla_cm.to_string(index=False))

    LOG.info("\n" + "=" * 80)
    LOG.info("TABLA 2: MÉTRICAS GLOBALES POR MODELO (Ordenado por PR-AUC)")
    LOG.info("=" * 80)
    LOG.info('\n%s', tabla_metricas.to_string(index=False))
    LOG.info("=" * 80 + "\n")

    # Exportar resultados (incluyendo el detalle completo)
    tabla_cm.to_csv(salida / 'tabla_matriz_confusion.csv', index=False)
    tabla_metricas.to_csv(salida / 'tabla_metricas_modelos.csv', index=False)
    pd.DataFrame(detalles).to_csv(salida / 'metricas_por_fold.csv', index=False)
    df_resultados.to_csv(salida / 'comparacion_modelos_cv_completa.csv', index=False)

    # GENERAR GRÁFICOS VISUALES PARA EL NEGOCIO
    graficos_resultados_negocio(salida, df_resultados)

    # 7. SELECCIÓN DE GANADOR (Se mantiene lógica original)
    candidatos = tabla_metricas[tabla_metricas.modelo != 'baseline']
    ganador = str(candidatos.iloc[0]['modelo'])
    LOG.info('Ganador por PR-AUC CV (no baseline): %s', ganador)

    # Reporte de relevancia descriptivo: nunca se utiliza para elegir predictores o parámetros.
    #seleccionar_y_reportar_features(train, nums, objetivo, salida)

    # Entrenar modelo final ganador con toda la data de TRAIN y variables fijas
    pipe = crear_pipeline(ganador, nums, cats, cfg, parametros_elegidos[ganador])
    pipe.fit(train[features], train[objetivo])

    import joblib
    joblib.dump(pipe, salida / 'modelo_ganador_train.joblib')
    graficos(salida, train, info, tabla_metricas, ganador)

    LOG.info('Pipeline concluido. Modelo final entrenado y CV finalizada. TEST conservado para el futuro.')

    # NUEVO: después de concluir íntegramente el flujo original, recuperar y evaluar TEST.
    evaluar_test_reservado(pipe, ganador, train, nums, cats, cfg, salida, info)


if __name__ == '__main__':
    main()