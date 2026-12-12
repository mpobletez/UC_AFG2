#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""AFG: pipeline prospectivo reproducible, cronológico, sin fuga del test.
Uso: python pipeline_afg.py --config configuracion.json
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
    cfg=json.loads(Path(ruta).read_text(encoding='utf-8'))
    cfg['_base']=str(Path(ruta).resolve().parent)
    return cfg

def resolver(cfg, ruta):
    r=Path(ruta)
    return r if r.is_absolute() else Path(cfg['_base'])/r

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
    if df[['año','mes','comuna']].isna().any().any(): raise ValueError('Llave temporal/comuna incompleta')
    df['fecha'] = pd.to_datetime(dict(year=df.año.astype(int), month=df.mes.astype(int), day=1))
    
    # Arreglo del FutureWarning de Pandas usando .map()
    target_map = {'TRUE': 1, 'FALSE': 0, True: 1, False: 0, '1': 1, '0': 0, 1: 1, 0: 0}
    s_obj = df[cfg['objetivo']].map(target_map)
    s_obj = s_obj.fillna(df[cfg['objetivo']])
    obj = pd.to_numeric(s_obj, errors='coerce')
    
    if obj.isna().any(): raise ValueError(f'Target nulo/no binario: {obj.isna().sum()} casos; auditar antes de modelar')
    df[cfg['objetivo']] = obj.astype(int)
    
    df = df.sort_values(['comuna','fecha']).reset_index(drop=True)
    if len(df) < 100: raise ValueError('Menos de 100 filas, verificar archivo')

    # =========================================================================
    # 1. SEPARACIÓN DE DATOS ANTES DE CUALQUIER LIMPIEZA
    # =========================================================================
    train, test, particion_info = separar_por_porcentaje_temporal(df, cfg)
    
    LOG.info('Partición solicitada TRAIN %.2f%% / TEST %.2f%%; real TRAIN %.2f%% / TEST %.2f%%; corte %s',
             particion_info['train_pct_configurado'], particion_info['test_pct_configurado'],
             particion_info['train_pct_real'], particion_info['test_pct_real'], particion_info['fecha_corte_test'])
    
    ruta_test = salida / 'dataset_test_aislado.csv'
    test.to_csv(ruta_test, index=False)
    LOG.info(f"¡Atención! Datos de TEST aislados y exportados a {ruta_test}. No intervendrán más.")

    if train.duplicated(['comuna', 'fecha']).any():
        raise ValueError('Llaves duplicadas comuna-mes en TRAIN')
    if not train[cfg['objetivo']].isin([0, 1]).all():
        raise ValueError('Target no binario en TRAIN')

    info = {
        'particion': particion_info,
        'filas_train': len(train),
        'positivos_train': int(train[cfg['objetivo']].sum()),
        'target_por_ano': {str(k): int(v) for k, v in df.groupby('año')[cfg['objetivo']].sum().items()}
    }
    return train, info



# Criterio experto de conservación: fuentes climáticas del experimento previo.
# No es una lista de variables descubiertas exclusivamente por ANOVA.
FUENTES_CLIMATICAS_PROTEGIDAS = (
    "E10000001_Temperatura_maxima_absoluta",
    "E10000002_Temperatura_minima_absoluta",
    "E10000003_Temperatura_media",
    "E10000004_Temperatura_maxima_media",
    "E10000005_Temperatura_minima_media",
    "E10000006_Humedad_relativa_media",
    "E10000007_Radiacion_global_media__Wh_m",
    "E20105001_Cantidad_de_agua_caida",
)


def seleccionar_fuentes_anova(train_fold, objetivo, etapa):
    """ANOVA de rezago 1 por fuente ambiental + conservación experta.

    Solo recibe entrenamiento; las fuentes no protegidas que superan ANOVA
    quedan como candidatas futuras, fuera del alcance de este modelo congelado.
    La lista que consume la ingeniería se obtiene de la decisión del reporte.
    """
    import re

    protegidas = FUENTES_CLIMATICAS_PROTEGIDAS
    faltantes = [c for c in protegidas if c not in train_fold.columns]
    if faltantes:
        raise ValueError(f'Fuentes climáticas protegidas ausentes: {faltantes}')
    extras = sorted(c for c in train_fold.columns
                    if re.match(r'^E\d{8}_', c) and c not in protegidas
                    and c != objetivo and c != 'cantidad_incendios')
    candidatas = list(protegidas) + extras
    y = train_fold[objetivo]
    if set(y.unique()) != {0, 1}:
        raise ValueError(f'ANOVA requiere ambas clases: {etapa}')

    # Evaluar información del mes anterior, nunca el clima del mes objetivo.
    panel = train_fold.set_index(['comuna', 'fecha']).sort_index()
    bruto = panel[candidatas].apply(
        lambda s: pd.to_numeric(s.astype(str).str.replace(',', '.', regex=False),
                                errors='coerce')
    ).replace([np.inf, -np.inf], np.nan)
    bloques = []
    for comuna, g in bruto.groupby(level=0):
        g = g.droplevel(0)
        fechas = pd.date_range(g.index.min(), g.index.max(), freq='MS')
        lag = g.reindex(fechas).shift(1)
        lag['comuna'], lag['fecha'] = comuna, fechas
        bloques.append(lag.set_index(['comuna', 'fecha']))
    X = pd.concat(bloques).reindex(
        pd.MultiIndex.from_frame(train_fold[['comuna', 'fecha']])
    )
    X.index = train_fold.index
    n_validos = X.notna().sum()
    n_distintos = X.nunique(dropna=True)
    aptas = X.columns[(n_validos > 0) & (n_distintos > 1)].tolist()
    f = pd.Series(np.nan, index=candidatas, dtype=float)
    p = f.copy()
    if aptas:
        imputado = SimpleImputer(strategy='median').fit_transform(X[aptas])
        with np.errstate(divide='ignore', invalid='ignore'):
            scores, pvalues = f_classif(imputado, y)
        f.loc[aptas], p.loc[aptas] = scores, pvalues

    alpha = 0.05
    r = pd.DataFrame({
        'Variable': candidatas, 'Score_F_ANOVA': f.to_numpy(),
        'P_Value': p.to_numpy(), 'N_no_nulos': n_validos.to_numpy(),
        'N_distintos': n_distintos.to_numpy(),
    })
    r['Etapa'] = etapa
    r['Transformacion_ANOVA'] = 'lag1_calendario'
    r['N_train'] = len(train_fold)
    r['Positivos_train'] = int(y.sum())
    r['Fecha_max_train'] = str(train_fold['fecha'].max().date())
    r['Alpha'] = alpha
    r['Protegida'] = r['Variable'].isin(protegidas)
    r['Estado_ANOVA'] = np.select(
        [r['N_no_nulos'].eq(0), r['N_distintos'].le(1),
         ~np.isfinite(r['P_Value']), r['P_Value'].le(alpha)],
        ['SIN_DATOS', 'CONSTANTE', 'NO_EVALUABLE', 'PASA'],
        default='NO_PASA')
    r['Supera_filtro_mixto'] = r['Estado_ANOVA'].eq('PASA') | r['Protegida']
    r['Decision'] = 'ELIMINADA'
    r['Motivo'] = 'DESCARTE_' + r['Estado_ANOVA']
    r.loc[r['Estado_ANOVA'].eq('PASA'), 'Motivo'] = 'FUERA_ALCANCE_MODELO_FIJO'
    conservar = r['Supera_filtro_mixto'] & r['Protegida']
    r.loc[conservar, 'Decision'] = 'CONSERVADA'
    r.loc[conservar, 'Motivo'] = 'CRITERIO_EXPERTO_PROTEGIDA'
    r.loc[conservar & r['Estado_ANOVA'].eq('PASA'), 'Motivo'] = 'ANOVA_Y_CRITERIO_EXPERTO'
    seleccion = r.loc[r['Decision'].eq('CONSERVADA'), 'Variable'].tolist()
    if seleccion != list(protegidas):
        raise RuntimeError(f'La selección alteró el contrato de ocho fuentes: {etapa}')
    LOG.info('ANOVA mixto %s: %d fuentes evaluadas, %d conservadas, %d descartadas por filtro, %d por alcance.',
             etapa, len(r), len(seleccion), int((~r['Supera_filtro_mixto']).sum()),
             int(r['Motivo'].eq('FUERA_ALCANCE_MODELO_FIJO').sum()))
    LOG.info('Fuentes seleccionadas %s: %s', etapa, seleccion)
    return seleccion, r


def guardar_seleccion_anova(reportes, seleccion_final, salida):
    """Exportar trazabilidad y lista de fuentes que efectivamente consume el modelo."""
    por_fold = reportes[:-1]
    pd.concat(por_fold, ignore_index=True).to_csv(
        salida / 'reporte_anova_por_fold.csv', index=False)
    reportes[-1].to_csv(salida / 'reporte_anova_train_final.csv', index=False)
    resumen = []
    for r in reportes:
        resumen.append({
            'etapa': r['Etapa'].iloc[0],
            'evaluadas': len(r),
            'conservadas': int(r['Decision'].eq('CONSERVADA').sum()),
            'descartadas_por_filtro': int((~r['Supera_filtro_mixto']).sum()),
            'descartadas_por_alcance': int(r['Motivo'].eq('FUERA_ALCANCE_MODELO_FIJO').sum()),
            'conservadas_por_excepcion_experta': int(r['Motivo'].eq('CRITERIO_EXPERTO_PROTEGIDA').sum()),
            'seleccionadas': r.loc[r['Decision'].eq('CONSERVADA'), 'Variable'].tolist()
        })
    (salida / 'variables_seleccionadas_anova.json').write_text(
        json.dumps({'fuentes_climaticas': seleccion_final, 'etapas': resumen},
                   ensure_ascii=False, indent=2), encoding='utf-8')


def construir_predictores(datos, fuentes_seleccionadas):
    """Ingeniería original de main, alimentada por la salida del selector."""
    train = datos.copy()
    clim = list(fuentes_seleccionadas)
    if not clim or len(set(clim)) != len(clim) or any(c not in train for c in clim):
        raise ValueError('Salida de selección ANOVA inválida')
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
    derivadas['mes_seno'] = np.sin(2*np.pi*full.index.get_level_values('fecha').month/12)
    derivadas['mes_coseno'] = np.cos(2*np.pi*full.index.get_level_values('fecha').month/12)
    historico = pd.DataFrame(derivadas, index=full.index).reset_index()
    features = [f'{c}_lag{lag}' for c in clim for lag in (1, 2, 3)]
    features += [f'{c}_mean3' for c in clim]
    features += ['mes_seno', 'mes_coseno']
    train = train.merge(historico[['comuna', 'fecha'] + features],
                        on=['comuna', 'fecha'], how='left', sort=False, validate='one_to_one')
    categorias = ['comuna']
    LOG.info('Ingeniería experimental: %d variables numéricas + comuna; lag1/2/3, media3 previa y estacionalidad.', len(features))

    return train, features, categorias


def crear_pipeline(nombre,nums,cats,cfg,parametros=None):
    # AQUÍ ESTÁ EL CAMBIO: Se usa RobustScaler en lugar de StandardScaler para manejar los outliers
    pnum=Pipeline([('imputar',SimpleImputer(strategy='median',add_indicator=False,keep_empty_features=True)),
                   ('escalar',RobustScaler())])
    
    pasos=[('num',pnum,nums)]
    if cats:
        pcat=OneHotEncoder(handle_unknown='ignore', sparse_output=False)
        pasos.append(('cat',pcat,cats))
        
    transformar=ColumnTransformer(pasos,remainder='drop',sparse_threshold=0)
    
    if nombre=='baseline': clas=DummyClassifier(strategy='prior')
    elif nombre=='logistica': clas=LogisticRegression(class_weight='balanced',max_iter=2000,random_state=cfg['semilla'])
    elif nombre=='random_forest': clas=RandomForestClassifier(class_weight='balanced_subsample',random_state=cfg['semilla'],n_jobs=1)
    elif nombre=='xgboost':
        from xgboost import XGBClassifier
        clas=XGBClassifier(random_state=cfg['semilla'],eval_metric='logloss',n_jobs=1,
                           tree_method='hist',scale_pos_weight=cfg.get('xgb_peso_positivo',30))
    else: raise ValueError(nombre)
    
    etapas=[('preprocesar',transformar)]
    # Las columnas ya provienen del selector mixto ANOVA por fold.
    etapas.append(('modelo',clas))
    
    pipe=Pipeline(etapas)
    if parametros: pipe.set_params(**parametros)
    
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

def medir(y,p,umbral):
    pred=(p>=umbral).astype(int)
    return {'pr_auc':float(average_precision_score(y,p)),
            'roc_auc':float(roc_auc_score(y,p)) if len(np.unique(y))==2 else np.nan,
            'precision':float(precision_score(y,pred,zero_division=0)),
            'recall':float(recall_score(y,pred,zero_division=0)),
            'f1':float(f1_score(y,pred,zero_division=0)),
            'brier':float(brier_score_loss(y,p)),
            'balanced_accuracy':float(balanced_accuracy_score(y,pred)),
            'tp':int(((y==1)&(pred==1)).sum()),'fp':int(((y==0)&(pred==1)).sum()),
            'fn':int(((y==1)&(pred==0)).sum()),'tn':int(((y==0)&(pred==0)).sum())}

def graficos(salida,train,info,tabla_metricas,ganador):
    fig,ax=plt.subplots(figsize=(9,4))
    años=list(info['target_por_ano']);cant=list(info['target_por_ano'].values())
    ax.bar(años,cant);ax.set_title('Casos positivos por año — universo descriptivo');ax.set_ylabel('Positivos')
    fig.tight_layout();fig.savefig(salida/'01_positivos_por_ano.png',dpi=150);plt.close(fig)
    
    orden=tabla_metricas.sort_values('pr_auc',ascending=False)
    fig,ax=plt.subplots(figsize=(9,4))
    ax.barh(orden['modelo'],orden['pr_auc']);ax.set_title('PR-AUC media por modelo — solo validación temporal (TRAIN)')
    ax.set_xlabel('Average precision (PR-AUC)');fig.tight_layout();fig.savefig(salida/'02_pr_auc_cv.png',dpi=150);plt.close(fig)
    
    fig,ax=plt.subplots(figsize=(9,4))
    x=np.arange(len(orden));ax.bar(x-.2,orden['recall'],.4,label='Recall');ax.bar(x+.2,orden['precision'],.4,label='Precision')
    ax.set_xticks(x,orden['modelo'],rotation=12);ax.set_ylim(0,1);ax.legend();ax.set_title('Métricas CV a umbral fijo')
    fig.tight_layout();fig.savefig(salida/'03_recall_precision_cv.png',dpi=150);plt.close(fig)

def seleccionar_y_reportar_features(train, features, objetivo, salida):
    from sklearn.impute import SimpleImputer
    from sklearn.preprocessing import RobustScaler
    from sklearn.feature_selection import f_classif
    from sklearn.ensemble import RandomForestClassifier
    import pandas as pd
    
    LOG.info("="*60)
    LOG.info("REPORTE DESCRIPTIVO POST-CV (ANOVA + RF; SIN ELIMINACIÓN)")
    LOG.info("="*60)
    
    # 1. Preparar datos temporales para el análisis (Imputar y Escalar)
    X = train[features].copy()
    y = train[objetivo]
    
    X_imputado = SimpleImputer(strategy='median',keep_empty_features=True).fit_transform(X)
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
    
    # 5. CRITERIO DE ELIMINACIÓN: 
    # Se elimina si el P-Value > 0.05 (sin significancia estadística) 
    # Y ADEMÁS su importancia en el Random Forest es menor a 0.005 (prácticamente nula)
    # Informe descriptivo post-CV; no altera los predictores del modelo.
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
    LOG.info("="*60)
    
    return conservadas['Variable'].tolist()

def graficos_resultados_negocio(salida, df_resultados):
    """
    Genera gráficos intuitivos basados en las métricas de la matriz de confusión
    y los objetivos de negocio (priorizando la detección de incendios reales).
    """
    # Filtrar el baseline (no aporta valor visual) y ordenar por Recall (Detección)
    df_plot = df_resultados[df_resultados['modelo'] != 'baseline'].copy()
    df_plot.sort_values('recall', ascending=True, inplace=True) # Ascendente para que el mejor quede arriba en barh
    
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
            ax.text(tp/2, i, f'{tp}%', va='center', ha='center', color='white', fontweight='bold')
        if fn > 0:
            ax.text(tp + fn/2, i, f'{fn}%', va='center', ha='center', color='white', fontweight='bold')
            
    fig.tight_layout()
    fig.savefig(salida / '04_tp_vs_fn_porcentaje.png', dpi=150)
    plt.close(fig)

    # ---------------------------------------------------------
    # GRÁFICO 2: COMPARACIÓN DE MÉTRICAS CLAVE
    # ---------------------------------------------------------
    df_plot.sort_values('recall', ascending=False, inplace=True) # Descendente para gráfico vertical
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

def main(argv=None):
    ap=argparse.ArgumentParser();ap.add_argument('--config',default=str(Path(__file__).resolve().parent / 'configuracion.json'));args=ap.parse_args(argv)
    cfg=leer_config(args.config);salida=resolver(cfg,cfg['salida']);configurar_logger(salida)
    LOG.info('Inicio pipeline AFG1: ANOVA mixto por fold; TEST aislado.')
    # Separar TEST antes de calcular cualquier estadístico de selección.
    train_raw, info = cargar_preparar(cfg, salida)
    objetivo = cfg['objetivo']
    LOG.info('Set de entrenamiento activo: TRAIN=%d (+%d positivos)',
             info['filas_train'], info['positivos_train'])

    folds = generar_folds(train_raw, cfg)
    datos_por_fold = {}
    reportes_anova = []
    for fold_id, tr, va in folds:
        fuentes, reporte = seleccionar_fuentes_anova(
            train_raw.iloc[tr], objetivo, f'fold_{fold_id}')
        reportes_anova.append(reporte)
        # Conservar el orden de filas de main dentro de cada partición.
        # Los rezagos se construyen con la historia disponible hasta el fin
        # de validación, sin usar valores contemporáneos ni futuros.
        datos = train_raw.iloc[np.concatenate([tr, va])]
        fold_data, ns, cs = construir_predictores(datos, fuentes)
        datos_por_fold[fold_id] = (fold_data.iloc[:len(tr)],
                                  fold_data.iloc[len(tr):], ns, cs)
    pd.concat(reportes_anova, ignore_index=True).to_csv(
        salida / 'reporte_anova_por_fold.csv', index=False)

    # 4. Configurar Grillas de Hiperparámetros
    modelos = cfg['modelos']
    grids = {
        'baseline':[{}],
        'logistica':[{'modelo__C':0.1}],
        'random_forest':list(ParameterGrid({'modelo__n_estimators':cfg['grid_rf_arboles'],
                                            'modelo__max_depth':cfg['grid_rf_profundidad'],
                                            'modelo__min_samples_leaf':cfg['grid_rf_hojas']})),
        'xgboost':list(ParameterGrid({'modelo__n_estimators':cfg['grid_xgb_arboles'],
                                      'modelo__max_depth':cfg['grid_xgb_profundidad'],
                                      'modelo__learning_rate':cfg['grid_xgb_aprendizaje']}))}
    
    resultados=[]; detalles=[]; parametros_elegidos={}
    
    # 5. Entrenamiento y Validación Cruzada (evaluando solo las variables seleccionadas)
    for nombre in modelos:
        mejor=-float('inf'); seleccion=None; registros=None
        for parametros in grids[nombre]:
            metrics=[]
            for año,tr,va in folds:
                train_fold, val_fold, ns, cs = datos_por_fold[año]
                features_fold = ns + cs
                p = crear_pipeline(nombre, ns, cs, cfg, parametros)
                p.fit(train_fold[features_fold], train_fold[objetivo])
                estimado = p.predict_proba(val_fold[features_fold])[:,1]
                
                fila = {'modelo':nombre, 'fold_validacion':int(año), 'parametros':json.dumps(parametros,ensure_ascii=False),
                        'n_validacion':len(va), 'positivos_validacion':int(val_fold[objetivo].sum())}
                fila.update(medir(val_fold[objetivo].to_numpy(), estimado, cfg['umbral']))
                metrics.append(fila)
                
            valor = float(np.mean([x['pr_auc'] for x in metrics]))
            if valor > mejor:
                mejor = valor; seleccion = parametros; registros = metrics
                
        if registros is None: raise RuntimeError('Sin métricas para '+nombre)
        parametros_elegidos[nombre] = seleccion
        detalles.extend(registros)
        
        fila = {'modelo':nombre, 'folds':len(registros), 'mejores_parametros':json.dumps(seleccion,ensure_ascii=False)}
        for clave in ['pr_auc','roc_auc','precision','recall','f1','brier','balanced_accuracy']:
            fila[clave] = float(np.mean([x[clave] for x in registros]))

        # =====================================================================
        # CÁLCULO DE TP, FP, FN, TN Y PORCENTAJES (NUEVO)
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
        
        # Almacenar en el diccionario de la fila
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
    # 6. GENERACIÓN, IMPRESIÓN Y EXPORTACIÓN DE LAS TABLAS (NUEVO)
    # =====================================================================
    df_resultados = pd.DataFrame(resultados)
    
    # Tabla 1: Matriz de Confusión y Porcentajes
    columnas_cm = ['modelo', 'Total_TP', 'Pct_TP (%)', 'Total_FN', 'Pct_FN (%)', 'Total_FP', 'Pct_FP (%)', 'Total_TN', 'Pct_TN (%)']
    tabla_cm = df_resultados[columnas_cm]
    
    # Tabla 2: Métricas (se mantiene el orden original por pr_auc)
    columnas_metricas = ['modelo', 'pr_auc', 'recall', 'precision', 'f1', 'brier', 'balanced_accuracy', 'roc_auc']
    tabla_metricas = df_resultados[columnas_metricas].sort_values(['pr_auc','brier'], ascending=[False,True])
    
    # Imprimir tablas en consola
    LOG.info("\n" + "="*80)
    LOG.info("TABLA 1: RESULTADOS MATRIZ DE CONFUSIÓN POR MODELO")
    LOG.info("="*80)
    LOG.info('\n%s', tabla_cm.to_string(index=False))
    
    LOG.info("\n" + "="*80)
    LOG.info("TABLA 2: MÉTRICAS GLOBALES POR MODELO (Ordenado por PR-AUC)")
    LOG.info("="*80)
    LOG.info('\n%s', tabla_metricas.to_string(index=False))
    LOG.info("="*80 + "\n")
    
# Exportar resultados (incluyendo el detalle completo)
    tabla_cm.to_csv(salida/'tabla_matriz_confusion.csv', index=False)
    tabla_metricas.to_csv(salida/'tabla_metricas_modelos.csv', index=False)
    pd.DataFrame(detalles).to_csv(salida/'metricas_por_fold.csv', index=False)
    df_resultados.to_csv(salida/'comparacion_modelos_cv_completa.csv', index=False)
    
    # =====================================================================
    # NUEVO: GENERAR GRÁFICOS VISUALES PARA EL NEGOCIO
    # =====================================================================
    graficos_resultados_negocio(salida, df_resultados)
    
    # 7. SELECCIÓN DE GANADOR (Se mantiene lógica original)
    candidatos = tabla_metricas[tabla_metricas.modelo != 'baseline']
    ganador = str(candidatos.iloc[0]['modelo'])
    LOG.info('Ganador por PR-AUC CV (no baseline): %s', ganador)
    
    # Reajustar el selector sobre TRAIN completo solo después de la CV.
    fuentes_final, reporte_final = seleccionar_fuentes_anova(train_raw, objetivo, 'train_final')
    guardar_seleccion_anova(reportes_anova + [reporte_final], fuentes_final, salida)
    train, nums, cats = construir_predictores(train_raw, fuentes_final)
    features = nums + cats
    info['variables_numericas_activas'] = len(nums)
    info['columnas_descartadas_total'] = int(reporte_final['Decision'].eq('ELIMINADA').sum())
    info['fuentes_climaticas_seleccionadas'] = fuentes_final
    (salida/'diagnostico_datos.json').write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding='utf-8')
    reglas = {
        'columnas_100_nulos': reporte_final.loc[
            reporte_final['Estado_ANOVA'].eq('SIN_DATOS') & ~reporte_final['Protegida'], 'Variable'].tolist(),
        'columnas_sin_varianza': reporte_final.loc[
            reporte_final['Estado_ANOVA'].eq('CONSTANTE') & ~reporte_final['Protegida'], 'Variable'].tolist(),
        'modo': 'anova_lag1_mixto_por_fold'
    }
    (salida/'reglas_limpieza_features.json').write_text(json.dumps(reglas, ensure_ascii=False, indent=2), encoding='utf-8')

    # Reporte heredado de relevancia de las derivadas: exclusivamente descriptivo.
    seleccionar_y_reportar_features(train, nums, objetivo, salida)

    # Entrenar modelo final con los predictores devueltos por el selector.
    pipe = crear_pipeline(ganador, nums, cats, cfg, parametros_elegidos[ganador])
    pipe.fit(train[features], train[objetivo])
    
    import joblib
    joblib.dump(pipe, salida/'modelo_ganador_train.joblib')
    graficos(salida, train, info, tabla_metricas, ganador)
    
    LOG.info('Pipeline concluido. Modelo final entrenado y CV finalizada. TEST conservado para el futuro.')

if __name__=='__main__': main()