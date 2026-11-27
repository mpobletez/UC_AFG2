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

    # =========================================================================
    # 2. VALIDACIÓN Y CORRECCIÓN DE TIPOS (SOLO EN TRAIN)
    # =========================================================================
    LOG.info("Iniciando auditoría y limpieza dinámica sobre TRAIN... Columnas iniciales: %d", len(train.columns))
    cols_excluir = ['año', 'mes', 'comuna', 'fecha', 'region', cfg['objetivo']]
    cols_texto = train.select_dtypes(include=['object']).columns.tolist()
    
    columnas_corregidas = 0
    for col in cols_texto:
        if col not in cols_excluir:
            train[col] = train[col].astype(str).str.replace(',', '.', regex=False).str.strip()
            train[col] = pd.to_numeric(train[col], errors='coerce')
            columnas_corregidas += 1
            
    LOG.info(f"Se corrigieron tipos de datos de {columnas_corregidas} variables a numérico.")

    # =========================================================================
    # 3. ELIMINACIÓN DE 100% NULOS Y VARIANZA CERO
    # =========================================================================
    # Nulos
    nulos_por_col = train.isnull().mean()
    cols_100_nulos = nulos_por_col[nulos_por_col == 1.0].index.tolist()
    train = train.drop(columns=cols_100_nulos)
    LOG.info("Limpieza: %d columnas eliminadas por 100%% de nulos.", len(cols_100_nulos))
    
    # Varianza cero (constantes)
    unicos = train.nunique(dropna=False)
    cols_constantes = unicos[unicos <= 1].index.tolist()
    cols_borrar_constantes = [c for c in cols_constantes if c not in cols_excluir]
    train = train.drop(columns=cols_borrar_constantes)
    LOG.info("Limpieza: %d columnas eliminadas por varianza cero.", len(cols_borrar_constantes))
    LOG.info("Limpieza finalizada. Columnas totales al finalizar la limpieza: %d", len(train.columns))
    
    # Guardar estas reglas para aplicarlas al Test en el futuro
    diccionario_limpieza = {
        'columnas_100_nulos': cols_100_nulos,
        'columnas_sin_varianza': cols_borrar_constantes
    }
    (salida/'reglas_limpieza_features.json').write_text(json.dumps(diccionario_limpieza, ensure_ascii=False, indent=2), encoding='utf-8')

    # =========================================================================
    # 4. INGENIERÍA DE CARACTERÍSTICAS (Rezagos dinámicos)
    # =========================================================================
    # Tomamos todas las variables numéricas que sobrevivieron a la limpieza
    features_base = [c for c in train.columns if c not in cols_excluir and pd.api.types.is_numeric_dtype(train[c])]
    
    temporal = train.groupby('comuna')['fecha'].shift(1)
    adyacente = (train['fecha'].dt.to_period('M') - temporal.dt.to_period('M')).apply(lambda x: x.n if pd.notna(x) else -1).eq(1)
    
    features = []
    for c in features_base:
        nombre = c + '_lag1'
        train[nombre] = train[c].groupby(train['comuna']).shift(1).where(adyacente)
        features.append(nombre)
        
    if cfg.get('incluir_estacionalidad', True):
        train['mes_seno'] = np.sin(2 * np.pi * train.mes / 12)
        train['mes_coseno'] = np.cos(2 * np.pi * train.mes / 12)
        features += ['mes_seno', 'mes_coseno']
        
    categorias = ['comuna'] if cfg.get('incluir_comuna', False) else []
    
    info = {
            'particion': particion_info, 
            'filas_train': len(train), 
            'positivos_train': int(train[cfg['objetivo']].sum()),
            'variables_numericas_activas': len(features), 
            'columnas_descartadas_total': len(cols_100_nulos) + len(cols_borrar_constantes),
            'target_por_ano': {str(k): int(v) for k, v in df.groupby('año')[cfg['objetivo']].sum().items()}
        }

    (salida/'diagnostico_datos.json').write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding='utf-8')

    return train, features, categorias, info

def crear_pipeline(nombre,nums,cats,cfg,parametros=None):
    # AQUÍ ESTÁ EL CAMBIO: Se usa RobustScaler en lugar de StandardScaler para manejar los outliers
    pnum=Pipeline([('imputar',SimpleImputer(strategy=cfg['imputacion_numerica'],add_indicator=True,keep_empty_features=True)),
                   ('escalar',RobustScaler())])
    
    pasos=[('num',pnum,nums)]
    if cats:
        pcat=Pipeline([('imputar',SimpleImputer(strategy='most_frequent')),
                        ('codificar',OneHotEncoder(handle_unknown='ignore'))])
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
    if cfg.get('seleccion_k',0)>0 and nombre!='baseline':
        etapas.append(('seleccionar',SelectKBest(score_func=f_classif,k=cfg['seleccion_k'])))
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
    LOG.info("INICIANDO COMITÉ DE SELECCIÓN DE VARIABLES (FILTRO + EMBEBIDO)")
    LOG.info("="*60)
    
    # 1. Preparar datos temporales para el análisis (Imputar y Escalar)
    X = train[features].copy()
    y = train[objetivo]
    
    X_imputado = SimpleImputer(strategy='median').fit_transform(X)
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
    df_metricas['Decision'] = df_metricas.apply(
        lambda row: 'ELIMINADA' if (row['P_Value'] > 0.05 and row['Importancia_RF'] < 0.005) else 'CONSERVADA',
        axis=1
    )
    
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
    plt.show()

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
    plt.show()

def main(argv=None):
    ap=argparse.ArgumentParser();ap.add_argument('--config',default=str(Path(__file__).resolve().parent / 'configuracion.json'));args=ap.parse_args(argv)
    cfg=leer_config(args.config);salida=resolver(cfg,cfg['salida']);configurar_logger(salida)
    LOG.info('Inicio pipeline AFG1; TEST ha sido abstraído y guardado para pruebas futuras.')
    
    # 1. Cargar y preparar datos (Train aislado y variables iniciales)
    train, nums, cats, info = cargar_preparar(cfg,salida)
    LOG.info('Set de entrenamiento activo: TRAIN=%d (+%d positivos)',info['filas_train'],info['positivos_train'])
    
    # 2. Selección Inteligente de Variables (Comité Filtro + Embebido)
    features_numericas_limpias = seleccionar_y_reportar_features(train, nums, cfg['objetivo'], salida)
    
    # Actualizamos las listas de variables: solo las que pasaron el filtro irán al modelo
    nums = features_numericas_limpias
    features = nums + cats
    objetivo = cfg['objetivo']
    
    # 3. Generar Folds para validación cruzada temporal
    folds = generar_folds(train,cfg)
    
    # 4. Configurar Grillas de Hiperparámetros
    modelos = cfg['modelos']
    grids = {
        'baseline':[{}],
        'logistica':[{'modelo__C':v} for v in cfg['grid_logistica_C']],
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
                p = crear_pipeline(nombre, nums, cats, cfg, parametros)
                p.fit(train.iloc[tr][features], train.iloc[tr][objetivo])
                estimado = p.predict_proba(train.iloc[va][features])[:,1]
                
                fila = {'modelo':nombre, 'fold_validacion':int(año), 'parametros':json.dumps(parametros,ensure_ascii=False),
                        'n_validacion':len(va), 'positivos_validacion':int(train.iloc[va][objetivo].sum())}
                fila.update(medir(train.iloc[va][objetivo].to_numpy(), estimado, cfg['umbral']))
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
    print(tabla_cm.to_string(index=False))
    
    LOG.info("\n" + "="*80)
    LOG.info("TABLA 2: MÉTRICAS GLOBALES POR MODELO (Ordenado por PR-AUC)")
    LOG.info("="*80)
    print(tabla_metricas.to_string(index=False))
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
    
    # Entrenar modelo final ganador con toda la data de TRAIN y variables limpias
    pipe = crear_pipeline(ganador, nums, cats, cfg, parametros_elegidos[ganador])
    pipe.fit(train[features], train[objetivo])
    
    import joblib
    joblib.dump(pipe, salida/'modelo_ganador_train.joblib')
    graficos(salida, train, info, tabla_metricas, ganador)
    
    LOG.info('Pipeline concluido. Modelo final entrenado y CV finalizada. TEST conservado para el futuro.')

if __name__=='__main__': main()