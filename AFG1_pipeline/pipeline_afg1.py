#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""AFG: pipeline prospectivo reproducible, cronológico, sin fuga del test.
Uso: python pipeline_afg.py --config configuracion.json
Lee directamente el libro Excel original desde la hoja configurable, sin CSV intermedio.
"""
from __future__ import annotations
import argparse, json, logging, warnings
from pathlib import Path
import sys
import subprocess


# --- INICIO INSTALACIÓN AUTOMÁTICA DE LIBRERÍAS ---
def verificar_e_instalar_librerias():
    """Verifica si las librerías requeridas están instaladas; si no, las instala usando pip."""
    # Diccionario con el formato: {'nombre_del_paquete_pip': 'nombre_de_importacion'}
    librerias_requeridas = {
        'numpy': 'numpy',
        'pandas': 'pandas',
        'matplotlib': 'matplotlib',
        'scikit-learn': 'sklearn',
        'xgboost': 'xgboost',
        'openpyxl': 'openpyxl'  # Sugerido ya que mencionas leer Excel directamente
    }

    for paquete, modulo in librerias_requeridas.items():
        try:
            __import__(modulo)
        except ImportError:
            print(f"Librería '{modulo}' no encontrada. Instalando '{paquete}'...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", paquete])
            print(f"'{paquete}' instalado correctamente.")


# Ejecutar la verificación antes de los imports de terceros
verificar_e_instalar_librerias()
# --- FIN INSTALACIÓN AUTOMÁTICA DE LIBRERÍAS ---

import numpy as np
import pandas as pd
import matplotlib

matplotlib.use('Agg')
import matplotlib.pyplot as plt
from sklearn.pipeline import Pipeline
from sklearn.compose import ColumnTransformer
from sklearn.preprocessing import OneHotEncoder, StandardScaler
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
    """Corte por mes completo que aproxima porcentajes de FILAS sin mezclar fechas.

    Configuración: particion.train_pct + particion.test_pct = 100.
    No mezcla comunas del mismo mes entre conjuntos; no garantiza porcentajes exactos.
    """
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

    # Todas las comunas con el mismo mes calendario quedan en el mismo conjunto.
    conteo_mensual = df.groupby('fecha').size().sort_index()
    if len(conteo_mensual) < 2:
        raise ValueError('Se necesitan al menos dos meses distintos para separar train/test')
    acumulados = conteo_mensual.cumsum().to_numpy()[:-1]
    posiciones = np.arange(len(acumulados))
    objetivo_n = len(df) * train_pct / 100.0
    # Ante empate, preferir más historia de entrenamiento.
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
    # Evita blancos accidentales en cabeceras, manteniendo los nombres existentes.
    df.columns = df.columns.astype(str).str.strip()
    LOG.info("Excel leído: %s | hoja: %s | %s registros | %s columnas",
             ruta, cfg['hoja_excel'], len(df), len(df.columns))
    faltan=[c for c in ['año','mes','comuna',cfg['objetivo']]+cfg['variables_climaticas'] if c not in df]
    if faltan: raise ValueError('Columnas requeridas ausentes: '+str(faltan))
    df['año']=pd.to_numeric(df['año'],errors='coerce')
    df['mes']=pd.to_numeric(df['mes'],errors='coerce')
    if df[['año','mes','comuna']].isna().any().any(): raise ValueError('Llave temporal/comuna incompleta')
    if not df['mes'].between(1,12).all(): raise ValueError('Mes fuera de 1..12')
    if df.duplicated(['año','mes','comuna']).any(): raise ValueError('Duplicados comuna-mes detectados')
    df['fecha']=pd.to_datetime(dict(year=df.año.astype(int),month=df.mes.astype(int),day=1))
    # Decidir antes del experimento qué es positivo; no convertir targets sin información en cero.
    obj=pd.to_numeric(df[cfg['objetivo']].replace({'TRUE':1,'FALSE':0,True:1,False:0}),errors='coerce')
    if obj.isna().any(): raise ValueError(f'Target nulo/no binario: {obj.isna().sum()} casos; auditar antes de modelar')
    if not obj.isin([0,1]).all(): raise ValueError('Target diferente de 0/1')
    df[cfg['objetivo']]=obj.astype(int)
    df=df.sort_values(['comuna','fecha']).reset_index(drop=True)
    # Variables climáticas retrasadas. Un shift(1) sin revisar continuidad puede usar un mes equivocado.
    temporal=df.groupby('comuna')['fecha'].shift(1)
    adyacente=(df['fecha'].dt.to_period('M')-temporal.dt.to_period('M')).apply(lambda x: x.n if pd.notna(x) else -1).eq(1)
    features=[]
    for c in cfg['variables_climaticas']:
        num=pd.to_numeric(df[c],errors='coerce')
        nombre=c+'_lag1'
        df[nombre]=num.groupby(df['comuna']).shift(1).where(adyacente)
        features.append(nombre)
    if cfg.get('incluir_estacionalidad',True):
        df['mes_seno']=np.sin(2*np.pi*df.mes/12)
        df['mes_coseno']=np.cos(2*np.pi*df.mes/12)
        features+=['mes_seno','mes_coseno']
    categorias=[]
    if cfg.get('incluir_comuna',False): categorias=['comuna']
    # Evitar automáticamente cantidad_incendios y ocurrencia_incendio como predictores (fuga directa).
    if len(df)<100: raise ValueError('Menos de 100 filas, verificar archivo')
    train, test, particion_info = separar_por_porcentaje_temporal(df, cfg)
    LOG.info('Partición solicitada TRAIN %.2f%% / TEST %.2f%%; real TRAIN %.2f%% / TEST %.2f%%; corte %s',
             particion_info['train_pct_configurado'], particion_info['test_pct_configurado'],
             particion_info['train_pct_real'], particion_info['test_pct_real'], particion_info['fecha_corte_test'])
    if train[cfg['objetivo']].nunique()!=2: raise ValueError('Train solo tiene una clase')
    info={'particion':particion_info,'filas_total':len(df),'filas_train':len(train),'filas_test':len(test),
          'positivos_total':int(df[cfg['objetivo']].sum()),'positivos_train':int(train[cfg['objetivo']].sum()),
          'positivos_test':int(test[cfg['objetivo']].sum()),
          'fecha_train_max':str(train.fecha.max().date()),'fecha_test_min':str(test.fecha.min().date()),
          'variables_numericas':features,'variables_categoricas':categorias,
          'meses_esperados_por_comuna':int((df.fecha.max().to_period('M')-df.fecha.min().to_period('M')).n+1),
          'comunas':int(df.comuna.nunique()),
          'faltantes_por_feature_train':train[features].isna().sum().astype(int).to_dict(),
          'target_por_ano':{str(k):int(v) for k,v in df.groupby('año')[cfg['objetivo']].sum().items()}}
    (salida/'diagnostico_datos.json').write_text(json.dumps(info,ensure_ascii=False,indent=2),encoding='utf-8')
    df.groupby('año').agg(filas=('comuna','size'),positivos=(cfg['objetivo'],'sum')).to_csv(salida/'distribucion_anual.csv')
    return train,test,features,categorias,info

def crear_pipeline(nombre,nums,cats,cfg,parametros=None):
    pnum=Pipeline([('imputar',SimpleImputer(strategy=cfg['imputacion_numerica'],add_indicator=True,keep_empty_features=True)),
                   ('escalar',StandardScaler())])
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
    """CV expanding sobre TRAIN únicamente, por meses completos (sin años prefijados).

    Validación: n_splits bloques consecutivos de meses. Primer bloque train
    contiene al menos inicial_train_pct de los meses disponibles. Los meses
    restantes se reparten en bloques contiguos; no se mezclan comunas de un mes.
    Si algún fold no tiene ambas clases, se informa explícitamente y se omite.
    """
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

def graficos(salida,train,test,info,tabla,ganador,resultado_test):
    fig,ax=plt.subplots(figsize=(9,4))
    años=list(info['target_por_ano']);cant=list(info['target_por_ano'].values())
    ax.bar(años,cant);ax.set_title('Casos positivos por año — universo descriptivo');ax.set_ylabel('Positivos')
    fig.tight_layout();fig.savefig(salida/'01_positivos_por_ano.png',dpi=150);plt.close(fig)
    orden=tabla.sort_values('pr_auc',ascending=False)
    fig,ax=plt.subplots(figsize=(9,4))
    ax.barh(orden['modelo'],orden['pr_auc']);ax.set_title('PR-AUC media por modelo — solo validación temporal')
    ax.set_xlabel('Average precision (PR-AUC)');fig.tight_layout();fig.savefig(salida/'02_pr_auc_cv.png',dpi=150);plt.close(fig)
    fig,ax=plt.subplots(figsize=(9,4))
    x=np.arange(len(orden));ax.bar(x-.2,orden['recall'],.4,label='Recall');ax.bar(x+.2,orden['precision'],.4,label='Precision')
    ax.set_xticks(x,orden['modelo'],rotation=12);ax.set_ylim(0,1);ax.legend();ax.set_title('Métricas CV a umbral fijo')
    fig.tight_layout();fig.savefig(salida/'03_recall_precision_cv.png',dpi=150);plt.close(fig)
    if resultado_test:
        fig,ax=plt.subplots(figsize=(4.8,4));m=np.array([[resultado_test['tn'],resultado_test['fp']],[resultado_test['fn'],resultado_test['tp']]])
        ax.imshow(m,cmap='Blues');ax.set_xticks([0,1],['Pred. 0','Pred. 1']);ax.set_yticks([0,1],['Real 0','Real 1'])
        for (i,j),v in np.ndenumerate(m): ax.text(j,i,str(v),ha='center',va='center',color='black')
        ax.set_title('Test final — '+ganador);fig.tight_layout();fig.savefig(salida/'04_confusion_test_ganador.png',dpi=150);plt.close(fig)

def main():
    ap=argparse.ArgumentParser();ap.add_argument('--config',default='configuracion.json');args=ap.parse_args()
    cfg=leer_config(args.config);salida=resolver(cfg,cfg['salida']);configurar_logger(salida)
    LOG.info('Inicio pipeline AFG1; test reservado hasta modelo elegido')
    train,test,nums,cats,info=cargar_preparar(cfg,salida)
    LOG.info('TRAIN=%d (+%d), TEST=%d (+%d)',info['filas_train'],info['positivos_train'],info['filas_test'],info['positivos_test'])
    if info['positivos_test']<5: LOG.warning('TEST TIENE SOLO %d POSITIVOS: métricas muy inestables',info['positivos_test'])
    features=nums+cats; objetivo=cfg['objetivo'];folds=generar_folds(train,cfg)
    modelos=cfg['modelos']; grids={
        'baseline':[{}],
        'logistica':[{'modelo__C':v} for v in cfg['grid_logistica_C']],
        'random_forest':list(ParameterGrid({'modelo__n_estimators':cfg['grid_rf_arboles'],
                                            'modelo__max_depth':cfg['grid_rf_profundidad'],
                                            'modelo__min_samples_leaf':cfg['grid_rf_hojas']})),
        'xgboost':list(ParameterGrid({'modelo__n_estimators':cfg['grid_xgb_arboles'],
                                      'modelo__max_depth':cfg['grid_xgb_profundidad'],
                                      'modelo__learning_rate':cfg['grid_xgb_aprendizaje']}))}
    resultados=[];detalles=[];parametros_elegidos={}
    for nombre in modelos:
        mejor=-float('inf');seleccion=None;registros=None
        for parametros in grids[nombre]:
            metrics=[]
            for año,tr,va in folds:
                p=crear_pipeline(nombre,nums,cats,cfg,parametros)
                p.fit(train.iloc[tr][features],train.iloc[tr][objetivo])
                estimado=p.predict_proba(train.iloc[va][features])[:,1]
                fila={'modelo':nombre,'fold_validacion':int(año),'parametros':json.dumps(parametros,ensure_ascii=False),
                      'n_validacion':len(va),'positivos_validacion':int(train.iloc[va][objetivo].sum())}
                fila.update(medir(train.iloc[va][objetivo].to_numpy(),estimado,cfg['umbral']))
                metrics.append(fila)
            valor=float(np.mean([x['pr_auc'] for x in metrics]))
            if valor>mejor:
                mejor=valor;seleccion=parametros;registros=metrics
        if registros is None: raise RuntimeError('Sin métricas para '+nombre)
        parametros_elegidos[nombre]=seleccion
        detalles.extend(registros)
        fila={'modelo':nombre,'folds':len(registros),'mejores_parametros':json.dumps(seleccion,ensure_ascii=False)}
        for clave in ['pr_auc','roc_auc','precision','recall','f1','brier','balanced_accuracy']:
            fila[clave]=float(np.mean([x[clave] for x in registros]))
        resultados.append(fila)
        LOG.info('%s | PR-AUC validacion %.4f | recall %.4f | precision %.4f',nombre,fila['pr_auc'],fila['recall'],fila['precision'])
    tabla=pd.DataFrame(resultados).sort_values(['pr_auc','brier'],ascending=[False,True])
    pd.DataFrame(detalles).to_csv(salida/'metricas_por_fold.csv',index=False)
    tabla.to_csv(salida/'comparacion_modelos_cv.csv',index=False)

    # La decisión completa se toma SOLAMENTE con TRAIN/CV, sin consultar el test.
    
    candidatos=tabla[tabla.modelo!='baseline']
    ganador=str(candidatos.iloc[0]['modelo'])
    LOG.info('Ganador por PR-AUC CV (no baseline): %s',ganador)
    pipe=crear_pipeline(ganador,nums,cats,cfg,parametros_elegidos[ganador])
    pipe.fit(train[features],train[objetivo])
    p=pipe.predict_proba(test[features])[:,1]
    score=medir(test[objetivo].to_numpy(),p,cfg['umbral'])
    resumen={'ganador':ganador,'criterio':'PR-AUC CV media, sin baseline','parametros':parametros_elegidos[ganador],
             'umbral_predefinido':cfg['umbral'],'test_final_una_vez':score,'diagnostico':info,
             'nota':'Solo el ganador se evalúa en test; los otros modelos se comparan sobre CV.'}
    (salida/'resumen_experimento.json').write_text(json.dumps(resumen,ensure_ascii=False,indent=2),encoding='utf-8')
    test[['año','mes','comuna','fecha',objetivo]].assign(probabilidad=p,prediccion=(p>=cfg['umbral']).astype(int)).to_csv(salida/'predicciones_test_ganador.csv',index=False)
    import joblib
    joblib.dump(pipe,salida/'modelo_ganador.joblib')
    graficos(salida,train,test,info,tabla,ganador,score)
    LOG.info('TEST FINAL ganador: %s',score)
    LOG.info('Resultados en %s',salida.resolve())

if __name__=='__main__': main()
