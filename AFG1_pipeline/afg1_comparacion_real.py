#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Comparacion exploratoria AFG1: train 70%, CV temporal expanding con 4 folds.
No evalua ni ajusta modelos usando el test futuro.
Uso: python afg1_comparacion_real.py --config configuracion.json
"""
import argparse, json, warnings
from pathlib import Path
import numpy as np
import pandas as pd
from sklearn.pipeline import Pipeline
from sklearn.compose import ColumnTransformer
from sklearn.preprocessing import OneHotEncoder, RobustScaler
from sklearn.impute import SimpleImputer
from sklearn.metrics import average_precision_score, roc_auc_score, precision_score, recall_score, brier_score_loss
from sklearn.ensemble import RandomForestClassifier, ExtraTreesClassifier
from sklearn.linear_model import LogisticRegression
from sklearn.dummy import DummyClassifier
from xgboost import XGBClassifier

parser = argparse.ArgumentParser()
parser.add_argument("--config", default="configuracion.json")
parser.add_argument("--excel", default=None)
parser.add_argument("--salida", default="resultados_experimentos")
args = parser.parse_args()
base = Path(args.config).resolve().parent
cfg = json.loads(Path(args.config).read_text(encoding="utf-8"))
excel = Path(args.excel) if args.excel else base / cfg["datos_excel"]
out = Path(args.salida)
out.mkdir(parents=True, exist_ok=True)
df = pd.read_excel(excel, sheet_name=cfg["hoja_excel"])
df["fecha"] = pd.to_datetime(dict(year=df["año"], month=df["mes"], day=1))
df["y"] = df[cfg["objetivo"]].astype(int)
df = df.sort_values(["comuna", "fecha"]).reset_index(drop=True)
assert not df.duplicated(["comuna", "fecha"]).any(), "Llaves duplicadas comuna-mes"
months = df.groupby("fecha").size().sort_index()
cum = months.cumsum().iloc[:-1]
target = len(df) * cfg["particion"]["train_pct"] / 100
ix = np.flatnonzero(np.isclose(np.abs(cum-target), np.abs(cum-target).min()))[-1]
cut = months.index[ix+1]
train, test = df[df.fecha < cut].copy(), df[df.fecha >= cut].copy()
mo = pd.DatetimeIndex(sorted(train.fecha.unique()))
start = int(np.ceil(len(mo) * cfg["validacion"]["inicial_train_pct"] / 100))
blocks = np.array_split(np.arange(start, len(mo)), cfg["validacion"]["n_splits"])
folds = []
for i, b in enumerate(blocks, 1):
    itr = np.flatnonzero(train.fecha.to_numpy() < np.datetime64(mo[b[0]]))
    iv = np.flatnonzero((train.fecha.to_numpy() >= np.datetime64(mo[b[0]])) & (train.fecha.to_numpy() <= np.datetime64(mo[b[-1]])))
    if train.y.iloc[itr].nunique() == 2 and train.y.iloc[iv].nunique() == 2:
        folds.append((i, itr, iv))
assert len(folds) >= 2, "Insuficientes folds con positivos"
allbase = [c for c in df.columns if c.startswith("E")]
clim = [c for c in cfg["variables_climaticas"] if c in df.columns]
assert len(clim) == len(cfg["variables_climaticas"]), "Revisar nombres de variables_climaticas"
panel = train.set_index(["comuna", "fecha"]).sort_index()
full = []
for comuna, g in panel.groupby(level=0):
    s = g.droplevel(0)
    dates = pd.date_range(s.index.min(), s.index.max(), freq="MS")
    s = s.reindex(dates)
    s["comuna"], s["fecha"] = comuna, dates
    full.append(s)
full = pd.concat(full, ignore_index=True).set_index(["comuna", "fecha"])
with warnings.catch_warnings():
    warnings.simplefilter("ignore", category=pd.errors.PerformanceWarning)
    for c in allbase:
        vals = pd.to_numeric(full[c].astype(str).str.replace(",", ".", regex=False), errors="coerce")
        for lag in ([1, 2, 3] if c in clim else [1]):
            full[f"{c}_lag{lag}"] = vals.groupby(level=0).shift(lag)
        if c in clim:
            lag1 = vals.groupby(level=0).shift(1)
            full[f"{c}_mean3"] = lag1.groupby(level=0).transform(lambda x:x.rolling(3, min_periods=3).mean())
full["mes_seno"] = np.sin(2*np.pi*full.index.get_level_values("fecha").month/12)
full["mes_coseno"] = np.cos(2*np.pi*full.index.get_level_values("fecha").month/12)
full = full.reset_index()
derived = [c for c in full if c.endswith(("_lag1", "_lag2", "_lag3", "_mean3"))]
train = train.merge(full[["comuna", "fecha"] + derived + ["mes_seno", "mes_coseno"]], on=["comuna", "fecha"], how="left", validate="one_to_one")
season = ["mes_seno", "mes_coseno"]
base1 = [c+"_lag1" for c in clim]
base3 = [f"{c}_lag{l}" for c in clim for l in (1,2,3)]
mean3 = [c+"_mean3" for c in clim]
land = [c+"_lag1" for c in allbase if c.startswith("E301") and train[c+"_lag1"].notna().sum() > 30]
groups = {
    "clima_lag1":base1+season,
    "clima_lag123":base3+season,
    "clima_lag123_media3":base3+mean3+season,
    "clima_lag1_suelo":base1+land+season,
    "todas_lag1":[c+"_lag1" for c in allbase]+season,
}
rows, preds = [], []
for group, cols0 in groups.items():
    for use_comuna in (False, True):
        cols = [c for c in cols0 if train[c].notna().sum()>0 and train[c].nunique(dropna=True)>1]
        for model in ["dummy","logistica","random_forest","extra_trees","xgboost"]:
            if model == "dummy" and (group != "clima_lag1" or use_comuna):
                continue
            for fold, itr, iv in folds:
                ytr, yv = train.y.iloc[itr], train.y.iloc[iv]
                numeric = Pipeline([("impute", SimpleImputer(strategy="median",keep_empty_features=True)), ("scale", RobustScaler())])
                transforms = [("num",numeric,cols)]
                if use_comuna:
                    transforms.append(("cat",OneHotEncoder(handle_unknown="ignore", sparse_output=False),["comuna"]))
                prep = ColumnTransformer(transforms, sparse_threshold=0)
                if model == "dummy":
                    clf = DummyClassifier(strategy="prior")
                elif model == "logistica":
                    clf = LogisticRegression(C=.1,class_weight="balanced",max_iter=2000,random_state=42)
                elif model == "random_forest":
                    clf = RandomForestClassifier(n_estimators=200,max_depth=6,min_samples_leaf=2,class_weight="balanced_subsample",random_state=42,n_jobs=2)
                elif model == "extra_trees":
                    clf = ExtraTreesClassifier(n_estimators=200,max_depth=6,min_samples_leaf=2,class_weight="balanced",random_state=42,n_jobs=2)
                else:
                    clf = XGBClassifier(n_estimators=180,max_depth=2,learning_rate=.05,min_child_weight=3,subsample=.8,colsample_bytree=.8,reg_lambda=10,scale_pos_weight=min(30,max(1,(len(ytr)-ytr.sum())/ytr.sum())),random_state=42,n_jobs=2,tree_method="hist",eval_metric="logloss")
                p = Pipeline([("prep",prep),("clf",clf)])
                xx = cols + (["comuna"] if use_comuna else [])
                p.fit(train.iloc[itr][xx],ytr)
                prob = p.predict_proba(train.iloc[iv][xx])[:,1]
                rows.append(dict(grupo=group,comuna=use_comuna,modelo=model,fold=fold,pr_auc=average_precision_score(yv,prob),roc_auc=roc_auc_score(yv,prob),recall_05=recall_score(yv,prob>=.5,zero_division=0),precision_05=precision_score(yv,prob>=.5,zero_division=0),brier=brier_score_loss(yv,prob),positivos_val=int(yv.sum()),filas_val=len(iv),variables=len(cols)))
                preds.extend(dict(grupo=group,comuna=use_comuna,modelo=model,fold=fold,observado=int(y),probabilidad=float(pr),fecha=str(fecha.date()),comuna_nombre=str(cm)) for y,pr,fecha,cm in zip(yv,prob,train.fecha.iloc[iv],train.comuna.iloc[iv]))
raw = pd.DataFrame(rows)
raw.to_csv(out/"metricas_por_fold.csv",index=False)
summary = raw.groupby(["grupo","comuna","modelo"],as_index=False).agg(pr_auc=("pr_auc","mean"),pr_auc_std=("pr_auc","std"),pr_auc_min=("pr_auc","min"),pr_auc_max=("pr_auc","max"),roc_auc=("roc_auc","mean"),recall_05=("recall_05","mean"),precision_05=("precision_05","mean"),brier=("brier","mean"),variables=("variables","first"),folds=("fold","count")).sort_values("pr_auc",ascending=False)
summary["diferencia_vs_01848"] = summary.pr_auc - .1848
summary.to_csv(out/"comparacion_general.csv",index=False)
pd.DataFrame(preds).to_csv(out/"predicciones_validacion.csv",index=False)
meta = dict(corte=str(cut.date()),n_train=len(train),positivos_train=int(train.y.sum()),n_test_reservado=len(test),positivos_test_reservado=int(test.y.sum()),folds=[dict(fold=i,train=len(a),validacion=len(b),positivos_val=int(train.y.iloc[b].sum()),inicio=str(train.fecha.iloc[b].min().date()),fin=str(train.fecha.iloc[b].max().date())) for i,a,b in folds],variables_climaticas=clim,variables_suelo=land,grupos=groups)
(out/"metodologia_y_variables.json").write_text(json.dumps(meta,ensure_ascii=False,indent=2),encoding="utf-8")
print(summary.head(20).to_string(index=False))
print("TEST RESERVADO SIN EVALUAR:",len(test),"registros")
