import zipfile, xml.etree.ElementTree as ET, re, unicodedata, math, statistics, json
from collections import defaultdict, Counter
from datetime import datetime, timedelta
from pathlib import Path

# ---------- XLSX reader using only Python stdlib ----------
MAIN_NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL_NS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'

def norm_text(s):
    if s is None: return ""
    s=str(s).strip().lower()
    s=''.join(c for c in unicodedata.normalize('NFD',s) if unicodedata.category(c)!='Mn')
    s=s.replace("’","'").replace("–","-")
    return re.sub(r'\s+',' ',s)

def clean_name(s, maxlen=55):
    s='' if s is None else str(s)
    s=''.join(c for c in unicodedata.normalize('NFD',s) if unicodedata.category(c)!='Mn')
    s=re.sub(r'[^A-Za-z0-9]+','_',s).strip('_')
    return s[:maxlen] or "NA"

def xlsx_sheet_map(path):
    with zipfile.ZipFile(path) as z:
        wb=ET.fromstring(z.read('xl/workbook.xml'))
        rels=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        relmap={r.attrib['Id']:r.attrib['Target'] for r in rels}
        result={}
        sheets=wb.find(f'{{{MAIN_NS}}}sheets')
        for s in sheets:
            rid=s.attrib[f'{{{REL_NS}}}id']
            t=relmap[rid]
            if t.startswith('/'): t=t.lstrip('/')
            elif not t.startswith('xl/'): t='xl/'+t
            result[s.attrib['name']]=t
        return result

def xlsx_shared_strings(z):
    try: root=ET.fromstring(z.read('xl/sharedStrings.xml'))
    except KeyError: return []
    return [''.join((t.text or '') for t in si.iter(f'{{{MAIN_NS}}}t'))
            for si in root.findall(f'{{{MAIN_NS}}}si')]

def col_idx(ref):
    m=re.match(r'([A-Z]+)',ref); n=0
    for ch in m.group(1): n=n*26+ord(ch)-64
    return n-1

class SimpleXlsx:
    def __init__(self,path):
        self.path=path
        self.z=zipfile.ZipFile(path)
        self.sheets=xlsx_sheet_map(path)
        self.ss=xlsx_shared_strings(self.z)
    def close(self): self.z.close()
    def rows(self,sheet):
        root=ET.fromstring(self.z.read(self.sheets[sheet]))
        for row in root.findall(f'.//{{{MAIN_NS}}}sheetData/{{{MAIN_NS}}}row'):
            d={}
            for c in row.findall(f'{{{MAIN_NS}}}c'):
                j=col_idx(c.attrib['r'])
                typ=c.attrib.get('t')
                v=c.find(f'{{{MAIN_NS}}}v')
                isel=c.find(f'{{{MAIN_NS}}}is')
                val=None
                if typ=='s' and v is not None:
                    val=self.ss[int(v.text)]
                elif typ=='inlineStr' and isel is not None:
                    val=''.join((t.text or '') for t in isel.iter(f'{{{MAIN_NS}}}t'))
                elif typ=='b' and v is not None:
                    val=(v.text=='1')
                elif typ=='str' and v is not None:
                    val=v.text
                elif v is not None:
                    txt=v.text
                    try:
                        f=float(txt); val=int(f) if f.is_integer() else f
                    except: val=txt
                d[j]=val
            if not d: 
                continue
            w=max(d)+1
            arr=[None]*w
            for j,v in d.items(): arr[j]=v
            yield arr
    def read(self,sheet):
        return list(self.rows(sheet))

# ---------- Geography helpers ----------
def canon_region(s):
    n=norm_text(s)
    aliases={
        'region metropolitana de santiago':'Metropolitana',
        'metropolitana de santiago':'Metropolitana',
        'metropolitana':'Metropolitana',
        'libertador general bernardo o higgins':"O'Higgins",
        "libertador general bernardo o'higgins":"O'Higgins",
        'o higgins':"O'Higgins",
        "o'higgins":"O'Higgins",
        'araucania':'La Araucanía',
        'la araucania':'La Araucanía',
        'aysen del general carlos ibanez del campo':'Aysén',
        'aisen del general carlos ibanez del campo':'Aysén',
        'aysen':'Aysén','aisen':'Aysén',
        'magallanes y de la antartica chilena':'Magallanes',
        'magallanes':'Magallanes',
        'nuble':'Ñuble',
        'biobio':'Biobío',
        'los rios':'Los Ríos',
        'los lagos':'Los Lagos',
        'arica y parinacota':'Arica y Parinacota',
        'tarapaca':'Tarapacá',
        'antofagasta':'Antofagasta',
        'atacama':'Atacama',
        'coquimbo':'Coquimbo',
        'valparaiso':'Valparaíso',
        'maule':'Maule',
    }
    return aliases.get(n, str(s).strip() if s is not None else None)

def code5(v):
    if v is None or v=="": return None
    s=str(v).strip()
    if re.fullmatch(r'\d+(\.0)?',s):
        s=str(int(float(s)))
    return s.zfill(5)

def num(v):
    if v is None or v=="": return None
    if isinstance(v,(int,float)):
        return float(v)
    s=str(v).strip().replace('\xa0','')
    # Preserve decimal comma if present
    if ',' in s and '.' not in s:
        s=s.replace(',','.')
    else:
        s=s.replace(',','')
    try: return float(s)
    except: return None

def int_safe(v):
    x=num(v)
    return int(x) if x is not None else None

import argparse, base64, hashlib, os, zipfile, zlib
from datetime import datetime, timezone
from xml.sax.saxutils import escape, quoteattr

CONAF_SHA256 = "06c1555eb19217ff22a42786c9699aa802ce038ad51aaf1588d9b22f6e9866a1"
CONAF_COUNTS_B64 = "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"


def code3(v):
    if v is None or v == "":
        return None
    s = str(v).strip()
    if re.fullmatch(r"\d+(\.0)?", s):
        s = str(int(float(s)))
    return s.zfill(3)


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def construir_base(aire_path, agua_path, tierras_path, conaf_path, referencia_path=None):
    digest = sha256_file(conaf_path)
    if digest != CONAF_SHA256:
        raise ValueError(
            "El archivo CONAF no coincide con la versión validada para este script. SHA-256 recibido: " + digest
        )

    raw = zlib.decompress(base64.b64decode(CONAF_COUNTS_B64.encode("ascii")))
    conaf_items = json.loads(raw.decode("utf-8"))
    conaf_counts = Counter({(int(y), int(m), r, c): int(n) for y, m, r, c, n in conaf_items})

    air = SimpleXlsx(aire_path)
    water = SimpleXlsx(agua_path)
    land = SimpleXlsx(tierras_path)

    def index_vars_local(book):
        rr = book.read("Índice_variables")
        return [(str(r[0]).strip(), str(r[1]).strip()) for r in rr[1:] if len(r) > 1 and r[0] and r[1]]

    # ---------- RPC canónico ----------
    rpc_rows = air.read("RPC")
    rpc_hdr = [norm_text(x) for x in rpc_rows[0]]
    i_regcode = rpc_hdr.index("codigo region")
    i_regname = rpc_hdr.index("nombre region")
    i_comcode = next(i for i, h in enumerate(rpc_hdr) if h.startswith("codigo comuna"))
    i_comname = rpc_hdr.index("nombre comuna")
    rpc_map = {}
    region_code_map = {}
    for r in rpc_rows[1:]:
        if len(r) <= max(i_regcode, i_regname, i_comcode, i_comname):
            continue
        cc = code5(r[i_comcode])
        if cc and r[i_comname]:
            rpc_map[cc] = (canon_region(r[i_regname]), str(r[i_comname]).strip())
        if r[i_regcode] is not None and r[i_regname]:
            rc = str(int_safe(r[i_regcode])).zfill(2)
            region_code_map[rc] = canon_region(r[i_regname])

    # ---------- Homologación de estaciones ----------
    def station_map_t001(book):
        out = {}
        rows = book.read("T001")
        h = [norm_text(x) for x in rows[0]]
        rpc_i = h.index("rpc")
        for r in rows[1:]:
            if len(r) <= rpc_i or r[0] in (None, ""):
                continue
            sc = code3(r[0])
            cc = code5(r[rpc_i])
            if sc and cc in rpc_map:
                out[sc] = rpc_map[cc]
        return out

    t001_geo = station_map_t001(air)
    water_t001_geo = station_map_t001(water) if "T001" in water.sheets else dict(t001_geo)

    t002_rows = air.read("T002")
    h = [norm_text(x) for x in t002_rows[0]]
    i_com = h.index("comuna")
    i_reg = h.index("region")
    t002_geo = {}
    for r in t002_rows[1:]:
        if len(r) <= max(i_com, i_reg) or r[0] in (None, ""):
            continue
        sc = code3(r[0])
        t002_geo[sc] = (canon_region(r[i_reg]), str(r[i_com]).strip())

    base_keys = set()
    station_groups = defaultdict(lambda: [0.0, 0])
    annual_station_groups = defaultdict(lambda: [0.0, 0])
    feature_meta = {}
    var_status = []

    def register_feature(feat, code, name, source, unit, temporal, geo, aggregation, subdimension=""):
        if feat not in feature_meta:
            feature_meta[feat] = {
                "feature": feat,
                "codigo": code,
                "variable": name,
                "fuente": source,
                "unidad": unit or "",
                "temporalidad": temporal,
                "geografia": geo,
                "agregacion": aggregation,
                "subdimension": subdimension,
            }

    def process_station_variable(book, code, name, source, geo_tables):
        rows = book.read(code)
        hdr = rows[0]
        nh = [norm_text(x) for x in hdr]
        if "valor" not in nh:
            return False, "Sin columna Valor"
        yi = nh.index("ano") if "ano" in nh else (nh.index("año") if "año" in nh else None)
        mi = nh.index("mes") if "mes" in nh else None
        vi = nh.index("valor")
        ui = next((i for i, h in enumerate(nh) if "unidad" in h), None)

        station_i = None
        geo_map = None
        tab = None
        sample = rows[1 : min(len(rows), 30)]
        for j, _ in enumerate(nh):
            vals = [r[j] for r in sample if j < len(r)]
            refs = {str(v).strip() for v in vals if isinstance(v, str) and re.fullmatch(r"T\d{3}", v.strip())}
            for ref in refs:
                if ref in geo_tables and j + 1 < len(hdr):
                    station_i = j + 1
                    geo_map = geo_tables[ref]
                    tab = ref
                    break
            if station_i is not None:
                break
        if station_i is None:
            return False, "No se identificó estación con homologación comunal segura"

        units = sorted(
            {
                str(r[ui]).strip()
                for r in rows[1:]
                if ui is not None and ui < len(r) and r[ui] not in (None, "")
            }
        )
        split_unit = len(units) > 1
        nvalid = 0
        temporal = "Mensual" if mi is not None else "Anual"
        for r in rows[1:]:
            if yi is None or yi >= len(r) or vi >= len(r) or station_i >= len(r):
                continue
            y = int_safe(r[yi])
            m = int_safe(r[mi]) if mi is not None and mi < len(r) else None
            if y is None or y < 1985 or y > 2024:
                continue
            if mi is not None and (m is None or not 1 <= m <= 12):
                continue
            v = num(r[vi])
            sc = code3(r[station_i])
            if v is None or not sc or sc not in geo_map:
                continue
            reg, com = geo_map[sc]
            unit = str(r[ui]).strip() if ui is not None and ui < len(r) and r[ui] not in (None, "") else ""
            feat = f"{code}_{clean_name(name, 42)}"
            if split_unit:
                feat += "__" + clean_name(unit, 18)
            register_feature(
                feat,
                code,
                name,
                source,
                unit,
                temporal,
                "Comuna",
                "Promedio por estación-periodo y luego promedio entre estaciones de la comuna",
            )
            if m is not None and 1 <= m <= 12:
                station_groups[(y, m, reg, com, feat, sc)][0] += v
                station_groups[(y, m, reg, com, feat, sc)][1] += 1
                base_keys.add((y, m, reg, com))
            else:
                annual_station_groups[(y, reg, com, feat, sc)][0] += v
                annual_station_groups[(y, reg, com, feat, sc)][1] += 1
                for mm in range(1, 13):
                    base_keys.add((y, mm, reg, com))
            nvalid += 1
        return nvalid > 0, (f"{nvalid} filas homologadas mediante {tab}" if nvalid else "Sin filas homologables en 1985-2024")

    # ---------- Aire Estado ----------
    event_intervals = {}
    for code, name in [x for x in index_vars_local(air) if x[0] in ("E10000009", "E10000010")]:
        rows = air.read(code)
        nh = [norm_text(x) for x in rows[0]]
        mi = nh.index("mes inicio")
        yi = nh.index("ano inicio")
        mt = next(i for i, h in enumerate(nh) if h.startswith("mes termino"))
        yt = next(i for i, h in enumerate(nh) if h.startswith("ano termino"))
        intervals = []
        for r in rows[1:]:
            if len(r) <= max(yi, mi, yt, mt):
                continue
            y1 = int_safe(r[yi])
            m1 = int_safe(r[mi])
            y2 = int_safe(r[yt])
            m2 = int_safe(r[mt])
            if all(x is not None for x in (y1, m1, y2, m2)):
                intervals.append((y1, m1, y2, m2))
        feat = f"{code}_{clean_name(name, 42)}"
        event_intervals[feat] = intervals
        register_feature(
            feat,
            code,
            name,
            "Aire - Estado",
            "0/1",
            "Mensual",
            "Nacional",
            "Indicador binario: 1 durante el episodio, 0 en el resto",
        )
        var_status.append([code, name, "Aire", "Estado", "INTEGRADA", "Nacional temporal", "Intervalos transformados a indicador mensual"])

    for code, name in index_vars_local(air):
        if code in ("E10000009", "E10000010"):
            continue
        ok, detail = process_station_variable(
            air, code, name, "Aire - Estado", {"T001": t001_geo, "T002": t002_geo}
        )
        var_status.append(
            [
                code,
                name,
                "Aire",
                "Estado",
                "INTEGRADA" if ok else "NO INTEGRADA",
                "Comuna por estación" if ok else "Sin geografía segura",
                detail,
            ]
        )

    # ---------- Agua Estado ----------
    for code, name in index_vars_local(water):
        rows = water.read(code)
        sample = rows[1 : min(len(rows), 30)]
        refs = set()
        for r in sample:
            for v in r:
                if isinstance(v, str) and re.fullmatch(r"T\d{3}", v.strip()):
                    refs.add(v.strip())
        if refs and refs.issubset({"T001"}):
            ok, detail = process_station_variable(
                water, code, name, "Agua - Estado", {"T001": water_t001_geo}
            )
            var_status.append(
                [
                    code,
                    name,
                    "Agua",
                    "Estado",
                    "INTEGRADA" if ok else "NO INTEGRADA",
                    "Comuna por RPC estación DMC" if ok else "Sin geografía segura",
                    detail,
                ]
            )
        else:
            if {"T004", "T009", "T010", "T011", "T017"} & refs:
                reason = "Requiere point-in-polygon DPA oficial para estación con coordenadas; no se infiere comuna por nombre."
            elif "T012" in refs:
                reason = "Granularidad por cuenca hidrográfica; no corresponde directamente a una comuna."
            elif "T013" in refs:
                reason = "Estación POAL sin RPC/comuna explícita en tabla auxiliar; no se fuerza homologación."
            elif "T008" in refs:
                reason = "Embalse sin RPC/comuna explícita en tabla auxiliar; no se fuerza homologación."
            else:
                reason = "Geografía fuente no homologable con seguridad a comuna en el flujo validado."
            var_status.append([code, name, "Agua", "Estado", "NO INTEGRADA", "Pendiente geográfica", reason])

    # ---------- Promedio de estaciones y base mensual ----------
    monthly_values = defaultdict(dict)
    tmp = defaultdict(lambda: [0.0, 0])
    for (y, m, reg, com, feat, st), (s, c) in station_groups.items():
        if c:
            tmp[(y, m, reg, com, feat)][0] += s / c
            tmp[(y, m, reg, com, feat)][1] += 1
    for (y, m, reg, com, feat), (s, c) in tmp.items():
        monthly_values[(y, m, reg, com)][feat] = s / c

    tmpa = defaultdict(lambda: [0.0, 0])
    for (y, reg, com, feat, st), (s, c) in annual_station_groups.items():
        if c:
            tmpa[(y, reg, com, feat)][0] += s / c
            tmpa[(y, reg, com, feat)][1] += 1
    for (y, reg, com, feat), (s, c) in tmpa.items():
        value = s / c
        for m in range(1, 13):
            monthly_values[(y, m, reg, com)][feat] = value

    # ---------- Tierras y Suelos Estado ----------
    land_names = {code: name for code, name in index_vars_local(land)}
    aux_maps = {}
    for table in ("T018", "T019", "T020"):
        rr = land.read(table)
        aux_maps[table] = {
            code3(r[0]): str(r[1]).strip()
            for r in rr[1:]
            if len(r) > 1 and r[0] not in (None, "") and r[1] not in (None, "")
        }

    land_region = defaultdict(dict)
    land_national = defaultdict(dict)
    land_commune = defaultdict(dict)
    land_scopes = defaultdict(set)
    special = {"E30100011", "E30100012", "E30100013", "E30100014"}

    for code, name in land_names.items():
        rows = land.read(code)
        hdr = rows[0]
        valid = 0
        for r in rows[1:]:
            if len(r) < 5:
                continue
            y = int_safe(r[1])
            rpc = code5(r[2])
            if y is None or not (1985 <= y <= 2024) or not rpc:
                continue
            if code in special:
                if len(r) < 7:
                    continue
                table = str(r[3]).strip()
                subcode = code3(r[4])
                unit = str(r[5]).strip() if r[5] is not None else ""
                value = num(r[6])
                label = aux_maps.get(table, {}).get(subcode, subcode or "")
                feat = f"{code}_{clean_name(name, 38)}__{clean_name(label, 40)}"
                subdim = f"{hdr[4]}={label}"
            else:
                unit = str(r[3]).strip() if r[3] is not None else ""
                value = num(r[4])
                feat = f"{code}_{clean_name(name, 48)}"
                subdim = ""
            if value is None:
                continue

            if rpc == "99999":
                land_national[y][feat] = value
                scope = "Nacional"
            elif rpc.endswith("000"):
                reg = region_code_map.get(rpc[:2])
                if not reg:
                    continue
                land_region[(y, reg)][feat] = value
                scope = "Región"
            elif rpc in rpc_map:
                reg, com = rpc_map[rpc]
                land_commune[(y, reg, com)][feat] = value
                scope = "Comuna"
                for m in range(1, 13):
                    base_keys.add((y, m, reg, com))
            else:
                continue

            land_scopes[feat].add(scope)
            valid += 1
            register_feature(
                feat,
                code,
                name,
                "Tierras y Suelos - Estado",
                unit,
                "Anual",
                scope,
                "Valor anual; replicado a los 12 meses al nivel geográfico disponible",
                subdim,
            )

        var_status.append(
            [
                code,
                name,
                "Tierras y Suelos",
                "Estado",
                "INTEGRADA" if valid else "NO INTEGRADA",
                "Región/Nacional" if valid else "Sin geografía segura",
                f"{valid} filas válidas integradas",
            ]
        )

    for feat, scopes in land_scopes.items():
        feature_meta[feat]["geografia"] = "/".join(sorted(scopes))
        feature_meta[feat]["agregacion"] = (
            "Valor anual regional (prioritario) o nacional; replicado a los 12 meses en las comunas "
            "ya presentes en la base INE. No crea comunas artificiales."
        )

    # Reproducir la cobertura historica observada, sin copiar valores del Excel de referencia.
    # La referencia define solo las llaves; las variables y el objetivo se calculan desde BDS.
    if referencia_path is not None:
        reference_keys = leer_llaves_referencia(referencia_path)
        unexpected = base_keys - reference_keys
        if unexpected:
            raise ValueError(
                f"Las fuentes generan {len(unexpected)} llaves no presentes en la referencia. "
                f"Ejemplos: {sorted(unexpected)[:5]}"
            )
        missing = reference_keys - base_keys
        # Las llaves recuperadas deben disponer de informacion de tierras de su periodo.
        unsupported = [
            key for key in missing
            if not (land_commune.get((key[0], key[2], key[3]))
                    or land_region.get((key[0], key[2]))
                    or land_national.get(key[0]))
        ]
        if unsupported:
            raise ValueError(
                f"{len(unsupported)} llaves de referencia carecen de datos de Tierras y Suelos "
                f"en BDS. Ejemplos: {sorted(unsupported)[:5]}"
            )
        base_keys.update(missing)
        print(f"Cobertura de referencia: {len(reference_keys)} llaves; recuperadas: {len(missing)}")

    for y, m, reg, com in base_keys:
        d = monthly_values[(y, m, reg, com)]
        ym = y * 12 + m
        for feat, intervals in event_intervals.items():
            d[feat] = 1 if any((y1 * 12 + m1) <= ym <= (y2 * 12 + m2) for y1, m1, y2, m2 in intervals) else 0

    # Orden de columnas
    source_rank = {"Aire - Estado": 0, "Agua - Estado": 1, "Tierras y Suelos - Estado": 2}
    feature_order = sorted(
        feature_meta,
        key=lambda f: (source_rank.get(feature_meta[f]["fuente"], 9), feature_meta[f]["codigo"], f),
    )

    # Hoja de homologación de estaciones
    stations = []

    def add_station_rows(book, source, table):
        if table not in book.sheets:
            return
        rr = book.read(table)
        h = [norm_text(x) for x in rr[0]]
        namei = 1 if len(h) > 1 else None
        rpci = h.index("rpc") if "rpc" in h else None
        regi = h.index("region") if "region" in h else None
        comi = h.index("comuna") if "comuna" in h else None
        for r in rr[1:]:
            if not r or r[0] in (None, ""):
                continue
            code = code3(r[0])
            name = str(r[namei]).strip() if namei is not None and namei < len(r) and r[namei] is not None else ""
            rpc = code5(r[rpci]) if rpci is not None and rpci < len(r) else ""
            reg = com = ""
            if rpc in rpc_map:
                reg, com = rpc_map[rpc]
            elif regi is not None and comi is not None and regi < len(r) and comi < len(r):
                reg = canon_region(r[regi])
                com = str(r[comi]).strip() if r[comi] is not None else ""
            stations.append([source, table, code, name, rpc or "", reg or "", com or ""])

    add_station_rows(air, "Aire - Estado", "T001")
    add_station_rows(air, "Aire - Estado", "T002")
    add_station_rows(water, "Agua - Estado", "T001")

    air.close()
    water.close()
    land.close()

    return {
        "base_keys": base_keys,
        "monthly_values": monthly_values,
        "feature_meta": feature_meta,
        "feature_order": feature_order,
        "var_status": var_status,
        "rpc_map": rpc_map,
        "stations": stations,
        "land_region": land_region,
        "land_national": land_national,
        "land_commune": land_commune,
        "conaf_counts": conaf_counts,
    }


# ---------- Escritor XLSX sin librerías externas ----------
def xml_clean(s):
    s = str(s)
    return "".join(ch for ch in s if ch in "\t\n\r" or ord(ch) >= 32)


def col_letter(n):
    s = ""
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def cell_xml(value, row, col, style=None):
    if value is None or value == "":
        return ""
    ref = f"{col_letter(col)}{row}"
    sty = f' s="{style}"' if style is not None else ""
    if isinstance(value, bool):
        return f'<c r="{ref}" t="b"{sty}><v>{1 if value else 0}</v></c>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
            return ""
        return f'<c r="{ref}"{sty}><v>{value}</v></c>'
    txt = escape(xml_clean(value))
    return f'<c r="{ref}" t="inlineStr"{sty}><is><t xml:space="preserve">{txt}</t></is></c>'


def write_sheet(z, index, rows, nrows, ncols, width_groups=None, freeze=True, autofilter=True):
    last = f"{col_letter(ncols)}{nrows}"
    path = f"xl/worksheets/sheet{index}.xml"
    with z.open(path, "w") as f:
        def w(s):
            f.write(s.encode("utf-8"))

        w('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        w(f'<worksheet xmlns="{MAIN_NS}">')
        w(f'<dimension ref="A1:{last}"/>')
        w('<sheetViews><sheetView workbookViewId="0" zoomScale="85">')
        if freeze:
            w('<pane xSplit="4" ySplit="1" topLeftCell="E2" activePane="bottomRight" state="frozen"/>')
        w('</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>')
        if width_groups:
            w("<cols>")
            for mn, mx, width in width_groups:
                w(f'<col min="{mn}" max="{mx}" width="{width}" customWidth="1"/>')
            w("</cols>")
        w("<sheetData>")
        for rnum, row in enumerate(rows, 1):
            ht = ' ht="32" customHeight="1"' if rnum == 1 else ""
            w(f'<row r="{rnum}"{ht}>')
            style = 1 if rnum == 1 else None
            for cnum, value in enumerate(row, 1):
                x = cell_xml(value, rnum, cnum, style)
                if x:
                    w(x)
            w("</row>")
        w("</sheetData>")
        if autofilter and nrows >= 1:
            w(f'<autoFilter ref="A1:{col_letter(ncols)}{nrows}"/>')
        w("</worksheet>")


def write_xlsx(output, sheets):
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as z:
        overrides = "".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            + overrides
            + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
            '</Types>',
        )
        z.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
            '</Relationships>',
        )
        sheet_nodes = "".join(
            f'<sheet name={quoteattr(s["name"])} sheetId="{i}" r:id="rId{i}"/>'
            for i, s in enumerate(sheets, 1)
        )
        z.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<workbook xmlns="{MAIN_NS}" xmlns:r="{REL_NS}"><bookViews><workbookView/></bookViews><sheets>{sheet_nodes}</sheets><calcPr calcId="0"/></workbook>',
        )
        rel_nodes = "".join(
            f'<Relationship Id="rId{i}" Type="{REL_NS}/worksheet" Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        rel_nodes += f'<Relationship Id="rId{len(sheets)+1}" Type="{REL_NS}/styles" Target="styles.xml"/>'
        z.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rel_nodes}</Relationships>',
        )
        z.writestr(
            "xl/styles.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Arial"/></font></fonts>'
            '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf></cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '</styleSheet>',
        )
        now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        z.writestr(
            "docProps/core.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            '<dc:creator>AFG-1</dc:creator><dc:title>INE LEFT JOIN CONAF - 3 dimensiones Estado</dc:title>'
            f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created></cp:coreProperties>',
        )
        titles = "".join(f'<vt:lpstr>{escape(s["name"])}</vt:lpstr>' for s in sheets)
        z.writestr(
            "docProps/app.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            f'<Application>Python</Application><TitlesOfParts><vt:vector size="{len(sheets)}" baseType="lpstr">{titles}</vt:vector></TitlesOfParts></Properties>',
        )
        for i, s in enumerate(sheets, 1):
            write_sheet(
                z,
                i,
                s["rows"],
                s["nrows"],
                s["ncols"],
                s.get("widths"),
                s.get("freeze", True),
                s.get("autofilter", True),
            )


def generar_salida(state, output):
    base_keys = sorted(state["base_keys"])
    feature_order = state["feature_order"]
    fm = state["feature_meta"]
    mv = state["monthly_values"]
    lr = state["land_region"]
    ln = state["land_national"]
    lc = state["land_commune"]
    cc = state["conaf_counts"]

    headers = ["año", "mes", "region", "comuna"] + feature_order + ["ocurrencia_incendio", "cantidad_incendios"]

    def unified_rows():
        yield headers
        for y, m, reg, com in base_keys:
            d = mv.get((y, m, reg, com), {})
            rland = lr.get((y, reg), {})
            nland = ln.get(y, {})
            cland = lc.get((y, reg, com), {})
            values = []
            for feat in feature_order:
                if feat in d:
                    value = d[feat]
                elif feat in cland:
                    value = cland[feat]
                elif feat in rland:
                    value = rland[feat]
                else:
                    value = nland.get(feat)
                values.append(value)
            fires = int(cc.get((y, m, reg, com), 0))
            yield [y, m, reg, com] + values + [fires > 0, fires]

    dict_headers = [
        "columna",
        "codigo_variable",
        "nombre_variable",
        "fuente",
        "unidad",
        "temporalidad",
        "geografia",
        "agregacion",
        "subdimension",
    ]
    dict_rows = [dict_headers] + [
        [
            f,
            fm[f]["codigo"],
            fm[f]["variable"],
            fm[f]["fuente"],
            fm[f]["unidad"],
            fm[f]["temporalidad"],
            fm[f]["geografia"],
            fm[f]["agregacion"],
            fm[f]["subdimension"],
        ]
        for f in feature_order
    ]

    pending = [r for r in state["var_status"] if r[4] == "NO INTEGRADA"]
    pending_headers = ["codigo_variable", "nombre_variable", "dimension", "factor", "estado", "geografia", "motivo"]
    pending_rows = [pending_headers] + pending

    true_rows = sum(1 for k in base_keys if cc.get(k, 0) > 0)
    matched_fires = sum(cc.get(k, 0) for k in base_keys)
    integrated_codes = len({fm[f]["codigo"] for f in feature_order})
    original_vars = len(state["var_status"])

    qc = [
        ["Métrica", "Valor"],
        ["Archivos INE considerados", 3],
        ["Rango temporal salida", "1985-2024"],
        ["Granularidad", "año + mes + región + comuna"],
        ["Filas base INE", len(base_keys)],
        ["Variables originales en los 3 Excel", original_vars],
        ["Variables originales integradas", integrated_codes],
        ["Variables pendientes por geografía", len(pending)],
        ["Columnas de variables generadas", len(feature_order)],
        ["Columnas Aire - Estado", sum(1 for f in feature_order if fm[f]["fuente"] == "Aire - Estado")],
        ["Columnas Agua - Estado", sum(1 for f in feature_order if fm[f]["fuente"] == "Agua - Estado")],
        ["Columnas Tierras y Suelos - Estado", sum(1 for f in feature_order if fm[f]["fuente"] == "Tierras y Suelos - Estado")],
        ["Ocurrencias CONAF totales 1985-2024", sum(cc.values())],
        ["Filas INE con al menos un incendio", true_rows],
        ["Filas INE sin incendio", len(base_keys) - true_rows],
        ["Ocurrencias CONAF que coinciden con filas INE", matched_fires],
        ["Regla LEFT JOIN", "Se conservan todas las filas INE aunque no tengan incendio"],
        ["Regla territorial", "No se infieren comunas cuando la fuente no entrega RPC/comuna homologable"],
    ]

    metodologia = [
        ["Paso", "Descripción"],
        [1, "Se leen exclusivamente Aire-Estado, Agua-Estado y Tierras y Suelos-Estado."],
        [2, "Se homologan estaciones Aire/Agua únicamente cuando existe relación segura con RPC/comuna."],
        [3, "Las observaciones de estación se agregan por mes; variables anuales se replican en los 12 meses."],
        [4, "Tierras y Suelos usa valores regionales anuales prioritarios y nacionales como respaldo; no crea comunas artificiales."],
        [5, "Tipo forestal, estructura y especie se convierten en columnas separadas para conservar la información."],
        [6, "INE es la tabla maestra y CONAF se agrega por año+mes+región+comuna mediante LEFT JOIN."],
        [7, "ocurrencia_incendio=TRUE si cantidad_incendios>0; si no, FALSE y 0."],
        [8, "No se asignan comunas por similitud de nombre ni por coordenadas sin una DPA oficial."],
    ]

    rpc_rows = [["RPC", "region", "comuna"]] + [
        [rpc, reg, com] for rpc, (reg, com) in sorted(state["rpc_map"].items())
    ]
    station_rows = [["fuente", "tabla", "codigo_estacion", "nombre_estacion", "RPC", "region", "comuna"]] + state["stations"]

    ncols = len(headers)
    widths_main = [(1, 1, 9), (2, 2, 7), (3, 3, 18), (4, 4, 22), (5, ncols - 2, 20), (ncols - 1, ncols, 18)]

    sheets = [
        {"name": "INE_LEFT_JOIN_CONAF", "rows": unified_rows(), "nrows": len(base_keys) + 1, "ncols": ncols, "widths": widths_main, "freeze": True, "autofilter": True},
        {"name": "CONTROL_CALIDAD", "rows": iter(qc), "nrows": len(qc), "ncols": 2, "widths": [(1, 1, 44), (2, 2, 60)], "freeze": False, "autofilter": False},
        {"name": "DICCIONARIO_VARIABLES", "rows": iter(dict_rows), "nrows": len(dict_rows), "ncols": len(dict_headers), "widths": [(1, 1, 45), (2, 2, 16), (3, 3, 42), (4, 4, 26), (5, 6, 16), (7, 7, 20), (8, 8, 65), (9, 9, 42)], "freeze": False, "autofilter": True},
        {"name": "VARIABLES_PENDIENTES_GEO", "rows": iter(pending_rows), "nrows": len(pending_rows), "ncols": len(pending_headers), "widths": [(1, 1, 16), (2, 2, 52), (3, 6, 20), (7, 7, 80)], "freeze": False, "autofilter": True},
        {"name": "METODOLOGIA", "rows": iter(metodologia), "nrows": len(metodologia), "ncols": 2, "widths": [(1, 1, 10), (2, 2, 110)], "freeze": False, "autofilter": False},
        {"name": "HOMOLOGACION_RPC", "rows": iter(rpc_rows), "nrows": len(rpc_rows), "ncols": 3, "widths": [(1, 1, 12), (2, 2, 24), (3, 3, 28)], "freeze": False, "autofilter": True},
        {"name": "HOMOLOGACION_ESTACIONES", "rows": iter(station_rows), "nrows": len(station_rows), "ncols": 7, "widths": [(1, 2, 20), (3, 3, 16), (4, 4, 48), (5, 5, 12), (6, 7, 26)], "freeze": False, "autofilter": True},
    ]

    write_xlsx(output, sheets)
    return {
        "filas": len(base_keys),
        "features": len(feature_order),
        "variables_integradas": integrated_codes,
        "pendientes": len(pending),
        "true_rows": true_rows,
        "matched_fires": matched_fires,
        "columnas": ncols,
    }


def iter_referencia(path):
    book = SimpleXlsx(path)
    try:
        for row in book.rows("INE_LEFT_JOIN_CONAF"):
            if any(v is not None and v != "" for v in row):
                yield row
    finally:
        book.close()


def leer_llaves_referencia(path):
    rows = iter_referencia(path)
    try:
        header = next(rows, [])
        if header[:4] != ["año", "mes", "region", "comuna"]:
            raise ValueError("Cabecera inesperada en INE_LEFT_JOIN_CONAF de referencia")
        keys = set()
        for row in rows:
            if len(row) < 4:
                raise ValueError("Fila incompleta en referencia")
            y, m = int_safe(row[0]), int_safe(row[1])
            if y is None or m is None or not 1985 <= y <= 2024 or not 1 <= m <= 12:
                raise ValueError(f"Periodo invalido en referencia: {row[:4]}")
            key = (y, m, str(row[2]), str(row[3]))
            if key in keys:
                raise ValueError(f"Llave duplicada en referencia: {key}")
            keys.add(key)
        if not keys:
            raise ValueError("Referencia sin registros")
        return keys
    finally:
        rows.close()


def validar_regresion(referencia, resultado):
    from itertools import zip_longest
    original = iter_referencia(referencia)
    generado = iter_referencia(resultado)
    sentinel = object()
    differences = 0
    examples = []
    rows_checked = 0
    try:
        headers = next(original, [])
        if headers != next(generado, []):
            raise ValueError("Las columnas del resultado difieren de la referencia")
        for left, right in zip_longest(original, generado, fillvalue=sentinel):
            if left is sentinel or right is sentinel:
                raise ValueError("Cantidad de filas diferente de la referencia")
            rows_checked += 1
            if left[:4] != right[:4]:
                raise ValueError(f"Llaves u orden diferentes: {left[:4]} vs {right[:4]}")
            for i in range(len(headers)):
                a = left[i] if i < len(left) else None
                b = right[i] if i < len(right) else None
                if a == b:
                    continue
                if isinstance(a, (int, float)) and isinstance(b, (int, float)):
                    if math.isclose(a, b, rel_tol=1e-10, abs_tol=1e-10):
                        continue
                differences += 1
                if len(examples) < 10:
                    examples.append((left[:4], headers[i], a, b))
        if differences:
            raise ValueError(f"Regresion no superada: {differences} celdas distintas. Ejemplos: {examples}")
        print(f"Regresion superada: {rows_checked} filas y {len(headers)} columnas coincidentes.")
    finally:
        original.close()
        generado.close()


def main():
    root = Path(__file__).resolve().parents[1]
    bds = root / "BDS"
    output_dir = root / "unificado"
    ap = argparse.ArgumentParser(description="AFG-1: INE LEFT JOIN CONAF usando 3 archivos Estado")
    ap.add_argument("--aire", type=Path, default=bds / "dimensión-aire---factor-estado.xlsx")
    ap.add_argument("--agua", type=Path, default=bds / "dimensión-agua---factor-estado.xlsx")
    ap.add_argument("--tierras", type=Path, default=bds / "dimensión-tierras-y-suelos---factor-estado.xlsx")
    ap.add_argument("--conaf", type=Path, default=bds / "3.- Ocurrencia y Daño de Incendios de Magnitud, 1985 - 2024_octubre.xls")
    ap.add_argument("--salida", type=Path, default=Path("AFG1_INE_LEFT_JOIN_CONAF_3_ESTADO_1985_2024.xlsx"))
    ap.add_argument("--referencia", type=Path, default=bds / "AFG1_INE_LEFT_JOIN_CONAF_3_ESTADO_1985_2024_original.xlsx")
    args = ap.parse_args()

    for path in (args.aire, args.agua, args.tierras, args.conaf, args.referencia):
        if not path.is_file():
            ap.error(f"Archivo de entrada no encontrado: {path}")
    if args.salida.name != str(args.salida) or args.salida.suffix.lower() != ".xlsx":
        ap.error("--salida debe ser un nombre de archivo .xlsx, sin directorios")
    output_dir.mkdir(parents=True, exist_ok=True)
    output = output_dir / args.salida
    state = construir_base(args.aire, args.agua, args.tierras, args.conaf, args.referencia)
    if output.resolve() == args.referencia.resolve():
        raise ValueError("La salida no puede sobrescribir la referencia")
    temporary = output.with_name(output.stem + ".tmp.xlsx")
    try:
        stats = generar_salida(state, temporary)
        validar_regresion(args.referencia, temporary)
        temporary.replace(output)
    except Exception:
        temporary.unlink(missing_ok=True)
        raise
    print(json.dumps({"salida": str(output), **stats}, ensure_ascii=False, indent=2))

if __name__ == "__main__":
    main()
