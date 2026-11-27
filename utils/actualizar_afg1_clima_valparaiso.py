"""AFG-1: completa SOLAMENTE celdas vacías usando clima NASA diario por comuna.
Usa exclusivamente biblioteca estándar para procesar XLSX grandes sin cargar
los millones de celdas en memoria (preserva las hojas y estilos originales).
Ejecutar: python actualizar_afg1_clima_valparaiso.py
"""
from pathlib import Path
from collections import defaultdict, Counter
from statistics import fmean
from xml.etree import ElementTree as ET
import csv, re, zipfile, unicodedata

RUTA = Path(__file__).parent
BASE = RUTA / 'AFG1_INE_LEFT_JOIN_CONAF_3_ESTADO_1985_2024 (2).xlsx'
CLIMA = RUTA / 'clima_valparaiso_variables_nasa_completas.xlsx'
DESTINO = RUTA / 'AFG1_ACTUALIZADO_CLIMA_NASA_VALIDADO.xlsx'
REPORTE = RUTA / 'AFG1_reporte_imputacion_NASA.csv'
N = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
# (columna NASA, columna AFG1, agregación mensual, unidad resultante)
MAPEO = [
    ('G','E','max','°C'), ('H','F','min','°C'), ('I','G','mean','°C'),
    ('J','H','mean','°C'), ('K','I','mean','°C'), ('L','J','mean','%'),
    ('M','L','mean','Wh/m²/día'), ('N','CA','sum','mm/mes')]

def col_a_num(col):
    n=0
    for c in col:n=n*26+ord(c)-64
    return n-1

def nombre_normalizado(v):
    v=unicodedata.normalize('NFKD',str(v or '').lower())
    return re.sub(r'[^a-z0-9]+',' ',''.join(c for c in v if not unicodedata.combining(c))).strip()

def filas_xlsx(archivo):
    """Iteración de filas sin mantener el libro en RAM."""
    with zipfile.ZipFile(archivo) as z:
        compartidas=[]
        if 'xl/sharedStrings.xml' in z.namelist():
            root=ET.fromstring(z.read('xl/sharedStrings.xml'))
            compartidas=[''.join(t.text or '' for t in si.iter(N+'t')) for si in root]
        with z.open('xl/worksheets/sheet1.xml') as f:
            for _,elem in ET.iterparse(f,events=('end',)):
                if elem.tag!=N+'row':continue
                d={}
                for c in elem:
                    if c.tag!=N+'c':continue
                    v=c.find(N+'v'); ins=c.find(N+'is')
                    if v is not None:
                        valor=compartidas[int(v.text)] if c.get('t')=='s' else v.text
                    elif ins is not None:
                        valor=''.join(t.text or '' for t in ins.iter(N+'t'))
                    else:valor=None
                    if valor is not None:d[col_a_num(re.match(r'[A-Z]+',c.attrib['r']).group())]=valor
                yield int(elem.attrib['r']),d
                elem.clear()

def numero(v):
    try:return float(v) if v is not None and str(v).strip() else None
    except (ValueError, TypeError):return None

def mensual(v,operacion):
    return {'max':max,'min':min,'mean':fmean,'sum':sum}[operacion](v)

def preparar_cambios():
    valores=defaultdict(lambda:defaultdict(list))
    titulos_nasa={};titulos_afg={}
    for f,d in filas_xlsx(CLIMA):
        if f==1:titulos_nasa=d;continue
        try:
            c=nombre_normalizado(d.get(0));a=int(float(d[2]));m=int(float(d[3]))
            if not c or m<1 or m>12:continue
        except (ValueError,TypeError,KeyError):continue
        for src,dst,op,uni in MAPEO:
            n=numero(d.get(col_a_num(src)))
            if n is not None:valores[(a,m,c)][dst].append(n)
    datos={key:{dest:mensual(vals[dest],op) for _,dest,op,_ in MAPEO
                if vals.get(dest)} for key,vals in valores.items()}
    cambios=defaultdict(dict);estad=Counter()
    for f,d in filas_xlsx(BASE):
        if f==1:titulos_afg=d;continue
        if nombre_normalizado(d.get(2)) not in ('valparaiso','region de valparaiso'):continue
        estad['filas_valparaiso']+=1
        try: llave=(int(float(d[0])),int(float(d[1])),nombre_normalizado(d.get(3)))
        except (TypeError,ValueError,KeyError):continue
        obs=datos.get(llave)
        if obs is None:
            estad['sin_coincidencia']+=1;continue
        estad['filas_con_coincidencia']+=1
        for src,dst,op,uni in MAPEO:
            original=d.get(col_a_num(dst))
            if original is not None and str(original).strip()!='':
                estad['celdas_preservadas']+=1;continue
            nuevo=obs.get(dst)
            if nuevo is not None:
                cambios[f][dst]=round(nuevo,6)
                estad[dst]+=1
    return cambios,estad,titulos_nasa,titulos_afg,len(datos)

PATRON_FILA=re.compile(rb'(<row\b[^>]*\br="(\d+)"[^>]*>)(.*?)(</row>)',re.S)
PATRON_CELDA=re.compile(rb'<c\b[^>]*?(?:/>|>(?:(?!<c\b).)*?</c>)',re.S)

def modificar_xml(original,cambios):
    """Agrega solo celdas vacías, manteniendo el orden de columnas y el resto idéntico."""
    def nueva_fila(match):
        i=int(match.group(2))
        pendientes=cambios.get(i)
        if not pendientes:return match.group(0)
        contenido=match.group(3)
        existentes=list(PATRON_CELDA.finditer(contenido))
        inserciones=[]
        for columna,valor in sorted(pendientes.items(),key=lambda x:col_a_num(x[0])):
            # Si ya existe una celda sin valor (p.ej. con estilo), escribir allí.
            indice=col_a_num(columna); codigo=(columna+str(i)).encode()
            encontrado=next((c for c in existentes if re.search(rb'\br="([A-Z]+)\d+"',c.group()).group(1)==columna.encode()),None)
            celda=(b'<c r="'+codigo+b'"><v>'+format(valor,'.12g').encode()+b'</v></c>')
            if encontrado:
                anterior=encontrado.group(0)
                if b'<v>' in anterior or b'<f' in anterior:raise ValueError('Intento de sobrescritura '+codigo.decode())
                inserciones.append((encontrado.start(),encontrado.end(),celda))
            else:
                pos=next((c.start() for c in existentes if col_a_num(re.search(rb'\br="([A-Z]+)\d+"',c.group()).group(1).decode())>indice),len(contenido))
                inserciones.append((pos,pos,celda))
        for ini,fin,nuevo in sorted(inserciones,reverse=True):contenido=contenido[:ini]+nuevo+contenido[fin:]
        return match.group(1)+contenido+match.group(4)
    return PATRON_FILA.sub(nueva_fila,original)

def ejecutar():
    cambios,estad,nasa,afg,cantidad_meses=preparar_cambios()
    total=sum(map(len,cambios.values()))
    print('Comuna-mes NASA:',cantidad_meses,'Filas Valparaíso:',estad['filas_valparaiso'],
          'Celdas para completar:',total,flush=True)
    with zipfile.ZipFile(BASE,'r') as entrada,zipfile.ZipFile(DESTINO,'w') as salida:
        for info in entrada.infolist():
            with entrada.open(info) as archivo:
                contenido=archivo.read()
            if info.filename=='xl/worksheets/sheet1.xml':
                contenido=modificar_xml(contenido,cambios)
            salida.writestr(info,contenido)
    with open(REPORTE,'w',newline='',encoding='utf-8-sig') as f:
        writer=csv.writer(f,delimiter=';')
        writer.writerow(['Variable NASA','Columna AFG1','Variable AFG1','Agregación mensual','Unidad','Celdas llenadas'])
        for src,dst,op,uni in MAPEO:
            writer.writerow([nasa[col_a_num(src)],dst,afg[col_a_num(dst)],op,uni,estad[dst]])
        writer.writerow(['TOTAL','','','','',total])
    print('Completado:',DESTINO,'Celdas:',total,'Estadísticas:',dict(estad),flush=True)

if __name__=='__main__':ejecutar()
