import requests
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import time
from pathlib import Path

def descargar_todas_variables_nasa_valparaiso(inicio,fin):
    # Listado completo de las 38 comunas de la Región de Valparaíso
    comunas_valparaiso_completa = [
        {"comuna": "Algarrobo", "lat": -33.3667, "lon": -71.6667},
        {"comuna": "Cabildo", "lat": -32.4167, "lon": -71.0667},
        {"comuna": "Calera", "lat": -32.7833, "lon": -71.2000},
        {"comuna": "Calle Larga", "lat": -32.8500, "lon": -70.6167},
        {"comuna": "Cartagena", "lat": -33.5500, "lon": -71.6000},
        {"comuna": "Casablanca", "lat": -33.3167, "lon": -71.4167},
        {"comuna": "Catemu", "lat": -32.7500, "lon": -70.9333},
        {"comuna": "Concón", "lat": -32.9256, "lon": -71.5283},
        {"comuna": "El Quisco", "lat": -33.3833, "lon": -71.6667},
        {"comuna": "El Tabo", "lat": -33.4500, "lon": -71.6500},
        {"comuna": "Hijuelas", "lat": -32.7833, "lon": -71.1500},
        {"comuna": "Isla de Pascua", "lat": -27.1167, "lon": -109.3667},
        {"comuna": "Juan Fernández", "lat": -33.6333, "lon": -78.8333},
        {"comuna": "La Cruz", "lat": -32.8167, "lon": -71.2333},
        {"comuna": "La Ligua", "lat": -32.4500, "lon": -71.2333},
        {"comuna": "Limache", "lat": -32.9833, "lon": -71.2667},
        {"comuna": "Llaillay", "lat": -32.8500, "lon": -70.9500},
        {"comuna": "Los Andes", "lat": -32.8333, "lon": -70.6000},
        {"comuna": "Nogales", "lat": -32.7167, "lon": -71.2167},
        {"comuna": "Olmué", "lat": -32.9833, "lon": -71.1833},
        {"comuna": "Panquehue", "lat": -32.7500, "lon": -70.8167},
        {"comuna": "Papudo", "lat": -32.5000, "lon": -71.4500},
        {"comuna": "Petorca", "lat": -32.2500, "lon": -70.9167},
        {"comuna": "Puchuncaví", "lat": -32.7167, "lon": -71.4167},
        {"comuna": "Putaendo", "lat": -32.6333, "lon": -70.7167},
        {"comuna": "Quillota", "lat": -32.8833, "lon": -71.2333},
        {"comuna": "Quilpué", "lat": -33.0458, "lon": -71.4444},
        {"comuna": "Quintero", "lat": -32.7833, "lon": -71.5333},
        {"comuna": "Rinconada", "lat": -32.8333, "lon": -70.7167},
        {"comuna": "San Antonio", "lat": -33.5833, "lon": -71.6167},
        {"comuna": "San Esteban", "lat": -32.8167, "lon": -70.5833},
        {"comuna": "San Felipe", "lat": -32.7500, "lon": -70.7333},
        {"comuna": "Santa María", "lat": -32.7500, "lon": -70.6833},
        {"comuna": "Santo Domingo", "lat": -33.6167, "lon": -71.6167},
        {"comuna": "Valparaíso", "lat": -33.0472, "lon": -71.6127},
        {"comuna": "Villa Alemana", "lat": -33.0406, "lon": -71.3789},
        {"comuna": "Viña del Mar", "lat": -33.0245, "lon": -71.5518},
        {"comuna": "Zapallar", "lat": -32.5500, "lon": -71.4667}
    ]
    
    url = "https://power.larc.nasa.gov/api/temporal/daily/point"
    # Solicitamos los parámetros base de la NASA que cubren temperatura, humedad, radiación y precipitación
    parametros = "T2M,T2M_MAX,T2M_MIN,RH2M,ALLSKY_SFC_SW_DWN,PRECTOTCORR"
    
    fecha_inicio = inicio
    fecha_fin = fin
    
    todos_los_datos = []
    
    print(f"Iniciando descarga de variables NASA para las {len(comunas_valparaiso_completa)} comunas...")
    
    for item in comunas_valparaiso_completa:
        comuna = item["comuna"]
        lat = item["lat"]
        lon = item["lon"]
        
        print(f"-> Procesando comuna: {comuna}")
        
        query_params = {
            "parameters": parametros,
            "community": "RE",
            "longitude": lon,
            "latitude": lat,
            "start": fecha_inicio,
            "end": fecha_fin,
            "format": "JSON"
        }
        
        try:
            response = requests.get(url, params=query_params, timeout=120)
            response.raise_for_status()
            data = response.json()
            
            parametros_diarios = data["properties"]["parameter"]
            primer_parametro = list(parametros_diarios.keys())[0]
            fechas_keys = list(parametros_diarios[primer_parametro].keys())
            
            for fecha_str in fechas_keys:
                anio = int(fecha_str[:4])
                mes = int(fecha_str[4:6])
                dia = int(fecha_str[6:])
                fecha_formato = f"{anio}-{mes:02d}-{dia:02d}"
                
                t2m_max = parametros_diarios.get("T2M_MAX", {}).get(fecha_str)
                t2m_min = parametros_diarios.get("T2M_MIN", {}).get(fecha_str)
                t2m = parametros_diarios.get("T2M", {}).get(fecha_str)
                rad_kwh = parametros_diarios.get("ALLSKY_SFC_SW_DWN", {}).get(fecha_str)
                
                # Conversión de Radiación de kWh/m²/día a Wh/m² (E10000007)
                rad_wh = rad_kwh * 1000 if rad_kwh is not None else None
                
                fila = {
                    "Comuna": comuna,
                    "Región": "Región de Valparaíso",
                    "Año": anio,
                    "Mes": mes,
                    "Día": dia,
                    "Fecha Completa": fecha_formato,
                    "E10000001_Temperatura_maxima_absoluta (°C)": t2m_max, # Referencia máxima diaria
                    "E10000002_Temperatura_minima_absoluta (°C)": t2m_min, # Referencia mínima diaria
                    "E10000003_Temperatura_media (°C)": t2m,
                    "E10000004_Temperatura_maxima_media (°C)": t2m_max,
                    "E10000005_Temperatura_minima_media (°C)": t2m_min,
                    "E10000006_Humedad_relativa_media (%)": parametros_diarios.get("RH2M", {}).get(fecha_str),
                    "E10000007_Radiacion_global_media (Wh/m²)": rad_wh,
                    "E20105001_Cantidad_de_agua_caida (mm)": parametros_diarios.get("PRECTOTCORR", {}).get(fecha_str)
                }
                todos_los_datos.append(fila)
                
            time.sleep(0.5)
            
        except requests.exceptions.RequestException as e:
            raise RuntimeError(f"Error al conectar con la API para {comuna}: {e}") from e

    # Consolidar en un DataFrame
    df = pd.DataFrame(todos_los_datos)
    if df.empty:
        raise ValueError("NASA no devolvió observaciones")
    esperadas = pd.date_range(pd.to_datetime(inicio, format="%Y%m%d"), pd.to_datetime(fin, format="%Y%m%d"), freq="D")
    if df.duplicated(["Comuna", "Fecha Completa"]).any() or any(len(g) != len(esperadas) or set(pd.to_datetime(g["Fecha Completa"])) != set(esperadas) for _, g in df.groupby("Comuna")) or df["Comuna"].nunique() != len(comunas_valparaiso_completa):
        raise ValueError("Descarga NASA incompleta o con fechas duplicadas")
    nombre_excel = Path(__file__).resolve().parents[1] / "unificado" / "clima_valparaiso_variables_nasa_completas.xlsx"
    nombre_excel.parent.mkdir(parents=True, exist_ok=True)
    
    # Creación y formateo avanzado del Excel con openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Variables NASA Valparaíso"
    
    ws.views.sheetView[0].showGridLines = True
    
    headers = list(df.columns)
    ws.append(headers)
    
    for row in df.itertuples(index=False):
        ws.append(list(row))
        
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    zebra_fill = PatternFill(start_color="F9FAFB", end_color="F9FAFB", fill_type="solid")
    
    thin_border = Border(
        left=Side(style='thin', color='D3D3D3'),
        right=Side(style='thin', color='D3D3D3'),
        top=Side(style='thin', color='D3D3D3'),
        bottom=Side(style='thin', color='D3D3D3')
    )
    
    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.row_dimensions[1].height = 35
    
    for row_num in range(2, len(df) + 2):
        ws.row_dimensions[row_num].height = 20
        is_even = (row_num % 2 == 0)
        
        for col_num in range(1, len(headers) + 1):
            cell = ws.cell(row=row_num, column=col_num)
            cell.border = thin_border
            cell.font = Font(name="Calibri", size=11)
            
            if is_even:
                cell.fill = zebra_fill
                
            if col_num in [1, 2, 3, 4, 5, 6]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "#,##0.00"

    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 15)
        
    temporal = nombre_excel.with_name(nombre_excel.stem + ".tmp.xlsx")
    try:
        wb.save(temporal)
        temporal.replace(nombre_excel)
    finally:
        temporal.unlink(missing_ok=True)
    print(f"¡Proceso finalizado! Archivo guardado como '{nombre_excel}'.")
