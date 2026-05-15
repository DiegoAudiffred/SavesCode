import requests
import json
from datetime import datetime, timedelta
import schedule
import time
import os

def fetch_bmx_data(series_ids):
    token = "4049c43fe432dfdb1da0ce86d7c5136a1100bfe951fc7f54824bbd1ade5dc079"
    url = f"https://www.banxico.org.mx/SieAPIRest/service/v1/series/{','.join(series_ids)}/datos/oportuno"
    headers = {
        "Accept": "application/json",
        "Bmx-Token": token,
        "Accept-Encoding": "gzip"
    }
    try:
        response = requests.get(url, headers=headers)
        if response.status_code == 200:
            return response.json()['bmx']['series']
    except Exception as e:
        print(f"Error en fetch_bmx_data: {e}")
    return []

def fetch_bmx_udis(serie_id, fecha):
    token = "4049c43fe432dfdb1da0ce86d7c5136a1100bfe951fc7f54824bbd1ade5dc079"
    url = f"https://www.banxico.org.mx/SieAPIRest/service/v1/series/{serie_id}/datos/{fecha}/{fecha}"
    headers = {
        "Accept": "application/json",
        "Bmx-Token": token,
        "Accept-Encoding": "gzip"
    }
    try:
        response = requests.get(url, headers=headers)
        if response.status_code == 200:
            return response.json()['bmx']['series']
    except Exception as e:
        print(f"Error en fetch_bmx_udis: {e}")
    return []

def safe_write(filename, content):
    if not os.path.exists(filename):
        with open(filename, "w") as f:
            f.write(content)
        print(f"Archivo local creado: {filename}")
    else:
        print(f"El archivo local ya existe: {filename}")

def job_morning():
    print(f"--- Iniciando job_morning: {datetime.now()} ---")
    hoy_dt = datetime.now()
    if hoy_dt.weekday() >= 5:
        print("Es fin de semana, saltando ejecución.")
        return
    
    formato_hoy = hoy_dt.strftime('%d%m%Y')
    fecha_iso = hoy_dt.strftime('%Y-%m-%d')
    
    series_normales = fetch_bmx_data(['SF343410', 'SF355632'])
    serie_udis = fetch_bmx_udis('SP68257', fecha_iso)
    todas_las_series = series_normales + serie_udis
    
    for s in todas_las_series:
        if 'datos' not in s:
            continue
            
        id_serie = s['idSerie']
        valor_dato = "{:.6f}".format(float(s['datos'][0]['dato']))
        valor_fecha = s['datos'][0]['fecha']
        fecha_corta = valor_fecha[:6] + valor_fecha[8:10]

        if id_serie == 'SF343410':
            safe_write(f"CierreJornada_{formato_hoy}.txt", valor_dato)
            safe_write(f"CierreJornadaFecha_{formato_hoy}.txt", fecha_corta)

        elif id_serie == 'SF355632':
            safe_write(f"TIIEFondeo_{formato_hoy}.txt", valor_dato)
            safe_write(f"TIIEFondeoFecha_{formato_hoy}.txt", fecha_corta)
            fecha_dt = datetime.strptime(fecha_corta, '%d/%m/%y')
            fecha_archivo = fecha_dt.strftime('%d%m%y')
            nombre_TIIEF_intranet = f"TIIEF{fecha_archivo}.txt"
            #ruta_completa = os.path.join(r"C:\IntranetUCG\BANXICO\TIIEF", nombre_TIIEF_intranet)
            #if not os.path.exists(ruta_completa):
            #    with open(ruta_completa, "w") as f:
            #        f.write(valor_dato)
            #    print(f"Archivo INTRANET creado: {ruta_completa}")
            #else:
            #    print(f"El archivo INTRANET ya existe: {ruta_completa}")

        elif id_serie == 'SP68257':
            safe_write(f"Udis_{formato_hoy}.txt", valor_dato)
            safe_write(f"UdisFecha_{formato_hoy}.txt", fecha_corta)
            fecha_dt = datetime.strptime(fecha_corta, '%d/%m/%y')
            fecha_archivo = fecha_dt.strftime('%d%m%y')
            nombre_UDIS_intranet = f"UDIS{fecha_archivo}.txt"
            #ruta_completa = os.path.join(r"C:\IntranetUCG\BANXICO\UDIS", nombre_UDIS_intranet)
            #if not os.path.exists(ruta_completa):
            #    with open(ruta_completa, "w") as f:
            #        f.write(valor_dato)
            #    print(f"Archivo INTRANET creado: {ruta_completa}")
            #else:
            #    print(f"El archivo INTRANET ya existe: {ruta_completa}")

def job_afternoon():
    print(f"--- Iniciando job_afternoon: {datetime.now()} ---")
    hoy_dt = datetime.now()
    if hoy_dt.weekday() >= 5:
        print("Es fin de semana, saltando ejecución.")
        return
    
    formato_hoy = hoy_dt.strftime('%d%m%Y')
    series_raw = fetch_bmx_data(['SF60653', 'SF43718', 'SF43936', 'SF43783'])
    
    datos_procesados = {}
    for s in series_raw:
        if 'datos' in s:
            id_s = s['idSerie']
            val = "{:.6f}".format(float(s['datos'][0]['dato']))
            fec = s['datos'][0]['fecha']
            fec_corta = fec[:6] + fec[8:10]
            datos_procesados[id_s] = {'valor': val, 'fecha_corta': fec_corta}

    if 'SF60653' in datos_procesados:
        fix = datos_procesados['SF60653']
        safe_write(f"TipodeCambioFecha_{formato_hoy}.txt", fix['fecha_corta'])
        
        if 'SF43718' in datos_procesados:
            dolar = datos_procesados['SF43718']
            safe_write(f"TipodeCambio_{formato_hoy}.txt", dolar['valor'])
            
            fecha_dt = datetime.strptime(fix['fecha_corta'], '%d/%m/%y')
            fecha_archivo = fecha_dt.strftime('%d%m%y')
            nombre_dolar_intranet = f"DOLAR{fecha_archivo}.txt"
            #ruta_dolar = os.path.join(r"C:\IntranetUCG\BANXICO\DOLAR", nombre_dolar_intranet)
            #if not os.path.exists(ruta_dolar):
            #    with open(ruta_dolar, "w") as f:
            #        f.write(dolar['valor'])
            #    print(f"Archivo INTRANET creado (DOLAR con fecha FIX): {ruta_dolar}")
            #else:
            #    print(f"El archivo DOLAR ya existe en intranet: {ruta_dolar}")

    if 'SF43936' in datos_procesados:
        cetes = datos_procesados['SF43936']
        safe_write(f"CETES_{formato_hoy}.txt", cetes['valor'])
        safe_write(f"CETESFecha_{formato_hoy}.txt", cetes['fecha_corta'])
        
        fecha_dt = datetime.strptime(cetes['fecha_corta'], '%d/%m/%y')
        fecha_ayer = fecha_dt - timedelta(days=1)
        fecha_archivo = fecha_ayer.strftime('%y%m%d')
        ruta_cetes = os.path.join(r"C:\IntranetUCG\BANXICO\CETES", f"CETES{fecha_archivo}.txt")
       
        #if not os.path.exists(ruta_cetes):
        #    with open(ruta_cetes, "w") as f:
        #        f.write(cetes['valor'])
        #    print(f"Archivo INTRANET creado (CETES fecha-1): {ruta_cetes}")
        #else:
        #    print(f"El archivo CETES ya existe en intranet: {ruta_cetes}")

    if 'SF43783' in datos_procesados:
        tiie = datos_procesados['SF43783']
        safe_write(f"TIIE_28_{formato_hoy}.txt", tiie['valor'])
        safe_write(f"TIIE_28Fecha_{formato_hoy}.txt", tiie['fecha_corta'])
        
        fecha_archivo = datetime.strptime(tiie['fecha_corta'], '%d/%m/%y').strftime('%d%m%y')
        ruta_tiie = os.path.join(r"C:\IntranetUCG\BANXICO\TIIE", f"TIIE{fecha_archivo}.txt")

        #if not os.path.exists(ruta_tiie):
        #    with open(ruta_tiie, "w") as f:
        #        f.write(tiie['valor'])
        #    print(f"Archivo INTRANET creado: {ruta_tiie}")
        #else:
        #    print(f"El archivo TIIE ya existe en intranet: {ruta_tiie}")

if __name__ == "__main__":
    print("Iniciando servicio de Banxico...")
    job_morning()   
    job_afternoon()
    schedule.every().day.at("07:00").do(job_morning)
    schedule.every().day.at("14:00").do(job_afternoon)
    while True:
        schedule.run_pending()
        time.sleep(30)