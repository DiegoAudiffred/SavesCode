import os
import csv
import shutil
import unicodedata
import xml.etree.ElementTree as ET
from datetime import date
from tkinter import Tk, filedialog
import re

ns = {"ns": "http://www.cnbv.gob.mx"}
ruta_base = r"\\192.168.0.96\xml$"
carpeta_hoy = os.path.join(ruta_base, date.today().strftime("%Y-%m-%d"))

def extraer_datos_complementarios(texto):
    fecha_nac = ""
    curp_comp = ""

    if texto:
        match_fecha = re.search(r"F\. de N\. (\d{2}/\d{2}/\d{4})", texto)
        if match_fecha:
            fecha_nac = match_fecha.group(1)

        match_curp = re.search(r"CURP\s+([A-Z0-9]{18})", texto)
        if match_curp:
            curp_comp = match_curp.group(1)

    return fecha_nac, curp_comp

def determinar_accion(accion_val, instrucciones):
    accion_val_lower = accion_val.lower().strip()
    instrucciones_lower = instrucciones.lower().strip()

    if "requerimiento de información" in accion_val_lower:
        return "1"#DAR INFORMACIÓN

    if "lista de personas bloqueadas" in accion_val_lower:
        if any(frase in instrucciones_lower for frase in [
            #"se elimina",
            #"dejar sin efectos",
            #"quitar",
            #"remover",
            "imposibilitar",
            "suspender"
        ]):
            return "2"#  QUITAR DE LISTA NEGRA
        else:
            #desincorporación 
            return "3"# AGREGAR A LISTA NEGRA

    return "DESCONOCIDO"


def procesar_xmls(ruta_destino):
    datos_csv = []
    archivos_xml = [f for f in os.listdir(ruta_destino) if f.lower().endswith('.xml')]

    for archivo in archivos_xml:
        ruta_archivo = os.path.join(ruta_destino, archivo)
        try:
            tree = ET.parse(ruta_archivo)
            root = tree.getroot()

            fecha_pub = root.find(".//ns:Cnbv_FechaPublicacion", ns)
            if fecha_pub is not None and fecha_pub.text:
                try:
                    fecha_pub_val = date.fromisoformat(fecha_pub.text.strip()).strftime("%d/%m/%Y")
                except ValueError:
                    fecha_pub_val = fecha_pub.text.strip()
            else:
                fecha_pub_val = ""

            acuerdo = root.find(".//ns:Cnbv_Acuerdo", ns)
            acuerdo_val = acuerdo.text.strip() if acuerdo is not None and acuerdo.text else ""

            oficio_uif = root.find(".//ns:Uif_NumeroOficio", ns)
            oficio_uif_val = oficio_uif.text.strip() if oficio_uif is not None and oficio_uif.text else ""

            oficio_cnbv = root.find(".//ns:Cnbv_NumeroOficio", ns)
            oficio_cnbv_val = oficio_cnbv.text.strip() if oficio_cnbv is not None and oficio_cnbv.text else ""
            
            expediente_cnbv = root.find(".//ns:Cnbv_NumeroExpediente", ns)
            expediente_cnbv_val = expediente_cnbv.text.strip() if expediente_cnbv is not None and expediente_cnbv.text else ""

            oficio_siara = root.find(".//ns:Cnbv_SolicitudSiara", ns)
            oficio_siara_val = oficio_siara.text.strip() if oficio_siara is not None and oficio_siara.text else ""

            anio_lpb = root.find(".//ns:Cnbv_OficioYear", ns)
            anio_lpb_val = anio_lpb.text.strip() if anio_lpb is not None and anio_lpb.text else ""

            accion = root.find(".//ns:Referencia", ns)
            accion_val = accion.text.strip() if accion is not None and accion.text else ""

            instrucciones = root.find(".//ns:InstruccionesCuentasPorConocer", ns)
            instrucciones_val = instrucciones.text.strip() if instrucciones is not None and instrucciones.text else ""

            tipo_accion = determinar_accion(accion_val, instrucciones_val)

            personas = root.findall(".//ns:PersonasSolicitud", ns)
            for persona in personas:
                paterno = persona.find("ns:Paterno", ns)
                materno = persona.find("ns:Materno", ns)
                nombre = persona.find("ns:Nombre", ns)

                def limpiar_texto(texto):
                    if not texto:
                        return ""
                    texto = unicodedata.normalize('NFD', texto)
                    texto = ''.join(c for c in texto if unicodedata.category(c) != 'Mn')
                    texto = re.sub(r'[^\w\s]', '', texto.strip())
                    return texto

                paterno_val = limpiar_texto(paterno.text if paterno is not None else "")
                materno_val = limpiar_texto(materno.text if materno is not None else "")
                nombre_val = limpiar_texto(nombre.text if nombre is not None else "")
                nombre_completo = f"{nombre_val} {paterno_val} {materno_val}".strip()

                rfc = persona.find("ns:Rfc", ns)
                rfc_val = rfc.text.strip() if rfc is not None and rfc.text else ""

                complementarios = persona.find("ns:Complementarios", ns)
                fecha_nac, curp_val = ("", "")
                if complementarios is not None and complementarios.text:
                    fecha_nac, curp_val = extraer_datos_complementarios(complementarios.text.strip())

                datos_csv.append([
                    nombre_completo,
                    fecha_nac,
                    rfc_val,
                    curp_val,
                    fecha_pub_val,
                    acuerdo_val,
                    oficio_uif_val,
                    oficio_cnbv_val,
                    oficio_siara_val,
                    anio_lpb_val,
                    tipo_accion,
                    expediente_cnbv_val
                ])

        except ET.ParseError:
            print(f"Error al leer el archivo XML: {archivo}")

    ruta_csv = os.path.join(ruta_destino, "personas.csv")
    with open(ruta_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerows(datos_csv)

    print(f"CSV generado con {len(datos_csv)} registros en: {ruta_csv}")

if __name__ == "__main__":
    os.makedirs(carpeta_hoy, exist_ok=True)

    Tk().withdraw()
    archivos_seleccionados = filedialog.askopenfilenames(
        title="Selecciona archivos XML",
        filetypes=[("Archivos XML", "*.xml")]
    )

    if archivos_seleccionados:
        for archivo in archivos_seleccionados:
            nombre_archivo = os.path.basename(archivo)
            destino_archivo = os.path.join(carpeta_hoy, nombre_archivo)

            if not os.path.exists(destino_archivo):
                shutil.copy2(archivo, destino_archivo)
                print(f"Archivo copiado: {nombre_archivo}")
            else:
                print(f"Archivo repetido (omitido): {nombre_archivo}")

    procesar_xmls(carpeta_hoy)
