import os
import csv
import shutil
import unicodedata
import xml.etree.ElementTree as ET
from datetime import date
from tkinter import Tk, filedialog, Frame, Label, Entry, Button, messagebox
import re

ns = {"ns": "http://www.cnbv.gob.mx"}
ruta_base = r"\\192.168.0.96\xml$"
carpeta_hoy = os.path.join(ruta_base, date.today().strftime("%Y-%m-%d"))


HEADER = [
    "Nombre completo",
    "Fecha nacimiento",
    "RFC",
    "CURP",
    "Fecha publicación",
    "Acuerdo",
    "Oficio UIF",
    "Oficio CNBV",
    "Oficio SIARA",
    "Año LPB",
    "Tipo acción",
    "Expediente CNBV",
]


datos_manual = []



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
    accion_val_lower = (accion_val or "").lower().strip()
    instrucciones_lower = (instrucciones or "").lower().strip()

    if "requerimiento de información" in accion_val_lower:
        return "1"  # DAR INFORMACIÓN

    if "lista de personas bloqueadas" in accion_val_lower:
        if any(frase in instrucciones_lower for frase in ["imposibilitar", "suspender"]):
            return "2"  # QUITAR DE LISTA NEGRA
        else:
            return "3"  # AGREGAR A LISTA NEGRA

    return "DESCONOCIDO"


def limpiar_texto(texto):
    if not texto:
        return ""
    texto = unicodedata.normalize("NFD", texto)
    texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
    texto = re.sub(r"[^\w\s]", "", texto.strip())
    return texto


def leer_csv_existente(ruta_csv):

    if not os.path.exists(ruta_csv):
        return []
    filas = []
    with open(ruta_csv, "r", newline="", encoding="utf-8") as f:
        reader = csv.reader(f)
        for i, row in enumerate(reader):
            if i == 0 and row == HEADER:
                
                continue
            if row:
                filas.append(row)
    return filas


def escribir_csv_final(ruta_destino, filas):

    os.makedirs(ruta_destino, exist_ok=True)
    ruta_csv = os.path.join(ruta_destino, "personas.csv")
    with open(ruta_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(HEADER)
        writer.writerows(filas)
    return ruta_csv


def combinar_sin_duplicados(*listas):

    vistos = set()
    salida = []
    for lista in listas:
        for fila in lista:
            clave = tuple(fila)
            if clave not in vistos:
                vistos.add(clave)
                salida.append(fila)
    return salida



def leer_xmls_a_filas(ruta_destino):

    filas = []
    archivos_xml = [f for f in os.listdir(ruta_destino) if f.lower().endswith(".xml")]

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
                paterno_val = limpiar_texto(persona.find("ns:Paterno", ns).text if persona.find("ns:Paterno", ns) is not None else "")
                materno_val = limpiar_texto(persona.find("ns:Materno", ns).text if persona.find("ns:Materno", ns) is not None else "")
                nombre_val = limpiar_texto(persona.find("ns:Nombre", ns).text if persona.find("ns:Nombre", ns) is not None else "")
                nombre_completo = f"{nombre_val} {paterno_val} {materno_val}".strip()

                rfc = persona.find("ns:Rfc", ns)
                rfc_val = rfc.text.strip() if rfc is not None and rfc.text else ""

                complementarios = persona.find("ns:Complementarios", ns)
                fecha_nac, curp_val = ("", "")
                if complementarios is not None and complementarios.text:
                    fecha_nac, curp_val = extraer_datos_complementarios(complementarios.text.strip())

                filas.append([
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
                    expediente_cnbv_val,
                ])

        except ET.ParseError:
            print(f"Error al leer el archivo XML: {archivo}")

    return filas


def agregar_manual(campos):

    fila = [
        campos["nombre"].get().strip(),
        campos["fecha_nac"].get().strip(),
        campos["rfc"].get().strip(),
        campos["curp"].get().strip(),
        date.today().strftime("%d/%m/%Y"), 
        campos["acuerdo"].get().strip(),
        campos["oficio_uif"].get().strip(),
        campos["oficio_cnbv"].get().strip(),
        campos["oficio_siara"].get().strip(),
        campos["anio_lpb"].get().strip(),
        campos["tipo_accion"].get().strip(),
        campos["expediente"].get().strip(),
    ]
    datos_manual.append(fila)
    messagebox.showinfo("Guardado", "Registro manual agregado.")


    for entry in campos.values():
        entry.delete(0, "end")


def generar_csv_final():

    os.makedirs(carpeta_hoy, exist_ok=True)
    ruta_csv = os.path.join(carpeta_hoy, "personas.csv")

    existentes = leer_csv_existente(ruta_csv)
    de_xml = leer_xmls_a_filas(carpeta_hoy)
    final = combinar_sin_duplicados(existentes, datos_manual, de_xml)

    ruta = escribir_csv_final(carpeta_hoy, final)
    messagebox.showinfo("Proceso terminado", f"CSV generado con {len(final)} registros en:\n{ruta}")


def seleccionar_archivos():

    archivos_seleccionados = filedialog.askopenfilenames(
        title="Selecciona archivos XML",
        filetypes=[("Archivos XML", "*.xml")]
    )
    os.makedirs(carpeta_hoy, exist_ok=True)

    if archivos_seleccionados:
        for archivo in archivos_seleccionados:
            destino_archivo = os.path.join(carpeta_hoy, os.path.basename(archivo))
            if not os.path.exists(destino_archivo):
                shutil.copy2(archivo, destino_archivo)

    generar_csv_final()


# ===== Interfaz =====
def interfaz():
    root = Tk()
    root.title("Procesar XML + Datos Manuales")

    # formulario 
    frame_izq = Frame(root, padx=10, pady=10)
    frame_izq.pack(side="left", fill="y")


    campos = {
        "nombre": None,
        "fecha_nac": None,
        "rfc": None,
        "curp": None,
        "acuerdo": None,
        "oficio_uif": None,
        "oficio_cnbv": None,
        "oficio_siara": None,
        "anio_lpb": None,
        "tipo_accion": None,
        "expediente": None,
    }

    etiquetas = {
        "nombre": "Nombre completo",
        "fecha_nac": "Fecha nacimiento (dd/mm/yyyy)",
        "rfc": "RFC",
        "curp": "CURP",
        "acuerdo": "Acuerdo",
        "oficio_uif": "Oficio UIF",
        "oficio_cnbv": "Oficio CNBV",
        "oficio_siara": "Oficio SIARA",
        "anio_lpb": "Año LPB",
        "tipo_accion": "Tipo acción (1,2,3)",
        "expediente": "Expediente",
    }

    for clave, titulo in etiquetas.items():
        Label(frame_izq, text=titulo).pack(anchor="w")
        entry = Entry(frame_izq, width=40)
        entry.pack()
        campos[clave] = entry

    Button(
        frame_izq,
        text="Agregar manual",
        command=lambda: agregar_manual(campos),
    ).pack(pady=8, fill="x")

    # acciones de archivos
    frame_der = Frame(root, padx=10, pady=10)
    frame_der.pack(side="right", fill="both", expand=True)

    Button(frame_der, text="Seleccionar XMLs", command=seleccionar_archivos).pack(pady=8, fill="x")
    Button(frame_der, text="Generar o Actualizar CSV", command=generar_csv_final).pack(pady=8, fill="x")

    root.mainloop()


if __name__ == "__main__":
    interfaz()
