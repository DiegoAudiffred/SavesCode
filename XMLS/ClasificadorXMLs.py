import os
import csv
import unicodedata
import joblib
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import re
from datetime import datetime
import pandas as pd
import sklearn
import sys       
import sklearn.feature_extraction.text
PLACEHOLDERS = {"", "SIN DATO", "SINDATO", "S/D", "SD", "N/D", "ND", "N APLICA", "N/A",
                "-", "QUIEN", "NO DISPONIBLE", "NO APLICA", "RESPONSABLE", "RESULTE"}

from sklearn.base import BaseEstimator, TransformerMixin
import re

class TextCleaner(BaseEstimator, TransformerMixin):
    def __init__(self):
        pass

    def fit(self, X, y=None):
        return self

    def transform(self, X):
        cleaned = []
        for text in X:
            if not isinstance(text, str):
                text = ""
            text = text.lower().strip()
            text = re.sub(r'\d+', '', text)
            text = re.sub(r'[^\w\s]', ' ', text)
            text = re.sub(r'\s+', ' ', text)
            cleaned.append(text)
        return cleaned

def _key_norm(s):
    if not s:
        return ""
    s2 = " ".join(s.split()).upper()
    s2 = unicodedata.normalize("NFKD", s2)
    return "".join(ch for ch in s2 if not unicodedata.combining(ch))

def is_placeholder(s):
    # acepta None, strings; normalize antes de comparar
    return _key_norm(str(s)) in PLACEHOLDERS
def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)
#Sin pipline
#clf = joblib.load(resource_path("modelo_instrucciones_pipeline.pkl"))
#vectorizer = joblib.load(resource_path("vectorizador_tfidf.pkl"))
#Con pipeline
modelo_pipeline = joblib.load(resource_path("modelo_instrucciones_pipeline.pkl"))

ns = {'ns': 'http://www.cnbv.gob.mx'}

# --- Funciones de extracción ---
def extraer_fecha_curp_complementarios(texto):
    if not texto or not texto.strip():
        return "", ""
    s = texto.strip()
    curp_match = re.search(r'\b([A-ZÑ]{4}\d{6}[HM][A-Z]{5}\d{2})\b', s, re.I)
    curp = curp_match.group(1).upper() if curp_match else ""
    fecha_nac = ""
    fecha_match = re.search(r'(\d{2}[\/\-]\d{2}[\/\-]\d{4})', s)
    if fecha_match:
        try:
            dt = datetime.strptime(fecha_match.group(1).replace('-', '/'), '%d/%m/%Y')
            fecha_nac = dt.strftime('%d/%m/%Y')
        except:
            pass
    else:
        rfc_match = re.search(r'\b[A-ZÑ]{3,4}(\d{6})\b', s, re.I)
        if rfc_match:
            yymmdd = rfc_match.group(1)
            yy = int(yymmdd[:2])
            mm = int(yymmdd[2:4])
            dd = int(yymmdd[4:6])
            year = 1900 + yy if yy > datetime.now().year % 100 else 2000 + yy
            try:
                dt = datetime(year, mm, dd)
                fecha_nac = dt.strftime('%d/%m/%Y')
            except:
                pass
    return fecha_nac, curp

def _norm(text):
    if not text:
        return ""
    return " ".join(text.split()).upper()

def _prefer_non_empty(a, b):
    return a if a and str(a).strip() else b


def procesar_xml(ruta_xml, modelo=None, keep_placeholders=False):

    try:
        tree = ET.parse(ruta_xml)
        root = tree.getroot()

        acuerdo_val = root.findtext(".//ns:Cnbv_Folio", default="", namespaces=ns).strip()
        oficio_uif_val = root.findtext(".//ns:Uif_NumeroOficio", default="", namespaces=ns).strip()
        oficio_cnbv_val = root.findtext(".//ns:Cnbv_NumeroOficio", default="", namespaces=ns).strip()
        expediente_cnbv_val = root.findtext(".//ns:Cnbv_NumeroExpediente", default="", namespaces=ns).strip()
        oficio_siara_val = root.findtext(".//ns:Cnbv_SolicitudSiara", default="", namespaces=ns).strip()
        anio_lpb_val = root.findtext(".//ns:Cnbv_OficioYear", default="", namespaces=ns).strip()
        fecha_pub_val = root.findtext(".//ns:Cnbv_FechaPublicacion", default="", namespaces=ns).strip()

        tipo_accion = ""
        texto_instruccion = root.findtext(".//ns:InstruccionesCuentasPorConocer", default="", namespaces=ns).strip()
        if texto_instruccion and modelo is not None:
          try:
              tipo_accion = modelo.predict([texto_instruccion])[0]
          except Exception as e:
              print(f"[error] predicción modelo: {e}")
              tipo_accion = ""
        #if texto_instruccion and modelo is not None and vectorizador is not None:
        #    try:
        #        X_vec = vectorizador.transform([texto_instruccion])
        #        tipo_accion = modelo.predict(X_vec)[0]
        #    except:
        #        tipo_accion = ""


        elementos_persona = []
        for sec in root.findall(".//ns:SolicitudEspecifica", ns):
            sec_id = sec.findtext("ns:SolicitudEspecificaId", default="", namespaces=ns)
            for p in sec.findall("ns:PersonasSolicitud", ns):
                elementos_persona.append((sec_id, p))

        PLACEHOLDERS = {"", "SIN DATO", "SINDATO", "S/D", "SD", "N/D", "ND", "N APLICA", "N/A",
                        "-", "QUIEN", "NO DISPONIBLE", "NO APLICA", "RESPONSABLE", "RESULTE"}

        def _key_norm(s):
            if not s:
                return ""
            s2 = " ".join(s.split()).upper()
            s2 = unicodedata.normalize("NFKD", s2)
            return "".join(ch for ch in s2 if not unicodedata.combining(ch))

        def is_placeholder(s):
            return _key_norm(s) in PLACEHOLDERS

        def valid_curp(c):
            return bool(re.match(r'^[A-ZÑ]{4}\d{6}[HM][A-Z]{5}\d{2}$', c)) if c else False

        mapa = {}
        unk_counter = 0
        print(f"[debug] procesar_xml: encontradas {len(elementos_persona)} PersonasSolicitud en SolicitudEspecifica")

        for sec_id, persona in elementos_persona:
            def txt_local(tag):
                val = persona.findtext(tag, default="", namespaces=ns)
                return val.strip() if val and val.strip() else ""

            persona_id = txt_local("ns:PersonaId") or persona.findtext("PersonaId") or ""
            def limpiar_texto_nombre(s):
                return s.replace(",", " ").strip() if s else ""
            
            nombre_raw = limpiar_texto_nombre(txt_local("ns:Nombre"))
            paterno_raw = limpiar_texto_nombre(txt_local("ns:Paterno"))
            materno_raw = limpiar_texto_nombre(txt_local("ns:Materno"))


            nombre_norm = _key_norm(nombre_raw)
            paterno_norm = _key_norm(paterno_raw)
            materno_norm = _key_norm(materno_raw)

            if is_placeholder(paterno_norm) or not paterno_norm.strip():
                paterno_raw = ""
            if is_placeholder(materno_norm) or not materno_norm.strip():
                materno_raw = ""

            if is_placeholder(nombre_norm) or not nombre_norm.strip():
                print(f"[debug] saltando personaId={persona_id} por nombre inválido")
                continue

            nombre_completo = " ".join([x for x in [nombre_raw.strip(), paterno_raw.strip(), materno_raw.strip()] if x]).strip()

            rfc_raw = txt_local("ns:Rfc")
            rfc_norm = _key_norm(rfc_raw)
            if rfc_norm == "SIN DATO":
                rfc_raw = "SIN DATO"
                rfc_norm = ""

            curp_raw = ""
            cnode = persona.find("ns:Curp", ns) or persona.find("ns:CURP", ns) or persona.find("Curp") or persona.find("CURP")
            if cnode is not None and cnode.text and cnode.text.strip():
                curp_raw = cnode.text.strip()

            complementarios_text = txt_local("ns:Complementarios") or persona.findtext("Complementarios", default="") or ""
            complementarios_text = complementarios_text.strip()
            fecha_nac_compl, curp_compl = extraer_fecha_curp_complementarios(complementarios_text)
            if not curp_raw and curp_compl:
                curp_raw = curp_compl

            fecha_nac_raw = txt_local("ns:FechaNacimiento") or persona.findtext("FechaNacimiento", default="") or ""
            fecha_nac_raw = _prefer_non_empty(fecha_nac_raw.strip(), fecha_nac_compl)

            curp_raw = curp_raw or ""
            curp_norm = curp_raw.strip().upper()
            nombre_completo = " ".join([x for x in [nombre_raw.strip(), paterno_raw.strip(), materno_raw.strip()] if x]).strip()

            print(f"[debug] sec={sec_id} personaId={persona_id} nombre='{nombre_completo}' rfc='{rfc_raw}' curp='{curp_raw}' fecha_nac='{fecha_nac_raw}'")

            if not keep_placeholders and is_placeholder(nombre_completo) and is_placeholder(rfc_raw) and is_placeholder(curp_raw):
                print(f"[debug] saltando personaId={persona_id} por placeholders")
                continue

            if valid_curp(curp_norm):
                clave = ("CURP", curp_norm)
            elif rfc_norm and not is_placeholder(rfc_norm):
                clave = ("RFC", rfc_norm)
            elif not is_placeholder(nombre_completo):
                clave = ("NAME", _key_norm(nombre_raw), _key_norm(paterno_raw), _key_norm(materno_raw), fecha_nac_raw or "")
            else:
                clave = ("UNK", unk_counter)
                unk_counter += 1

            fila = [
                nombre_completo, fecha_nac_raw, rfc_raw, curp_raw,
                fecha_pub_val, acuerdo_val, oficio_uif_val, oficio_cnbv_val,
                oficio_siara_val, anio_lpb_val, tipo_accion, expediente_cnbv_val
            ]

            if clave in mapa:
                existente = mapa[clave]
                for i in range(len(fila)):
                    existente[i] = _prefer_non_empty(fila[i], existente[i])
                print(f"[debug] fusionando clave={clave}")
            else:
                mapa[clave] = fila
                print(f"[debug] agregado clave={clave}")

        resultado = list(mapa.values())
        print(f"[debug] procesar_xml: resultado final con {len(resultado)} filas")
        return resultado

    except Exception as e:
        print(f"[error] procesar_xml: {e}")
        return [[f"Error: {str(e)}"] * 12]

# --- Interfaz y Treeview ---
root = tk.Tk()
root.title("Clasificador de XMLs")
root.geometry("1200x500")

columnas = [
    "Nombre", "F.Nacimiento", "RFC", "CURP",
    "F.Publicación", "Folio", "Oficio UIF", "Oficio CNBV",
    "Oficio SIARA", "Año LPB", "Acción", "Expediente CNBV"
]

treeview = ttk.Treeview(root, columns=columnas, show="headings", selectmode="browse")
for col in columnas:
    treeview.heading(col, text=col)
    treeview.column(col, width=100, minwidth=100, stretch=False)

treeview.pack(fill=tk.BOTH, expand=True)

def insertar_o_fusionar_fila_en_treeview(fila):
    """
    Reglas:
    - Merge por RFC solo si RFC es válido (formato RFC).
    - Merge por CURP solo si CURP es válido (formato CURP).
    - Si ninguno es válido -> insertar siempre (no bloquear).
    """
    nombre_in, fecha_nac_in, rfc_in, curp_in, fecha_pub_in, acuerdo_in, oficio_uif_in, oficio_cnbv_in, oficio_siara_in, anio_in, tipo_acc_in, expediente_in = fila

    nombre_norm = _norm(nombre_in)
    rfc_raw = (rfc_in or "").strip()
    rfc_norm_display = _norm(rfc_raw)
    curp_raw = (curp_in or "").strip().upper()

    def _valid_rfc(r):
        return bool(re.match(r'^[A-ZÑ&]{3,4}\d{6}[A-Z0-9]{3}$', (r or '').strip(), re.I))

    def _valid_curp(c):
        return bool(re.match(r'^[A-ZÑ]{4}\d{6}[HM][A-Z]{5}\d{2}$', (c or '').strip(), re.I))

    rfc_es_valido = _valid_rfc(rfc_raw)
    curp_es_valida = _valid_curp(curp_raw)

    if rfc_es_valido:
        for row_id in treeview.get_children():
            vals = treeview.item(row_id)["values"]
            existing_rfc = vals[2] if len(vals) > 2 else ""
            if rfc_norm_display == _norm(existing_rfc):
                nuevos = [_prefer_non_empty(x, y) for x, y in zip(fila, vals)]
                treeview.item(row_id, values=nuevos)
                print(f"[debug insertar] fusionado por RFC: '{nombre_in}' -> RFC={rfc_norm_display}")
                root.update_idletasks()
                return

    if curp_es_valida:
        for row_id in treeview.get_children():
            vals = treeview.item(row_id)["values"]
            existing_curp = (vals[3] if len(vals) > 3 else "") or ""
            if existing_curp.strip().upper() == curp_raw:
                nuevos = [_prefer_non_empty(x, y) for x, y in zip(fila, vals)]
                treeview.item(row_id, values=nuevos)
                print(f"[debug insertar] fusionado por CURP: '{nombre_in}' -> CURP={curp_raw}")
                root.update_idletasks()
                return

    treeview.insert("", tk.END, values=fila)
    print(f"[debug insertar] insertada fila: '{nombre_in}' RFC='{rfc_raw if rfc_raw else ''}' CURP='{curp_raw if curp_raw else ''}'")
    root.update_idletasks()




def cargar_archivos():
    rutas = filedialog.askopenfilenames(title="Selecciona archivos XML", filetypes=[("Archivos XML", "*.xml")])
    if not rutas:
        return
    for i in treeview.get_children():
        treeview.delete(i)
    for ruta in rutas:
        #filas = procesar_xml(ruta, clf, vectorizer)

        filas = procesar_xml(ruta, modelo_pipeline)
        for fila in filas:
            print("DBG antes insert:", fila)
            insertar_o_fusionar_fila_en_treeview(fila)
    print("DBG total filas treeview:", len(treeview.get_children()))

def quitar_acentos(texto):
    if isinstance(texto, str):
        texto = texto.replace("ñ", "__ene_min__").replace("Ñ", "__ene_may__")

        texto = unicodedata.normalize('NFKD', texto)
        texto = texto.encode('ASCII', 'ignore').decode('ASCII')

        texto = texto.replace("__ene_min__", "ñ").replace("__ene_may__", "Ñ")
    return texto

def exportar_csv():
    ruta_base = r"\\192.168.0.96\Servidor$$\Kepler\CSVsPLD"
    fecha_hoy = datetime.now().strftime("%Y%m%d")
    nombre_archivo = f"pldlayout_{fecha_hoy}.csv"
    ruta_completa = os.path.join(ruta_base, nombre_archivo)

    if not treeview.get_children():
        messagebox.showwarning("Atención", "No hay datos para exportar")
        return

    os.makedirs(ruta_base, exist_ok=True)

    columnas_header = [quitar_acentos(treeview.heading(col)["text"]) for col in treeview["columns"]]

    with open(ruta_completa, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        for row_id in treeview.get_children():
            valores = [quitar_acentos(str(v)) for v in treeview.item(row_id)["values"]]
            writer.writerow(valores)

    messagebox.showinfo("Éxito", f"Datos exportados correctamente a:\n{ruta_completa}")



def exportar_excel():
    if not treeview.get_children():
        messagebox.showwarning("Atención", "No hay datos para exportar")
        return
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], title="Guardar como")
    if not ruta:
        return
    columnas_header = [treeview.heading(col)["text"] for col in treeview["columns"]]
    datos = [treeview.item(row_id)["values"] for row_id in treeview.get_children()]
    df = pd.DataFrame(datos, columns=columnas_header)
    try:
        df.to_excel(ruta, index=False)
        messagebox.showinfo("Éxito", f"Datos exportados a {ruta}")
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo exportar a Excel: {e}")

def eliminar_fila(event):
    item = treeview.identify_row(event.y)
    if item:
        nombre = treeview.item(item)["values"][0]
        if messagebox.askyesno("Eliminar", f"¿Deseas eliminar a {nombre}?"):
            treeview.delete(item)

def limpiar_pantalla():
    if messagebox.askyesno("Eliminar", f"¿Deseas limpiar toda la pantalla?"):
        for i in treeview.get_children():
            treeview.delete(i)

frame_btn = tk.Frame(root)
frame_btn.pack(fill=tk.X, pady=5)

btn_cargar = tk.Button(frame_btn, text="Subir XML(s)", command=cargar_archivos)
btn_cargar.pack(side=tk.LEFT, padx=10)

btn_exportar = tk.Button(frame_btn, text="Exportar a CSV", command=exportar_csv)
btn_exportar.pack(side=tk.LEFT, padx=10)

btn_exportar_excel = tk.Button(frame_btn, text="Exportar a Excel", command=exportar_excel)
btn_exportar_excel.pack(side=tk.LEFT, padx=10)

btn_limpiar = tk.Button(frame_btn, text="Limpiar pantalla", command=limpiar_pantalla)
btn_limpiar.pack(side=tk.RIGHT, padx=10)

treeview.bind("<Double-1>", eliminar_fila)

root.mainloop()


#pyinstaller --noconfirm --onefile --windowed --icon=file.ico  --add-data "modelo_accion.pkl;." --add-data "vectorizador_tfidf.pkl;." .\ClasificadorXMLs.py
#pyinstaller --noconfirm --onefile --windowed --icon=file.ico  --add-data "modelo_instrucciones_pipeline.pkl;." .\ClasificadorXMLs.py
