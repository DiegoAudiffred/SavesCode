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
import sys 

from sklearn.base import BaseEstimator, TransformerMixin
from sklearn.linear_model import SGDClassifier
from sklearn.feature_extraction.text import HashingVectorizer
from sklearn.pipeline import Pipeline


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

            text = str(text).lower() 
            text = re.sub(r"[^a-záéíóúüñ0-9 ]", " ", text)
            text = re.sub(r"\s+", " ", text).strip()
            
            cleaned.append(text)
        return cleaned

MODELO_FILENAME = "modelo_instrucciones_incremental.pkl" 
DATASET_FILENAME = "dataset_instrucciones_new.xlsx" 

PLACEHOLDERS = {"", "SIN DATO", "SINDATO", "S/D", "SD", "N/D", "ND", "N APLICA", "N/A",
 "-", "QUIEN", "NO DISPONIBLE", "NO APLICA", "RESPONSABLE", "RESULTE"}
ns = {'ns': 'http://www.cnbv.gob.mx'}

#SGDClassifier + HashingVectorizer
try:
    def resource_path(relative_path):
        try:
            base_path = sys._MEIPASS
        except Exception:
            base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)
        
    modelo_pipeline = joblib.load(resource_path(MODELO_FILENAME))
    

    df_clases = pd.read_excel(resource_path(DATASET_FILENAME))
    CLASES_CONOCIDAS = sorted(df_clases["accion_manual"].dropna().unique().tolist())
    print(f"[INFO] Modelo incremental y clases iniciales cargadas. Clases: {CLASES_CONOCIDAS}")
except FileNotFoundError:
    messagebox.showerror("Error de Carga", 
                         f"No se encontró el modelo: {MODELO_FILENAME}. "
                         "Asegúrate de ejecutar el script de entrenamiento incremental inicial.")
    sys.exit()
except Exception as e:
    messagebox.showerror("Error de Carga", f"Error al cargar el modelo o dataset: {e}")
    sys.exit()


correcciones_cache = {} 


def _key_norm(s):
    if not s:
        return ""
    s2 = " ".join(str(s).split()).upper()
    s2 = unicodedata.normalize("NFKD", s2)
    return "".join(ch for ch in s2 if not unicodedata.combining(ch))

def is_placeholder(s):
    return _key_norm(str(s)) in PLACEHOLDERS


def entrenar_con_cache_incremental():
    """
    Usa el SGDClassifier del Pipeline cargado para entrenar incrementalmente
    con los datos de la caché y guarda el modelo actualizado.
    """
    global modelo_pipeline, CLASES_CONOCIDAS, correcciones_cache

    if not correcciones_cache:
        messagebox.showwarning("Atención", "No hay correcciones en caché para reentrenar.")
        return

    nuevas_instrucciones = []
    nuevas_acciones = []
    for instruccion, accion in correcciones_cache.values():
        nuevas_instrucciones.append(instruccion)
        nuevas_acciones.append(accion)
    
    X_nuevo = pd.Series(nuevas_instrucciones)
    y_nuevo = pd.Series(nuevas_acciones)

    try:
        cleaner = modelo_pipeline.named_steps['cleaner']
        vectorizer = modelo_pipeline.named_steps['vectorizer']
        
        X_clean = cleaner.transform(X_nuevo)
        X_vec = vectorizer.transform(X_clean)
        

        clases_actualizadas = sorted(list(set(modelo_pipeline.named_steps['clf'].classes_) | set(y_nuevo.unique())))

        modelo_pipeline.named_steps['clf'].partial_fit(
            X_vec, 
            y_nuevo, 
            classes=clases_actualizadas
        )
        

        joblib.dump(modelo_pipeline, resource_path(MODELO_FILENAME))
        

        CLASES_CONOCIDAS = clases_actualizadas
        num_correcciones = len(correcciones_cache)
        correcciones_cache = {}
        
        messagebox.showinfo("Éxito", f"Modelo reentrenado y guardado correctamente con {num_correcciones} correcciones.")
        
    except Exception as e:
        messagebox.showerror("Error", f"Error durante el reentrenamiento incremental: {e}")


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

        elementos_persona = []
        for sec in root.findall(".//ns:SolicitudEspecifica", ns):
            sec_id = sec.findtext("ns:SolicitudEspecificaId", default="", namespaces=ns)
            for p in sec.findall("ns:PersonasSolicitud", ns):
                elementos_persona.append((sec_id, p))

        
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
                oficio_siara_val, anio_lpb_val, tipo_accion, expediente_cnbv_val, 
                texto_instruccion 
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

        resultado_final = [fila[:-1] for fila in resultado]
        
        print(f"[debug] procesar_xml: resultado final con {len(resultado)} filas")
        return resultado


    except Exception as e:
        print(f"[error] procesar_xml: {e}")
        return [[f"Error: {str(e)}"] * 12 + [""]] 


root = tk.Tk()
root.title("Clasificador de XMLs (Incremental)")
root.geometry("1500x600")

columnas = ["Nombre", "F.Nacimiento", "RFC", "CURP",
"F.Publicación", "Folio", "Oficio UIF", "Oficio CNBV",
"Oficio SIARA", "Año LPB", "Acción", "Expediente CNBV"
]

treeview = ttk.Treeview(root, columns=columnas, show="headings", selectmode="browse")
for col in columnas:
    treeview.heading(col, text=col)
    treeview.column(col, width=120, minwidth=120, stretch=False)

treeview.pack(fill=tk.BOTH, expand=True)



def on_cell_edited(event):
    """Maneja la edición de la celda de Acción."""
    global correcciones_cache
    
    region = treeview.identify_region(event.x, event.y)
    if region != "cell":
        return

    col_id = treeview.identify_column(event.x)
    col_index = int(col_id.replace('#', '')) - 1
    

    if col_index != 10: 
        return

    item_id = treeview.focus()
    if not item_id:
        return

    current_value = treeview.item(item_id, 'values')[col_index]
    
    entry_edit = ttk.Entry(treeview, width=treeview.column(col_id, 'width'))
    entry_edit.insert(0, current_value)
    
    x, y, width, height = treeview.bbox(item_id, col_id)
    entry_edit.place(x=x, y=y, w=width, h=height)
    entry_edit.focus()

    def on_edit_finish(event=None):
        new_value = entry_edit.get().strip().upper()
        entry_edit.destroy()

        if new_value and new_value != current_value:
            valores = list(treeview.item(item_id, 'values'))
            valores[col_index] = new_value
            treeview.item(item_id, values=valores)
            

            instruccion_texto = treeview.set(item_id, "instruccion_oculta")
            
            if instruccion_texto:
                correcciones_cache[item_id] = (instruccion_texto, new_value)
                treeview.tag_configure("modificado", background='#FFFFE0') 
                treeview.item(item_id, tags=("modificado",))
                print(f"[CACHE] Agregado: '{instruccion_texto}' -> '{new_value}'")
            else:
                messagebox.showwarning("Atención", "No se encontró la instrucción original para guardar la corrección.")


    entry_edit.bind("<Return>", on_edit_finish)
    entry_edit.bind("<FocusOut>", on_edit_finish)

treeview.bind("<1>", on_cell_edited) 

def insertar_o_fusionar_fila_en_treeview(fila_completa):
    """ Inserta fila_completa (con 13 elementos) pero solo muestra los primeros 12. """
    nombre_in, fecha_nac_in, rfc_in, curp_in, fecha_pub_in, acuerdo_in, oficio_uif_in, oficio_cnbv_in, oficio_siara_in, anio_in, tipo_acc_in, expediente_in, instruccion_texto = fila_completa
    fila_display = fila_completa[:-1]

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
                nuevos = [_prefer_non_empty(x, y) for x, y in zip(fila_display, vals)]
                treeview.item(row_id, values=nuevos)
                print(f"[debug insertar] fusionado por RFC: '{nombre_in}' -> RFC={rfc_norm_display}")
                root.update_idletasks()
                return

    if curp_es_valida:
        for row_id in treeview.get_children():
            vals = treeview.item(row_id)["values"]
            existing_curp = (vals[3] if len(vals) > 3 else "") or ""
            if existing_curp.strip().upper() == curp_raw:
                nuevos = [_prefer_non_empty(x, y) for x, y in zip(fila_display, vals)]
                treeview.item(row_id, values=nuevos)
                print(f"[debug insertar] fusionado por CURP: '{nombre_in}' -> CURP={curp_raw}")
                root.update_idletasks()
                return

    new_id = treeview.insert("", tk.END, values=fila_display)
    treeview.set(new_id, "instruccion_oculta", instruccion_texto) 

    print(f"[debug insertar] insertada fila: '{nombre_in}' RFC='{rfc_raw if rfc_raw else ''}' CURP='{curp_raw if curp_raw else ''}' Instrucción='{instruccion_texto[:30]}...'")
    root.update_idletasks()
def cargar_archivos():
    global correcciones_cache
    rutas = filedialog.askopenfilenames(title="Selecciona archivos XML", filetypes=[("Archivos XML", "*.xml")])
    if not rutas:
        return
    for i in treeview.get_children():
        treeview.delete(i)
    
    correcciones_cache = {} 
    
    column_added = False
    if "instruccion_oculta" not in treeview["columns"]:
        treeview["columns"] = treeview["columns"] + ("instruccion_oculta",)
        
        treeview.column("instruccion_oculta", width=0, minwidth=0, stretch=False)
        treeview.heading("instruccion_oculta", text="") 
        
        column_added = True

    if column_added:

        visible_columns = ["Nombre", "F.Nacimiento", "RFC", "CURP",
                           "F.Publicación", "Folio", "Oficio UIF", "Oficio CNBV",
                           "Oficio SIARA", "Año LPB", "Acción", "Expediente CNBV"]
                           
        for col in visible_columns:
            treeview.heading(col, text=col)
            treeview.column(col, width=120, minwidth=120, stretch=False)
            
    for ruta in rutas:
        filas = procesar_xml(ruta, modelo_pipeline) 
        for fila in filas:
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

    columnas_header = [quitar_acentos(treeview.heading(col)["text"]) for col in treeview["columns"] if col != "instruccion_oculta"]

    with open(ruta_completa, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        for row_id in treeview.get_children():
            valores_full = treeview.item(row_id)["values"]
            valores_visibles = valores_full[:12] 
            valores = [quitar_acentos(str(v)) for v in valores_visibles]
            writer.writerow(valores)

    messagebox.showinfo("Éxito", f"Datos exportados correctamente a:\n{ruta_completa}")

def exportar_excel():
    if not treeview.get_children():
        messagebox.showwarning("Atención", "No hay datos para exportar")
        return
    ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], title="Guardar como")
    if not ruta:
        return
    
    columnas_header = [treeview.heading(col)["text"] for col in treeview["columns"] if col != "instruccion_oculta"]
    
    datos = []
    for row_id in treeview.get_children():
        valores_full = treeview.item(row_id)["values"]
        datos.append(valores_full[:12]) 
        
    df = pd.DataFrame(datos, columns=columnas_header)
    try:
        df.to_excel(ruta, index=False)
        messagebox.showinfo("Éxito", f"Datos exportados a {ruta}")
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo exportar a Excel: {e}")

def eliminar_fila(event):
   
    item = treeview.identify_row(event.y)
    if item:
        if item in correcciones_cache:
            del correcciones_cache[item]
            print(f"[CACHE] Eliminado item {item} de la caché.")
        
        nombre = treeview.item(item)["values"][0]
        if messagebox.askyesno("Eliminar", f"¿Deseas eliminar a {nombre}?"):
            treeview.delete(item)

def limpiar_pantalla():
    global correcciones_cache
    if messagebox.askyesno("Eliminar", f"¿Deseas limpiar toda la pantalla? Esto borrará {len(correcciones_cache)} correcciones de la caché."):
        for i in treeview.get_children():
            treeview.delete(i)
        correcciones_cache = {} 

frame_btn = tk.Frame(root)
frame_btn.pack(fill=tk.X, pady=5)

btn_cargar = tk.Button(frame_btn, text="Subir XML(s)", command=cargar_archivos)
btn_cargar.pack(side=tk.LEFT, padx=10)

btn_exportar = tk.Button(frame_btn, text="Exportar a CSV", command=exportar_csv)
btn_exportar.pack(side=tk.LEFT, padx=10)

btn_exportar_excel = tk.Button(frame_btn, text="Exportar a Excel", command=exportar_excel)
btn_exportar_excel.pack(side=tk.LEFT, padx=10)

btn_reentrenar = tk.Button(frame_btn, text="REENTRENAR (Cache)", command=entrenar_con_cache_incremental, bg='red', fg='white')
btn_reentrenar.pack(side=tk.LEFT, padx=20)

btn_limpiar = tk.Button(frame_btn, text="Limpiar pantalla", command=limpiar_pantalla)
btn_limpiar.pack(side=tk.RIGHT, padx=10)


treeview.bind("<Double-1>", eliminar_fila)
root.mainloop()
#pyinstaller --onefile --windowed --icon=file.ico --add-data "modelo_instrucciones_incremental.pkl;." --add-data "dataset_instrucciones_new.xlsx;." .\ModeloAutoaprendizajeCodigo.py