import os
import tkinter as tk
from tkinter import ttk, messagebox
from docx import Document
from num2words import num2words
from datetime import datetime
import subprocess
import re
from copy import deepcopy

ruta_base = r"\\192.168.0.96\Servidor$$\XML\LayoutCartaMandato"

def listar_archivos():

    if not os.path.exists(ruta_base):
        return []


    archivos_filtrados = [f for f in os.listdir(ruta_base)
                          if f.lower().endswith(".txt") and f.startswith("LayoutCarta")]

    archivos_con_tiempo = []
    for f in archivos_filtrados:
        path = os.path.join(ruta_base, f)
        try:
            mod_time = os.path.getmtime(path)
            archivos_con_tiempo.append((mod_time, f))
        except OSError:
            continue
            
    archivos_con_tiempo.sort(key=lambda x: x[0], reverse=True)
    
    archivos_ordenados = [f[1] for f in archivos_con_tiempo]
    
    return archivos_ordenados[:10]

def mostrar_contenido():
    sel = combo_archivos.get()
    if not sel:
        messagebox.showwarning("Aviso", "Selecciona un archivo.")
        return
    path = os.path.join(ruta_base, sel)
    with open(path, "r", encoding="utf-8") as f:
        data = f.read()
    text_box.delete("1.0", tk.END)
    text_box.insert(tk.END, data)

def parse_number(s):
    if s is None:
        raise ValueError("vacío")
    s = s.strip()
    if s == "":
        raise ValueError("vacío")
    s = re.sub(r"[^\d,.\-]", "", s)
    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) == 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        return float(s)
    except Exception:
        raise ValueError(f"No se pudo parsear número '{s}'")

def formato_numero_en_US(n):
    try:
        return f"{n:,.2f}"
    except:
        return str(n)

def monto_en_letras(n):
    entero = int(abs(int(n)))
    centavos = int(round((abs(n) - entero) * 100))
    texto = num2words(entero, lang="es").upper()
    return f"{texto} PESOS {centavos:02d}/100 M.N."

def num_a_texto_entero(n):
    try:
        entero = int(abs(int(n)))
        texto = num2words(entero, lang="es")
        return texto.upper()
    except:
        return str(n).upper()

def formato_fecha(fecha_txt):
    try:
        fecha = datetime.strptime(fecha_txt, "%d/%m/%y")
        meses = ["enero","febrero","marzo","abril","mayo","junio","julio",
                 "agosto","septiembre","octubre","noviembre","diciembre"]
        return f"{fecha.day} de {meses[fecha.month-1]} de {fecha.year}"
    except:
        return fecha_txt

def copy_run_format(src_run, dst_run):
    try:
        if src_run.style is not None:
            dst_run.style = src_run.style
    except Exception:
        pass
    try:
        if src_run.font.name:
            dst_run.font.name = src_run.font.name
    except Exception:
        pass
    try:
        if src_run.font.size:
            dst_run.font.size = src_run.font.size
    except Exception:
        pass
    try:
        dst_run.font.bold = src_run.font.bold
    except Exception:
        pass
    try:
        dst_run.font.italic = src_run.font.italic
    except Exception:
        pass
    try:
        dst_run.font.underline = src_run.font.underline
    except Exception:
        pass
    try:
        if src_run.font.color and src_run.font.color.rgb:
            dst_run.font.color.rgb = src_run.font.color.rgb
    except Exception:
        pass

def replace_in_paragraph(paragraph, replacements):
    full_text = "".join(r.text for r in paragraph.runs)

    if not any(k in full_text for k in replacements):
        return

    base_run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
    base_font = base_run.font

    new_runs = []
    i = 0
    while i < len(full_text):
        found = False
        for k, v in replacements.items():
            if full_text.startswith(k, i):
                new_runs.append(("bold", str(v)))
                i += len(k)
                found = True
                break
        if not found:
            new_runs.append(("normal", full_text[i]))
            i += 1

    for r in paragraph.runs:
        r.text = ""

    for kind, text in new_runs:
        run = paragraph.add_run(text)
        run.font.name = base_font.name
        run.font.size = base_font.size
        run.bold = (kind == "bold")

    paragraph.paragraph_format.line_spacing = 1.0

def replace_in_doc(doc, replacements):
    for p in doc.paragraphs:
        replace_in_paragraph(p, replacements)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_in_paragraph(p, replacements)
    try:
        for section in doc.sections:
            for p in section.header.paragraphs:
                replace_in_paragraph(p, replacements)
            for p in section.footer.paragraphs:
                replace_in_paragraph(p, replacements)
    except Exception:
        pass

def copy_doc_from_template(template_doc):
    new_doc = Document()
    for child in new_doc.element.body[:]:
        new_doc.element.body.remove(child)
    for child in template_doc.element.body:
        new_doc.element.body.append(deepcopy(child))
    return new_doc

def pegar_en_word():
    sel = combo_archivos.get()
    if not sel:
        messagebox.showwarning("Aviso", "Selecciona un archivo.")
        return

    path_txt = os.path.join(ruta_base, sel)
    try:
        with open(path_txt, "r", encoding="utf-8") as f:
            line = f.readline().strip()
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo leer el archivo: {e}")
        return

    campos = line.split(",")  
    
    if len(campos) < 14:
        messagebox.showerror("Error", "El archivo no contiene suficientes valores.")
        return

  
    Z = {f"Z{i+1}": campos[i].strip() for i in range(len(campos))}


    D_globals = {}
    D_globals["{D8}"] = formato_fecha(Z.get("Z8", ""))
    D_globals["{D2}"] = Z.get("Z2", "")
    D_globals["{D5}"] = Z.get("Z5", "")
    try:
        z6num = parse_number(Z.get("Z6", "")) 
        D_globals["{D6}"] = formato_numero_en_US(z6num)
        D_globals["{D10}"] = f"{num_a_texto_entero(z6num)} PESOS 00/100 M.N."
    except Exception:
        D_globals["{D6}"] = Z.get("Z6", "")
        D_globals["{D10}"] = ""

    frecuencia = combo_frecuencia.get()
    D_globals["{D21}"] = frecuencia
    
    tipo = combo_tipo.get()
    D_globals["{D100}"] = tipo
    socios = []

    for i in range(11, len(campos), 4): 
        z_name = Z.get(f"Z{i}", "").strip()
        z_monto = Z.get(f"Z{i+1}", "").strip()
        z_credito = Z.get(f"Z{i+2}", "").strip() 
        z_rep_legal = Z.get(f"Z{i+3}", "").strip() 

        if not z_name and not z_monto and not z_credito:
            continue
        

        
        monto_form = z_monto
        monto_letras = ""
        try:
            mnum = parse_number(z_monto)
            monto_form = formato_numero_en_US(mnum)
            monto_letras = monto_en_letras(mnum)
        except Exception:
            monto_form = z_monto
            monto_letras = ""
        
        socios.append({
            "nombre": z_name,
            "monto": monto_form,
            "monto_letras": monto_letras,
            "credito": z_credito, 
            "rep_legal": z_rep_legal 
        })

    doc_path = os.path.join(ruta_base, "LayoutCarta.docx")
    if not os.path.exists(doc_path):
        messagebox.showerror("Error", "No se encontró LayoutCarta.docx en la ruta.")
        return
    template = Document(doc_path)

    doc_final = Document()
    for child in doc_final.element.body[:]:
        doc_final.element.body.remove(child)

    def preparar_reemplazos_base():
        repl = {}
        for k in range(1, 22): 
            repl[f"{{D{k}}}"] = Z.get(f"Z{k}", "")
        for k, v in D_globals.items():
            repl[k] = v
        
        repl["{D22}"] = ""
        repl["{D23}"] = ""
        return repl

    if not socios:
        temp = copy_doc_from_template(template)
        repl = preparar_reemplazos_base()
        replace_in_doc(temp, repl)
        for child in temp.element.body:
            doc_final.element.body.append(deepcopy(child))
    else:
        for idx, s in enumerate(socios):
            temp = copy_doc_from_template(template)
            repl = preparar_reemplazos_base()

            repl["{D4}"] = s["nombre"]
            repl["{D7}"] = s["monto"]
            repl["{D9}"] = s["monto_letras"]
            repl["{D11}"] = s["credito"] 

            rep_legal = s["rep_legal"]
            if rep_legal:
                repl["{D22}"] = "Representante legal"
                repl["{D23}"] = rep_legal
            else:
                repl["{D22}"] = ""
                repl["{D23}"] = ""

            replace_in_doc(temp, repl)
            if idx > 0:
                doc_final.add_page_break()
            for child in temp.element.body:
                doc_final.element.body.append(deepcopy(child))

    nuevo_nombre = sel.replace(".txt", ".docx")
    salida = os.path.join(ruta_base, nuevo_nombre)
    doc_final.save(salida)

    messagebox.showinfo("Completado", f"Archivo Word generado: {os.path.basename(salida)}")

    try:
        os.startfile(salida)
    except Exception:
        subprocess.Popen(["start", "", salida], shell=True)

root = tk.Tk()
root.title("LayoutCartaMandato")
root.geometry("400x400")

frame = ttk.Frame(root, padding=10)
frame.pack(fill="both", expand=True)

ttk.Label(frame, text="Selecciona archivo:").pack(anchor="w")
archivos = listar_archivos()
combo_archivos = ttk.Combobox(frame, values=archivos, width=100)
combo_archivos.pack(fill="x", pady=5)

ttk.Label(frame, text="Frecuencia:").pack(anchor="w", pady=(10, 0))
combo_frecuencia = ttk.Combobox(frame,
    values=["Mensualmente","Bimestralmente","Trimestralmente","Cuatrimestralmente","Semestralmente","Anualmente"],
    state="readonly", width=30)
combo_frecuencia.set("Mensualmente")
combo_frecuencia.pack(pady=5)

ttk.Label(frame, text="Tipo:").pack(anchor="w", pady=(10, 0))
combo_tipo = ttk.Combobox(frame,
    values=["crédito","arrendamiento"],
    state="readonly", width=30)
combo_tipo.set("crédito")
combo_tipo.pack(pady=5)

ttk.Button(frame, text="Ver contenido", command=mostrar_contenido).pack(pady=5)
ttk.Button(frame, text="Generar Word", command=pegar_en_word).pack(pady=5)

text_box = tk.Text(frame, wrap="word", height=22)
text_box.pack(fill="both", expand=True, pady=5)

root.mainloop()
