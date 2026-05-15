import csv
import os
import shutil
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
from openpyxl import Workbook, load_workbook
import subprocess
import re
from copy import deepcopy

ruta = fr"\\192.168.0.96\Servidor$$\XML\LayoutContabilidad"

def listar_archivos():
    if not os.path.exists(ruta):
        return []

    archivos_filtrados = [f for f in os.listdir(ruta)
                          if f.lower().endswith(".txt") and f.startswith("2Layout_Machote_640602")]

    archivos_con_tiempo = []
    for f in archivos_filtrados:
        path = os.path.join(ruta, f)
        try:
            mod_time = os.path.getmtime(path)
            archivos_con_tiempo.append((mod_time, f))
        except OSError:
            continue
            
    archivos_con_tiempo.sort(key=lambda x: x[0], reverse=True)
    archivos_ordenados = [f[1] for f in archivos_con_tiempo]
    
    return archivos_ordenados[:10]

def actualizar_lista_archivos():
    archivos_frescos = listar_archivos()
    combo_archivos['values'] = archivos_frescos

def mostrar_contenido(event):
    sel = combo_archivos.get()
    if not sel:
        messagebox.showwarning("Aviso", "Selecciona un archivo.")
        return
    path = os.path.join(ruta, sel)
    
    try:
        with open(path, "r", encoding="latin-1") as f:
            data = f.read()
    except UnicodeDecodeError:
        with open(path, "r", encoding="cp1252") as f:
            data = f.read()

    text_box.delete("1.0", tk.END)
    
    global info_preview
    info_preview = data.split(",")
    
    
    text_box.insert(tk.END, "Cuenta: " + str(info_preview[0]) + "\n")
    text_box.insert(tk.END, "Fecha Inicial: " + str(info_preview[1]) + "\n")
    
    fecha_final_limpia = str(info_preview[2]).replace("\n", "").strip()
    text_box.insert(tk.END, "Fecha Final: " + fecha_final_limpia + "\n")
def generar_excel():
    sel = combo_archivos.get()
    if not sel:
        messagebox.showwarning("Error", "Selecciona un archivo primero")
        return

    path_txt = os.path.join(ruta, sel)
    
    try:
        with open(path_txt, 'r', encoding="latin-1") as f:
            reader = csv.reader(f)
            datos_tabla = list(reader)
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo leer el archivo: {e}")
        return

    if len(datos_tabla) < 2:
        return

    info_cabecera = datos_tabla[0]
    
    startRow = 8
    nombre_limpio_rfc = str(info_cabecera[1]).replace('/', '-')
    nombre_limpio_iva = str(info_cabecera[2]).replace('/', '-')
    fileName = f"Machote_{info_cabecera[0]}_{nombre_limpio_rfc}_de_{nombre_limpio_iva}.xlsx"
    originalFileName = "Machote2.xlsx"

    shutil.copy(os.path.join(ruta, originalFileName), os.path.join(ruta, fileName))
    
    wb = load_workbook(os.path.join(ruta, fileName))
    ws = wb["Hoja1"]
    
    total = 0
    current_row = startRow

    for i, fila in enumerate(datos_tabla[1:]):
        current_row = startRow + i
        ws.cell(row=current_row, column=1, value=i + 1)
        ws.cell(row=current_row, column=2, value="04")
        ws.cell(row=current_row, column=4, value=fila[1] if len(fila) > 1 else "")
        
        if len(fila) > 2 and fila[2]:
            valor_iva = int(float(fila[2]))
            ws.cell(row=current_row, column=23, value=valor_iva)
            total += valor_iva

    ws.cell(row=current_row + 1, column=23, value=total)
    
    wb.save(os.path.join(ruta, fileName))
    os.startfile(os.path.join(ruta, fileName))

root = tk.Tk()
root.title("Llenado de Machote")
root.geometry("600x350")
frame = ttk.Frame(root, padding=10)
frame.pack(fill="both", expand=True)

ttk.Label(frame, text="Selecciona archivo a corde a la fecha:").pack(anchor="w")
archivos = listar_archivos()
combo_archivos = ttk.Combobox(
    frame, 
    values=archivos, 
    width=100, 
    postcommand=actualizar_lista_archivos
)
combo_archivos.bind('<<ComboboxSelected>>', mostrar_contenido)
combo_archivos.pack(fill="x", pady=5)

text_box = tk.Text(frame, wrap="word", height=10)
text_box.pack(fill="both", expand=True, pady=5)

ttk.Button(frame, text="Generar excel", command=generar_excel).pack(pady=5,anchor="w",fill="x",padx=30)

root.mainloop()