import os
import shutil
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
import locale
from openpyxl import Workbook, load_workbook
import subprocess
import re
from copy import deepcopy

ruta = fr"\\192.168.0.96\Servidor$$\XML\ReporteRecursos"
def listar_archivos():

    if not os.path.exists(ruta):
        return []


    archivos_filtrados = [f for f in os.listdir(ruta)
                          if f.lower().endswith(".txt") and f.startswith("LayoutRecursos") and "creditos" not in f.lower()]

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
    
    global info
    info = data.split(",")
    
    text_box.insert(tk.END, "Fecha Consulta: " + str(info[0]) + "\n")
    text_box.insert(tk.END, "Num Linea: " + str(info[1]) + "\n")
    text_box.insert(tk.END, "Nombre: " + str(info[2]) + "\n")
    text_box.insert(tk.END, "Numero del socio: " + str(info[3]) + "\n")
    text_box.insert(tk.END, "Direccion: " + str(info[4]) + "\n")
    representantes = []
    
    if info[5]:
        text_box.insert(tk.END, "Representante Legal 1: " + str(info[5]) + "\n")
        representantes.append(str(info[5]))
    
    if info[6]:
        text_box.insert(tk.END, "Representante Legal 2: " + str(info[6]) + "\n")
        representantes.append(str(info[6]))
    
    if info[7]:
        text_box.insert(tk.END, "Representante Legal 3: " + str(info[7]) + "\n")
        representantes.append(str(info[7]))
    
    combo_representante['values'] = representantes

    text_box.insert(tk.END, "======================== Datos de la linea ========================" + "\n")
    
    text_box.insert(tk.END, "Tipo de crédito: " + str(info[9]) + "\n")
    text_box.insert(tk.END, "Monto: " + str(info[10]) + "\n")
    text_box.insert(tk.END, "Moneda: " + str(info[11]) + "\n")
    text_box.insert(tk.END, "Plazo: " + str(info[12]) + "-"+ str(info[13]) +"\n")
    text_box.insert(tk.END, "Tipo de garantia: " + str(info[14]) + "\n")

def generar_excel():
    originalFileName = f"Reporte de Seguimiento y Supervisión.xlsx"
    
    fecha_limpia = info[0].replace("/", "-")
    fileName = f"Reporte de Seguimiento y Supervisión_{info[3]}_{fecha_limpia}.xlsx"
    
    shutil.copy(ruta + "/" + originalFileName, ruta + "/" + fileName)
    wb = load_workbook(ruta + "/" + fileName)
    ws = wb.active
    
    try:
        locale.setlocale(locale.LC_TIME, 'es_ES.UTF-8')
    except locale.Error:
        locale.setlocale(locale.LC_TIME, 'es_ES')

    fecha = datetime(int("20" + info[0][6:8]), int(info[0][3:5]), int(info[0][:2]))    
    
    fecha_texto = fecha.strftime('%A %d de %B de %Y')
    try:
        ws['J5'] = fecha_texto.encode('latin-1').decode('utf-8')
    except:
        ws['J5'] = fecha_texto

    ws['L6'] = combo_ejecutivos.get()
    ws['F7'] = str(info[2])
    ws['AD7'] = str(info[3])
    ws['F8'] = str(info[4])
    ws['G9'] = combo_representante.get()
    ws['G14'] = str(info[9])
    ws['M14'] = int(info[10])
    ws['R14'] = str(info[11])

    ws['V14'] = calcular_diferencia_meses(info[12],info[13])
    ws['AA14'] = str(info[14])

 

    archivosCreditos = f"LayoutRecursosCreditos{str(info[0][:2])}{str(info[0][3:5])}{info[0][6:8]}_{str(info[1])}_{str(info[3])}.txt"


    if not archivosCreditos:
        messagebox.showwarning("Aviso", "Archivo no encontrado.")
        return
    pathCreditos = os.path.join(ruta, archivosCreditos)
    
    try:
        with open(pathCreditos, "r", encoding="latin-1") as fr:
            dataCreditos = fr.read()
    except UnicodeDecodeError:
        with open(pathCreditos, "r", encoding="cp1252") as fr:
            dataCreditos = fr.read()

    
    global infoCreditos
    infoCreditos = dataCreditos.split(",")
    
    columnas = ['B', 'E', 'H', 'L', 'P', 'T']
    fila = 22

    for i, col in enumerate(columnas):
        valor = str(infoCreditos[i]).strip()
        ws[f'{col}{fila}'] = int(valor) if i in [2, 5] else valor



    wb.save(ruta + "/" + fileName)
    os.startfile(ruta + "/" + fileName)


def calcular_diferencia_meses(fecha_inicio, fecha_fin):
    f1 = datetime.strptime(fecha_inicio, "%d/%m/%y")
    f2 = datetime.strptime(fecha_fin, "%d/%m/%y")
    
    meses = (f1.year - f2.year) * 12 + (f1.month - f2.month)
    return abs(meses)

root = tk.Tk()
root.title("Reporte Recursos")
root.geometry("600x500")

frame = ttk.Frame(root, padding=10)
frame.pack(fill="both", expand=True)

ttk.Label(frame, text="Selecciona archivo:").pack(anchor="w")
archivos = listar_archivos()
combo_archivos = ttk.Combobox(frame, values=archivos, width=100)
combo_archivos.bind('<<ComboboxSelected>>', mostrar_contenido)
combo_archivos.pack(fill="x", pady=5)

ttk.Label(frame, text="Selecciona al ejecutivo que realizar el reporte").pack()
combo_ejecutivos = ttk.Combobox(frame, values=["Maria Eugenia Romero Ruan","Esther Gonzalez Garcia","Sin nombre"], width=100)
combo_ejecutivos.pack(fill="x", pady=5)

ttk.Label(frame, text="Información en el archivo").pack()
text_box = tk.Text(frame, wrap="word", height=10)
text_box.pack(fill="both", expand=True, pady=5)

ttk.Label(frame, text="Seleccionar representante legal").pack()
combo_representante = ttk.Combobox(frame, values=[], width=100)
combo_representante.pack(fill="x", pady=5)

tk.Button(root, text="Generar Reporte ", command=generar_excel, padx=15, pady=8, font=("Arial", 11, "bold"), fg="white", bg="#2AB2D4", relief=tk.RAISED).pack(pady=20)


root.mainloop()
