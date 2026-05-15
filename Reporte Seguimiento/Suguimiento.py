import os
import shutil
import tkinter as tk
from tkinter import ttk, messagebox
from num2words import num2words
from datetime import datetime
from openpyxl import Workbook, load_workbook
import subprocess
import re
from copy import deepcopy

ruta = fr"\\192.168.0.96\Servidor$$\XML\ReporteSeguimiento"
def listar_archivos():

    if not os.path.exists(ruta):
        return []


    archivos_filtrados = [f for f in os.listdir(ruta)
                          if f.lower().endswith(".txt") and f.startswith("LayoutSeguimiento")]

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
    
    text_box.insert(tk.END, "Numero: " + str(info[0]) + "\n")
    text_box.insert(tk.END, "Nombre: " + str(info[1]) + "\n")
    text_box.insert(tk.END, "Direccion: " + str(info[4]) + "\n")
    text_box.insert(tk.END, "Representante Legal: " + str(info[3]) + "\n")
    text_box.insert(tk.END, "Fecha de Corte: " + str(info[2]) + "\n")
    text_box.insert(tk.END, "======================== Creditos con saldo ========================" + "\n")
    
    global info_size
    global info_credits
    info_size = len(info)
    info_credits = (info_size - 10) / 10

    if info_credits > 0:
        for i in range(int(info_credits)):
            base_idx = 10 + (i * 10)
            text_box.insert(tk.END, "Credito: " + str(info[base_idx]) + " | " + str(info[base_idx + 1]) + " | " + str(info[base_idx + 5]) + "\n")
def generar_excel():
    originalFileName = f"Reporte de Seguimiento y Supervisión.xlsx"
    fileName = f"{info[0]}_Reporte de Seguimiento y Supervisión_{info[1]}.xlsx"
    shutil.copy(ruta + "/" + originalFileName, ruta + "/" + fileName)
    wb = load_workbook(ruta + "/" + fileName)
    
    if "REP.SEG.SUP" in wb.sheetnames:
        ws = wb["REP.SEG.SUP"]
    else:
        ws = wb.active

    ws['X5'] = str(info[0])
    ws['B11'] = str(info[1])
    ws['B13'] = str(info[4])
    ws['B15'] = str(info[3])
    ws['R25'] = str(info[2])

    if info_credits:
        total_creditos = int(info_credits)
        fila_inicio = 27
        limite_principal = 5
        
        sumMontoResto = 0.0
        sumSaldosResto = 0.0
        ws_resto = None

        for i in range(total_creditos):
            base_idx = 10 + (i * 10)
            monto_val = float(info[base_idx + 2])
            saldo_val = float(info[base_idx + 4])
            
            if i < limite_principal:
                fila_actual = fila_inicio + i
                ws.cell(row=fila_actual, column=2, value=str(info[base_idx]))
                ws.cell(row=fila_actual, column=5, value=str(info[base_idx + 1]))
                ws.cell(row=fila_actual, column=8, value=monto_val)
                ws.cell(row=fila_actual, column=11, value=str(info[base_idx + 3]))
                ws.cell(row=fila_actual, column=13, value=saldo_val)
                ws.cell(row=fila_actual, column=17, value=str(info[base_idx + 5]))
                ws.cell(row=fila_actual, column=20, value=str(info[base_idx + 6]))
                ws.cell(row=fila_actual, column=23, value=str(info[base_idx + 7]))
            else:
                if ws_resto is None:
                    if "Resto" in wb.sheetnames:
                        ws_resto = wb["Resto"]
                    else:
                        ws_resto = wb.create_sheet("Resto")
                    
                    encabezados = ["NO. DE CREDITO", "TIPO DE CREDITO", "MONTO", "PLAZO", "SALDO", "GARANTIA", "FECHA INICIO", "FECHA VENCIMIENTO"]
                    for col_num, texto in enumerate(encabezados, 1):
                        ws_resto.cell(row=1, column=col_num, value=texto)

                sumMontoResto += monto_val
                sumSaldosResto += saldo_val
                
                fila_resto = i - limite_principal + 2
                ws_resto.cell(row=fila_resto, column=1, value=str(info[base_idx]))
                ws_resto.cell(row=fila_resto, column=2, value=str(info[base_idx + 1]))
                ws_resto.cell(row=fila_resto, column=3, value=monto_val)
                ws_resto.cell(row=fila_resto, column=4, value=str(info[base_idx + 3]))
                ws_resto.cell(row=fila_resto, column=5, value=saldo_val)
                ws_resto.cell(row=fila_resto, column=6, value=str(info[base_idx + 5]))
                ws_resto.cell(row=fila_resto, column=7, value=str(info[base_idx + 6]))
                ws_resto.cell(row=fila_resto, column=8, value=str(info[base_idx + 7]))

        if ws_resto:
            ultima_fila = (total_creditos - limite_principal) + 2
            ws_resto.cell(row=ultima_fila + 1, column=2, value="TOTALES (RESTO):")
            ws_resto.cell(row=ultima_fila + 1, column=3, value=sumMontoResto)
            ws_resto.cell(row=ultima_fila + 1, column=5, value=sumSaldosResto)

    wb.save(ruta + "/" + fileName)
    os.startfile(ruta + "/" + fileName)

root = tk.Tk()
root.title("Reporte Seguimiento")
root.geometry("600x300")

frame = ttk.Frame(root, padding=10)
frame.pack(fill="both", expand=True)

ttk.Label(frame, text="Selecciona archivo:").pack(anchor="w")
archivos = listar_archivos()
combo_archivos = ttk.Combobox(frame, values=archivos, width=100)
combo_archivos.bind('<<ComboboxSelected>>', mostrar_contenido)
combo_archivos.pack(fill="x", pady=5)

text_box = tk.Text(frame, wrap="word", height=10)
text_box.pack(fill="both", expand=True, pady=5)


ttk.Button(frame, text="Generar excel", command=generar_excel).pack(pady=5)


root.mainloop()
