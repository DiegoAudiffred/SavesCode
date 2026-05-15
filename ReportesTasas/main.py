import os
import csv
import shutil
import unicodedata
import xml.etree.ElementTree as ET
import datetime
from datetime import date, datetime
from tkinter import OptionMenu, StringVar, Tk, filedialog, Frame, Label, Entry, Button, messagebox
import re


import pandas as pd

import os

import openpyxl
import subprocess

def generar_archivo(mes, ano):
    ano = ano[-2:] 
    ruta = r'\\192.168.0.96\Servidor$$\Reportes'
    archivoexcel = r'\\192.168.0.96\Servidor$$\Reportes\TazasPonderadas.xlsx'
    
    archivo = f"REP_CL_PLAZO_{ano}-{mes}.txt"
    ruta_completa = os.path.join(ruta, archivo)
    print(ruta_completa)

    data = pd.read_csv(
        ruta_completa,
        sep=";",          
        header=None,
        encoding="latin-1"   
    )    
    subset = data[[14, 17, 18, 19, 20]].copy()  # cuenta, moneda, tasa, cap, int
    subset.columns = ["cuenta", "moneda", "tasa", "cap", "int"]

    suma_tasas = subset.groupby(["cuenta", "moneda"])["tasa"].transform("sum")
    subset.loc[:, "tasa_ponderada"] = (subset["tasa"] / suma_tasas) * subset["tasa"]

    resultado = subset.groupby(["cuenta", "moneda"]).agg({
        "tasa":"sum",
        "tasa_ponderada": "sum",
        "cap": "sum",
        "int": "sum"
    }).reset_index()

    pd.set_option("display.float_format", "{:.2f}".format)
    print(resultado)

    # Abrir plantilla
    wb = openpyxl.load_workbook(archivoexcel)
    ws = wb.active

    col = 2 
    for _, row in resultado.iterrows():
        cap_int = row["cap"] + row["int"]
        tasa_pond = row["tasa_ponderada"]

        ws.cell(row=4, column=col, value=cap_int)
        ws.cell(row=5, column=col, value=tasa_pond)

        col += 1

    wb.save(archivoexcel)
    subprocess.Popen(["start", "excel.exe", archivoexcel], shell=True)

    print(f"Archivo actualizado: {archivoexcel}")


def generar_archivo(mes, ano):
    ano = ano[-2:] 
    ruta = r'\\192.168.0.96\Servidor$$\Reportes'
    archivoexcel = r'\\192.168.0.96\Servidor$$\Reportes\TazasPonderadas.xlsx'
    
    archivo = f"REP_CL_PLAZO_{ano}-{mes}.txt"
    ruta_completa = os.path.join(ruta, archivo)
    #print(ruta_completa)

    # Leer archivo txt
    data = pd.read_csv(
        ruta_completa,
        sep=";",          
        header=None,
        encoding="latin-1"   
    )    
    subset = data[[14, 17, 18, 19, 20]].copy()  # cuenta, moneda, tasa, cap, int
    subset.columns = ["cuenta", "moneda", "tasa", "cap", "int"]

    suma_tasas = subset.groupby(["cuenta", "moneda"])["tasa"].transform("sum")
    subset.loc[:, "tasa_ponderada"] = (subset["tasa"] / suma_tasas) * subset["tasa"]

    resultado = subset.groupby(["cuenta", "moneda"]).agg({
        "tasa":"sum",
        "tasa_ponderada": "sum",
        "cap": "sum",
        "int": "sum"
    }).reset_index()


    carpeta_local = r"C:\ExcelTasas"
    os.makedirs(carpeta_local, exist_ok=True)

    archivo_salida = os.path.join(carpeta_local, f"Tasas_{ano}-{mes}.xlsx")
    shutil.copy(archivoexcel, archivo_salida)

    wb = openpyxl.load_workbook(archivo_salida)
    ws = wb.active

    col = 2 
    for _, row in resultado.iterrows():
        cap_int = row["cap"] + row["int"]
        tasa_pond = row["tasa_ponderada"]

        ws.cell(row=4, column=col, value=cap_int)
        ws.cell(row=5, column=col, value=tasa_pond)

        col += 1

    wb.save(archivo_salida)

    subprocess.Popen(["start", "excel.exe", archivo_salida], shell=True)

def interfaz():
    root = Tk()
    root.title("Reporte de inversiones mensuales ")

    frame_izq = Frame(root, padx=10, pady=10)
    frame_izq.pack(side="top", fill="y")

    meses = [f"{i:02d}" for i in range(1, 13)]
    años = [str(i) for i in range(2020, 2031)]
    
    fecha_hoy = datetime.now()
    mes_var = StringVar(value=f"{fecha_hoy.month:02d}")
    año_var = StringVar(value=str(fecha_hoy.year))

    fila = Frame(frame_izq)
    fila.pack(anchor="w", pady=5)

    col_mes = Frame(fila)
    col_mes.pack(side="left", padx=5)
    Label(col_mes, text="Mes").pack()
    OptionMenu(col_mes, mes_var, *meses).pack()

    col_ano = Frame(fila)
    col_ano.pack(side="left", padx=5)
    Label(col_ano, text="Año").pack()
    OptionMenu(col_ano, año_var, *años).pack()

    Button(
    frame_izq, 
    text="Generar archivo", 
    command=lambda: generar_archivo(mes_var.get(), año_var.get())
    ).pack(pady=8, fill="x")

    root.mainloop()


if __name__ == "__main__":
    interfaz()
