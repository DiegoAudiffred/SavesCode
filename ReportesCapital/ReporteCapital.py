import os
import shutil
import pandas as pd
import numpy as np
import datetime
from tkinter import *
from tkinter import ttk, messagebox
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import PatternFill, Border, Side
import subprocess

def create_excel(date):
    try:
        d1 = date.get()
        d1_dt = pd.to_datetime(d1, dayfirst=True)
        ruta_txt = rf"\\192.168.0.96\Servidor$$\Reportes\INVERSIONES_{d1[6:10]}{d1[3:5]}{d1[0:2]}.txt"

        if not os.path.exists(ruta_txt):
            messagebox.showerror("Error", f"No existe el archivo: {ruta_txt}")
            return

        columns = ["Socio","No.Oper","F.Inicio","F.Vencim","Tasa","Importe",
                   "Ni idea","Tipo","Ni idea2","Moneda","Ni idea3","Ni idea5",
                   "Ejecutivo","Ni idea4","Comentario","Nombre","Tipo P","Tipo Plazo"]

        df = pd.read_csv(ruta_txt, sep=",", header=None, encoding='latin-1',
                         on_bad_lines='skip', dtype=str, names=columns)
        df.drop(['Ni idea','Ni idea2','Ni idea3','Ni idea5','Ni idea4','Comentario'], axis=1, inplace=True)

        df["F.Inicio"] = pd.to_datetime(df["F.Inicio"], errors="coerce", dayfirst=True)
        df["F.Vencim"] = pd.to_datetime(df["F.Vencim"], errors="coerce", dayfirst=True)
        dias = (df["F.Vencim"] - d1_dt).dt.days
        df["Tipo Plazo"] = np.where(dias >= 365, "Largo Plazo", "Corto Plazo")

        df = df.reindex(columns=['Socio','Nombre','No.Oper','F.Inicio','F.Vencim',
                                 'Tasa','Importe','Tipo','Moneda','Tipo Plazo','Tipo P','Ejecutivo'])
        df = df.astype(str)

        carpeta_salida = r"C:\ReportesCapital"
        if not os.path.exists(carpeta_salida):
            os.makedirs(carpeta_salida)

        ruta_origen = r"\\192.168.0.96\Servidor$$\Reportes\ReporteCapitalesLayout.xlsx"
        ruta_salida = os.path.join(carpeta_salida, f"ReporteCapitalesLayout_{d1_dt.strftime('%d%m%Y')}.xlsx")

        if not os.path.exists(ruta_origen):
            messagebox.showerror("Error", f"No existe el archivo de plantilla: {ruta_origen}")
            return

        shutil.copy2(ruta_origen, ruta_salida)

        wb = load_workbook(ruta_salida)
        ws = wb.active

        ws["K3"] = d1_dt.strftime("%d/%m/%Y")
        headers = ["No. Socio","Nombre","No. Oper","F. Inicio","F. Vencim.","Tasa",
                   "Importe","Tipo","Moneda","Tipo de Plazo","Tipo de Persona","Ejecutivo"]
        for col, val in enumerate(headers, start=1):
            ws.cell(row=6, column=col, value=val)

        df_calc = df.copy()
        df_calc["Importe"] = pd.to_numeric(df_calc["Importe"], errors="coerce")
        df_calc["Tasa"] = pd.to_numeric(df_calc["Tasa"], errors="coerce")

        orden = [("B","P"),("B","D"),("L","P"),("L","D")]
        titulos = {
            ("B","D"): ("Préstamos Back Dólares", "ADD8E6"),
            ("L","P"): ("Préstamos Libres Pesos", "90EE90"),
            ("L","D"): ("Préstamos Libres Dólares", "FFB6C1")
        }

        thin = Side(border_style="thin", color="000000")
        border = Border(top=thin, bottom=thin, left=thin, right=thin)

        row_start = 7
        for grupo in orden:
            subdf = df_calc[(df_calc["Tipo"]==grupo[0]) & (df_calc["Moneda"]==grupo[1])]
            if subdf.empty:
                continue

            if grupo != ("B","P"):
                row_start += 3
                titulo, color = titulos[grupo]
                ws.merge_cells(start_row=row_start, start_column=1, end_row=row_start, end_column=12)
                cell = ws.cell(row=row_start, column=1, value=titulo)
                cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
                cell.border = border
                row_start += 1

            suma_importe = subdf["Importe"].sum()
            suma_tasas = subdf["Tasa"].sum()
            if suma_tasas > 0:
                tasa_pond = ((subdf["Tasa"] / suma_tasas) * subdf["Tasa"]).sum()
            else:
                tasa_pond = None
            asd = ws.cell(row=row_start, column=13, value=round(tasa_pond,4) if tasa_pond else None)
            asd.fill = PatternFill(start_color="ffff00", end_color="ffff00", fill_type="solid")

            start_table = row_start
            subdf_write = subdf.astype(str)
            for r in dataframe_to_rows(subdf_write[['Socio','Nombre','No.Oper','F.Inicio','F.Vencim','Tasa','Importe',
                                              'Tipo','Moneda','Tipo Plazo','Tipo P','Ejecutivo']], index=False, header=False):
                for c_idx, val in enumerate(r, start=1):
                    ws.cell(row=row_start, column=c_idx, value=val)
                row_start += 1
            end_table = row_start - 1

            for r in ws.iter_rows(min_row=start_table, max_row=end_table, min_col=1, max_col=12):
                for cell in r:
                    cell.border = border

            ws.cell(row=row_start, column=7, value=suma_importe)
            row_start += 1

        total_importe = df_calc["Importe"].sum()
        ws.cell(row=row_start+2, column=6, value="TOTAL GENERAL")
        ws.cell(row=row_start+2, column=7, value=total_importe)

        ws2 = wb.create_sheet("Tasa Ponderada Detalle")
        headers2 = ["No. Socio","Nombre","No. Oper","F. Inicio","F. Vencim.","Tasa",
                    "Importe","Tipo","Moneda","Tipo de Plazo","Tipo de Persona","Ejecutivo","Division","Multiplicacion"]
        for col, val in enumerate(headers2, start=1):
            ws2.cell(row=1, column=col, value=val)

        row2 = 2
        for grupo in orden:
            subdf = df_calc[(df_calc["Tipo"]==grupo[0]) & (df_calc["Moneda"]==grupo[1])]
            if subdf.empty:
                continue
            suma_tasas = subdf["Tasa"].sum()
            sub = subdf.copy()
            if suma_tasas > 0:
                sub["Division"] = sub["Tasa"] / suma_tasas
                sub["Multiplicacion"] = sub["Division"] * sub["Tasa"]
            else:
                sub["Division"] = 0
                sub["Multiplicacion"] = 0
            for _, row in sub.iterrows():
                try:
                    fin = pd.to_datetime(row["F.Inicio"]).strftime("%d/%m/%Y")
                except:
                    fin = row["F.Inicio"]
                try:
                    fvn = pd.to_datetime(row["F.Vencim"]).strftime("%d/%m/%Y")
                except:
                    fvn = row["F.Vencim"]
                ws2.cell(row=row2, column=1, value=row["Socio"])
                ws2.cell(row=row2, column=2, value=row["Nombre"])
                ws2.cell(row=row2, column=3, value=row["No.Oper"])
                ws2.cell(row=row2, column=4, value=fin)
                ws2.cell(row=row2, column=5, value=fvn)
                ws2.cell(row=row2, column=6, value=float(row["Tasa"]))
                ws2.cell(row=row2, column=7, value=float(row["Importe"]))
                ws2.cell(row=row2, column=8, value=row["Tipo"])
                ws2.cell(row=row2, column=9, value=row["Moneda"])
                ws2.cell(row=row2, column=10, value=row["Tipo Plazo"])
                ws2.cell(row=row2, column=11, value=row["Tipo P"])
                ws2.cell(row=row2, column=12, value=row["Ejecutivo"])
                ws2.cell(row=row2, column=13, value=round(row["Division"], 8))
                ws2.cell(row=row2, column=14, value=round(row["Multiplicacion"], 8))
                row2 += 1
            row2 += 1

        wb.save(ruta_salida)
        subprocess.Popen(['start', ruta_salida], shell=True)
        root.destroy()

    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un error: {str(e)}")

today = datetime.date.today()
d1 = today.strftime("%d/%m/%Y")
d1 = pd.to_datetime(d1, dayfirst=True)

root = Tk()
root.title("Generador de reportes de capitales")

frm = ttk.Frame(root, padding=10)
frm.grid()
ttk.Label(frm, text="Ingrese la fecha a generar el reporte").grid(column=0, row=0,pady=10)
date = ttk.Entry(frm)
date.grid(column=1, row=0)

date.insert(0, d1.strftime("%d/%m/%Y"))

ttk.Button(frm, text="Generar reporte de capitales", command=lambda: create_excel(date)).grid(column=0, row=2)
root.mainloop()
#pyinstaller --noconfirm --onefile --windowed --hidden-import=openpyxl.styles --collect-submodules openpyxl "tu_script.py"