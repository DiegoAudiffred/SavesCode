import pandas as pd
import shutil
import datetime
import os
import tkinter as tk
from tkinter import messagebox
import subprocess
import xlwings as xw

def generar_excel():
    def limpiar_texto(texto: str) -> str:
        if not isinstance(texto, str):
            return texto
        import unicodedata
        # Normalizar para quitar acentos
        texto = unicodedata.normalize("NFD", texto)
        texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
        # Reemplazar Ñ/ñ por N/n
        texto = texto.replace("Ñ", "N").replace("ñ", "n")
        return texto

    fecha_input = entry_fecha.get().strip()
    if not fecha_input:
        messagebox.showerror("Error", "Ingrese una fecha en formato yymmdd")
        return
    
    try:
        datetime.datetime.strptime(fecha_input, "%y%m%d")
    except ValueError:
        messagebox.showerror("Error", "Formato de fecha inválido. Use yymmdd")
        return
    
    directorio_layouts = r"\\192.168.0.96\Servidor$$\Kepler\SolRecLayout"
    txt_file = os.path.join(directorio_layouts, f"Layout_SolicitudDeRecursos{fecha_input}.txt")
    excel_original = os.path.join(directorio_layouts, "Desembolso.xlsx")

    if not os.path.exists(txt_file):
        messagebox.showerror("Error", "El archivo no pudo ser encontrado")
    else: 
        directorio_reportes = r"C:\Reportes_Desembolso"
        os.makedirs(directorio_reportes, exist_ok=True)  
        
        excel_copia = os.path.join(directorio_reportes, f"Desembolso_{fecha_input}.xlsx")
        shutil.copy(excel_original, excel_copia)

        df = pd.read_csv(txt_file, header=None, dtype=str, encoding="latin-1")

        columnas_excel = ["A", "B", "C", "D", "E", "F", "H", "I"]
        fila_base = 1  
        tamaño_layout = 42  
        tamaño_bloque = 10  

        # Abrir el archivo con xlwings
        app = xw.App(visible=False)  # invisible mientras procesa
        wb = xw.Book(excel_copia)
        ws = wb.sheets[0]  # primera hoja

        total_bloques = -(-len(df) // tamaño_bloque)

        # Guardar layout original
        layout_original = {}
        for row in range(1, tamaño_layout + 1):
            for col in range(1, 10):  
                layout_original[(row, col)] = ws.range((row, col)).value

        # Replicar layout
        for b in range(total_bloques):
            inicio_fila = fila_base + (b * tamaño_layout)
            for (row, col), value in layout_original.items():
                ws.range((inicio_fila + row - 1, col)).value = value

        # Insertar datos
        for b in range(total_bloques):
            inicio_fila = fila_base + (b * tamaño_layout) + 12  
            suma_pesos = 0
            suma_dolares = 0

            for j in range(tamaño_bloque):
                index = (b * tamaño_bloque) + j
                if index >= len(df):
                    break  

                moneda = df.iloc[index, -1]  
                monto = df.iloc[index, 3]  
                valor_h = df.iloc[index, 6]  

                for i, col in enumerate(columnas_excel):
                    cell = ws.range(f"{col}{inicio_fila + j}")

                    if col == "D" and monto.replace(".", "", 1).isdigit():
                        monto_num = float(monto)
                        cell.value = monto_num  

                        if moneda == "P":
                            suma_pesos += monto_num
                        elif moneda == "D":
                            suma_dolares += monto_num

                    elif col == "H":
                        if isinstance(valor_h, str):
                            cell.value = limpiar_texto("-".join(valor_h[k:k+2] for k in range(0, len(valor_h), 2)))
                        else:
                            cell.value = valor_h

                    else:
                        valor = str(df.iloc[index, i])
                        cell.value = limpiar_texto(valor)

                    ws.range(f"G{inicio_fila + j}").value = "TF"

            ws.range(f"D{inicio_fila + 10}").value = suma_pesos
            ws.range(f"D{inicio_fila + 11}").value = suma_dolares

        wb.save(excel_copia)
        wb.close()
        app.quit()

        messagebox.showinfo("Éxito", "Excel creado con éxito")
        subprocess.run(["start", "excel", excel_copia], shell=True)


root = tk.Tk()
root.title("Generador de Excel")
root.geometry("350x200")

tk.Label(root, text="Ingrese la fecha (yymmdd):").pack(pady=5)
fecha_hoy = datetime.datetime.now().strftime("%y%m%d")
entry_fecha = tk.Entry(root)
entry_fecha.insert(0, fecha_hoy)
entry_fecha.pack(pady=5)

btn_generar = tk.Button(root, text="Generar Excel", command=generar_excel, padx=10, pady=5)
btn_generar.pack(pady=20)

root.mainloop()
