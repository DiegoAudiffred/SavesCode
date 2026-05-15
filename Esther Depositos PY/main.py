import pandas as pd
from openpyxl import load_workbook
import shutil
import datetime
import os

# Obtener la fecha actual en formato YYMMDD y YYYYMMDD
fecha_actual = datetime.datetime.now().strftime("%y%m%d")
fecha_actual_completa = datetime.datetime.now().strftime("%Y%m%d")

# Definir rutas de origen
directorio_layouts = r"\\192.168.0.96\Servidor$$\Kepler\SolRecLayout"
txt_file = os.path.join(directorio_layouts, f"Layout_SolicitudDeRecursos{fecha_actual}.txt")
excel_original = os.path.join(directorio_layouts, "Desembolso.xlsx")

# Definir ruta de destino en C:\Reportes_Desembolso
directorio_reportes = r"C:\Reportes_Desembolso"
os.makedirs(directorio_reportes, exist_ok=True)  # Crea la carpeta si no existe

excel_copia = os.path.join(directorio_reportes, f"Desembolso_{fecha_actual_completa}.xlsx")

# Verificar si el archivo de solicitud de recursos existe
if not os.path.exists(txt_file):
    print(f"⚠️ Error: No se encontró el archivo {txt_file}")
    exit()

# Copiar el archivo de Excel a la carpeta de reportes
shutil.copy(excel_original, excel_copia)

# Leer el archivo CSV
df = pd.read_csv(txt_file, header=None, dtype=str)

columnas_excel = ["A", "B", "C", "D", "E", "F", "H", "I"]
fila_base = 1  
tamaño_layout = 42  
tamaño_bloque = 10  

wb = load_workbook(excel_copia)
ws = wb.active

total_bloques = -(-len(df) // tamaño_bloque)  # Redondeo hacia arriba

# Guardar el contenido del layout original
layout_original = {}
for row in range(1, tamaño_layout + 1):
    for col in range(1, 10):  
        layout_original[(row, col)] = ws.cell(row=row, column=col).value

# Duplicar el layout las veces necesarias
for b in range(total_bloques):
    inicio_fila = fila_base + (b * tamaño_layout)
    
    for (row, col), value in layout_original.items():
        ws.cell(row=inicio_fila + row - 1, column=col, value=value)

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
            cell = ws[f"{col}{inicio_fila + j}"]

            if col == "D" and monto.replace(".", "", 1).isdigit():
                monto_num = float(monto)
                cell.value = monto_num  

                if moneda == "P":
                    suma_pesos += monto_num
                elif moneda == "D":
                    suma_dolares += monto_num

            elif col == "H":
                cell.value = "-".join(valor_h[k:k+2] for k in range(0, len(valor_h), 2)) if isinstance(valor_h, str) else valor_h

            else:
                cell.value = str(df.iloc[index, i])

            ws[f"G{inicio_fila + j}"] = "TF"

    # Agregar sumas en el bloque correspondiente
    ws[f"D{inicio_fila + 10}"] = suma_pesos
    ws[f"D{inicio_fila + 11}"] = suma_dolares

wb.save(excel_copia)
print(f"✅ Datos insertados con layout replicado en {excel_copia}")
