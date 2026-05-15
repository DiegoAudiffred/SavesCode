import csv
import shutil
import datetime
import os
import tkinter as tk
from tkinter import messagebox
import subprocess
import xlwings as xw
import sys

def generar_excel():
    def limpiar_texto(texto: str) -> str:
        if not isinstance(texto, str):
            return texto
        import unicodedata
        texto = unicodedata.normalize("NFD", texto)
        texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
        texto = texto.replace("Ñ", "N").replace("ñ", "n")
        return texto

    fecha_input = f"{año_var.get()}{mes_var.get()}{dia_var.get()}"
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
        messagebox.showerror("Error", "El archivo .txt no pudo ser encontrado")
        return
    if not os.path.exists(excel_original):
        messagebox.showerror("Error", "El archivo Excel original no pudo ser encontrado")
        return

    directorio_reportes = r"C:\Reportes_Desembolso"
    os.makedirs(directorio_reportes, exist_ok=True)
    excel_copia = os.path.join(directorio_reportes, f"Desembolso_{fecha_input}.xlsx")

    if os.path.exists(excel_copia):
        try:
            os.remove(excel_copia)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo eliminar el archivo existente:\n{e}")
            return

    try:
        shutil.copy(excel_original, excel_copia)
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo copiar el Excel original:\n{e}")
        return

    datos_filtrados = []
    try:
        with open(txt_file, mode='r', encoding='latin-1') as f:
            reader = csv.reader(f, delimiter=',')
            for row in reader:
                if not row:
                    continue
                
                if not chk_var.get():
                    if row[-1].strip().upper() == "N":
                        datos_filtrados.append(row)
                else:
                    datos_filtrados.append(row)
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo leer el .txt: {e}")
        return

    if not datos_filtrados:
        messagebox.showwarning("Sin datos", "No hay registros que cumplan el criterio seleccionado.")
        return

    tamaño_layout = 42
    tamaño_bloque = 10
    app = None
    wb = None
    
    try:
        app = xw.App(visible=False)
        app.display_alerts = False
        app.screen_updating = False
        wb = xw.Book(excel_copia)
        ws = wb.sheets[0]

        total_bloques = -(-len(datos_filtrados) // tamaño_bloque)
        layout_original = ws.range((1, 1), (tamaño_layout, 10)).value

        def detectar_moneda(fila_lista):
            max_check = min(3, len(fila_lista))
            for offset in range(1, max_check + 1):
                val = str(fila_lista[-offset]).strip().upper()
                if val in ("P", "D"):
                    return val
            return ""

        for b in range(total_bloques):
            inicio_fila = 1 + (b * tamaño_layout)
            if b > 0:
                ws.range((inicio_fila, 1)).value = layout_original

            inicio_fila_datos = inicio_fila + 11
            suma_pesos = 0.0
            suma_dolares = 0.0
            datos_bloque = []

            for j in range(tamaño_bloque):
                index = (b * tamaño_bloque) + j
                if index >= len(datos_filtrados):
                    datos_bloque.append([""] * 9)
                    continue

                fila = datos_filtrados[index]
                moneda = detectar_moneda(fila)
                monto_raw = str(fila[3]) if len(fila) > 3 else "0"
                
                try:
                    valor_a_convertir = monto_raw.strip()
                    if "," in valor_a_convertir and "." in valor_a_convertir:
                        valor_limpio = valor_a_convertir.replace(".", "").replace(",", ".")
                    elif "," in valor_a_convertir:
                        valor_limpio = valor_a_convertir.replace(",", ".")
                    else:
                        valor_limpio = valor_a_convertir
                    monto_num = float(valor_limpio)
                except:
                    monto_num = 0.0

                if moneda == "P": suma_pesos += monto_num
                elif moneda == "D": suma_dolares += monto_num

                v_h = fila[6] if len(fila) > 6 else ""
                if isinstance(v_h, str) and len(v_h) > 0:
                    v_h = "-".join(v_h[k:k+2] for k in range(0, len(v_h), 2))

                fila_excel_data = [
                    limpiar_texto(str(fila[0])),
                    limpiar_texto(str(fila[1])),
                    limpiar_texto(str(fila[2])),
                    monto_num,
                    limpiar_texto(str(fila[4])),
                    limpiar_texto(str(fila[5])),
                    "TF",
                    limpiar_texto(v_h),
                    limpiar_texto(str(fila[7])) if len(fila) > 8 else ""
                ]
                datos_bloque.append(fila_excel_data)

            ws.range((inicio_fila_datos + 1, 1)).value = datos_bloque
            ws.range(f"D{inicio_fila_datos + 11}").value = suma_pesos
            ws.range(f"D{inicio_fila_datos + 12}").value = suma_dolares

        wb.save(excel_copia)
    except Exception as e:
        messagebox.showerror("Error", f"Ocurrió un error: {e}")
    finally:
        if wb: wb.close()
        if app: app.quit()

    messagebox.showinfo("Éxito", f"Excel creado con éxito en {excel_copia}")
    subprocess.run(["start", "excel", excel_copia], shell=True, check=True)

root = tk.Tk()
root.title("Generador de Excel")
root.geometry("450x250")
root.config(bg="#f0f0f0")

tk.Label(root, text="Seleccione la fecha:", bg="#f0f0f0", font=("Arial", 10, "bold")).pack(pady=10)
frame_fecha = tk.Frame(root, bg="#f0f0f0")
frame_fecha.pack(pady=5)

año_actual = datetime.datetime.now().year
años = [str(año)[2:] for año in range(año_actual, año_actual + 6)]
año_var = tk.StringVar(value=str(año_actual)[2:])
tk.Label(frame_fecha, text="Año (YY):", bg="#f0f0f0").grid(row=0, column=0, padx=5)
tk.OptionMenu(frame_fecha, año_var, *años).grid(row=0, column=1, padx=5)

meses = [f"{m:02d}" for m in range(1, 13)]
mes_var = tk.StringVar(value=datetime.datetime.now().strftime("%m"))
tk.Label(frame_fecha, text="Mes (MM):", bg="#f0f0f0").grid(row=0, column=2, padx=5)
tk.OptionMenu(frame_fecha, mes_var, *meses).grid(row=0, column=3, padx=5)

dias = [f"{d:02d}" for d in range(1, 32)]
dia_var = tk.StringVar(value=datetime.datetime.now().strftime("%d"))
tk.Label(frame_fecha, text="Día (DD):", bg="#f0f0f0").grid(row=0, column=4, padx=5)
tk.OptionMenu(frame_fecha, dia_var, *dias).grid(row=0, column=5, padx=5)

chk_var = tk.BooleanVar(value=True)
tk.Checkbutton(root, text="Contemplar inversiones operadas", variable=chk_var, bg="#f0f0f0").pack(pady=10)

tk.Button(root, text="Generar Excel", command=generar_excel, padx=15, pady=8, font=("Arial", 11, "bold"), fg="white", bg="#4CAF50", relief=tk.RAISED).pack(pady=20)

root.mainloop()