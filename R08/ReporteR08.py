import csv
import os
import tkinter as tk
from tkinter import ttk, messagebox
import datetime

def mostrar_resultados(texto):
    ventana_res = tk.Toplevel(root)
    ventana_res.title("Resultados de la Verificación")
    ventana_res.geometry("700x500")
    
    frame = tk.Frame(ventana_res)
    frame.pack(expand=True, fill='both', padx=10, pady=10)

    txt_area = tk.Text(frame, wrap=tk.NONE)
    txt_area.insert(tk.END, texto)
    txt_area.config(state=tk.DISABLED) # Solo lectura
    
    scroll_y = tk.Scrollbar(frame, orient=tk.VERTICAL, command=txt_area.yview)
    scroll_x = tk.Scrollbar(frame, orient=tk.HORIZONTAL, command=txt_area.xview)
    txt_area.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
    
    scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
    scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
    txt_area.pack(side=tk.LEFT, expand=True, fill=tk.BOTH)

def buscarArchivo():
    mensajes = []
    ruta = rf"\\192.168.0.96\Servidor$$\Kepler\DATOS\cnbv"
    archivo = f"20{año_var.get()}_{mes_var.get()}_R08_D_0811.csv"
    txt_file = os.path.join(ruta, archivo)
    excel_original = os.path.join(ruta, "CITIInversiones.xlsx")
    if not os.path.exists(txt_file):
        messagebox.showerror("Error", "El archivo .csv no pudo ser encontrado")
        return
    if not os.path.exists(excel_original):
        messagebox.showerror("Error", "El archivo Excel original no pudo ser encontrado")
        return
    #48 columnas
    columnasIncompletas = []
    totales_por_cuenta_moneda = {}
    
    try:
        with open(txt_file, mode='r', encoding='latin-1') as f:
            reader = csv.reader(f, delimiter=';')
            for row in reader:
                if len(row) != 48:
                    mensajes.append(f"Fila con datos incompletos (Columnas: {len(row)})")
                    columnasIncompletas.append(row)
                else:
                    cuenta = row[26]
                    moneda = row[28]
                    try:
                        monto = float(row[42])
                    except ValueError:
                        monto = 0.0
    
                    clave = (cuenta, moneda)
    
                    if clave in totales_por_cuenta_moneda:
                        totales_por_cuenta_moneda[clave] += monto
                    else:
                        totales_por_cuenta_moneda[clave] = monto
    
                    for index, value in enumerate(row):
                        if index == 0:
                            if str(value) != "811":
                                mensajes.append(f"Registro no corresponde (Valor {value} en columna {index})")    
                        if index == 1:
                            if len(value) != 5:
                                mensajes.append(f"Número de socio incompleto: {value}") 
                     
                        if index == 8:
                            if str(value) == "0":    
                                if row[index-4] != "0" or row[index-3] != "0":
                                    mensajes.append(f"Persona moral con apellidos: {row[index-4]} {row[index-3]} Aqui:{row}")
                                if row[index-1] != "0":
                                    mensajes.append(f"Persona moral no puede tener CURP: {row[index-1]}")

                            if str(value) in ["1", "2"]:
                                if row[index-4] in [None, ""] or row[index-3] in [None, ""]:
                                    mensajes.append(f"Persona física sin apellidos (Columna {index})")
                                if row[index-1] == "0":
                                    mensajes.append(f"Persona física debe tener CURP (Columna {index})")
    
                        if index == 22:
                            if "PS" not in value or value == "" or len(value) != 8:
                                mensajes.append(f"Número de contrato incompleto o vacío: {value}")
    
        mensajes.append("\n" + "="*30)
        mensajes.append("--- TOTALES AGRUPADOS POR CADA MONEDA Y CUENTA---")
        final = 0 
        
        for (cta, mon), total in totales_por_cuenta_moneda.items():
            mensajes.append(f"Cuenta: {cta} | Moneda: {mon} | Total: {total:,.2f}")
            final += total
        mensajes.append(f"TOTAL FINAL: {final:,.2f}")
        
        mostrar_resultados("\n".join(mensajes) if mensajes else "No se encontraron registros o advertencias.")
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo leer el .csv: {e}")
    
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



tk.Button(root, text="Verificar", command=buscarArchivo, padx=15, pady=8, font=("Arial", 11, "bold"), fg="white", bg="#4CAF50", relief=tk.RAISED).pack(pady=20)

root.mainloop()