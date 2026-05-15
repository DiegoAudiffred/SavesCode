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

ruta = fr"\\192.168.0.96\Servidor$$\XML\FormatoConoceTuSocio"
def listar_archivos():
    if not os.path.exists(ruta):
        return []

    archivos_filtrados = [f for f in os.listdir(ruta)
                          if f.lower().endswith(".txt") and f.startswith("LayoutConoceSocio")]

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
    text_box.insert(tk.END, "Fecha del documento: " + str(info[2]) + "\n")
    text_box.insert(tk.END, "Pais: " + str(info[3]) + "\n")
    text_box.insert(tk.END, "Direccion: " + str(info[4]) + "\n")
    text_box.insert(tk.END, "Colonia: " + str(info[5]) + "\n")
    text_box.insert(tk.END, "Poblacion: " + str(info[6]) + "\n")
    text_box.insert(tk.END, "CP: " + str(info[7]) + "\n")
    text_box.insert(tk.END, "Telefono: " + str(info[8]) + "\n")
    text_box.insert(tk.END, "Municipio: " + str(info[9]) + "\n")
    text_box.insert(tk.END, "RFC: " + str(info[10]) + "\n")
    text_box.insert(tk.END, "Tipo: " + str(info[11]) + "\n")
    text_box.insert(tk.END, "Estado: " + str(info[12]) + "\n")
    text_box.insert(tk.END, "Correo: " + str(info[13]) + "\n")
    text_box.insert(tk.END, "CURP: " + str(info[14]) + "\n")
    text_box.insert(tk.END, "Fecha de Nacimiento: " + str(info[15]) + "\n")
    text_box.insert(tk.END, "Sexo: " + str(info[16]) + "\n")
    text_box.insert(tk.END, "Pais de Nacimiento: " + str(info[17]) + "\n")
    text_box.insert(tk.END, "Entidad de Nacimiento: " + str(info[18]) + "\n")
    text_box.insert(tk.END, "Estado Civil: " + str(info[19]) + "\n")
    text_box.insert(tk.END, "Serie Fiel: " + str(info[20]) + "\n")
    text_box.insert(tk.END, "Actividad Real: " + str(info[21]) + "\n")
    text_box.insert(tk.END, "Fecha de Alta: " + str(info[22]) + "\n")
    text_box.insert(tk.END, "Ejecutivo: " + str(info[23]) + "\n")

    if str(info[11]) == "F":
        tipo_persona.set("fisica")
    else:
        tipo_persona.set("moral")
def generar_excel():
    originalFileName = f"ConoceATuSocio.xlsx"
    fileName = f"{info[0]}_Reporte de Conoce a tu Socio_{info[1]}.xlsx"
    
    shutil.copy(ruta + "/" + originalFileName, ruta + "/" + fileName)
    
    wb = load_workbook(ruta + "/" + fileName)
    
    if tipo_persona.get() == "fisica":
        ws = wb["Fisicas"]
        ws['J10'] = str(info[0])
        ws['A10'] = str(info[1])
        ws['D84'] = str(info[1])

        if str(info[3]) == "MX":
            ws['H14'] = "México"
        else:
            ws['H14'] = str(info[3])

        if str(info[17]) == "MX":
            ws['J16'] = "México"
        else:   
            ws['J16'] = str(info[17])
     
        ws['A12'] = str(info[4])
        ws['J5'] = str(info[2][:2])
        ws['K5'] = str(info[2][3:5])
        ws['L5'] = str(info[2][6:8])
        ws['G12'] = str(info[5])
        ws['D14'] = str(info[6])
        ws['J12'] = str(info[7])
        ws['A16'] = str(info[8])
        ws['A14'] = str(info[9])
        ws['A22'] = str(info[10])
        ws['G14'] = str(info[12])
        ws['F18'] = str(info[13])
        ws['C18'] = str(info[14])
        ws['D16'] = str(info[15])
        #ws['A18'] = str(info[16])
        ws['J14'] = str(info[18])
        ws['A20'] = str(info[19])

        if str(info[19]) == "Soltero":
            ws['C20'] = "No aplica"
            ws['F20'] = "No aplica"
        

        ws['H22'] = str(info[20])
        ws['C23'] = str(info[21])
        ws['A94'] = str(info[22])
        #ws['D22'] = str(info[15])
        ws['D95'] = str(info[23])
        ws['H16'] = str(info[26])
        
        valor_actual2 = str(info[25])
        if valor_actual2 == "A":
             ws['F31'] = "Solicitar Credito [X]"
        elif valor_actual2 == "I":
             ws['H31'] = "Invertir [X]"
        elif valor_actual2 == "":
             ws['J31'] = "Ambos [X]"

    else:
        ws = wb["Morales"]
        ws['J10'] = str(info[0])
        ws['A10'] = str(info[1])
        ws['A105'] = str(info[1])
        ws['A106'] = f"representado por {str(info[24])}"
        
        if str(info[3]) == "MX":
            ws['I16'] = "México"
        else:
            ws['I16'] = str(info[3])
            
        ws['A14'] = str(info[4])
        ws['I5'] = str(info[2][:2])
        ws['J5'] = str(info[2][3:5])
        ws['K5'] = str(info[2][6:8])
        ws['F14'] = str(info[5])
        ws['D16'] = str(info[6])
        ws['I14'] = str(info[7])
        ws['A18'] = str(info[8])
        ws['A16'] = str(info[9])
        ws['I27'] = str(info[10])
        ws['G16'] = str(info[12])
        ws['A20'] = str(info[13])
        ws['D27'] = str(info[15])

        ws['E18'] = str(info[20])
        ws['C21'] = str(info[21])
        ws['B118'] = str(info[22])
        ws['E118'] = str(info[23])
        ws['D20'] = str(info[24])
        ws['H20'] = str(info[31])

        valor_actual2 = str(info[25])
        if valor_actual2 == "A":
             ws['F31'] = "Solicitar Credito [X]"
        elif valor_actual2 == "I":
             ws['H31'] = "Invertir [X]"
        elif valor_actual2 == "":
             ws['J31'] = "Ambos [X]"

        ws['H10'] = str(info[26])
        ws['C25'] = str(info[27])
        
        valor_actual = str(info[28])
        if valor_actual == "INDUSTRIA":
             ws['A27'] = "INDUSTRIA [X]"
        elif valor_actual == "COMERCIO":
             ws['B27'] = "COMERCIO [X]"
        elif valor_actual == "SERVICIOS":
             ws['C27'] = "SERVICIOS [X]"
             
        ws['F25'] = str(info[29])

        inicio_accionistas = 50
        for i in range(inicio_accionistas, len(info), 5):
            if i + 4 < len(info):
                indice_accionista = (i - inicio_accionistas) // 5
                
                if indice_accionista < 5:
                    target_ws = ws
                    fila_base = 61 + (indice_accionista * 2)
                else:
                    if 'Accionistas' not in wb.sheetnames:
                        wb.create_sheet('Accionistas')
                    target_ws = wb['Accionistas']
                    fila_base = 1 + ((indice_accionista - 5) * 2)

                target_ws[f'A{fila_base}'] = str(info[i])
                target_ws[f'G{fila_base}'] = str(info[i+1])
                target_ws[f'I{fila_base}'] = str(info[i+2])
                target_ws[f'A{fila_base+1}'] = str(info[i+3])
                target_ws[f'I{fila_base+1}'] = str(info[i+4])

    wb.save(ruta + "/" + fileName)
    os.startfile(ruta + "/" + fileName)

def actualizar_lista_archivos():
    archivos_frescos = listar_archivos()
    combo_archivos['values'] = archivos_frescos


root = tk.Tk()
root.title("Reporte Conoce a tu socio")
root.geometry("600x300")

frame = ttk.Frame(root, padding=10)
frame.pack(fill="both", expand=True)

ttk.Label(frame, text="Selecciona archivo del socio:").pack(anchor="w")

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

tipo_persona = tk.StringVar(value="tipo_persona")

ttk.Label(frame, text="Tipo de Persona").pack(anchor="w")

type_person = ttk.Radiobutton(frame, text='Persona Fisica', variable=tipo_persona, value="fisica")
type_person.pack(anchor="w", fill="x", pady=5,side="left")

type_moral = ttk.Radiobutton(frame, text='Persona Moral', variable=tipo_persona, value="moral")
type_moral.pack(anchor="w", fill="x", pady=5,side="left")


ttk.Button(frame, text="Generar excel", command=generar_excel).pack(pady=5,anchor="w",fill="x",padx=30)

root.mainloop()
