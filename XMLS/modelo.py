

import os
import pandas as pd
import xml.etree.ElementTree as ET

def leer_xmls_a_df(ruta_xmls: str) -> pd.DataFrame:
    registros = []


    for archivo in os.listdir(ruta_xmls):
        if archivo.lower().endswith(".xml"):
            ruta_archivo = os.path.join(ruta_xmls, archivo)
            try:
                tree = ET.parse(ruta_archivo)
                root = tree.getroot()

                ns = {'ns': 'http://www.cnbv.gob.mx'}

                instruccion = root.find(".//ns:InstruccionesCuentasPorConocer", ns)
                texto_instruccion = instruccion.text.strip() if instruccion is not None and instruccion.text else ""

                registros.append({
                    "archivo": archivo,
                    "instruccion_texto": texto_instruccion,
                    "accion": "" 
                })
            except Exception as e:
                print(f"Error procesando {archivo}: {e}")

    df = pd.DataFrame(registros)
    return df


ruta = r"\\192.168.0.96\IntercambioInterno\Marco\Pruebas de sistemas Lista de Personas Bloqueadas"  # cámbiala por la carpeta donde tengas los XML
df = leer_xmls_a_df(ruta)

print(df.head())

df.to_excel("dataset_instrucciones.xlsx", index=False)
