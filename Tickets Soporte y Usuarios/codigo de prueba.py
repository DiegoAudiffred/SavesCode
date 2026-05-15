import os
import pandas as pd
import xml.etree.ElementTree as ET

carpeta_xml = r'C:\Users\Diego Audiffred\Downloads\CQA 2023\CQA 2023\JULIO 2023'
archivo_salida = r'C:\Users\Diego Audiffred\Downloads\CQA 2023\CQA 2023\JUNIO 2023\JULIO2023.xlsx'

namespaces = {
    'cfdi': 'http://www.sat.gob.mx/cfd/4',
    'tfd': 'http://www.sat.gob.mx/TimbreFiscalDigital'
}

todos_los_conceptos = []

columnas_base = [
    'Archivo',
    'Folio',
    'Fecha',
    'Emisor',
    'concepto',
    'monto sin iva'
]

def procesar_xml(ruta_xml, nombre_archivo):
    tree = ET.parse(ruta_xml)
    root = tree.getroot()

    folio = root.attrib.get('Folio', '')
    fecha = root.attrib.get('Fecha', '')

    emisor = root.find('cfdi:Emisor', namespaces)
    nombre_emisor = emisor.attrib.get('Nombre', '') if emisor is not None else ''

    for concepto in root.findall('.//cfdi:Concepto', namespaces):
        descripcion = concepto.attrib.get('Descripcion', '')
        importe = concepto.attrib.get('Importe', '')

        fila = {
            'Archivo': nombre_archivo,
            'Folio': folio,
            'Fecha': fecha,
            'Emisor': nombre_emisor,
            'concepto': descripcion,
            'monto sin iva': importe
        }

        todos_los_conceptos.append(fila)

for archivo in os.listdir(carpeta_xml):
    if archivo.lower().endswith('.xml'):
        ruta_completa = os.path.join(carpeta_xml, archivo)
        try:
            procesar_xml(ruta_completa, archivo)
            print(f'Procesado: {archivo}')
        except Exception as e:
            print(f'Error al procesar {archivo}: {e}')

df = pd.DataFrame(todos_los_conceptos)

for col in columnas_base:
    if col not in df.columns:
        df[col] = ''

columnas_finales = columnas_base + [col for col in df.columns if col not in columnas_base]
df = df[columnas_finales]

df.to_excel(archivo_salida, index=False)
