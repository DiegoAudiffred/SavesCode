import sqlite3
from datetime import datetime

DB_FILE = r"\\192.168.0.96\Tickets\tickets.db"

# Mapeo de abreviaciones de meses en español a número
meses = {
    "ene": "01", "feb": "02", "mar": "03", "abr": "04", "may": "05", "jun": "06",
    "jul": "07", "ago": "08", "sep": "09", "oct": "10", "nov": "11", "dic": "12"
}

with sqlite3.connect(DB_FILE) as conn:
    c = conn.cursor()
    c.execute("SELECT FOLIO, FECHA FROM tickets")
    registros = c.fetchall()

    for folio, fecha in registros:
        try:
            partes = fecha.strip().lower().split("-")
            if len(partes) == 3 and partes[1] in meses:
                dia = partes[0].zfill(2)
                mes = meses[partes[1]]
                anio = "20" + partes[2].zfill(2)
                nueva_fecha = f"{dia}/{mes}/{anio} 00:00:00"
                c.execute("UPDATE tickets SET FECHA = ? WHERE FOLIO = ?", (nueva_fecha, folio))
        except:
            continue

    conn.commit()
