import csv
import sqlite3

db_path = r"\\192.168.0.96\Tickets\tickets.db"
csv_path = r"C:\Users\Diego Audiffred\Downloads\CQA 2023\Tickets2025.csv"
tabla = "tickets"

conn = sqlite3.connect(db_path)
cur = conn.cursor()

cur.execute(f'''
    CREATE TABLE IF NOT EXISTS {tabla} (
        FOLIO INTEGER PRIMARY KEY AUTOINCREMENT,
        FECHA TEXT,
        USUARIO TEXT,
        TIPOASUNTO TEXT,
        DESCRIPCION TEXT,
        STATUS TEXT,
        FECHA_FINALIZADO TEXT,
        ATENDIDO TEXT
    )
''')

with open(csv_path, newline='', encoding='latin1') as csvfile:
    reader = csv.reader(csvfile)
    for row in reader:
        if len(row) < 8:
            continue

        cur.execute(f'''
            INSERT INTO {tabla} (FECHA, USUARIO, TIPOASUNTO, DESCRIPCION, STATUS, FECHA_FINALIZADO, ATENDIDO)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        ''', (
            row[1],  # FECHA
            row[2],  # USUARIO
            row[3],  # TIPOASUNTO
            row[4],  # DESCRIPCION
            row[5],  # STATUS
            row[6],  # FECHA_FINALIZADO
            row[7],  # ATENDIDO
        ))

conn.commit()
conn.close()
