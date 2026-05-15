import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import sqlite3
import datetime
import shutil
import os
import getpass
from PIL import Image, ImageTk
import datetime
import os
import sqlite3
from datetime import datetime
import webbrowser 
import winsound 
import openpyxl

from datetime import datetime, timedelta
import calendar

DB_FILE = r"\\192.168.0.96\Tickets\tickets.db"
ATTACH_DIR = r"\\192.168.0.96\Tickets\attachments"

def init_db():
    
    with sqlite3.connect(DB_FILE) as conn:
        c = conn.cursor()

        c.execute('''CREATE TABLE IF NOT EXISTS tickets (
                        FOLIO INTEGER PRIMARY KEY AUTOINCREMENT,
                        FECHA TEXT,
                        USUARIO TEXT,
                        TIPOASUNTO TEXT,
                        DESCRIPCION TEXT,
                        STATUS TEXT,
                        FECHA_FINALIZADO TEXT,
                        ATENDIDO TEXT
                    )''')

        c.execute('''CREATE TABLE IF NOT EXISTS attachments (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        FOLIO INTEGER,
                        filename TEXT,
                        filepath TEXT,
                        FOREIGN KEY(FOLIO) REFERENCES tickets(FOLIO)
                    )''')

    os.makedirs(ATTACH_DIR, exist_ok=True)


class TicketApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Panel de manejo de Tickets")
        self.root.resizable(False, False)

        self.ultimo_folio = 0 
        self.ventana_historial = None
        self.ventanas_detalle = {}
        root.iconbitmap(r"\\192.168.0.96\Tickets\ticket.ico")


        self.root.geometry("800x350")  
        self.primer_refresco = True  

        self.usuario = getpass.getuser()

        # ---------- Carga de imagen ----------
        img_path = r"\\192.168.0.96\Tickets\logo.png"
        img = Image.open(img_path)
        img = img.resize((110, 40))
        self.img_tk = ImageTk.PhotoImage(img)

        self.main_frame = tk.Frame(root, bg="#e6f2ff", bd=2, relief="groove", padx=10, pady=10)
        self.main_frame.pack(fill="both", expand=True, padx=20, pady=20)


        self.img_label = tk.Label(self.main_frame, image=self.img_tk, bg="#e6f2ff")
        self.img_label.image = self.img_tk
        self.img_label.pack(pady=(20, 5))

        titulo_frame = tk.Frame(self.main_frame, bg="#e6f2ff")
        titulo_frame.pack(pady=(5, 0))


        tk.Button(titulo_frame, text="Ver historial de tickets", font=("Arial", 10, "bold"), fg="blue", command=self.ver_historial_tickets).pack(side="left", padx=20)
        tk.Label(titulo_frame, text="Tickets activos", font=("Arial", 14, "bold"), fg="#333333",bg="#e6f2ff").pack(side="left", padx=10)

        tk.Button(titulo_frame, text="Generar reporte", font=("Arial", 10, "bold"), fg="blue", command=self.reports).pack(side="left", padx=30)

        # ---------- Contenedor del formulario ----------
        form_frame = tk.Frame(self.main_frame)
        form_frame.pack(pady=20)
        tree_frame = tk.Frame(form_frame)
        tree_frame.pack(fill="both", expand=True)

        scrollbar = ttk.Scrollbar(tree_frame, orient="vertical")
        scrollbar.pack(side="right", fill="y")

        self.tree = ttk.Treeview(
            tree_frame,
            columns=("folio", "fecha", "usuario", "tipo", "descripcion", "status"),
            show="headings",
            yscrollcommand=scrollbar.set
        )
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.tree.yview)

        for col, name in zip(self.tree["columns"], ["Folio", "Fecha", "Usuario", "Tipo","Descripcion", "Status",]):
            self.tree.heading(col, text=name)
            self.tree.column(col, width=120)
            self.tree.bind("<Double-1>", self._abrir_detalles_ticket)

        self.tree.tag_configure("abierto", background="#d4fcd4")  
        self.tree.tag_configure("cerrado", background="#fcd4d4")  
        def actualizar():   
            try:
                self._refrescar_tickets(self.tree)
                form_frame.after(10000, actualizar)
            except:
                pass 

        actualizar()

    def reports(self):
        self.ventana_reportes = tk.Toplevel(self.root)
        self.ventana_reportes.title("Generador de Reportes de Tickets")
        self.ventana_reportes.geometry("500x200")

        hoy = datetime.now()
        primer_dia = hoy.replace(day=1)
        ultimo_dia = hoy.replace(day=calendar.monthrange(hoy.year, hoy.month)[1])

        tk.Label(self.ventana_reportes, text="Fecha Inicial (dd/mm/yyyy):", font=("Arial", 12)).grid(row=0, column=0, padx=10, pady=10, sticky="e")
        tk.Label(self.ventana_reportes, text="Fecha Final (dd/mm/yyyy):", font=("Arial", 12)).grid(row=1, column=0, padx=10, pady=10, sticky="e")

        fecha_ini_entry = tk.Entry(self.ventana_reportes, font=("Arial", 12))
        fecha_ini_entry.grid(row=0, column=1, padx=10, pady=10)
        fecha_ini_entry.insert(0, primer_dia.strftime("%d/%m/%Y"))

        fecha_fin_entry = tk.Entry(self.ventana_reportes, font=("Arial", 12))
        fecha_fin_entry.grid(row=1, column=1, padx=10, pady=10)
        fecha_fin_entry.insert(0, ultimo_dia.strftime("%d/%m/%Y"))

        def generar_reporte():
            fecha_ini_str = fecha_ini_entry.get().strip()
            fecha_fin_str = fecha_fin_entry.get().strip()

            try:
                fecha_ini = datetime.strptime(fecha_ini_str, "%d/%m/%Y")
                fecha_fin = datetime.strptime(fecha_fin_str, "%d/%m/%Y")
            except ValueError:
                messagebox.showerror("Error de formato", "Las fechas deben tener el formato: dd/mm/yyyy")
                return

            datos_filtrados = []

            with sqlite3.connect(DB_FILE) as conn:
                c = conn.cursor()
                c.execute("SELECT FOLIO, FECHA, USUARIO, TIPOASUNTO, DESCRIPCION, STATUS, FECHA_FINALIZADO, ATENDIDO FROM tickets")
                for row in c.fetchall():
                    try:
                        fecha_ticket = datetime.strptime(row[1], "%d/%m/%Y %H:%M:%S")
                        if fecha_ini <= fecha_ticket <= fecha_fin:
                            datos_filtrados.append(row)
                    except:
                        continue
                    
            if not datos_filtrados:
                messagebox.showinfo("Sin datos", "No se encontraron tickets en el rango de fechas especificado.")
                return

            layout_path = r"\\192.168.0.96\Tickets\LayoutReporteTickets.xlsx"
            try:
                wb = openpyxl.load_workbook(layout_path)
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo abrir el layout: {e}")
                return

            ws = wb.active

            start_row = 2
            while ws.cell(row=start_row, column=1).value:
                start_row += 1

            for fila_idx, fila_datos in enumerate(datos_filtrados, start=start_row):
                for col_idx, valor in enumerate(fila_datos, start=1):
                    ws.cell(row=fila_idx, column=col_idx, value=valor)

        
            ruta_salida = rf"\\192.168.0.96\Tickets\Reportes\ReporteTickets_{fecha_ini.strftime('%d-%m-%Y')}_a_{fecha_fin.strftime('%d-%m-%Y')}.xlsx"
            try:
                wb.save(ruta_salida)
                messagebox.showinfo("Éxito", f"Reporte guardado en: {ruta_salida}")
            except Exception as e:
                messagebox.showerror("Error al guardar", f"No se pudo guardar el archivo: {e}")

        tk.Button(self.ventana_reportes, text="Generar Reporte", font=("Arial", 12, "bold"), command=generar_reporte).grid(row=2, column=0, columnspan=2, pady=20)


    def ver_historial_tickets(self):
        if self.ventana_historial and self.ventana_historial.winfo_exists():
            self.ventana_historial.lift()
            self.ventana_historial.focus_force()
            return
    
        self.ventana_historial = tk.Toplevel(self.root)
        self.ventana_historial.title("Historial de Tickets Cerrados")
        self.ventana_historial.geometry("1000x400")
        self.ventana_historial.protocol("WM_DELETE_WINDOW", lambda: self._cerrar_historial())
    
        tree = ttk.Treeview(
            self.ventana_historial,
            columns=("folio", "fecha", "usuario", "tipo", "descripcion", "status", "fecha_finalizado", "atendido"),
            show="headings"
        )
    
        tree.tag_configure("Diego Audiffred", background="#d4fcd4")
        tree.tag_configure("Jesus Roman", background="#fcd4d4")
        tree.tag_configure("Admin2", background="#d4e96c")
    
        tree.pack(fill="both", expand=True)
    
        encabezados = ["Folio", "Fecha", "Usuario", "Tipo de Asunto", "Descripción", "Status", "Fecha Finalizado", "Atendido"]
        for col, name in zip(tree["columns"], encabezados):
            tree.heading(col, text=name)
            tree.column(col, width=120)
    
        def cargar_datos():
            for row in tree.get_children():
                tree.delete(row)
            with sqlite3.connect(DB_FILE) as conn:
                c = conn.cursor()
                c.execute("""SELECT FOLIO, FECHA, USUARIO, TIPOASUNTO, DESCRIPCION, STATUS, FECHA_FINALIZADO, ATENDIDO
                             FROM tickets WHERE STATUS = 'Cerrado' ORDER BY -FOLIO""")
                for row in c.fetchall():
                    atendido_por = row[7] or ""  # En caso de NULL
                    tree.insert("", "end", values=row, tags=(atendido_por,))
    
        def abrir_ticket(event):
            item = tree.selection()
            if not item:
                return
            valores = tree.item(item, "values")
            folio = valores[0]
    
            confirmar = messagebox.askyesno("Reabrir Ticket", f"¿Desea abrir nuevamente el ticket #{folio}?")
            if confirmar:
                with sqlite3.connect(DB_FILE) as conn:
                    c = conn.cursor()
                    c.execute("""
                        UPDATE tickets
                        SET STATUS = 'Abierto',
                            FECHA_FINALIZADO = NULL,
                            ATENDIDO = NULL
                        WHERE FOLIO = ?
                    """, (folio,))
                    conn.commit()
                cargar_datos()
    
        # Vincular doble clic al tree
        tree.bind("<Double-1>", abrir_ticket)
    
        # Cargar datos iniciales
        cargar_datos()

    
            


    def _cerrar_historial(self):
        if self.ventana_historial:
            self.ventana_historial.destroy()
            self.ventana_historial = None

    def _abrir_detalles_ticket(self, event):
        item = self.tree.selection()
        if not item:
            return
    
        valores = self.tree.item(item, "values")
        folio = valores[0]
    
        if folio in self.ventanas_detalle and self.ventanas_detalle[folio].winfo_exists():
            self.ventanas_detalle[folio].lift()
            self.ventanas_detalle[folio].focus_force()
            return

    
        with sqlite3.connect(DB_FILE) as conn:
            c = conn.cursor()
            c.execute("SELECT * FROM tickets WHERE FOLIO = ? ", (folio,))
            ticket = c.fetchone()
    
        if ticket:
            c.execute("SELECT filename FROM attachments WHERE FOLIO = ?", (folio,))
            archivos = c.fetchall()
            cantidad_adjuntos = len(archivos)
         
            import tkinter.font as tkFont

            altura_base = 300


            # Fuente que usarán tus Labels
            font = tkFont.Font(family="Arial", size=10)

            # Ancho disponible dentro de la ventana
            ancho_px = 380  

            # Separar por saltos de línea primero
            bloques = ticket[4].split("\n")
            lineas = 0

            for bloque in bloques:
                if not bloque.strip():  # línea vacía
                    lineas += 1
                    continue
                
                palabras = bloque.split()
                linea_actual = ""
                for palabra in palabras:
                    if font.measure(linea_actual + " " + palabra) > ancho_px:
                        lineas += 1
                        linea_actual = palabra
                    else:
                        linea_actual += " " + palabra
                lineas += 1  # cuenta la última línea de ese bloque

            lineas_desc = lineas
            altura_desc = max(50, 30 * lineas_desc)

            altura_adjuntos = 20 * cantidad_adjuntos

            altura_total = altura_base + altura_desc + altura_adjuntos

            ventana = tk.Toplevel(self.root)
            ventana.title(f"Detalles del Ticket #{folio}")
            ventana.geometry(f"400x{altura_total}")
            ventana.resizable(False, False)
            self.ventanas_detalle[folio] = ventana


            ventana.protocol("WM_DELETE_WINDOW", lambda: self._cerrar_detalle(folio))


    
            campos = ["Folio", "Fecha", "Usuario", "Tipo de Asunto", "Descripción", "Status", "Fecha Finalizado", "Atendido"]
    
            row_actual = 0
            for i, (campo, valor) in enumerate(zip(campos, ticket)):
                tk.Label(ventana, text=f"{campo}:", font=("Arial", 11, "bold")).grid(row=row_actual, column=0, sticky="w", padx=10, pady=2)
    
                if campo == "Descripción":
                    desc = tk.Label(
                        ventana,
                        text=valor,
                        font=("Arial", 11),
                        wraplength=360,
                        justify="left",
                        anchor="nw"
                    )
                    desc.grid(row=row_actual+1, column=0, columnspan=2, sticky="w", padx=10, pady=(0, 10))
                    row_actual += 2  
                else:
                    tk.Label(
                        ventana,
                        text=valor,
                        font=("Arial", 11),
                        wraplength=260,
                        justify="left",
                        anchor="w"
                    ).grid(row=row_actual, column=1, sticky="w", padx=10, pady=2)
                    row_actual += 1
    
            # Archivos adjuntos
            c.execute("SELECT filename FROM attachments WHERE FOLIO = ?", (folio,))
            archivos = c.fetchall()
    
            if archivos:
                tk.Label(ventana, text="Archivos adjuntos:", font=("Arial", 11, "bold")).grid(
                    row=row_actual, column=0, sticky="nw", padx=10, pady=5
                )
                for i, (nombre,) in enumerate(archivos):
                    def abrir_archivo(ruta=nombre):
                        archivo_completo = os.path.join(ATTACH_DIR, f"{folio}_{ruta}")
                        if os.path.exists(archivo_completo):
                            os.startfile(archivo_completo)
                        else:
                            messagebox.showerror("Archivo no encontrado", f"No se encontró: {archivo_completo}")
    
                    enlace = tk.Label(
                        ventana,
                        text=nombre,
                        font=("Arial", 11, "underline"),
                        fg="blue",
                        cursor="hand2"  
                    )
                    enlace.grid(row=row_actual+i, column=1, sticky="w", padx=10, pady=2)
                    enlace.bind("<Button-1>", lambda e, ruta=nombre: abrir_archivo(ruta))
            def cerrar_ticket():
                now = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
                atendido = self.usuario  # usuario actual del sistema
                with sqlite3.connect(DB_FILE) as conn:
                    c = conn.cursor()
                    c.execute('''UPDATE tickets 
                                 SET STATUS = ?, FECHA_FINALIZADO = ?, ATENDIDO = ?
                                 WHERE FOLIO = ?''',
                              ("Cerrado", now, atendido, folio))
                    conn.commit()
                messagebox.showinfo("Ticket cerrado", f"El ticket #{folio} fue cerrado correctamente.")
                ventana.destroy()
                self._refrescar_tickets(self.tree)
            
            tk.Button(ventana, text="Cerrar Ticket", font=("Arial", 12, "bold"), fg="red", command=cerrar_ticket).grid(
                row=len(ticket)+len(archivos)+1, column=1, sticky="w", padx=10, pady=15
            )
            def actualizar():   
                try:
                    self._refrescar_tickets(self.tree)
                    ventana.after(10000, actualizar)
                except:
                    pass 

            actualizar()
    def _cerrar_detalle(self, folio):
        if folio in self.ventanas_detalle:
            self.ventanas_detalle[folio].destroy()
            del self.ventanas_detalle[folio]

    def _refrescar_tickets(self, tree):
        for item in tree.get_children():
            tree.delete(item)

        with sqlite3.connect(DB_FILE) as conn:
            c = conn.cursor()
            c.execute("SELECT FOLIO, FECHA, USUARIO, TIPOASUNTO, DESCRIPCION, STATUS FROM tickets WHERE STATUS = ? ORDER BY -FOLIO", ("Abierto",))
            registros = c.fetchall()


            if registros:
                folio_mas_alto = registros[0][0]
                if folio_mas_alto > self.ultimo_folio:
                    if not self.primer_refresco:
                        winsound.PlaySound(r"\\192.168.0.96\Tickets\bellsound.wav", winsound.SND_FILENAME | winsound.SND_ASYNC)
                    self.ultimo_folio = folio_mas_alto

            self.primer_refresco = False        

            for row in registros:
                tag = "abierto" if row[5] == "Abierto" else "cerrado"
                tree.insert("", "end", values=row, tags=(tag,))

                       
if __name__ == "__main__":
    init_db()
    root = tk.Tk()
    app = TicketApp(root)
    root.mainloop()
