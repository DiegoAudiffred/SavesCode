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
        self.root.title("Envio de Tickets")
        self.root.resizable(False, False)
        self.folios_cerrados_previos = set()
        self.ventana_tickets = None
        root.iconbitmap(r"\\192.168.0.96\Tickets\ticket.ico")
        self.ventana_historial = None

        self.max_caracteres = 300 
        self.root.geometry("550x500")
        self.usuario = getpass.getuser()
        with sqlite3.connect(DB_FILE) as conn:
            c = conn.cursor()
            c.execute("SELECT FOLIO FROM tickets WHERE USUARIO = ? AND STATUS = 'Cerrado'", (self.usuario,))
            self.folios_cerrados_previos = set(f[0] for f in c.fetchall())
        # ----------- Contenedor principal -------------
        self.main_frame = tk.Frame(root)
        self.main_frame.pack(fill="both", expand=True)
        # ----------- Imagen centrada horizontalmente -------------
        # Cargar y mostrar logo
        imagen_logo = Image.open(r"\\192.168.0.96\Tickets\logo.png").resize((110, 40))
        self.img_tk = ImageTk.PhotoImage(imagen_logo)
        logo_label = tk.Label(self.main_frame, image=self.img_tk)
        logo_label.image = self.img_tk  # evitar que se borre
        logo_label.pack(pady=(20, 5))
        titulo = tk.Label(
            self.main_frame,
            text="Envío de Tickets",
            font=("Arial", 14, "bold"),
            fg="#333333"
        )
        titulo.pack()
        # ---------- Contenedor del formulario ----------
        form_frame = tk.Frame(self.main_frame)
        form_frame.pack(pady=10)
        # ---------- Remitente ----------
        tk.Label(form_frame, text="Remitente:", font=("Arial", 16, "bold"), fg="#00cccc").grid(
            row=0, column=0, sticky='w', padx=10, pady=5
        )
        tk.Label(form_frame, text=self.usuario, font=("Arial", 12)).grid(
            row=0, column=1, sticky='w', padx=10, pady=5
        )
        self.time_label = tk.Label(form_frame, text=datetime.now().strftime("%d/%m/%Y %H:%M:%S"), font=("Arial", 12))
        self.time_label.grid(row=0, column=1, sticky='w', padx=(180, 0))
        # ---------- Tema ----------
        tk.Label(form_frame, text="Asunto:", font=("Arial", 16, "bold"), fg="#00cccc").grid(
            row=1, column=0, sticky='w', padx=10, pady=5
        )
        self.topic_var = tk.StringVar()
        self.topic_options = ["Soporte de software", "Soporte de hardware", "Sin conexión" ,"Impresiones","Accesos a páginas web","Correos","Perfiles de acceso al sistema", "Cambios a Kepler", "Flujo de ventas","Caida de kepler","Reportes"]
        self.topic_menu = ttk.Combobox(
            form_frame,
            textvariable=self.topic_var,
            values=self.topic_options,
            font=("Arial", 12, "bold"),
            state="readonly",
            width=20
        )
        self.topic_menu.grid(row=1, column=1, sticky='w', padx=10, pady=5)
        self.topic_menu.current(0)
        # ---------- Folio ----------
        with sqlite3.connect(DB_FILE) as conn:
            c = conn.cursor()
            c.execute("SELECT MAX(FOLIO) FROM tickets")
            resultado = c.fetchone()[0]
            self.next_folio = (resultado or 0) + 1
        self.folio_label = tk.Label(form_frame, text=f"Folio: {self.next_folio}", font=("Arial", 12, "bold"), fg="purple")
        self.folio_label.grid(row=1, column=1, sticky='w', padx=(220,0))
        # ---------- Descripcion ----------
        tk.Label(form_frame, text="Descripción:", font=("Arial", 14, "bold"), fg="#00cccc").grid(row=2, column=0, sticky='nw', padx=10, pady=5)
        self.text = tk.Text(form_frame, height=4, width=40, font=("Arial", 11))
        self.text.grid(row=2, column=1, padx=10, pady=5)
        self.text.bind("<KeyRelease>", self._verificar_limite)
        self.attachments = []
        #-------------Agregar archivos--------------
        tk.Button(form_frame, text="Archivos", font=("Arial", 14, "bold"), fg="#00cccc",command=self.add_attachment).grid(row=3, column=0, sticky='w', padx=10, pady=5)
        self.file_frame = tk.Frame(form_frame)
        self.file_frame.grid(row=3, column=1, sticky='w', padx=10, pady=5)
        tk.Label(form_frame, text="Opcional", font=("Arial", 10),fg="purple").grid(
            row=3, column=0, sticky='w',pady=(0,75),padx=10
        )
        #-------------Enviar ticket--------------
        self.buttons_frame = tk.Frame(form_frame)
        self.buttons_frame.grid(row=3, column=3, sticky='w', padx=10, pady=5)
        tk.Button(form_frame, text="Enviar Ticket", font=("Arial", 14, "bold"), fg="purple", command=self.save_ticket).grid(
            row=5, column=1, sticky='w',padx=10
        )
        #-------------Ver ticket--------------
        tk.Button(form_frame, text="Tickets Activos", font=("Arial", 14, "bold"), fg="black", command=self.show_tickets).grid(
            row=5, column=0, sticky='w',padx=10
        )
        tk.Button(form_frame, text="Ver Historial", font=("Arial", 14, "bold"), fg="orange", command=self.show_historial).grid(
            row=5, column=1, sticky='w', padx=(170,0)
        )
        with sqlite3.connect(DB_FILE) as conn:
            c = conn.cursor()
            c.execute("SELECT COUNT(*) FROM tickets WHERE USUARIO = ? AND STATUS = 'Abierto'", (self.usuario,))
            abiertos = c.fetchone()[0]

        if abiertos > 0:
            
            self.show_tickets()


    def _verificar_limite(self, event=None):
            contenido = self.text.get("1.0", "end-1c")
            if len(contenido) > self.max_caracteres:
                self.text.delete("1.0", "end")
                self.text.insert("1.0", contenido[:self.max_caracteres])
                messagebox.showwarning("Límite de caracteres", f"Solo se permiten {self.max_caracteres} caracteres.")
        
    def save_ticket(self):
            fecha = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            usuario = self.usuario
            tipo_asunto = self.topic_var.get()
            descripcion = self.text.get("1.0", "end").strip()
            status = "Abierto"
            fecha_finalizado = ""
            atendido = ""
            if not descripcion:
                messagebox.showwarning("Faltan datos", "La descripción no puede estar vacía.")
                return
            with sqlite3.connect(DB_FILE) as conn:
                c = conn.cursor()
                c.execute('''INSERT INTO tickets (FECHA, USUARIO, TIPOASUNTO, DESCRIPCION, STATUS, FECHA_FINALIZADO, ATENDIDO)
                              VALUES (?, ?, ?, ?, ?, ?, ?)''',
                           (fecha, usuario, tipo_asunto, descripcion, status, fecha_finalizado, atendido))
                folio = c.lastrowid

                for archivo in self.attachments:
                    nombre = os.path.basename(archivo)
                    destino = os.path.join(ATTACH_DIR, f"{folio}_{nombre}")
                    shutil.copy(archivo, destino)
                    c.execute('''INSERT INTO attachments (FOLIO, filename, filepath)
                                 VALUES (?, ?, ?)''', (folio, nombre, destino))
            self.attachments.clear()
            self.text.delete("1.0", "end")
            for widget in self.file_frame.winfo_children():
                widget.destroy()
            messagebox.showinfo("Ticket creado exitosamente", f"El ticket fue enviado exitosamente a sistemas \nNúmero de folio: {folio}")
            with sqlite3.connect(DB_FILE) as conn:
                c = conn.cursor()
                c.execute("SELECT MAX(FOLIO) FROM tickets")
                resultado = c.fetchone()[0]
                self.next_folio = (resultado or 0) + 1
            now = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            self.time_label.config(text=now)

            self.folio_label.config(text=f"Folio: {self.next_folio}")
            self.show_tickets()
    
    def add_attachment(self):
        files = filedialog.askopenfilenames()
        for f in files:
            if f not in self.attachments:
                self.attachments.append(f)
                self._mostrar_archivo(f)

    def _mostrar_archivo(self, filepath):
        frame = tk.Frame(self.file_frame)
        frame.pack(anchor='w')
    
        nombre = os.path.basename(filepath)
        tk.Label(frame, text=nombre, font=("Arial", 10)).pack(side="left")
    
        eliminar = tk.Button(frame, text="✖", fg="red", command=lambda: self._eliminar_archivo(filepath, frame), bd=0, font=("Arial", 10, "bold"))
        eliminar.pack(side="left", padx=5)

    def _eliminar_archivo(self, filepath, widget_frame):
        if filepath in self.attachments:
            self.attachments.remove(filepath)
        widget_frame.destroy()
  
    def _refrescar_tickets(self, tree):
        for item in tree.get_children():
            tree.delete(item)

        with sqlite3.connect(DB_FILE) as conn:
            c = conn.cursor()
            c.execute("SELECT FOLIO, FECHA, USUARIO, TIPOASUNTO, STATUS, ATENDIDO FROM tickets WHERE USUARIO = ? AND STATUS = ? ORDER BY -FOLIO", (self.usuario,"Abierto",))
            for row in c.fetchall():
                tag = "abierto" if row[4] == "Abierto" else "cerrado"
                tree.insert("", "end", values=row, tags=(tag,))
    
    def show_historial(self):
     if hasattr(self, "ventana_historial") and self.ventana_historial and self.ventana_historial.winfo_exists():
         self.ventana_historial.lift()
         self.ventana_historial.focus_force()
         return

     self.ventana_historial = tk.Toplevel(self.root)
     self.ventana_historial.title(f"Historial de Tickets de {self.usuario}")
     self.ventana_historial.geometry("750x400")

     tree = ttk.Treeview(self.ventana_historial, columns=("folio", "fecha", "usuario", "tipo", "status", "atendido"), show="headings")
     tree.pack(fill="both", expand=True)

     for col, name in zip(tree["columns"], ["Folio", "Fecha", "Usuario", "Tipo", "Status", "Atendido"]):
         tree.heading(col, text=name)
         tree.column(col, width=100)

     tree.tag_configure("abierto", background="#d4fcd4")
     tree.tag_configure("cerrado", background="#fcd4d4")

     with sqlite3.connect(DB_FILE) as conn:
         c = conn.cursor()
         c.execute("SELECT FOLIO, FECHA, USUARIO, TIPOASUNTO, STATUS, ATENDIDO FROM tickets WHERE USUARIO = ? ORDER BY -FOLIO", (self.usuario,))
         for row in c.fetchall():
             tag = "abierto" if row[4] == "Abierto" else "cerrado"
             tree.insert("", "end", values=row, tags=(tag,))

     # Cuando se cierre la ventana, limpiar la referencia
     def limpiar_historial():
         self.ventana_historial = None

     self.ventana_historial.protocol("WM_DELETE_WINDOW", lambda: [self.ventana_historial.destroy(), limpiar_historial()])

    def show_tickets(self):
       if self.ventana_tickets and self.ventana_tickets.winfo_exists():
           self.ventana_tickets.lift()
           self.ventana_tickets.focus_force()
           return

       self.ventana_tickets = tk.Tk()
       self.ventana_tickets.title(f"Tickets Abiertos de {self.usuario}")
       self.ventana_tickets.geometry("700x300")

       tree = ttk.Treeview(self.ventana_tickets, columns=("folio", "fecha", "usuario", "tipo", "status", "atendido"), show="headings")
       tree.pack(fill="both", expand=True)

       for col, name in zip(tree["columns"], ["Folio", "Fecha", "Usuario", "Tipo", "Status", "Atendido"]):
           tree.heading(col, text=name)
           tree.column(col, width=100)

       tree.tag_configure("abierto", background="#d4fcd4")
       tree.tag_configure("cerrado", background="#fcd4d4")

       def actualizar():
           with sqlite3.connect(DB_FILE) as conn:
               c = conn.cursor()
               c.execute("SELECT FOLIO FROM tickets WHERE USUARIO = ? AND STATUS = 'Cerrado'", (self.usuario,))
               folios_actuales = set(f[0] for f in c.fetchall())

           nuevos_cerrados = folios_actuales - self.folios_cerrados_previos
           for folio in nuevos_cerrados:
               try:
                   import winsound
                   winsound.PlaySound(r"\\192.168.0.96\Tickets\bellsound.wav", winsound.SND_FILENAME | winsound.SND_ASYNC)
               except:
                   pass

               messagebox.showinfo("Ticket Resuelto", f"Tu ticket {folio} ha sido resuelto.")

           self.folios_cerrados_previos = folios_actuales
           self._refrescar_tickets(tree)

           if self.ventana_tickets and self.ventana_tickets.winfo_exists():
               self.ventana_tickets.after(10000, actualizar)

       def al_cerrar_ventana_tickets():
            with sqlite3.connect(DB_FILE) as conn:
               c = conn.cursor()
               c.execute("SELECT COUNT(*) FROM tickets WHERE USUARIO = ? AND STATUS = 'Abierto'", (self.usuario,))
               abiertos = c.fetchone()[0]
            if abiertos > 0:
               messagebox.showinfo("No se puede cerrar", "Tienes tickets abiertos. Esta ventana debe permanecer abierta.")
            else:
               self.ventana_tickets.destroy()
               self.ventana_tickets = None

       self.ventana_tickets.protocol("WM_DELETE_WINDOW", al_cerrar_ventana_tickets)

       self._refrescar_tickets(tree)
       actualizar()


# Ejecuta
if __name__ == "__main__":
    init_db()
    root = tk.Tk()
    app = TicketApp(root)
    root.mainloop()
