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

from datetime import datetime, timedelta
import calendar
ruta = rf"\\192.168.0.96\Servidor$$\XML\LayoutsDisposiciones"

class MailsApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Panel de manejo de Tickets")
        self.root.resizable(False, False)

        self.ultimo_folio = 0 
        self.ventana_historial = None
        self.ventanas_detalle = {}
        #root.iconbitmap(r"\\192.168.0.96\Tickets\ticket.ico")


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

        self.tree.tag_configure("abierto", background="#d4fcd4")  
        self.tree.tag_configure("cerrado", background="#fcd4d4")  
        def actualizar():   
            try:
                self._refrescar_tickets(self.tree)
                form_frame.after(10000, actualizar)
            except:
                pass 

        actualizar()

def _refrescar_tickets(self, tree):
  pass

if __name__ == "__main__":
    root = tk.Tk()
    app = MailsApp(root)
    root.mainloop()
