import os
import sys
import json
import time
import shutil
import threading
import datetime
import logging
import random
import subprocess
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor
from turtle import pd
from tkinter import Toplevel, messagebox
from tkinterweb import HtmlFrame
import webview
from pathlib import Path

from docx import Document
from bs4 import BeautifulSoup

import pdfkit

# Firebase
import firebase_admin
from firebase_admin import credentials, firestore

# Tkinter UI
import tkinter as tk
from tkinter import ttk, messagebox, Toplevel, Label, Button, StringVar, Text, Scrollbar, Listbox, simpledialog, OptionMenu, filedialog
from tkinter.scrolledtext import ScrolledText

# PIL para imágenes
from PIL import Image, ImageTk

# OpenCV y cámara
import cv2
from pygrabber.dshow_graph import FilterGraph # type: ignore

# Office y PDF
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from docx import Document
from docx.shared import Inches
from docx2pdf import convert

# Web y navegador embebido
import webbrowser
from tkinterweb import HtmlFrame # type: ignore

# Eventos y teclado
from pynput import keyboard # type: ignore
from threading import Event


def probar_camara(index):
    cap = cv2.VideoCapture(index) # Usa DirectShow (Windows)
    if cap.isOpened():
        cap.release()
        return index
    return None

def detectar_camaras(max_camaras=10):
    with ThreadPoolExecutor() as executor:
        resultados = list(executor.map(probar_camara, range(max_camaras)))
    return [i for i in resultados if i is not None]

def obtener_nombres_camaras():
    graph = FilterGraph()
    return graph.get_input_devices()

def buscar_camara_concurrente(index):
    try:
        cap = cv2.VideoCapture(index)
        if cap.isOpened():
            cap.release()
            return index
        cap.release()
    except:
        pass
    return None

def detectar_camaras_rapido(max_camaras=10):
    with ThreadPoolExecutor(max_workers=5) as executor:
        resultados = list(executor.map(buscar_camara_concurrente, range(max_camaras)))
    return [i for i in resultados if i is not None]

def obtener_nombres_camaras():
    try:
        graph = FilterGraph()
        return graph.get_input_devices()
    except:
        return []


def resource_path(relative_path):
    """Compatibilidad con ejecutables empaquetados"""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)

# Ruta al archivo de credenciales
cred_path = resource_path("credenciales-firebase.json")

# Conexión a Firebase
if not firebase_admin._apps:
    cred = credentials.Certificate(cred_path)
    firebase_admin.initialize_app(cred)

db = firestore.client()

def cargar_usuarios():
    try:
        usuarios_ref = db.collection("usuarios").stream()
        usuarios = [doc.to_dict() for doc in usuarios_ref]
        return {"usuarios": usuarios}
    except Exception as e:
        print("Error al cargar usuarios desde Firebase:", e)
        return {"usuarios": []}


def guardar_usuarios(usuarios):
    """Guarda todos los usuarios en Firestore."""
    try:
        for usuario in usuarios["usuarios"]:
            email = usuario["email"]
            doc_ref = db.collection("usuarios").document(email)
            doc_ref.set(usuario)  # Guarda todo el diccionario
        print("✅ Usuarios guardados en Firebase.")
    except Exception as e:
        print("❌ Error al guardar usuarios en Firebase:", e)


def agregar_usuario(email, password, rol, nombre, identificacion, telefono):
    doc_ref = db.collection("usuarios").document(email)
    if doc_ref.get().exists:
        print("El usuario ya existe en Firebase.")
        return False

    doc_ref.set({
        "email": email,
        "password": password,
        "rol": rol,
        "nombre": nombre,
        "identificacion": identificacion,
        "telefono": telefono
    })

    print(f"Usuario {email} agregado correctamente en Firebase.")
    return True


def resource_path(relative_path):
    """ Obtiene la ruta del archivo al estar empaquetado con PyInstaller """
    try:
        # PyInstaller crea una carpeta temporal y almacena los archivos allí
        base_path = sys._MEIPASS
    except AttributeError:
        base_path = os.path.abspath(".")
    
    return os.path.join(base_path, relative_path)

class EditorPlantillaDiagnostico(tk.Frame):
    def __init__(self, parent, datos_paciente, imagenes):
        super().__init__(parent, bg="white")
        self.datos_paciente = datos_paciente
        self.imagenes = imagenes
        self.camino_txt = os.path.join(datos_paciente["ruta_carpeta"], "datos.txt")

        self.crear_widgets()

    def crear_widgets(self):
        # Barra de herramientas primero
        self.toolbar = tk.Frame(self, bg="#e0e0e0")
        self.toolbar.pack(fill="x")

        tk.Button(self.toolbar, text="📄 Insertar datos", command=self.insertar_datos_paciente).pack(side="left", padx=5)
        tk.Button(self.toolbar, text="🖼 Insertar imágenes", command=self.insertar_imagenes).pack(side="left", padx=5)
        tk.Button(self.toolbar, text="💾 Guardar .docx", command=self.guardar_docx).pack(side="left", padx=5)
        tk.Button(self.toolbar, text="📤 Exportar PDF", command=self.exportar_pdf).pack(side="left", padx=5)

        # Ahora el editor debajo
        self.texto = ScrolledText(self, wrap="word", font=("Arial", 12))
        self.texto.pack(fill="both", expand=True, padx=10, pady=10)


    def insertar_datos_paciente(self):
        # Leer datos del archivo TXT si existe
        if os.path.exists(self.camino_txt):
            with open(self.camino_txt, "r", encoding="utf-8") as f:
                texto = f.read()
        else:
            # Si no hay archivo, usar los datos del JSON
            texto = "\n".join([f"{k.replace('_', ' ').capitalize()}: {v}" for k, v in self.datos_paciente.items()])

        self.texto.insert("end", texto + "\n\n")

    def insertar_imagenes(self):
        for img_path in self.imagenes:
            if os.path.exists(img_path):
                try:
                    # Abrir imagen y escalar para que no sea gigante
                    img = Image.open(img_path)
                    img.thumbnail((400, 400))  # tamaño máximo
                    tk_img = ImageTk.PhotoImage(img)

                    # Insertar en el editor
                    self.texto.image_create("end", image=tk_img)
                    self.texto.insert("end", "\n\n")

                    # Guardar referencia
                    self._imagenes_ref.append(tk_img)
                except Exception as e:
                    self.texto.insert("end", f"[Error al cargar {img_path}: {e}]\n")
            else:
                self.texto.insert("end", f"[Imagen no encontrada: {img_path}]\n")


    def guardar_docx(self):
        path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Documento Word", "*.docx")])
        if not path:
            return

        doc = Document()
        doc.add_heading("Informe de Diagnóstico", 0)

        # Insertar texto del editor
        for line in self.texto.get("1.0", "end").splitlines():
            if line.strip().startswith("[Imagen:"):
                nombre_archivo = line.strip().split(":")[1].strip(" ]")
                imagen_path = next((img for img in self.imagenes if os.path.basename(img) == nombre_archivo), None)
                if imagen_path:
                    try:
                        doc.add_picture(imagen_path, width=Inches(5))
                        doc.add_paragraph("")  # Espaciado
                    except Exception as e:
                        print(f"⚠️ Error insertando imagen {imagen_path}: {e}")
                continue
            doc.add_paragraph(line)

        doc.save(path)
        messagebox.showinfo("Guardado", f"Documento guardado en:\n{path}")

    def exportar_pdf(self):
        try:
            html_content = self.texto.get("1.0", "end-1c")  
            ruta_pdf = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF files", "*.pdf")])

            if not ruta_pdf:
                return

            config = pdfkit.configuration(wkhtmltopdf=r"C:\Program Files (x86)\wkhtmltopdf\bin\wkhtmltopdf.exe")
            pdfkit.from_string(html_content, ruta_pdf, configuration=config)

            messagebox.showinfo("Éxito", "Informe exportado como PDF correctamente.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo exportar el PDF: {e}")

    def guardar_docx_custom(self, path):
        doc = Document()
        doc.add_heading("Informe de Diagnóstico", 0)

        for line in self.texto.get("1.0", "end").splitlines():
            if line.strip().startswith("[Imagen:"):
                nombre_archivo = line.strip().split(":")[1].strip(" ]")
                imagen_path = next((img for img in self.imagenes if os.path.basename(img) == nombre_archivo), None)
                if imagen_path:
                    try:
                        doc.add_picture(imagen_path, width=Inches(5))
                        doc.add_paragraph("")
                    except Exception as e:
                        print(f"⚠️ Error insertando imagen {imagen_path}: {e}")
                continue
            doc.add_paragraph(line)
        doc.save(path)

# Clase principal de la aplicación
class Aplicacion(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sistema Médico")
        self.state('zoomed')
        self.current_user_id = None

        # Conexión a la base de datos
        self.conn = None
        self.cursor = None
    
        # Crea un contenedor principal
        container = tk.Frame(self, bg="#BEE8E7")
        container.pack(fill="both", expand=True)

        # Contenedor principal que contiene todas las páginas
        container.grid_rowconfigure(0, weight=1)
        container.grid_columnconfigure(0, weight=1)
        
        self.frames = {}
        for F in (PaginaLogin, PaginaDashboardAdmin, PaginaDashboardSuperadmin):
            page_name = F.__name__
            frame = F(parent=container, controller=self, cursor=None, bg="#184079")
            self.frames[page_name] = frame
            frame.grid(row=0, column=0, sticky="nsew")
        
        self.mostrar_pagina("PaginaLogin")
    
    def set_user_id(self, user_id):
        self.current_user_id = user_id

    def get_user_id(self):
        return self.current_user_id

    def mostrar_pagina(self, page_name):
        frame = self.frames[page_name]
        frame.tkraise()
        if page_name == "PaginaLogin":
            frame.clear_entries()  # Limpia los campos al mostrar la página de login
        # PASAR el user_id a la página destino
        if hasattr(frame, "set_usuario"):
            frame.set_usuario(self.get_user_id())

        frame.tkraise()
   
    def set_user_id(self, user_id):
        self.current_user_id = user_id
        self.frames["PaginaDashboardAdmin"].current_user_id = user_id  # Pasar user_id a la página de DashboardAdmin
        self.frames["PaginaDashboardSuperadmin"].current_user_id = user_id  # Pasar user_id a la página de DashboardSuperadmin

class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command=None, width=180, height=50,
                 btn_color="#35B9D6", hover_color="#0056b3", text_color="white",
                 hover_text_color="#1C86AA", bg_color=None, border_color="white",
                 hover_border_color="#1C86AA", selected_border_color="#888888", 
                 radius=25, **kwargs):
        super().__init__(parent, **kwargs, highlightthickness=0, bd=0, width=width, height=height)
        
        self.command = command
        self.radius = radius  # Aumentado para más ovalado
        self.btn_color = btn_color
        self.hover_color = hover_color
        self.text_color = text_color
        self.hover_text_color = hover_text_color
        self.text = text
        self.bg_color = bg_color if bg_color else parent["bg"]
        self.border_color = border_color  
        self.hover_border_color = hover_border_color  
        self.selected_border_color = selected_border_color  
        self.current_border = self.border_color  

        self.configure(bg=self.bg_color)

        # Dibujar botón inicial con borde blanco
        self.draw_button(self.btn_color, self.text_color, self.current_border)

        # Eventos para animación y bordes
        self.bind("<Button-1>", self.on_click)
        self.bind("<Enter>", self.on_hover)
        self.bind("<Leave>", self.on_leave)
        self.bind("<FocusIn>", self.on_focus)
        self.bind("<FocusOut>", self.on_unfocus)

    def draw_button(self, color, text_color, border):
        """Dibuja el botón con bordes ovalados y un borde completo."""
        self.delete("all")
        w, h = self.winfo_reqwidth(), self.winfo_reqheight()
        r = min(self.radius, h // 2)  # Evitar que el radio sea mayor que la altura

        # Dibujar borde
        self.create_round_rect(2, 2, w-2, h-2, r, fill=border, outline=border)

        # Dibujar botón sobre el borde
        self.create_round_rect(4, 4, w-4, h-4, r, fill=color, outline=color)

        # Agregar el texto centrado
        self.text_id = self.create_text(w // 2, h // 2, text=self.text, fill=text_color, font=("Montserrat", 12, "bold"))

    def create_round_rect(self, x1, y1, x2, y2, radius, fill, outline):
        """Dibuja un rectángulo con bordes ovalados más suaves."""
        points = [
            x1 + radius * 1.5, y1,
            x2 - radius * 1.5, y1,
            x2, y1, x2, y1 + radius * 1.5,
            x2, y2 - radius * 1.5,
            x2, y2, x2 - radius * 1.5, y2,
            x1 + radius * 1.5, y2,
            x1, y2, x1, y2 - radius * 1.5,
            x1, y1 + radius * 1.5,
            x1, y1
        ]
        return self.create_polygon(points, smooth=True, fill=fill, outline=outline, width=2)

    def on_click(self, event):
        """Mantiene el borde blanco y ejecuta el comando al hacer clic."""
        self.draw_button(self.hover_color, self.text_color, self.border_color)
        if self.command:
            self.command()

    def on_hover(self, event):
        """Cambia el color del botón y del texto, y pone el borde en #1C86AA al pasar el cursor."""
        self.draw_button(self.hover_color, self.hover_text_color, self.hover_border_color)

    def on_leave(self, event):
        """Restaura el color del botón y el borde blanco al salir el cursor."""
        self.draw_button(self.btn_color, self.text_color, self.border_color)

    def on_focus(self, event):
        """Cambia el borde a un color más opaco al seleccionar el botón."""
        self.current_border = self.selected_border_color
        self.draw_button(self.btn_color, self.text_color, self.current_border)

    def on_unfocus(self, event):
        """Restaura el borde blanco cuando pierde el foco."""
        self.current_border = self.border_color
        self.draw_button(self.btn_color, self.text_color, self.current_border)

class PaginaLogin(tk.Frame):
    def __init__(self, parent, controller, cursor, bg):
        super().__init__(parent, bg=bg)
        self.controller = controller
        

        self.conn = None  
        self.cursor = None
    

        # Configura el frame para llenar todo el espacio disponible
        self.pack(fill="both", expand=True)
        
        # Crea un contenedor para centrar los elementos de la página de login
        container = tk.Frame(self, bg=bg)
        container.place(relx=0.5, rely=0.5, anchor="center", relwidth=0.5, relheight=0.7)
        
        # Cargar y colocar el logo
        logo_path = resource_path("df_medikal_logo.png")
        logo_image = Image.open(logo_path)  # Carga la imagen usando PIL
        logo_image = logo_image.resize((400, 100), Image.LANCZOS)  # Cambiado a Image.LANCZOS
        logo_photo = ImageTk.PhotoImage(logo_image)
        logo_label = tk.Label(container, image=logo_photo, bg=bg)
        logo_label.image = logo_photo  # Mantiene una referencia para que no sea recolectado por el garbage collector
        logo_label.pack(pady=20)
        
        tk.Label(container, text="Login", font=("Montserrat", 30, "bold"), fg="#59BCD7", bg=bg).pack(pady=10)
        
        tk.Label(container, text="Usuario",font=("Montserrat"), fg="#59BCD7", bg=bg).pack(pady=5)
        self.entry_usuario = ttk.Entry(container, width=30)
        self.entry_usuario.pack(pady=5)
        
        tk.Label(container, text="Contraseña", font=("Montserrat"), fg="#59BCD7", bg=bg).pack(pady=5)
        self.entry_contraseña = ttk.Entry(container, show="*", width=30)
        self.entry_contraseña.pack(pady=5)
        
         # Botón redondeado con menor altura
        btn_login = RoundedButton(container, text="Ingresar", command=self.login, width=150, height=40, radius=15)
        btn_login.pack(pady=20)

         # Enlace "¿Olvidaste tu contraseña?"
        btn_olvido = tk.Label(container, text="¿Olvidaste tu contraseña?", font=("Montserrat", 10, "underline"),
                              fg="#59BCD7", bg=bg, cursor="hand2")
        btn_olvido.pack(pady=5)
        btn_olvido.bind("<Button-1>", lambda event: self.mostrar_soporte())

        # Vincular la tecla Enter al campo de contraseña
        self.entry_contraseña.bind("<Return>", lambda event: self.login())

    def mostrar_soporte(self):
        """Muestra una ventana emergente con los datos de soporte."""
        messagebox.showinfo("Recuperación de Contraseña",
                            "Si olvidaste tu contraseña, contacta con soporte:\n\n"
                            "📧 Email: soportedfmedikal@gmail.com\n"
                            "📞 Teléfono: +57 3102974674\n")


        # Vincular la tecla Enter al campo de contraseña
        self.entry_contraseña.bind("<Return>", lambda event: self.login())

    def clear_entries(self):
        self.entry_usuario.delete(0, tk.END)
        self.entry_contraseña.delete(0, tk.END)

    def login(self):
        usuario = self.entry_usuario.get().strip()
        contraseña = self.entry_contraseña.get().strip()

        try:
            # Buscar al usuario por su email (documento en Firestore)
            doc_ref = db.collection("usuarios").document(usuario)
            doc = doc_ref.get()

            if doc.exists:
                user_data = doc.to_dict()
                
                # Verificar la contraseña
                if user_data["password"] == contraseña:
                    self.controller.set_user_id(usuario)  # Guardar el email como ID del usuario actual

                    # Redirigir según el rol
                    if user_data["rol"] == "admin":
                        self.controller.mostrar_pagina("PaginaDashboardAdmin")
                    elif user_data["rol"] == "superadmin":
                        self.controller.mostrar_pagina("PaginaDashboardSuperadmin")
                    else:
                        messagebox.showinfo("Info", f"Rol desconocido: {user_data['rol']}")
                    return
                else:
                    messagebox.showerror("Error", "Contraseña incorrecta.")
            else:
                messagebox.showerror("Error", "El usuario no existe.")

        except Exception as e:
            print("❌ Error al iniciar sesión con Firebase:", e)
            messagebox.showerror("Error", "Hubo un problema al conectarse con Firebase.")


# Clase para manejar el scroll en el marco de contenido
class ScrollableFrame(ttk.Frame):
    def __init__(self, container, *args, **kwargs):
        super().__init__(container, style="Custom.TFrame", *args, **kwargs)
        
        # Configuración del estilo para el marco scrollable
        style = ttk.Style()
        style.configure("Custom.TFrame", background="#ffffff")  # Fondo blanco para el marco scrollable

        self.canvas = tk.Canvas(self, bg="#ffffff")  # Fondo blanco para el canvas
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.scrollable_frame = ttk.Frame(self.canvas, style="Custom.TFrame")

        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(
                scrollregion=self.canvas.bbox("all")
            )
        )

        self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

class EditorApi:
    def exportar_pdf(self, html_content):
        ruta = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("Archivos PDF", "*.pdf")])
        if not ruta:
            return
        try:
            config = pdfkit.configuration(wkhtmltopdf=r"C:\Program Files (x86)\wkhtmltopdf\bin\wkhtmltopdf.exe")
            pdfkit.from_string(html_content, ruta, configuration=config)
            messagebox.showinfo("Éxito", f"PDF guardado en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo exportar el PDF:\n{e}")

    def exportar_docx(self, html_content):
        ruta = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Documentos Word", "*.docx")])
        if not ruta:
            return
        try:
            doc = Document()
            doc.add_heading("Informe de Diagnóstico", 0)
            soup = BeautifulSoup(html_content, "html.parser")
            for tag in soup.find_all(['h1', 'h2', 'h3', 'p']):
                doc.add_paragraph(tag.get_text())
            doc.save(ruta)
            messagebox.showinfo("Éxito", f"Word guardado en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar el Word:\n{e}")

#vista administrador
class PaginaDashboardAdmin(tk.Frame):
    def __init__(self, parent, controller, cursor, bg, usuario_actual=None):
        super().__init__(parent, bg=bg)
        self.cursor = None
        self.usuario_actual = usuario_actual
        self.controller = controller
        self.current_user_id = usuario_actual  # Se define el usuario actual directamente
        self.ruta_pacientes = None
        self.usuario = None  # inicializar vacío

        self.recording_thread = None
        self.listener_thread = None
        self.cap = None
        self.out = None
        self.is_recording = False
        self.recording_in_progress = False
        self.photo_taken = False
        self.photo_counter = 0
        self.file_counter = 0
        self.stop_event = threading.Event()
        self.ventana_espera = None
        self.camera_initialized = False
        self.examen = None
        self.paciente = None
        self.carpeta_examen = None
        self.listener = None
        self.ventana_espera_inicializacion = None
        self.camaras_disponibles = []  # Inicializa la lista de cámaras disponibles
        self.lista_camaras = tk.Listbox(self)  # O un ttk.Combobox si es el caso
        self.camara_inicializada = False  # La cámara no está inicializada al principio
        self.lista_camaras = ttk.Combobox(self, state="readonly")  # El combobox para las cámaras
        # Inicializamos la cámara como None al inicio
        self.camara = None
        self.camara_seleccionada_anterior = None
        self.ventana_espera_busqueda = None
        self.ventana_seleccion_camara = None
        self.camera_lock = threading.Lock()  # Bloqueo para controlar acceso concurrente
        self.last_f5_press_time = 0  # Tiempo de la última presion de F5
        self.ventana_controles = None
        self.rotation_angle = 0  # Inicializa la rotación por defecto a 0°
        
       
        self.is_stopping = False  # Asegúrate de inicializar esta variable
        self.boton_grabar = None  # Aquí se asignará el botón más tarde.
        

        
        #self.current_user_id = None  # Se definirá después del login

        # Conexión a la base de datos
        self.conn = None
        self.cursor = None

        # Verifica el valor de current_user_id
        print(f"current_user_id en PaginaDashboardAdmin: {self.current_user_id}")

        # Configure the grid
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        # Main container frame
        container = tk.Frame(self, bg="#BEE8E7", padx=20, pady=20)
        container.grid(row=0, column=0, sticky="nsew")
        container.grid_rowconfigure(1, weight=1)
        container.grid_columnconfigure(1, weight=2)
        #container.grid_columnconfigure(1, weight=2)
        
        # Title
        # Cargar la imagen del logo
        logo_path = resource_path("DFMEDIKAL.png")
        logo_image = Image.open(logo_path)  # Carga la imagen usando PIL

        # Redimensionar la imagen del logo
        logo_image = logo_image.resize((450, 100), Image.Resampling.LANCZOS)

        # Convertir la imagen a un objeto PhotoImage para usar en Tkinter
        logo_photo = ImageTk.PhotoImage(logo_image)

        # Usar el logo en un widget de Tkinter
        logo_label = tk.Label(container, image=logo_photo, bg="#BEE8E7")
        
        # Logo arriba del título
        logo_label.grid(row=0, column=0, columnspan=2, pady=(10, 5), sticky="n")

        # Forzar actualización para evitar que la imagen desaparezca
        logo_label.image = logo_photo  # Mantiene una referencia
        
        # Buttons container frame
        buttons_frame = tk.Frame(container, bg="#BEE8E7")
        buttons_frame.grid(row=1, column=0, sticky="nsew", padx=(0, 20))

        # Crear botones con la misma animación que el botón "Ingresar"
        btn_nuevo_paciente = RoundedButton(
            buttons_frame, text="Nuevo Paciente", command=self.nuevo_paciente,
            radius=20, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA"
        )
        btn_nuevo_paciente.pack(fill="x", pady=20)

        btn_ver_pacientes = RoundedButton(
            buttons_frame, text="Ver Pacientes", command=self.ver_pacientes,
            radius=20, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA"
        )
        btn_ver_pacientes.pack(fill="x", pady=20)

        btn_configuraciones = RoundedButton(
            buttons_frame, text="Datos usuario", command=self.mostrar_configuraciones,
            radius=20, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA"
        )
        btn_configuraciones.pack(fill="x", pady=20)

        btn_logout = RoundedButton(
            buttons_frame, text="Cerrar Sesión", command=self.cerrar_sesion,
            radius=20, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA"
        )
        btn_logout.pack(fill="x", pady=20)

         # Content frames
        self.content_frame = tk.Frame(container, bd=1, relief=tk.SUNKEN, bg="#ffffff")
        self.content_frame.grid(row=1, column=1, rowspan=2, sticky="nsew", padx=(0, 20))
        self.content_frame.grid_rowconfigure(0, weight=1)
        self.content_frame.grid_columnconfigure(0, weight=1)
        
        self.edit_frame = tk.Frame(container, bd=1, relief=tk.SUNKEN, bg="#BEE8E7")
        self.edit_frame.grid(row=1, column=2, rowspan=2, sticky="nsew")
        self.edit_frame.grid_rowconfigure(0, weight=1)
        self.edit_frame.grid_columnconfigure(0, weight=1)

    def set_usuario(self, usuario_id):
        self.usuario = usuario_id
        print("Usuario cargado correctamente:", self.usuario)

    def establecer_usuario_actual(self, usuario_id):
        self.current_user_id = usuario_id
        # Verifica el valor de current_user_id después de establecerlo
        print(f"Usuario ID actual: {self.current_user_id}")

    def obtener_configuraciones(self):
        """Obtiene la configuración del usuario actual desde Firebase."""
        try:
            doc_ref = db.collection("usuarios").document(self.current_user_id)
            doc = doc_ref.get()
            if doc.exists:
                user = doc.to_dict()
                return (user["email"], user["rol"], user["email"])
            else:
                print("Usuario no encontrado en Firebase.")
                return []
        except Exception as e:
            print("Error al obtener configuraciones desde Firebase:", e)
            return []

    def exportar_pdf_desde_html(self, html_content):
        ruta = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("Archivos PDF", "*.pdf")])
        if not ruta:
            return
        try:
            soup = BeautifulSoup(html_content, "html.parser")

            for img in soup.find_all("img"):
                src = img.get("src", "")
                if src:
                    p = Path(src)
                    if p.exists():
                        # Convertir a URI correcto: file:///C:/...
                        img["src"] = p.as_uri()

            html_fixed = str(soup)

            config = pdfkit.configuration(wkhtmltopdf=r"C:\Program Files (x86)\wkhtmltopdf\bin\wkhtmltopdf.exe")
            options = {"enable-local-file-access": ""}
            pdfkit.from_string(html_fixed, ruta, configuration=config, options=options)


            messagebox.showinfo("Éxito", f"Informe guardado como PDF en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo exportar a PDF: {e}")

    def exportar_docx_desde_html(self, html_content):
        ruta = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Documentos Word", "*.docx")])
        if not ruta:
            return
        try:
            doc = Document()
            doc.add_heading("Informe de Diagnóstico", 0)

            soup = BeautifulSoup(html_content, "html.parser")

            for elem in soup.find_all(["p", "h1", "h2", "h3", "li", "img"]):
                if elem.name == "img":
                    src = elem.get("src")
                    if src and Path(src).exists():
                        doc.add_picture(src, width=Inches(4))
                        doc.add_paragraph("")
                else:
                    txt = elem.get_text(strip=True)
                    if txt:
                        doc.add_paragraph(txt)

            doc.save(ruta)
            messagebox.showinfo("Éxito", f"Word guardado en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar el Word:\n{e}")



    def plantilla(self):
        if not self.examen or not self.paciente:
            messagebox.showerror("Error", "Debe tener un paciente y un examen seleccionado.")
            return

        # DATOS DEL PACIENTE
        datos = {
            "nombre_completo": self.paciente.get("nombre_completo", ""),
            "numero_id": self.paciente.get("numero_id", ""),
            "tipo_id": self.paciente.get("tipo_id", ""),
            "email": self.paciente.get("email", ""),
            "telefono": self.paciente.get("telefono", ""),
            "residencia": self.paciente.get("residencia", ""),
            "direccion": self.paciente.get("direccion", ""),
        }

        # IMÁGENES DEL EXAMEN
        imagenes = self.obtener_imagenes_examen_local()

        # Carpeta temporal para assets
        assets_dir = Path("temp_assets")
        assets_dir.mkdir(exist_ok=True)

        html_imagenes = ""
        for img_path in imagenes:
            p = Path(img_path)
            if p.exists():
                destino = assets_dir / p.name
                try:
                    shutil.copy(p, destino)  # Copiar imagen a ./temp_assets
                except shutil.SameFileError:
                    pass  # Si ya existe, la ignoramos
                # Usamos ruta relativa
                html_imagenes += f'<img src="temp_assets/{p.name}" width="300"><br>'
            else:
                html_imagenes += f'<p style="color:red;">Imagen no encontrada: {img_path}</p>'

        # PLANTILLA BASE HTML
        ruta_html_base = "plantilla_analisis.html"
        with open(ruta_html_base, "r", encoding="utf-8") as f:
            html = f.read()

        # Reemplazar datos
        for clave, valor in datos.items():
            html = html.replace(f"{{{{{clave}}}}}", str(valor))
        html = html.replace("{{imagenes}}", html_imagenes)

        # Guardar archivo temporal
        ruta_temp = "temp_editor_diagnostico.html"
        with open(ruta_temp, "w", encoding="utf-8") as f:
            f.write(html)

        # Crear ventana para incrustar WebView + botones
        ventana = tk.Toplevel(self)
        ventana.title("Editor Diagnóstico")
        ventana.geometry("1024x850")

        # Contenedor de botones
        frame_botones = tk.Frame(ventana, bg="white")
        frame_botones.pack(side="bottom", fill="x", pady=10)

        tk.Button(frame_botones, text="💾 Guardar como Word", command=lambda: self.exportar_docx_desde_html(html)).pack(side="left", padx=10)
        tk.Button(frame_botones, text="📤 Exportar como PDF", command=lambda: self.exportar_pdf_desde_html(html)).pack(side="left", padx=10)

        # Mostrar el WebView embebido
        webview_frame = tk.Frame(ventana)
        webview_frame.pack(fill="both", expand=True)

        api = EditorApi()
        webview.create_window(
            "Editor Diagnóstico",
            ruta_temp,
            width=1000,
            height=800,
            js_api=api
        )
        webview.start()

    
    def obtener_datos_paciente_local(self):
        try:
            with open("pacientes.json", "r", encoding="utf-8") as f:
                data = json.load(f)

            usuario_id = str(self.usuario)  # El usuario actual debe estar definido
            paciente_id = str(self.paciente["numero_id"])  # ID del paciente actual

            paciente_data = data.get(usuario_id, {}).get(paciente_id)

            if not paciente_data:
                print(f"⚠️ No se encontró el paciente {paciente_id} para el usuario {usuario_id}.")
                return self.paciente  # fallback si ya tienes algo cargado

            return paciente_data
        except Exception as e:
            print(f"❌ Error cargando datos del paciente: {e}")
            return self.paciente

    def obtener_imagenes_examen_local(self):
        carpeta = os.path.join(self.paciente["ruta_examenes"], self.examen)
        imagenes = [os.path.join(carpeta, f) for f in os.listdir(carpeta)
                    if f.lower().endswith(('.png', '.jpg', '.jpeg'))]
        return sorted(imagenes, key=os.path.getctime)

    def mostrar_configuraciones(self):
        self.limpiar_marco_contenido()

        configuraciones = self.obtener_configuraciones()
        if not configuraciones:
            messagebox.showerror("Error", "No se pudo obtener la configuración.")
            return

        nombre_usuario, rol, email = configuraciones

        # Limpia el frame de contenido antes de añadir nuevos widgets
        for widget in self.content_frame.winfo_children():
            widget.destroy()

       
        # **Imagen de usuario (Derecha)**
        logo_path = resource_path("avatar.png")
        imagen_defecto = Image.open(logo_path)
        imagen_defecto = imagen_defecto.resize((300, 250), Image.Resampling.LANCZOS)
        self.imagen_usuario = ImageTk.PhotoImage(imagen_defecto)

        self.imagen_label = tk.Label(self.content_frame, image=self.imagen_usuario, bg="#ffffff")
        self.imagen_label.grid(row=0, column=0, padx=20, pady=10, sticky="e")

        # **Marco de información del usuario (Izquierda)**
        info_frame = tk.Frame(self.content_frame, bg="#1980A5", bd=2, relief="groove")
        info_frame.grid(row=0, column=1, padx=20, pady=10, sticky="w")

        # Etiquetas de información del usuario
        tk.Label(info_frame, text="Usuario actual:", font=("Helvetica", 14, "bold"), bg="#1980A5").grid(row=0, column=0, sticky="w", padx=10, pady=5)
        tk.Label(info_frame, text=nombre_usuario, font=("Helvetica", 14), bg="#1980A5").grid(row=0, column=1, sticky="w", padx=10, pady=5)

        tk.Label(info_frame, text="Rol:", font=("Helvetica", 14, "bold"), bg="#1980A5").grid(row=1, column=0, sticky="w", padx=10, pady=5)
        tk.Label(info_frame, text=rol, font=("Helvetica", 14), bg="#1980A5").grid(row=1, column=1, sticky="w", padx=10, pady=5)

        tk.Label(info_frame, text="Correo electrónico:", font=("Helvetica", 14, "bold"), bg="#1980A5").grid(row=2, column=0, sticky="w", padx=10, pady=5)
        tk.Label(info_frame, text=email, font=("Helvetica", 14), bg="#1980A5").grid(row=2, column=1, sticky="w", padx=10, pady=5)

        # **Marco para los botones de soporte**
        # Configurar el contenedor de botones y centrarlo
        botones_frame = tk.Frame(self.content_frame, bg="#ffffff")
        botones_frame.grid(row=1, column=0, columnspan=2, pady=20)

        # Centrar el frame de botones
        botones_frame.grid_columnconfigure(0, weight=1)
        botones_frame.grid_columnconfigure(1, weight=1)

        # Botón "Contactar Soporte Email" (centrado y redondeado)
        boton_soporte_email = RoundedButton(
            botones_frame, text="Soporte Email", command=self.abrir_correo_soporte,
            radius=10, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA", width=180, height=40  # Ajuste de tamaño
        )
        boton_soporte_email.pack(side=tk.LEFT, padx=10, pady=5, expand=True)

        # Botón "Contactar Soporte WhatsApp" (centrado y redondeado)
        boton_soporte_whatsapp = RoundedButton(
            botones_frame, text="Soporte WhatsApp", command=self.contactar_soporte,
            radius=10, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA", width=180, height=40  # Ajuste de tamaño
        )
        boton_soporte_whatsapp.pack(side=tk.LEFT, padx=10, pady=5, expand=True)


        # **Información de contacto**
        info_contacto_frame = tk.Frame(self.content_frame, bg="#ffffff")
        info_contacto_frame.grid(row=2, column=0, columnspan=2, pady=20)

        tk.Label(info_contacto_frame, text="Para soporte adicional, por favor contáctenos:", font=("Helvetica", 12, "bold"), bg="#ffffff", fg="#184079").grid(row=0, column=0, pady=5)
        tk.Label(info_contacto_frame, text="Teléfono: +573102974674", font=("Helvetica", 12), bg="#ffffff", fg="#184079").grid(row=1, column=0, pady=5)
        tk.Label(info_contacto_frame, text="Correo: soportedfmedikal@gmail.com", font=("Helvetica", 12), bg="#ffffff", fg="#184079").grid(row=2, column=0, pady=5)

    def limpiar_marco_contenido(self):
        for widget in self.content_frame.winfo_children():
            widget.destroy()

    def contactar_soporte(self):
        numero_telefono = "+573102974674"  # Sustituir con el número
        mensaje = "Hola, necesito ayuda con mi configuración DFMedikal."
        url = f"https://wa.me/{numero_telefono}?text={mensaje}"
        webbrowser.open(url)

    def abrir_correo_soporte(self, event=None):
        destinatario = "soportedfmedikal@gmail.com"
        asunto = "Aviso error"
        cuerpo = "Cuerpo del mensaje"
        webbrowser.open(f"mailto:{destinatario}?subject={asunto}&body={cuerpo}")

    def nuevo_paciente(self):
        self.limpiar_marco_contenido()

        # Configuración del grid del content_frame
        self.content_frame.grid_rowconfigure(0, weight=1)
        self.content_frame.grid_rowconfigure(1, weight=1)
        self.content_frame.grid_rowconfigure(2, weight=1)
        self.content_frame.grid_rowconfigure(3, weight=1)
        self.content_frame.grid_rowconfigure(4, weight=1)
        self.content_frame.grid_rowconfigure(5, weight=1)
        self.content_frame.grid_columnconfigure(0, weight=1)
        #self.content_frame.grid_columnconfigure(1, weight=1)
        #self.content_frame.grid_columnconfigure(2, weight=1)

        # Título
        tk.Label(self.content_frame, text="Nuevo Paciente", font=("Helvetica", 20, "bold"), bg="#ffffff", fg="#184079").grid(row=0, column=0, pady=5, sticky="n")

        # Datos Personales
        frame_datos_personales = tk.LabelFrame(self.content_frame, text="Datos Personales", padx=10, pady=5, font=("Helvetica", 10, "bold"), bg="#ffffff")
        frame_datos_personales.grid(row=1, column=0, padx=50, pady=5, sticky="ew")

        # Configuración de columnas para que se expandan igualmente
        frame_datos_personales.grid_columnconfigure(0, weight=1)
        frame_datos_personales.grid_columnconfigure(1, weight=1)

        # Campos de Datos Personales
        tk.Label(frame_datos_personales, text="Nombre Completo", font=("Helvetica", 12), bg="#ffffff").grid(row=0, column=0, sticky="e", padx=5)
        self.entry_nombre_completo = tk.Entry(frame_datos_personales, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
        self.entry_nombre_completo.grid(row=0, column=1, pady=5, padx=5, sticky="ew")

        # Etiqueta
        tk.Label(frame_datos_personales, text="Tipo de identificación", font=("Helvetica", 12), bg="#ffffff").grid(row=1, column=0, sticky="e", padx=5)

        # Opciones del menú desplegable
        opciones_identificacion = ["CC", "CE", "TI", "RC", "Passport"]
        self.tipo_id_var = tk.StringVar()
        self.tipo_id_var.set(opciones_identificacion[0])

        # Menú desplegable
        self.menu_tipo_id = tk.OptionMenu(frame_datos_personales, self.tipo_id_var, *opciones_identificacion, command=self.actualizar_campos_adicionales)

        # Configuración del menú desplegable
        self.menu_tipo_id.config(
            width=27,
            bg="#ffffff",         # Fondo blanco
            highlightthickness=1,  # Espesor del borde
            highlightbackground="#d3d3d3",  # Color del borde cuando no está enfocado (gris claro)
            highlightcolor="#000000"  # Color del borde cuando está enfocado (gris oscuro)
        )

        # Posicionamiento del menú en la cuadrícula
        self.menu_tipo_id.grid(row=1, column=1, pady=5, padx=5, sticky="ew")

        tk.Label(frame_datos_personales, text="Número de identificación", font=("Helvetica", 12), bg="#ffffff").grid(row=2, column=0, sticky="e", padx=5)
        self.entry_numero_id = tk.Entry(frame_datos_personales, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
        self.entry_numero_id.grid(row=2, column=1, pady=5, padx=5, sticky="ew")

        tk.Label(frame_datos_personales, text="Correo electrónico", font=("Helvetica", 12), bg="#ffffff").grid(row=3, column=0, sticky="e", padx=5)
        self.entry_email = tk.Entry(frame_datos_personales, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
        self.entry_email.grid(row=3, column=1, pady=5, padx=5, sticky="ew")

        tk.Label(frame_datos_personales, text="Teléfono", font=("Helvetica", 12), bg="#ffffff").grid(row=4, column=0, sticky="e", padx=5)
        self.entry_telefono = tk.Entry(frame_datos_personales, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
        self.entry_telefono.grid(row=4, column=1, pady=(5, 10), padx=5, sticky="ew")

        # Dirección
        self.frame_direccion = tk.LabelFrame(self.content_frame, text="Ubicación", padx=10, pady=5, font=("Helvetica", 10, "bold"), bg="#ffffff")
        self.frame_direccion.grid(row=2, column=0, padx=50, pady=5, sticky="ew")

        # Configuración de columnas para que se expandan igualmente
        self.frame_direccion.grid_columnconfigure(0, weight=1)
        self.frame_direccion.grid_columnconfigure(1, weight=1)

        tk.Label(self.frame_direccion, text="Dirección", font=("Helvetica", 12), bg="#ffffff").grid(row=0, column=0, sticky="e", padx=1)
        self.entry_direccion = tk.Entry(self.frame_direccion, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
        self.entry_direccion.grid(row=0, column=1, pady=1, padx=5, sticky="ew")

        tk.Label(self.frame_direccion, text="Ciudad", font=("Helvetica", 12), bg="#ffffff").grid(row=1, column=0, sticky="e", padx=5)
        self.entry_residencia = tk.Entry(self.frame_direccion, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
        self.entry_residencia.grid(row=1, column=1, pady=(5, 10), padx=5, sticky="ew")

        # Botones
        self.frame_botones = tk.Frame(self.content_frame, bg="#ffffff")
        self.frame_botones.grid(row=7, column=0, pady=10, sticky="ew")

        self.btn_guardar = RoundedButton(
            self.frame_botones, text="Guardar", command=self.guardar_paciente,
            radius=15, btn_color="#184079", hover_color="#184079",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA", width=100, height=40  # Ajusta el tamaño
        )
        self.btn_guardar.pack(pady=1, padx=1, ipadx=1, ipady=1, anchor="center", expand=False)

        # Asegúrate de que el formulario esté bien posicionado
        self.actualizar_campos_adicionales(self.tipo_id_var.get())

    def actualizar_campos_adicionales(self, tipo_id):
        if hasattr(self, 'frame_acudiente'):
            self.frame_acudiente.destroy()

        if tipo_id in ["TI", "RC"]:
            self.frame_acudiente = tk.LabelFrame(self.content_frame, text="Datos del Acudiente", padx=10, pady=5, font=("Helvetica", 10, "bold"), bg="#ffffff")
            self.frame_acudiente.grid(row=3, column=0, padx=50, pady=5, sticky="ew")

            # Configuración de columnas para que se expandan igualmente
            self.frame_acudiente.grid_columnconfigure(0, weight=1)
            self.frame_acudiente.grid_columnconfigure(1, weight=1)

            tk.Label(self.frame_acudiente, text="Nombre del Acudiente", font=("Helvetica", 12), bg="#ffffff").grid(row=0, column=0, sticky="e", padx=5)
            self.entry_nombre_acudiente = tk.Entry(self.frame_acudiente, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
            self.entry_nombre_acudiente.grid(row=0, column=1, pady=5, padx=5, sticky="ew")

            tk.Label(self.frame_acudiente, text="Número de Identificación del Acudiente", font=("Helvetica", 12), bg="#ffffff").grid(row=1, column=0, sticky="e", padx=5)
            self.entry_numero_id_acudiente = tk.Entry(self.frame_acudiente, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
            self.entry_numero_id_acudiente.grid(row=1, column=1, pady=5, padx=5, sticky="ew")

            tk.Label(self.frame_acudiente, text="Parentesco del Acudiente", font=("Helvetica", 12), bg="#ffffff").grid(row=2, column=0, sticky="e", padx=5)
            self.entry_parentesco_acudiente = tk.Entry(self.frame_acudiente, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
            self.entry_parentesco_acudiente.grid(row=2, column=1, pady=5, padx=5, sticky="ew")

            tk.Label(self.frame_acudiente, text="Número de Teléfono del Acudiente", font=("Helvetica", 12), bg="#ffffff").grid(row=3, column=0, sticky="e", padx=5)
            self.entry_telefono_acudiente = tk.Entry(self.frame_acudiente, width=30, highlightthickness=1, highlightbackground="#d3d3d3", highlightcolor="#000000")
            self.entry_telefono_acudiente.grid(row=3, column=1, pady=(5, 10), padx=5, sticky="ew")

            # Ajusta la fila de los botones si es necesario
            self.frame_botones.grid(row=4, column=0, pady=0, sticky="ew")


    def seleccionar_ruta_pacientes(self):
        ruta = filedialog.askdirectory(title="Seleccione la carpeta donde desea guardar las carpetas de pacientes")
        if ruta:
            # Guardar la ruta en un archivo de configuración
            with open("config.json", "w") as config_file:
                json.dump({"ruta_pacientes": ruta}, config_file)
        return ruta

    def obtener_ruta_pacientes(self):
        if os.path.exists("config.json"):
            with open("config.json", "r") as config_file:
                config = json.load(config_file)
                ruta = config.get("ruta_pacientes")
                print(f"Ruta obtenida del archivo de configuración: {ruta}")  # Mensaje de depuración
                return ruta
        else:
            print("Archivo de configuración no encontrado.")  # Mensaje de depuración
        return None

        
    def buscar_carpeta_paciente(self, ruta_base, nombre_carpeta):
        for root, dirs, files in os.walk(ruta_base):
            if nombre_carpeta in dirs:
                return os.path.join(root, nombre_carpeta)
        return None
    

    def crear_carpeta_paciente(self, ruta_base, nombre_completo, tipo_id, numero_id, buscar_carpeta_paciente):
        nombre_carpeta = f"{nombre_completo}_{tipo_id}_{numero_id}"
        
        # Buscar si la carpeta ya existe en cualquier lugar dentro de ruta_base
        ruta_existente = buscar_carpeta_paciente(ruta_base, nombre_carpeta)
        
        if ruta_existente:
            print(f"Carpeta ya existe: {ruta_existente}")
            return ruta_existente
        
        # Si no existe, crear la carpeta
        ruta_completa = os.path.join(ruta_base, nombre_carpeta)
        try:
            os.makedirs(ruta_completa)
            print(f"Carpeta creada: {ruta_completa}")
        except OSError as e:
            print(f"Error al crear la carpeta del paciente: {e}")
            return None  # Salir de la función si no se puede crear la carpeta

        return ruta_completa
        

    def crear_subcarpeta_examen(carpeta_examenes, tipo_examen, fecha):
        subcarpeta_examen = os.path.join(carpeta_examenes, f"{tipo_examen}_{fecha}")
        if not os.path.exists(subcarpeta_examen):
            os.makedirs(subcarpeta_examen)
        return subcarpeta_examen
    
    def crear_archivo_paciente(self, carpeta_paciente, nombre_completo, tipo_id, numero_id, email, telefono, residencia, direccion, nombre_acudiente="", numero_id_acudiente="", parentesco_acudiente="", telefono_acudiente=""):
        # Verificar y crear la carpeta si no existe
        if not os.path.exists(carpeta_paciente):
            os.makedirs(carpeta_paciente)
        
        archivo_info_paciente = os.path.join(carpeta_paciente, "info_paciente.txt")
        print(f"Ruta del archivo: {archivo_info_paciente}")  # Depuración

        with open(archivo_info_paciente, "w") as archivo:
            archivo.write(f"Nombre completo: {nombre_completo}\n")
            archivo.write(f"Tipo de ID: {tipo_id}\n")
            archivo.write(f"Número de ID: {numero_id}\n")
            archivo.write(f"Email: {email}\n")
            archivo.write(f"Teléfono: {telefono}\n")
            archivo.write(f"Residencia: {residencia}\n")
            archivo.write(f"Dirección: {direccion}\n")
            if nombre_acudiente:
                archivo.write(f"Nombre del Acudiente: {nombre_acudiente}\n")
                archivo.write(f"Número de ID Acudiente: {numero_id_acudiente}\n")
                archivo.write(f"Parentesco del Acudiente: {parentesco_acudiente}\n")
                archivo.write(f"Número de Tel del Acudiente: {telefono_acudiente}\n")

    def guardar_datos_pacientes(self, datos_pacientes):
        # Obtener la ruta base de los pacientes desde el archivo de configuración
        ruta_base = self.obtener_ruta_pacientes()
        if ruta_base:
            # Ruta del archivo pacientes.json en una ubicación oculta (por ejemplo, una subcarpeta con punto al inicio)
            archivo_json_oculto = os.path.join(ruta_base, ".pacientes.json")

            with open(archivo_json_oculto, 'w') as f:
                json.dump(datos_pacientes, f)
            print(f"Datos de pacientes guardados en: {archivo_json_oculto}")
        else:
            print("No se encontró una ruta de pacientes configurada.")

    #logging.basicConfig(filename='app.log', level=logging.DEBUG)

    def obtener_usuario_actual(self):
        # Verifica si el usuario está autenticado
        if hasattr(self, 'controller') and self.controller.current_user_id is not None:
            return self.controller.current_user_id  # Retorna el email como identificador
        return None  # No hay usuario autenticado



    def seleccionar_carpeta_pacientes(self):
        carpeta_seleccionada = filedialog.askdirectory(title="Seleccione la carpeta para guardar los pacientes")
        if carpeta_seleccionada:
            self.ruta_pacientes = carpeta_seleccionada  # Actualiza la ruta con la selección del usuario
            print(f"Carpeta seleccionada y guardada: {self.ruta_pacientes}")
            return self.ruta_pacientes
        else:
            messagebox.showerror("Error", "No se ha seleccionado ninguna carpeta.")
            return None

    def cargar_configuracion(self):
        # Supongamos que cargas la configuración desde un archivo JSON
        with open('config.json', 'r') as config_file:
            config = json.load(config_file)
            self.ruta_pacientes = config.get('ruta_pacientes', None)

        print(f"Ruta cargada desde configuración: {self.ruta_pacientes}")

    # Función para obtener la ruta donde se guardarán los pacientes
    def obtener_ruta_pacientes(self):
        if hasattr(self, 'ruta_pacientes') and self.ruta_pacientes:
            return self.ruta_pacientes
        else:
            return self.seleccionar_carpeta_pacientes()

    # Función para guardar la información del paciente
    def guardar_paciente(self):
        # Obtener la ruta base para guardar los pacientes
        ruta_base = self.obtener_ruta_pacientes()
        if not ruta_base:
            messagebox.showerror("Error", "No se ha seleccionado una carpeta para guardar los pacientes.")
            return

        # Obtener datos del formulario
        nombre_completo = self.entry_nombre_completo.get().strip()
        tipo_id = self.tipo_id_var.get().strip()
        numero_id = self.entry_numero_id.get().strip()
        email = self.entry_email.get().strip()
        telefono = self.entry_telefono.get().strip()
        residencia = self.entry_residencia.get().strip()
        direccion = self.entry_direccion.get().strip()

        # Verifica si el tipo de identificación requiere datos del acudiente
        if tipo_id == "TI" or tipo_id == "RC":
            nombre_acudiente = self.entry_nombre_acudiente.get() if hasattr(self, 'entry_nombre_acudiente') else ""
            numero_id_acudiente = self.entry_numero_id_acudiente.get() if hasattr(self, 'entry_numero_id_acudiente') else ""
            parentesco_acudiente = self.entry_parentesco_acudiente.get() if hasattr(self, 'entry_parentesco_acudiente') else ""
            telefono_acudiente = self.entry_telefono_acudiente.get() if hasattr(self, 'entry_telefono_acudiente') else ""
        else:
            nombre_acudiente = ""
            numero_id_acudiente = ""
            parentesco_acudiente = ""
            telefono_acudiente = ""

        # Validar que todos los campos estén llenos
        if not all([nombre_completo, tipo_id, numero_id, email, telefono, residencia, direccion]):
            messagebox.showerror("Error", "Por favor, complete todos los campos.")
            return

        # Cargar o inicializar el archivo JSON de pacientes
        pacientes_file = "pacientes.json"
        if os.path.exists(pacientes_file):
            with open(pacientes_file, "r") as file:
                pacientes = json.load(file)
        else:
            pacientes = {}

        # Obtener el ID del usuario actual
        usuario_id = self.obtener_usuario_actual()
        if usuario_id is None:
            messagebox.showerror("Error", "No se pudo obtener el ID del usuario actual.")
            return

        # Verificar si el paciente ya existe para este usuario
        usuarios_pacientes = pacientes.get(str(usuario_id), {})
        if numero_id in usuarios_pacientes:
            messagebox.showerror("Error", "El número de ID ya existe para este usuario.")
            return

        # Construir la ruta de la carpeta 'Pacientes'
        ruta_pacientes = os.path.join(ruta_base, "Pacientes")
        os.makedirs(ruta_pacientes, exist_ok=True)  # Crear si no existe

        # Construir la ruta de la carpeta del paciente
        nombre_carpeta_paciente = f"{nombre_completo}_{tipo_id}_{numero_id}"
        carpeta_paciente = os.path.join(ruta_pacientes, nombre_carpeta_paciente)
        os.makedirs(carpeta_paciente, exist_ok=True)  # Crear si no existe

        # Construir la ruta de la carpeta de exámenes
        carpeta_examenes = os.path.join(carpeta_paciente, "Examenes")
        os.makedirs(carpeta_examenes, exist_ok=True)  # Crear si no existe

        # Crear archivo con información del paciente
        self.crear_archivo_paciente(
            carpeta_paciente=carpeta_paciente,
            nombre_completo=nombre_completo,
            tipo_id=tipo_id,
            numero_id=numero_id,
            email=email,
            telefono=telefono,
            residencia=residencia,
            direccion=direccion,
            nombre_acudiente=nombre_acudiente,
            numero_id_acudiente=numero_id_acudiente,
            parentesco_acudiente=parentesco_acudiente,
            telefono_acudiente=telefono_acudiente
        )

        # Agregar el nuevo paciente al diccionario
        usuarios_pacientes[numero_id] = {
            "nombre_completo": nombre_completo,
            "tipo_id": tipo_id,
            "numero_id": numero_id,
            "email": email,
            "telefono": telefono,
            "residencia": residencia,
            "direccion": direccion,
            "ruta_carpeta": carpeta_paciente,
            "ruta_examenes": carpeta_examenes
        }
        pacientes[str(usuario_id)] = usuarios_pacientes

        # Guardar el diccionario actualizado en el archivo JSON
        with open(pacientes_file, "w") as file:
            json.dump(pacientes, file, indent=4)

        messagebox.showinfo("Éxito", "Paciente guardado exitosamente.")

        # Limpiar campos del formulario
        self.entry_nombre_completo.delete(0, tk.END)
        self.entry_numero_id.delete(0, tk.END)
        self.entry_email.delete(0, tk.END)
        self.entry_telefono.delete(0, tk.END)
        self.entry_residencia.delete(0, tk.END)
        self.entry_direccion.delete(0, tk.END)

        # Actualizar la vista de pacientes
        self.ver_pacientes()


    
    def ver_pacientes(self):
        self.limpiar_marco_contenido()

        # Título
        tk.Label(self.content_frame, text="Listado de Pacientes", font=("Helvetica", 24, "bold"), bg="#ffffff", fg="#184079").pack(pady=20)

        # Marco de búsqueda
        search_frame = tk.Frame(self.content_frame, bg="#ffffff")
        search_frame.pack(fill=tk.X, padx=20, pady=10)

        # Label de búsqueda
        tk.Label(search_frame, text="Buscar:", font=("Helvetica", 14, "bold"), bg="#ffffff").pack(side=tk.LEFT, padx=15)

        # Campo de entrada de búsqueda
        self.search_var = tk.StringVar()
        self.search_var.trace("w", self.update_patient_list)
        search_entry = tk.Entry(search_frame, textvariable=self.search_var, font=("Helvetica", 14), bg="#ffffff", fg="#000000", bd=2, relief=tk.SOLID, width=30)
        search_entry.pack(side=tk.LEFT, padx=5)

        # Botón de exportación con mismo estilo y tamaño pequeño
        self.export_button = RoundedButton(
            search_frame, text="Exportar a Excel", command=self.export_to_excel_paciente,
            radius=20, btn_color="#184079", hover_color="#184079",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA", width=150, height=50  # Ajusta el tamaño
        )
        self.export_button.pack(side=tk.RIGHT, padx=5, pady=2, ipadx=1, ipady=1, expand=False)

        # Marco de pacientes
        self.frame_pacientes = ScrollableFrame(self.content_frame)  # Asegúrate de que ScrollableFrame esté definido
        self.frame_pacientes.pack(fill="both", expand=True)

        self.update_patient_list()

    def update_patient_list(self, *args):
        # Limpiar contenido previo
        for widget in self.frame_pacientes.scrollable_frame.winfo_children():
            widget.destroy()

        pacientes_file = "pacientes.json"
        if os.path.exists(pacientes_file):
            with open(pacientes_file, "r") as file:
                pacientes = json.load(file)
        else:
            pacientes = {}

        usuario_id = self.obtener_usuario_actual()

        if usuario_id is None:
            messagebox.showerror("Error", "No se pudo obtener el ID del usuario actual.")
            return

        search_term = self.search_var.get().lower()
        row = 0
        col = 0

        # Tamaño fijo para los rectángulos
        rect_width = 300
        rect_height = 180
        num_columns = 3  # Número de columnas

        # Configurar el ancho total del `ScrollableFrame`
        total_width = (rect_width + 20) * num_columns  
        self.frame_pacientes.scrollable_frame.configure(width=total_width, height=600)
        self.frame_pacientes.scrollable_frame.grid_propagate(False)

        # Asegurar centrado si hay menos pacientes que columnas
        pacientes_filtrados = [
            (numero_id, paciente) for numero_id, paciente in pacientes[str(usuario_id)].items()
            if search_term in paciente["nombre_completo"].lower() or search_term in numero_id
        ]

        total_pacientes = len(pacientes_filtrados)
        col_offset = (num_columns - total_pacientes) // 2 if total_pacientes < num_columns else 0

        for numero_id, paciente in pacientes_filtrados:
            # Crear marco del paciente con tamaño FIJO
            paciente_frame = tk.Frame(
                self.frame_pacientes.scrollable_frame,
                width=rect_width, height=rect_height,
                bg="#e0e0e0", bd=2, relief=tk.RAISED
            )
            paciente_frame.grid(row=row, column=col + col_offset, padx=10, pady=10, sticky="nsew")
            paciente_frame.grid_propagate(False)

            # Encabezado FIJO con mayor altura para soportar dos líneas
            header_frame = tk.Frame(paciente_frame, bg="#b0bec5", height=50)
            header_frame.pack(fill="x", side=tk.TOP)
            header_frame.pack_propagate(False)  # No permitir expansión

            # Etiqueta del nombre con múltiples líneas y centrado
            tk.Label(header_frame, 
                    text=paciente["nombre_completo"], 
                    bg="#b0bec5", font=("Helvetica", 14, "bold"), 
                    wraplength=rect_width - 20,  # Permitir quiebre de línea
                    justify="center", anchor="center").pack(expand=True, fill="both", padx=10, pady=5)

            # ID del paciente
            tk.Label(paciente_frame, text=f"ID: {numero_id}", bg="#e0e0e0", 
                    font=("Helvetica", 12), wraplength=rect_width-20, 
                    justify="center").pack(pady=(5, 10))

            # Botón de Ver Exámenes
            btn_ver_examenes = RoundedButton(
                paciente_frame, text="Ver Exámenes", 
                command=lambda p=paciente: self.ver_examenes(p),
                radius=5, btn_color="#184079", hover_color="#184079",
                text_color="white", hover_text_color="#1C86AA",
                border_color="white", selected_border_color="#1C86AA",
                width=150, height=30
            )
            btn_ver_examenes.pack(side=tk.BOTTOM, pady=(5, 5))

            # Control de posición en la cuadrícula
            col += 1
            if col >= num_columns:
                col = 0
                row += 1

        # Configurar el grid SOLO en horizontal
        for i in range(num_columns):
            self.frame_pacientes.scrollable_frame.columnconfigure(i, weight=1)

        self.frame_pacientes.scrollable_frame.update_idletasks()  # Forzar actualización de UI



    def export_to_excel_paciente(self):
        pacientes_file = "pacientes.json"
        if not os.path.exists(pacientes_file):
            messagebox.showerror("Error", "No hay datos de pacientes para exportar.")
            return

        with open(pacientes_file, "r") as file:
            pacientes = json.load(file)

        usuario_id = self.obtener_usuario_actual()
        if usuario_id is None:
            messagebox.showerror("Error", "No se pudo obtener el ID del usuario actual.")
            return

        pacientes_usuario = pacientes.get(str(usuario_id), {})
        if not pacientes_usuario:
            messagebox.showinfo("Información", "No hay datos de pacientes para exportar.")
            return

        # Crear DataFrame
        data = []
        for numero_id, paciente in pacientes_usuario.items():
            data.append({
                "Nombre": paciente["nombre_completo"],
                "ID": numero_id,
                "Email": paciente["email"],
                "Teléfono": paciente["telefono"],
                "Residencia": paciente["residencia"],
                "Dirección": paciente["direccion"]
            })

        df = pd.DataFrame(data)

        # Solicitar nombre y ubicación del archivo
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Archivos Excel", "*.xlsx")])
        if not file_path:
            return  # El usuario canceló la acción

        # Crear archivo Excel con formato
        try:
            with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Pacientes', startrow=1)  # Cambiar startrow a 1

                workbook = writer.book
                sheet = workbook['Pacientes']

                # Agregar cabecera
                sheet.insert_rows(1)
                sheet['A1'] = "Listado de pacientes creados"
                sheet['A1'].font = Font(bold=True, size=14)
                sheet['A1'].alignment = Alignment(horizontal="center")
                sheet.merge_cells('A1:F1')

                # Aplicar estilos a la fila de encabezado de datos
                header_cells = sheet[2]  # Fila 2 para los encabezados de datos
                for cell in header_cells:
                    cell.font = Font(bold=True, color="FFFFFF")
                    cell.fill = openpyxl.styles.PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
                    cell.alignment = Alignment(horizontal="center", vertical="center")

                # Ajustar ancho de columnas
                for col in sheet.columns:
                    max_length = 0
                    column_letter = None
                    for cell in col:
                        if cell.row > 1:  # No ajustar el ancho para la fila de cabecera
                            try:
                                if len(str(cell.value)) > max_length:
                                    max_length = len(cell.value)
                            except:
                                pass
                        if cell.row == 2:  # Obtener el `column_letter` solo si está en la fila 2
                            column_letter = cell.column_letter
                    if column_letter:
                        adjusted_width = (max_length + 2)
                        sheet.column_dimensions[column_letter].width = adjusted_width

                # Añadir fila con conteo de pacientes
                sheet.append([])
                sheet.append(["Total de pacientes:", len(df)])

                # Ajustar el ancho de la columna para la fila de conteo
                total_col = openpyxl.utils.get_column_letter(sheet.max_column)
                sheet.column_dimensions[total_col].width = max_length + 2

            messagebox.showinfo("Éxito", "Archivo Excel generado correctamente.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo generar el archivo Excel. {str(e)}")

    def restaurar_carpeta_paciente(self, numero_id):
        # Obtener la ruta base de los pacientes
        ruta_base = self.obtener_ruta_pacientes()
        if not ruta_base:
            messagebox.showerror("Error", "No se ha seleccionado una carpeta para guardar los pacientes.")
            return

        # Construir la ruta de la carpeta 'Pacientes'
        ruta_pacientes = os.path.join(ruta_base, "Pacientes")

        # Buscar el paciente en el archivo JSON de pacientes
        pacientes_file = "pacientes.json"
        if not os.path.exists(pacientes_file):
            messagebox.showerror("Error", "Archivo de pacientes no encontrado.")
            return

        with open(pacientes_file, "r") as file:
            pacientes = json.load(file)

        usuario_id = self.obtener_usuario_actual()
        if usuario_id is None:
            messagebox.showerror("Error", "No se pudo obtener el ID del usuario actual.")
            return

        paciente_info = pacientes.get(str(usuario_id), {}).get(numero_id)
        if not paciente_info:
            messagebox.showerror("Error", "Paciente no encontrado en el archivo de pacientes.")
            return

        # Construir la ruta de la carpeta del paciente
        nombre_carpeta_paciente = f"{paciente_info['nombre_completo']}_{paciente_info['tipo_id']}_{numero_id}"
        carpeta_paciente = os.path.join(ruta_pacientes, nombre_carpeta_paciente)

        # Verificar si la carpeta del paciente no existe
        if not os.path.exists(carpeta_paciente):
            # Crear la carpeta y el archivo de información del paciente
            os.makedirs(carpeta_paciente, exist_ok=True)

            # Crear el archivo con la información del paciente
            self.crear_archivo_paciente(
                carpeta_paciente=carpeta_paciente,
                nombre_completo=paciente_info["nombre_completo"],
                tipo_id=paciente_info["tipo_id"],
                numero_id=numero_id,
                email=paciente_info["email"],
                telefono=paciente_info["telefono"],
                residencia=paciente_info["residencia"],
                direccion=paciente_info["direccion"],
                nombre_acudiente=paciente_info.get("nombre_acudiente", ""),
                numero_id_acudiente=paciente_info.get("numero_id_acudiente", ""),
                parentesco_acudiente=paciente_info.get("parentesco_acudiente", ""),
                telefono_acudiente=paciente_info.get("telefono_acudiente", "")
            )

            # También crear la carpeta de exámenes
            carpeta_examenes = os.path.join(carpeta_paciente, "Examenes")
            os.makedirs(carpeta_examenes, exist_ok=True)

            messagebox.showinfo("Éxito", "Carpeta y archivo de paciente restaurados exitosamente.")
        else:
            messagebox.showinfo("Información", "La carpeta del paciente ya existe.")

    
    def ver_examenes(self, paciente):
        self.limpiar_marco_contenido()

        numero_id = paciente["numero_id"]
        carpeta_paciente = paciente["ruta_carpeta"]
        
        # Verificar si la carpeta del paciente existe
        if not os.path.exists(carpeta_paciente):
            # Intentar restaurar la carpeta del paciente
            self.restaurar_carpeta_paciente(numero_id)
            # Volver a obtener la ruta de la carpeta del paciente después de restaurarla
            carpeta_paciente = os.path.join(self.obtener_ruta_pacientes(), f"{paciente['nombre_completo']}_{paciente['tipo_id']}_{numero_id}")

        # Continuar con la lógica para mostrar los exámenes
        carpeta_examenes = os.path.join(carpeta_paciente, "Examenes")
        if os.path.exists(carpeta_examenes):
            # Lógica para mostrar los exámenes
            pass
        else:
            messagebox.showinfo("Información", "No se encontraron exámenes para este paciente.")


        nombre_paciente = paciente.get('nombre_completo')
        title_label = tk.Label(self.content_frame, text=f"Exámenes de {nombre_paciente}", font=("Helvetica", 20, "bold"), bg="#ffffff", fg="#184079")
        title_label.grid(row=0, column=0, columnspan=2, pady=(20, 10))

        self.examenes_listbox = tk.Listbox(self.content_frame, font=("Helvetica", 12), width=50, height=15, bg="#BEE8E7", fg="#000000")
        self.examenes_listbox.grid(row=2, column=0, pady=(0, 20), padx=(20, 10), sticky="nsew")
        self.examenes_listbox.bind("<<ListboxSelect>>", lambda event: self.ver_archivos_examen(paciente))

        self.actualizar_examenes_listbox(paciente)

        tipo_examen_label = tk.Label(self.content_frame, text="Nombre del Examen", font=("Helvetica", 15, "bold"), bg="#ffffff", fg="#184079")
        tipo_examen_label.grid(row=3, column=0, padx=(20, 10), pady=(10, 5), sticky="e")
        self.entry_tipo_examen = tk.Entry(self.content_frame, font=("Helvetica", 12), bg="#ffffff", fg="#000000", bd=2, relief="solid")
        self.entry_tipo_examen.grid(row=3, column=1, padx=(10, 20), pady=(10, 5), sticky="w")

        # Botón de "Crear nuevo Examen" con bordes redondeados y tamaño ajustado
        btn_nuevo_examen = RoundedButton(
            self.content_frame, text="Crear nuevo Examen", command=lambda: self.crear_examen(paciente),
            radius=30, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA", width=180, height=40  # Ajuste de tamaño
        )
        btn_nuevo_examen.grid(row=3, column=1, pady=(5, 10), padx=10, sticky="e")

        # Botón "Volver" con diseño redondeado y tamaño ajustado
        btn_volver = RoundedButton(
            self.content_frame, text="Volver", command=self.ver_pacientes,
            radius=30, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA", width=150, height=40  # Ajuste de tamaño
        )
        btn_volver.grid(row=4, column=2, padx=(10, 10), pady=(10, 10), sticky="e")

        self.archivos_listbox = tk.Listbox(self.content_frame, font=("Helvetica", 12), width=50, height=15, bg="#BEE8E7", fg="#000000")
        self.archivos_listbox.grid(row=2, column=1, pady=(0, 20), padx=(10, 20), sticky="nsew")

        self.content_frame.grid_rowconfigure(0, weight=1)
        self.content_frame.grid_columnconfigure(0, weight=1)
        #self.content_frame.grid_columnconfigure(1, weight=1)

    def crear_examen(self, paciente):
        tipo_examen = self.entry_tipo_examen.get().strip()
        
        if not tipo_examen:
            messagebox.showerror("Error", "Por favor, ingrese el nombre del examen.")
            return

        fecha = datetime.now().strftime("%d del %m de %Y a las %I-%M %p")
        nombre_examen = f"ENDOSCOPIA {tipo_examen} ({fecha})"

        carpeta_examenes = paciente.get('ruta_examenes')
        if not carpeta_examenes or not os.path.exists(carpeta_examenes):
            messagebox.showerror("Error", "No se encontró la carpeta de exámenes para este paciente.")
            return

        # Verificar si el examen ya existe
        ruta_examen = os.path.join(carpeta_examenes, nombre_examen)
        if os.path.exists(ruta_examen):
            messagebox.showwarning("Advertencia", f"El examen '{nombre_examen}' ya existe.")
            return

        try:
            os.makedirs(ruta_examen)
            messagebox.showinfo("Éxito", f"Examen '{nombre_examen}' creado exitosamente.")
            self.actualizar_examenes_listbox(paciente)
            self.entry_tipo_examen.delete(0, tk.END)
        
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo crear el examen: {e}")

    def ver_archivos_examen(self, paciente):
        self.paciente = paciente  # Almacenar paciente seleccionado
        seleccion = self.examenes_listbox.curselection()
        if seleccion:
            examen = self.examenes_listbox.get(seleccion)
            self.examen = examen  # Almacenar examen seleccionado
            carpeta_examenes = paciente.get('ruta_examenes')
            carpeta_examen = os.path.join(carpeta_examenes, examen)

            if not os.path.exists(carpeta_examen):
                messagebox.showerror("Error", "No se encontró la carpeta del examen.")
                return

            self.archivos_listbox.delete(0, tk.END)
            for archivo in os.listdir(carpeta_examen):
                self.archivos_listbox.insert(tk.END, archivo)

            # Botón "Iniciar Examen" con diseño redondeado y tamaño ajustado
            btn_iniciar_examen = RoundedButton(
                self.content_frame, text="Iniciar Examen", command=self.iniciar_examen,
                radius=30, btn_color="#184079", hover_color="#0056b3",
                text_color="white", hover_text_color="#1C86AA", border_color="white",
                selected_border_color="#1C86AA", width=150, height=40  # Ajuste de tamaño
            )
            btn_iniciar_examen.grid(row=4, column=0, padx=10, pady=10, sticky="e")

            # Botón "Abrir Archivo" centrado, con diseño redondeado y tamaño compacto
            self.btn_abrir_archivo = RoundedButton(
                self.content_frame, text="Abrir Archivo", command=self.abrir_archivo,
                radius=30, btn_color="#184079", hover_color="#0056b3",
                text_color="white", hover_text_color="#1C86AA", border_color="white",
                selected_border_color="#1C86AA", width=150, height=40  # Ajuste de tamaño
            )
            self.btn_abrir_archivo.grid(row=4, column=1, padx=10, pady=10, sticky="nsew")

            btn_plantilla = RoundedButton(
                self.content_frame, text="Plantilla", command=self.plantilla,
                radius=60, btn_color="#184079", hover_color="#0056b3",
                text_color="white", hover_text_color="#1C86AA", border_color="white",
                selected_border_color="#1C86AA", width=150, height=40  # Ajuste de tamaño
            )
            btn_plantilla.grid(row=0, column=2, padx=10, pady=10, sticky="nsew")

    def abrir_archivo(self):
        seleccion = self.archivos_listbox.curselection()
        if seleccion and self.paciente and self.examen:
            archivo = self.archivos_listbox.get(seleccion)
            ruta_archivo = os.path.join(self.paciente['ruta_examenes'], self.examen, archivo)

            if os.path.exists(ruta_archivo):
                if os.name == 'nt':  # Windows
                    os.startfile(ruta_archivo)
                elif os.name == 'posix':  # Unix-like
                    subprocess.run(['xdg-open', ruta_archivo])
            else:
                messagebox.showerror("Error", "No se encontró el archivo.")
        else:
            messagebox.showwarning("Advertencia", "Por favor, selecciona un archivo y asegúrate de que el paciente y el examen estén disponibles.")
    
    def actualizar_examenes_listbox(self, paciente):
        self.examenes_listbox.delete(0, tk.END)

        carpeta_examenes = paciente.get('ruta_examenes')
        if not carpeta_examenes or not os.path.exists(carpeta_examenes):
            messagebox.showerror("Error", "No se encontró la carpeta de exámenes para este paciente.")
            return

        examenes = os.listdir(carpeta_examenes)
        if not examenes:
            self.examenes_listbox.insert(tk.END, "No hay exámenes disponibles.")
        else:
            for examen in examenes:
                self.examenes_listbox.insert(tk.END, examen)
    
    
    def iniciar_examen(self):
        # Detener hilos anteriores si aún están en ejecución
        self.detener_hilos()

        # Verificar que haya un examen y paciente seleccionados
        if not self.examen or not self.paciente:
            messagebox.showerror("Error", "No hay un examen seleccionado.")
            return

        self.carpeta_examen = os.path.join(self.paciente['ruta_examenes'], self.examen)
        if not os.path.exists(self.carpeta_examen):
            messagebox.showerror("Error", "No se encontró la carpeta del examen.")
            return

        # Si ya se seleccionó una cámara previamente, no realizar la búsqueda
        if self.camara_seleccionada_anterior is not None:
            print(f"Usando cámara previamente seleccionada: {self.camara_seleccionada_anterior}")
            self.confirmar_seleccion_camara(self.camara_seleccionada_anterior)
            return

        # Mostrar mensaje de espera inicial mientras se busca la cámara (en segundo plano)
        self.mostrar_mensaje_espera_busqueda()

        # Iniciar la búsqueda de cámaras en un hilo separado
        threading.Thread(target=self.mostrar_lista_camaras_en_hilo, daemon=True).start()

        # Leer el contador de archivos existente para continuar con el siguiente número disponible
        self.inicializar_contadores()

    def detener_hilos(self):
        # Detener el hilo de grabación si está activo y no es el hilo actual
        if self.recording_thread and self.recording_thread.is_alive():
            print("Deteniendo hilo de grabación...")
            self.stop_event.set()  # Señalar que debe detenerse
            if threading.current_thread() != self.recording_thread:
                self.recording_thread.join()  # Esperar que el hilo termine
                print("Hilo de grabación detenido correctamente.")
            self.recording_thread = None  # Reiniciar la variable del hilo

        # Detener el hilo de escucha de eventos si está activo y no es el hilo actual
        if self.listener_thread and self.listener_thread.is_alive():
            print("Deteniendo hilo de escucha...")
            self.stop_event.set()
            if threading.current_thread() != self.listener_thread:
                self.listener_thread.join()  # Esperar que el hilo termine
                print("Hilo de escucha detenido correctamente.")
            self.listener_thread = None  # Reiniciar la variable del hilo

        # Liberar cámara si está en uso
        self.liberar_camara()


    def mostrar_mensaje_espera_busqueda(self):
        self.ventana_espera_busqueda = Toplevel()
        self.ventana_espera_busqueda.title("Buscando cámaras...")
        self.ventana_espera_busqueda.geometry("300x100")
        self.ventana_espera_busqueda.configure(bg="white")
        Label(self.ventana_espera_busqueda, text="Buscando cámaras disponibles...", bg="white").pack(pady=20)

            
    def mostrar_lista_camaras_en_hilo(self):
        self.camaras_disponibles = detectar_camaras_rapido(max_camaras=5)
        self.nombres_dispositivos = obtener_nombres_camaras()


        self.ventana_espera_busqueda.destroy()

        if len(self.camaras_disponibles) == 1:
            self.confirmar_seleccion_camara(self.camaras_disponibles[0])
        else:
            self.mostrar_lista_camaras()

    # --- AJUSTE EN mostrar_lista_camaras PARA MOSTRAR NOMBRES ---
    def mostrar_lista_camaras(self):
        if not self.camaras_disponibles:
            messagebox.showerror("Error", "No se encontraron cámaras disponibles.")
            return

        self.ventana_seleccion_camara = Toplevel()
        self.ventana_seleccion_camara.title("Seleccionar Cámara")
        self.ventana_seleccion_camara.geometry("350x250")
        self.ventana_seleccion_camara.configure(bg="#f7f7f7")

        Label(self.ventana_seleccion_camara, text="Seleccione una cámara", bg="#f7f7f7", font=("Arial", 14, "bold"), fg="#333").pack(pady=15)
        self.camara_seleccionada = StringVar(self.ventana_seleccion_camara)
        self.camara_seleccionada.set(self.camaras_disponibles[0])

        self.etiqueta_camara = Label(self.ventana_seleccion_camara, text=f"Cámara seleccionada: {self.camara_seleccionada.get()}", bg="#f7f7f7", font=("Arial", 12), fg="#666")
        self.etiqueta_camara.pack(pady=5)
        self.camara_seleccionada.trace("w", lambda *args: self.etiqueta_camara.config(text=f"Cámara seleccionada: {self.camara_seleccionada.get()}"))

        opciones = []
        for i in self.camaras_disponibles:
            if i < len(self.nombres_dispositivos):
                opciones.append(f"{i}: {self.nombres_dispositivos[i]}")
            else:
                opciones.append(f"{i}: Cámara {i}")

        OptionMenu(self.ventana_seleccion_camara, self.camara_seleccionada, *opciones).pack(pady=10)
        Button(self.ventana_seleccion_camara, text="Confirmar", command=self.confirmar_seleccion_camara).pack(pady=10)

    # --- AJUSTE EN confirmar_seleccion_camara PARA EXTRAER EL ÍNDICE ---
    def confirmar_seleccion_camara(self, seleccion=None):
        if seleccion is None:
            if not hasattr(self, 'camara_seleccionada'):
                messagebox.showerror("Error", "No se ha seleccionado una cámara.")
                return
            seleccion_texto = self.camara_seleccionada.get()
            seleccion = int(str(seleccion_texto).split(':')[0])

        self.camara_seleccionada_anterior = seleccion
        if hasattr(self, 'ventana_seleccion_camara') and self.ventana_seleccion_camara:
            self.ventana_seleccion_camara.destroy()

        self.mostrar_mensaje_espera_inicializacion()
        threading.Thread(target=self.iniciar_camara, args=(seleccion,), daemon=True).start()

    def mostrar_mensaje_espera_inicializacion(self):
        # Mostrar la ventana de espera en el hilo principal usando after()
        self.after(0, self._mostrar_mensaje_espera_inicializacion)
        
    def _mostrar_mensaje_espera_inicializacion(self):
        """Método interno para mostrar la ventana de inicialización en el hilo principal"""
        print("Mostrando ventana de inicialización...")
        self.ventana_espera_inicializacion = Toplevel()
        self.ventana_espera_inicializacion.title("Iniciando cámara...")
        self.ventana_espera_inicializacion.geometry("300x100")
        self.ventana_espera_inicializacion.configure(bg="white")
        Label(self.ventana_espera_inicializacion, text="Inicializando cámara, por favor espere...", bg="white").pack(pady=20)
        print("Ventana de inicialización mostrada.")
    def cerrar_ventana_inicializacion(self):
        # Asegúrate de que la destrucción de la ventana ocurra en el hilo principal usando after()
        if self.ventana_espera_inicializacion is not None and self.ventana_espera_inicializacion.winfo_exists():
            self.after(0, self._cerrar_ventana_inicializacion)

    def _cerrar_ventana_inicializacion(self):
        """Método interno para cerrar la ventana de inicialización"""
        print("Cerrando ventana de inicialización...")
        self.ventana_espera_inicializacion.destroy()
        print("Ventana de inicialización cerrada.")

    def inicializar_contadores(self):
        self.inicializar_contador_archivos()
        self.inicializar_contador_fotos()

    def inicializar_contador_fotos(self):
        try:
            fotos = [f for f in os.listdir(self.carpeta_examen) if f.startswith('foto_') and f.endswith('.jpg')]
            self.photo_counter = max([int(f.split('_')[-1].split('.')[0]) for f in fotos], default=0)
        except Exception as e:
            print(f"Error al inicializar el contador de fotos: {e}")
            self.photo_counter = 0

    def inicializar_contador_archivos(self):
        try:
            videos = [f for f in os.listdir(self.carpeta_examen) if f.startswith('video_examen_') and f.endswith('.mp4')]
            self.file_counter = max([int(f.split('_')[-1].split('.')[0]) for f in videos], default=0)
        except Exception as e:
            print(f"Error al inicializar el contador de archivos: {e}")
            self.file_counter = 0

    def iniciar_camara_en_hilo(self, seleccion):
        # Iniciar el hilo y pasar 'seleccion' como argumento
        seleccion = 0  # O el valor que corresponda a la selección de la cámara
        hilo_camara = threading.Thread(target=self.iniciar_camara, args=(seleccion,))
        hilo_camara.start()

    def lista_camara_clear(self):
        """Limpia la lista de cámaras antes de llenarla nuevamente."""
        # Si la lista de cámaras es un ttk.Combobox o un Listbox de Tkinter
        if hasattr(self, 'lista_camaras'):  # Asegúrate de que el atributo existe
            if isinstance(self.lista_camaras, ttk.Combobox):
                self.lista_camaras['values'] = ()  # Limpia las opciones del Combobox
            elif isinstance(self.lista_camaras, tk.Listbox):
                self.lista_camaras.delete(0, 'end')  # Limpia las opciones del Listbox


    def actualizar_lista_camaras(self):
        """Actualiza la lista de cámaras disponibles."""
        # Primero limpiar la lista de cámaras
        self.lista_camara_clear()
        
        # Luego, detectar y agregar las cámaras disponibles
        try:
            # Aquí simulas la detección de cámaras
            cameras_disponibles = [0, 1]  # Por ejemplo, dos cámaras con índices 0 y 1
            
            if isinstance(self.lista_camaras, ttk.Combobox):
                self.lista_camaras['values'] = cameras_disponibles  # Llena el combobox con los nuevos valores
            elif isinstance(self.lista_camaras, tk.Listbox):
                for cam in cameras_disponibles:
                    self.lista_camaras.insert('end', cam)  # Llena el listbox con las nuevas cámaras
        except Exception as e:
            print(f"Error actualizando la lista de cámaras: {e}")
    
    #logging.basicConfig(filename='app.log', level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')

    # --- AJUSTE EN iniciar_camara PARA USAR cv2.CAP_DSHOW ---
    def iniciar_camara(self, seleccion=0):
        self.liberar_camara()
        try:
            with self.camera_lock:
                self.reset_camera_variables()
                self.photo_taken = False

                print(f"Iniciando cámara {seleccion}...")
                self.cap = cv2.VideoCapture(int(seleccion), cv2.CAP_DSHOW if os.name == 'nt' else 0)

                if not self.cap.isOpened():
                    raise Exception("No se pudo acceder a la cámara.")

                self.camera_initialized = True
                self.inicializar_contadores()

                self.mostrar_controles_camara()
                self.stop_event.clear()

                if not self.recording_thread or not self.recording_thread.is_alive():
                    print("Iniciando el hilo de grabación...")
                    self.recording_thread = threading.Thread(target=self.record_video, daemon=True)
                    self.recording_thread.start()

                if not self.listener_thread or not self.listener_thread.is_alive():
                    print("Iniciando el hilo de escucha de eventos...")
                    self.listener_thread = threading.Thread(target=self.iniciar_listener, daemon=True)
                    self.listener_thread.start()

                self.cerrar_ventana_inicializacion()

        except Exception as e:
            print(f"Error al iniciar la cámara: {e}")
            self.cerrar_camara()

    def mostrar_controles_camara(self):
        """Muestra los controles de grabación y captura de fotos con una interfaz estética."""
        # Cerrar la ventana de controles si ya está abierta
        if self.ventana_controles is not None and self.ventana_controles.winfo_exists():
            self.ventana_controles.destroy()

        self.ventana_controles = Toplevel()
        self.ventana_controles.title("Controles de Cámara")

        # Configuración para abrir la ventana en la esquina superior derecha
        self.ventana_controles.update_idletasks()  # Actualiza para obtener el tamaño correcto
        screen_width = self.ventana_controles.winfo_screenwidth()
        screen_height = self.ventana_controles.winfo_screenheight()
        window_width, window_height = 300, 400  # Aumentar el tamaño para incluir más botones
        x_position = screen_width - window_width - 10  # 10 px de margen derecho
        y_position = 10  # 10 px de margen superior
        self.ventana_controles.geometry(f"{window_width}x{window_height}+{x_position}+{y_position}")

        # Estilo inicial
        self.ventana_controles.configure(bg="#f0f0f0")

        # Vincular teclas para cerrar la ventana y actuar como botones
        self.ventana_controles.bind("<Escape>", self.cerrar_ventanas_camara)  # Tecla ESC para cerrar
        self.ventana_controles.bind("<q>", self.cerrar_ventanas_camara)  # Tecla 'q' para cerrar
        self.ventana_controles.bind("<F4>", self.simular_tomar_foto)  # F4 para simular "Tomar Foto"
        self.ventana_controles.bind("<F5>", lambda event: self.toggle_grabacion())  # F5 para grabar/detener grabación

        # Crear botones estéticamente agradables
        self.boton_grabar = Button(
            self.ventana_controles,
            text="Grabar",
            command=self.toggle_grabacion,  # El mismo método que F5
            font=("Arial", 12, "bold"),
            bg="#4CAF50",  # Color verde para grabar
            fg="white",
            width=15,
            height=2,
            activebackground="#45a049",
            activeforeground="white"
        )
        self.boton_grabar.pack(pady=10)

        self.boton_foto = Button(
            self.ventana_controles,
            text="Tomar Foto",
            command=self.simular_tomar_foto,  # Cambia aquí para usar el nuevo método
            font=("Arial", 12, "bold"),
            bg="#2196F3",  # Color
            fg="white",
            width=15,
            height=2,
            activebackground="#1e88e5",
            activeforeground="white"
        )
        self.boton_foto.pack(pady=10)

        # Guardar referencia al botón de "Tomar Foto"
        self.boton_foto_referencia = self.boton_foto

        # Botones para cambiar el ángulo de rotación
        self.boton_rotar_90 = Button(
            self.ventana_controles,
            text="Rotar 90°",
            command=lambda: self.cambiar_angulo(90),
            font=("Arial", 12, "bold"),
            bg="#70eede",  # Color naranja
            fg="white",
            width=15,
            height=2,
            activebackground="#ffffff",
            activeforeground="black"
        )
        self.boton_rotar_90.pack(pady=5)

        self.boton_rotar_180 = Button(
            self.ventana_controles,
            text="Rotar 180°",
            command=lambda: self.cambiar_angulo(180),
            font=("Arial", 12, "bold"),
            bg="#70eede",  # Color naranja
            fg="white",
            width=15,
            height=2,
            activebackground="#ffffff",
            activeforeground="black"
        )
        self.boton_rotar_180.pack(pady=5)

        self.boton_rotar_270 = Button(
            self.ventana_controles,
            text="Rotar 270°",
            command=lambda: self.cambiar_angulo(270),
            font=("Arial", 12, "bold"),
            bg="#70eede",  # Color naranja
            fg="white",
            width=15,
            height=2,
            activebackground="#ffffff",
            activeforeground="black"
        )
        self.boton_rotar_270.pack(pady=5)

        self.boton_reset_rotacion = Button(
            self.ventana_controles,
            text="Rotar 0°",
            command=lambda: self.cambiar_angulo(0),
            font=("Arial", 12, "bold"),
            bg="#91fa82",  # Color verde para resetear
            fg="white",
            width=15,
            height=2,
            activebackground="#ffffff",
            activeforeground="black"
        )
        self.boton_reset_rotacion.pack(pady=5)

        # Asegura que la ventana de controles esté siempre visible
        self.ventana_controles.attributes("-topmost", True)

    def cambiar_angulo(self, nuevo_angulo):
        """Cambia el ángulo de rotación y reinicia la grabación si es necesario."""
        with self.camera_lock:
            if nuevo_angulo != self.rotation_angle:
                print(f"Ángulo de rotación cambiado de {self.rotation_angle} a {nuevo_angulo} grados.")
                self.rotation_angle = nuevo_angulo
                
              
        
    def simular_tomar_foto(self, event=None):
        """Simula la acción de tomar una foto y cambia el color del botón momentáneamente."""
        # Cambiar el color del botón
        original_color = self.boton_foto_referencia.cget("bg")  # Obtener color original
        self.boton_foto_referencia.configure(bg="#FFC107")  # Cambiar a color amarillo
        self.boton_foto_referencia.update_idletasks()  # Actualizar la interfaz

        # Simular tomar foto
        self.take_photo()  # Este método puede realizar otras operaciones

        # Usar after para restablecer el color después de 500 ms
        self.ventana_controles.after(500, lambda: self.boton_foto_referencia.configure(bg=original_color))

    def restablecer_color_boton(self, original_color):
        """Restablece el color del botón de 'Tomar Foto' a su color original después de un breve retraso."""
        time.sleep(1)  # Esperar 0.5 segundos
        self.boton_foto_referencia.configure(bg=original_color)  # Volver al color original

    def cerrar_ventanas_camara(self, event=None):
        """Cierra las ventanas de la cámara y los controles."""
        print("Cerrando cámaras y ventanas de controles...")

        # Señalar a los hilos que deben detenerse
        self.stop_event.set()

        # Esperar a que el hilo de grabación termine
        if self.recording_thread and self.recording_thread.is_alive():
            self.recording_thread.join()
            print("Hilo de grabación detenido correctamente.")

        # Esperar a que el hilo de escucha termine
        if self.listener_thread and self.listener_thread.is_alive():
            self.listener_thread.join()
            print("Hilo de escucha detenido correctamente.")

        # Liberar la cámara
        self.liberar_camara()

        # Cerrar la ventana de controles
        if hasattr(self, 'ventana_controles') and self.ventana_controles is not None and self.ventana_controles.winfo_exists():
            self.ventana_controles.destroy()
            print("Ventana de controles cerrada correctamente.")

        # Cerrar la ventana de controles
        if hasattr(self, 'ventana_botones') and self.ventana_controles is not None and self.ventana_controles.winfo_exists():
            self.ventana_controles.destroy()
            #self.ventana_espera_inicializacion.destroy()
            print("Ventana de controles cerrada correctamente.")
            logging.info("Ventana de controles cerrada correctamente.")

    def toggle_grabacion(self):
        """Inicia o detiene/pausa la grabación cuando se presiona el botón o la tecla F5."""
        if self.is_recording:
            if not self.is_stopping:  # Solo si no se está deteniendo ya
                self.is_stopping = True  # Indica que se está deteniendo
                self.stop_recording()
                self.boton_grabar.config(text="Grabar", bg="#4CAF50")  # Cambia el texto a "Grabar"
                self.is_recording = False
                self.is_stopping = False  # Resetea la bandera de detención
        else:
            if not self.is_stopping:  # Solo si no se está deteniendo ya
                self.start_recording()
                self.boton_grabar.config(text="Detener", bg="#F44336")  # Cambia el texto a "Detener"
                self.is_recording = True

    def liberar_camara(self):
        """Liberar cámara correctamente y reiniciar variables relacionadas."""
        with self.camera_lock:
            if self.cap is not None and self.cap.isOpened():
                print("Liberando cámara...")
                self.cap.release()
                cv2.destroyAllWindows()
                self.cap = None
                print("Cámara liberada correctamente.")
            self.is_recording = False  # Reiniciar el estado de grabación

            # Detener cualquier hilo activo
            if self.recording_thread and self.recording_thread.is_alive():
                self.stop_event.set()
                self.recording_thread.join()
                print("Hilo de grabación detenido.")
            if self.listener_thread and self.listener_thread.is_alive():
                self.stop_event.set()
                self.listener_thread.join()
                print("Hilo de escucha detenido.")

            # Cerrar ventanas abiertas
            self.cerrar_ventanas()

        # Reiniciar todas las variables de cámara
        self.reset_camera_variables()

    def reset_camera_variables(self):
        """Método para reiniciar todas las variables relacionadas con la cámara."""
        self.cap = None
        self.camera_initialized = False
        self.is_recording = False
        self.recording_thread = None
        self.listener_thread = None
        self.stop_event = threading.Event()
        self.camara_seleccionada_anterior = None
        self.ventana_controles = None
        self.out = None
            
    def cerrar_ventanas(self):
        """Cierra todas las ventanas secundarias como la de los controles de cámara."""
        if hasattr(self, 'ventana_controles') and self.ventana_controles is not None and self.ventana_controles.winfo_exists():
            self.ventana_controles.destroy()
        if hasattr(self, 'ventana_seleccion_camara') and self.ventana_seleccion_camara is not None and self.ventana_seleccion_camara.winfo_exists():
            self.ventana_seleccion_camara.destroy()
        if hasattr(self, 'ventana_espera_busqueda') and self.ventana_espera_busqueda is not None and self.ventana_espera_busqueda.winfo_exists():
            self.ventana_espera_busqueda.destroy()

        # Destruir la ventana de inicialización si se cerró correctamente la cámara
        if hasattr(self, 'ventana_espera_inicializacion') and self.ventana_espera_inicializacion is not None and self.ventana_espera_inicializacion.winfo_exists():
            self.ventana_espera_inicializacion.destroy()
        

    def record_video(self):
        """Función de grabación de video controlada por el estado self.is_recording."""
        cv2.namedWindow("Cámara", cv2.WND_PROP_FULLSCREEN)
        cv2.setWindowProperty("Cámara", cv2.WND_PROP_FULLSCREEN, cv2.WINDOW_FULLSCREEN)

        while not self.stop_event.is_set():
            if not self.camera_initialized:
                print("Error: La cámara no está inicializada.")
                break

            ret, frame = self.cap.read()
            if not ret or frame is None:
                print("Error: No se pudo leer el frame o el frame es None.")
                break

            # Aplicar la rotación y redimensionar el frame
            rotated_frame = self.rotar_frame(frame, self.rotation_angle)

            # Obtener la hora actual
            current_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            text = f'Grabando {current_time}' if self.is_recording else f'Pausado {current_time}'

            # Dibujar el texto en el frame rotado
            cv2.putText(rotated_frame, text, (10, 30), cv2.FONT_HERSHEY_SIMPLEX, 0.5, (0, 0, 255), 1, cv2.LINE_AA)

            # Proceso de grabación o pausa
            if self.is_recording:
                # Verificar si self.out está correctamente inicializada
                if self.out is None or not self.out.isOpened():
                    print("Error: La salida de video no está inicializada correctamente.")
                else:
                    self.out.write(rotated_frame)  # Escribir el frame rotado

            cv2.imshow("Cámara", rotated_frame)

            key = cv2.waitKey(1) & 0xFF
            if key == ord('f'):
                self.take_photo()
            elif key == ord('q'):
                print("Tecla 'q' presionada: Deteniendo la grabación y cerrando la ventana de controles...")
                self.stop_recording()
                self.cerrar_ventanas()  # Nueva función para cerrar ventanas
                break
            elif key == 27:  # ESC
                print("Tecla 'ESC' presionada: Cerrando la cámara y la ventana de controles...")
                self.clean_up()
                self.cerrar_ventanas()  # Nueva función para cerrar ventanas
                break
            elif key in [ord('1'), ord('2'), ord('3'), ord('0')]:  # Cambiar ángulo de rotación
                angle_mapping = {ord('1'): 90, ord('2'): 180, ord('3'): 270, ord('0'): 0}
                self.rotation_angle = angle_mapping[key]
                self.restart_video_writer()  # Reiniciar el VideoWriter
                print(f"Rotación ajustada a {self.rotation_angle} grados.")


    def rotar_frame(self, frame, angle):
        """Rota el frame de la cámara en función del ángulo dado y lo ajusta al tamaño correcto."""
        if angle == 90:
            rotated_frame = cv2.rotate(frame, cv2.ROTATE_90_CLOCKWISE)
            # Ajustar el tamaño para mantener 640x480
            return cv2.resize(rotated_frame, (640, 480))
        elif angle == 180:
            rotated_frame = cv2.rotate(frame, cv2.ROTATE_180)
            return cv2.resize(rotated_frame, (640, 480))
        elif angle == 270:
            rotated_frame = cv2.rotate(frame, cv2.ROTATE_90_COUNTERCLOCKWISE)
            # Ajustar el tamaño para mantener 640x480
            return cv2.resize(rotated_frame, (640, 480))
        else:
            return cv2.resize(frame, (640, 480))  # Asegurarse de que sea del mismo tamaño

    def restart_video_writer(self):
        """Reinicia el VideoWriter con dimensiones consistentes."""
        if self.out is not None:
            self.out.release()  # Liberar el VideoWriter anterior
            self.out = None

        frame_width = 640
        frame_height = 480

        fourcc = cv2.VideoWriter_fourcc(*'mp4v') 
        self.out = cv2.VideoWriter('ruta_a_tu_video.mp4', fourcc, 20.0, (frame_width, frame_height))


        # fourcc = cv2.VideoWriter_fourcc(*'XVID')
        # self.out = cv2.VideoWriter('ruta_a_tu_video.avi', fourcc, 20.0, (frame_width, frame_height))
        # self.is_recording = True

    def start_recording(self):
        """Inicia la grabación del video."""
        fourcc = cv2.VideoWriter_fourcc(*'mp4v') 
        self.out = cv2.VideoWriter('C:/ruta/del/video.mp4', fourcc, 20.0, (640, 480))  # Asegúrate de que la resolución sea constante

    def iniciar_listener(self):
        try:
            self.listener = keyboard.Listener(on_press=self.on_press)
            self.listener.start()
        except Exception as e:
            print(f"Error en el escuchador de teclado: {e}")

    def on_press(self, key):
        try:
            current_time = time.time()

            # Si la tecla presionada es F5
            if key == keyboard.Key.f5:
                if current_time - self.last_f5_press_time < 0.3:
                    return
                self.last_f5_press_time = current_time
                self.toggle_grabacion()

            elif key == keyboard.Key.f4:
                self.take_photo()

        except Exception as e:
            print(f"Error al capturar la tecla: {e}")

    def start_recording(self):
        """Inicia la grabación del video."""
        with self.camera_lock:
            if not self.cap or not self.cap.isOpened():
                print("Error: Cámara no inicializada.")
                return

            if self.is_recording:
                print("Error: Ya hay una grabación en curso.")
                return

            # Preparación para grabación
            self.is_recording = True
            self.file_counter += 1
            filename = os.path.join(self.carpeta_examen, f'video_examen_{self.file_counter}.mp4')
            print(f"Iniciando nueva grabación en {filename}...")

            frame_width = int(self.cap.get(cv2.CAP_PROP_FRAME_WIDTH))
            frame_height = int(self.cap.get(cv2.CAP_PROP_FRAME_HEIGHT))

            if frame_width <= 0 or frame_height <= 0:
                print("Error: Dimensiones del frame no válidas.")
                self.is_recording = False
                return

            print(f"Resolución: {frame_width}x{frame_height}")

            # Iniciar VideoWriter
            try:
                self.out = cv2.VideoWriter(filename, cv2.VideoWriter_fourcc(*'XVID'), 30, (frame_width, frame_height))
                if not self.out.isOpened():
                    print("Error: La salida de video no se pudo abrir.")
                    self.is_recording = False  # Asegúrate de reiniciar el estado
                else:
                    print("Grabación iniciada.")
            except Exception as e:
                print(f"Error al iniciar la grabación: {e}")
                self.is_recording = False  # Asegúrate de reiniciar el estado




    def stop_recording(self):
        """Detiene la grabación del video."""
        with self.camera_lock:
            if not self.is_recording:
                print("Error: No hay grabación en progreso para detener.")
                return

            print("Deteniendo la grabación...")
            self.is_recording = False

            if self.out:
                self.out.release()  # Libera el archivo de video
                self.out = None  # Reinicia el VideoWriter
                print("Archivo de video liberado correctamente.")


    def release_camera(self):
        with self.camera_lock:
            print("Liberando cámara y recursos...")
            if self.cap:
                self.cap.release()
                self.cap = None
            if self.out:
                self.out.release()
                self.out = None
            cv2.destroyAllWindows()
            self.is_recording = False
            self.recording_in_progress = False
            print("Cámara y recursos liberados correctamente.")

    def take_photo(self):
        with self.camera_lock:
            if not self.cap or not self.cap.isOpened():
                logging.warning("Error: Cámara no inicializada.")
                messagebox.showerror("Error", "Cámara no inicializada.")
                return

            if self.photo_taken:
                # Si ya se ha tomado una foto, simplemente regresa
                return

            try:
                # Incrementar el contador antes de tomar la foto
                self.photo_counter += 1
                filename = os.path.join(self.carpeta_examen, f'foto_{self.photo_counter}.jpg')
                print(f"Tomando foto y guardando en {filename}...")

                ret, frame = self.cap.read()
                if ret:
                    # Aplicar rotación al frame antes de guardar
                    rotated_frame = self.rotar_frame(frame, self.rotation_angle)

                    # Guardar el marco rotado como una imagen
                    cv2.imwrite(filename, rotated_frame)
                    self.photo_taken = True  # Establece que ya se tomó una foto
                    print("Foto tomada correctamente. Espere un momento.")
                    # Resetear photo_taken después de un segundo
                    threading.Timer(1, self.reset_photo_taken).start()  # Espera 1 segundo para habilitar otra foto
                    logging.info(f"Foto guardada correctamente: {filename}")
                else:
                    raise Exception("No se pudo capturar la imagen.")

            except Exception as e:
                logging.error(f"Error al tomar la foto: {e}")
                messagebox.showerror("Error", f"Error al tomar la foto: {e}")

    def reset_photo_taken(self):
        self.photo_taken = False

    def cerrar_camara(self):
        """Método para cerrar la cámara y reiniciar las variables."""
        with self.camera_lock:
            if self.cap is not None and self.cap.isOpened():
                print("Cerrando cámara...")
                self.cap.release()
                cv2.destroyAllWindows()
                self.ventana_controles.destroy()
                print("Cámara cerrada correctamente.")
            self.cap = None
            self.camera_initialized = False
            self.photo_taken = False  # Reinicializa photo_taken aquí
            self.photo_counter = 0  # Reinicializa photo_counter aquí

             # Cerrar la ventana de controles si existe
            if self.ventana_controles is not None and self.ventana_controles.winfo_exists():
                self.ventana_controles.destroy()
                self.ventana_controles = None  # Reiniciar a None después de cerrar


        # Asegurarse de que todos los hilos estén detenidos
        self.detener_hilos()
       
    def clean_up(self):
        """Limpieza completa al cerrar la aplicación o detener el proceso."""
        self.detener_hilos()
        self.liberar_camara()

        # Asegurarse de que todos los hilos se detengan correctamente
        if self.recording_thread and self.recording_thread.is_alive():
            if self.recording_thread is not threading.current_thread():
                self.stop_event.set()
                self.recording_thread.join()
                print("Hilo de grabación detenido correctamente.")
            else:
                print("El hilo de grabación no puede unirse a sí mismo.")
        
        if self.listener_thread and self.listener_thread.is_alive():
            if self.listener_thread is not threading.current_thread():
                self.stop_event.set()
                self.listener_thread.join()
                print("Hilo de escucha de teclado detenido correctamente.")

    def limpiar_marco_contenido(self):
        for widget in self.content_frame.winfo_children():
            widget.destroy()
    
    def limpiar_marco_edicion(self):
        for widget in self.edit_frame.winfo_children():
            widget.destroy()

    def cerrar_sesion(self):
        self.controller.mostrar_pagina("PaginaLogin")

class Configuraciones:
    def obtener_configuraciones(self):
        usuarios_prueba = {
            "admin@example.com": {"rol": "admin", "email": "admin@example.com"},
            "superadmin@example.com": {"rol": "superadmin", "email": "superadmin@example.com"}
        }
        
        user_id = self.controller.current_user_id
        if user_id in usuarios_prueba:
            return (user_id, usuarios_prueba[user_id]["rol"], usuarios_prueba[user_id]["email"])
        return []

    
#Vista de superadministrador
class PaginaDashboardSuperadmin(tk.Frame):
    def __init__(self, parent, controller, bg, cursor):
        super().__init__(parent, bg=bg)
        self.controller = controller
        self.cursor = None
        self.current_user_id = controller.current_user_id  # Se obtiene el usuario actual del controlador
        
        # Verifica el valor de current_user_id
        print(f"current_user_id en PaginaDashboardSuperadmin: {self.current_user_id}")

        # Configure the grid for the main frame
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        # Main container frame
        container = tk.Frame(self, bg="#BEE8E7", padx=20, pady=20)
        container.grid(row=0, column=0, sticky="nsew")
        container.grid_rowconfigure(1, weight=1)
        container.grid_columnconfigure(1, weight=1)

        # Title and logo
       # Title
        # Cargar la imagen del logo
        logo_path = resource_path("DFMEDIKAL1.png")
        logo_image = Image.open(logo_path)  # Carga la imagen usando PIL

        # Redimensionar la imagen del logo
        logo_image = logo_image.resize((450, 100), Image.Resampling.LANCZOS)

        # Convertir la imagen a un objeto PhotoImage para usar en Tkinter
        logo_photo = ImageTk.PhotoImage(logo_image)

        # Usar el logo en un widget de Tkinter
        logo_label = tk.Label(container, image=logo_photo, bg="#BEE8E7")
        
        # Logo arriba del título
        logo_label.grid(row=0, column=0, columnspan=2, pady=(10, 5), sticky="n")

        # Forzar actualización para evitar que la imagen desaparezca
        logo_label.image = logo_photo  # Mantiene una referencia
    

        # 📌 Crear el contenedor de botones
        buttons_frame = tk.Frame(container, bg="#BEE8E7")
        buttons_frame.grid(row=1, column=0, sticky="nsew", padx=20, pady=20)

        # 📌 Configurar el layout para que los botones se centren
        buttons_frame.grid_columnconfigure(0, weight=1)

        # 📌 Botón "Crear Usuario"
        btn_crear_usuario = RoundedButton(
            buttons_frame, text="Crear Usuario", command=self.mostrar_formulario_crear_usuario,
            radius=20, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA"
        )
        btn_crear_usuario.pack(fill="x", pady=20)

        # 📌 Botón "Ver Usuarios"
        btn_ver_usuarios = RoundedButton(
            buttons_frame, text="Ver Usuarios", command=self.mostrar_usuarios,
            radius=20, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA"
        )
        btn_ver_usuarios.pack(fill="x", pady=20)

        # 📌 Botón "Cerrar Sesión"
        btn_logout = RoundedButton(
            buttons_frame, text="Cerrar Sesión", command=self.cerrar_sesion,
            radius=20, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA"
        )
        btn_logout.pack(fill="x", pady=20)


        # Content frames
        self.content_frame = tk.Frame(container, bd=1, relief=tk.SUNKEN, bg="#ffffff")
        self.content_frame.grid(row=1, column=1, rowspan=2, sticky="nsew", padx=(0, 20))
        self.content_frame.grid_rowconfigure(0, weight=1)
        self.content_frame.grid_columnconfigure(0, weight=1)

        self.edit_frame = tk.Frame(container, bd=1, relief=tk.SUNKEN, bg="#ffffff")
        self.edit_frame.grid(row=1, column=2, rowspan=2, sticky="nsew")
        self.edit_frame.grid_rowconfigure(0, weight=1)
        self.edit_frame.grid_columnconfigure(0, weight=1)

        # Frame para el formulario de creación de usuario (inicialmente oculto)
        self.formulario_usuario_frame = tk.Frame(self.content_frame, bg="#ffffff")
        self.formulario_usuario_frame.grid(row=0, column=0, sticky="nsew")
        self.formulario_usuario_frame.grid_remove()  # Ocultar el frame al inicio

        # Frame para mostrar usuarios
        self.usuarios_frame = tk.Frame(self.content_frame, bg="#ffffff")
        self.usuarios_frame.grid(row=0, column=0, sticky="nsew")
        self.usuarios_frame.grid_remove()  # Ocultar al inicio

        # Frame para el formulario de creación de usuario
        self.formulario_usuario_frame = tk.Frame(self.content_frame, bg="#ffffff")
        self.formulario_usuario_frame.grid(row=0, column=0, sticky="nsew")
        self.formulario_usuario_frame.grid_remove()  # Ocultar al inicio

    def mostrar_usuarios(self):
        # Ocultar el formulario de usuario y mostrar el frame de usuarios
        self.formulario_usuario_frame.grid_remove()
        self.usuarios_frame.grid()

        usuarios = self.obtener_usuarios()

        # Limpiar el frame de usuarios
        for widget in self.usuarios_frame.winfo_children():
            widget.destroy()

        # Frame para título y botones
        top_frame = tk.Frame(self.usuarios_frame, bg="white")
        top_frame.pack(fill=tk.X, padx=20, pady=10)

        # Título de la vista
        titulo = tk.Label(top_frame, text="Listado de usuarios", font=("Helvetica", 22, "bold"), bg="white")
        titulo.pack(pady=20)

        # Crear botón de eliminar usuario
        eliminar_btn = tk.Button(top_frame, text="Eliminar Usuario", command=lambda: self.eliminar_usuario(tree), font=("Helvetica", 12, "bold"), bg="#E74C3C", fg="white", relief=tk.RAISED, borderwidth=2)
        eliminar_btn.pack(side=tk.RIGHT, padx=10)

        # Crear botón de descargar Excel
        descargar_btn = tk.Button(top_frame, text="Descargar Excel", command=lambda: self.descargar_excel(usuarios), font=("Helvetica", 12, "bold"), bg="#2ECC71", fg="white", relief=tk.RAISED, borderwidth=2)
        descargar_btn.pack(side=tk.RIGHT, padx=10)

        # Crear el Treeview para mostrar usuarios
        tree = ttk.Treeview(self.usuarios_frame, columns=("Nombre", "Correo", "Telefono", "ID", "Contraseña"), show="headings", style="Custom.Treeview")
        tree.heading("Nombre", text="Nombre de Usuario")
        tree.heading("Correo", text="Correo electrónico")
        tree.heading("Telefono", text="Teléfono de contacto")
        tree.heading("ID", text="Número de identificación")
        tree.heading("Contraseña", text="Contraseña")

        # Ajustar las columnas
        tree.column("Nombre", anchor=tk.W, width=200)
        tree.column("Correo", anchor=tk.W, width=200)
        tree.column("Telefono", anchor=tk.W, width=200)
        tree.column("ID", anchor=tk.W, width=200)
        tree.column("Contraseña", anchor=tk.W, width=200)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=20, pady=10)

        # Añadir datos al Treeview
        for usuario in usuarios:
            tree.insert("", tk.END, values=usuario)

        # Agregar la barra de desplazamiento vertical
        scrollbar = ttk.Scrollbar(self.usuarios_frame, orient=tk.VERTICAL, command=tree.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, pady=10)
        tree.configure(yscrollcommand=scrollbar.set)

        # Actualizar la lista de usuarios periódicamente
        self.after(60000, self.mostrar_usuarios)  # Actualiza cada 1 minuto

    def descargar_excel(self, usuarios):
        # Crear un archivo Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Usuarios"

        # Estilo para la cabecera
        titulo_font = Font(size=14, bold=True)
        header_font = Font(size=12, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        # Crear la cabecera principal
        ws.merge_cells('A1:F1')
        titulo_cell = ws['A1']
        titulo_cell.value = "Listado de Usuarios"
        titulo_cell.font = titulo_font
        titulo_cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Encabezados de columnas
        headers = ["#", "Nombre de Usuario", "Correo electrónico", "Teléfono de contacto", "Número de identificación", "Contraseña"]
        ws.append(headers)

        # Aplicar estilo a los encabezados
        for col in range(1, len(headers) + 1):
            cell = ws.cell(row=2, column=col)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        
        # Agregar datos de usuarios con una columna de conteo
        for i, usuario in enumerate(usuarios, start=1):
            ws.append([i] + list(usuario))
        
        # Ajustar el ancho de las columnas
        col_widths = {col: 0 for col in range(1, len(headers) + 1)}
        
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell, openpyxl.cell.cell.Cell):  # Verifica que sea una celda normal
                    col = cell.column
                    try:
                        value_length = len(str(cell.value))
                        if value_length > col_widths[col]:
                            col_widths[col] = value_length
                    except:
                        pass
        
        for col, width in col_widths.items():
            ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = width + 2
        
        # Guardar el archivo
        file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")])
        if file_path:
            wb.save(file_path)
            messagebox.showinfo("Exportación Exitosa", f"Archivo guardado en: {file_path}")

    def eliminar_usuario(self, tree):
        try:
            selected_item = tree.selection()[0]  # Obtener el ítem seleccionado
            usuario = tree.item(selected_item, "values")
            email_usuario = usuario[1]  # Suponiendo que el email está en la segunda columna

            if not messagebox.askyesno("Confirmar", f"¿Deseas eliminar al usuario {email_usuario}?"):
                return

            # Verificar si el usuario existe en Firestore
            doc_ref = db.collection("usuarios").document(email_usuario)
            doc = doc_ref.get()
            if not doc.exists:
                messagebox.showwarning("Advertencia", "El usuario no se encontró en Firebase.")
                return

            # Eliminar el usuario en Firebase
            doc_ref.delete()

            # Eliminar de la tabla visual
            tree.delete(selected_item)

            messagebox.showinfo("Éxito", f"Usuario {email_usuario} eliminado exitosamente.")

        except IndexError:
            messagebox.showwarning("Advertencia", "Por favor, selecciona un usuario para eliminar.")
        except Exception as err:
            messagebox.showerror("Error", f"No se pudo eliminar el usuario: {err}")


    def obtener_usuarios(self):
        """Carga los usuarios desde Firestore y los devuelve como lista de tuplas."""
        try:
            usuarios_ref = db.collection("usuarios").stream()
            usuarios = []
            for doc in usuarios_ref:
                u = doc.to_dict()
                usuarios.append((u["nombre"], u["email"], u["telefono"], u["identificacion"], u["password"]))
            return usuarios
        except Exception as e:
            print("❌ Error al obtener usuarios desde Firebase:", e)
            return []

    
    def mostrar_formulario_crear_usuario(self):
    # Mostrar el frame del formulario de usuario
        self.formulario_usuario_frame.grid()  

    # Limpiar el frame antes de agregar los widgets
        for widget in self.formulario_usuario_frame.winfo_children():
            widget.destroy()

    # Configurar el grid para el formulario
        self.formulario_usuario_frame.grid_rowconfigure(0, weight=1)
        self.formulario_usuario_frame.grid_rowconfigure(7, weight=1)
        self.formulario_usuario_frame.grid_columnconfigure(0, weight=1)
        self.formulario_usuario_frame.grid_columnconfigure(2, weight=1)

    # Crear widgets
        title = tk.Label(self.formulario_usuario_frame, text="Crear Nuevo Usuario", font=("Helvetica", 24, "bold"), bg="white")
        title.grid(row=1, column=1, pady=10, sticky="n")

        tk.Label(self.formulario_usuario_frame, text="Nombre usuario:", font=("Helvetica", 12, "bold"), bg="white").grid(row=2, column=1, sticky="w")
        self.entry_usuario = tk.Entry(self.formulario_usuario_frame, font=("Helvetica", 12))
        self.entry_usuario.grid(row=3, column=1, pady=5, sticky="ew")
        self.entry_usuario.insert(0, "")

        tk.Label(self.formulario_usuario_frame, text="Contraseña:", font=("Helvetica", 12, "bold"), bg="white").grid(row=4, column=1, sticky="w")
        self.entry_contrasena = tk.Entry(self.formulario_usuario_frame, show="*", font=("Helvetica", 12))
        self.entry_contrasena.grid(row=5, column=1, pady=5, sticky="ew")
        self.entry_contrasena.insert(0, "")

        tk.Label(self.formulario_usuario_frame, text="Rol:", font=("Helvetica", 12, "bold"), bg="white").grid(row=6, column=1, sticky="w", pady=0)
        self.combo_rol = ttk.Combobox(self.formulario_usuario_frame, values=["admin", "superadmin"], state="readonly", font=("Helvetica", 12))
        self.combo_rol.grid(row=7, column=1, pady=0, sticky="ew")
        self.combo_rol.set("Selecciona un rol")

        tk.Label(self.formulario_usuario_frame, text="Número de identificación:", font=("Helvetica", 12, "bold"), bg="white").grid(row=8, column=1, sticky="w")
        self.entry_num_identificacion = tk.Entry(self.formulario_usuario_frame, font=("Helvetica", 12))
        self.entry_num_identificacion.grid(row=9, column=1, pady=5, sticky="ew")
        self.entry_num_identificacion.insert(0, "")

        tk.Label(self.formulario_usuario_frame, text="Teléfono de Contacto:", font=("Helvetica", 12, "bold"), bg="white").grid(row=10, column=1, sticky="w")
        self.entry_telefono = tk.Entry(self.formulario_usuario_frame, font=("Helvetica", 12))
        self.entry_telefono.grid(row=11, column=1, pady=5, sticky="ew")
        self.entry_telefono.insert(0, "")

        tk.Label(self.formulario_usuario_frame, text="Correo Electrónico:", font=("Helvetica", 12, "bold"), bg="white").grid(row=12, column=1, sticky="w")
        self.entry_correo = tk.Entry(self.formulario_usuario_frame, font=("Helvetica", 12))
        self.entry_correo.grid(row=13, column=1, pady=5, sticky="ew")
        self.entry_correo.insert(0, "")

        # 📌 Botón "Crear Usuario" con diseño uniforme
        btn_crear_usuario = RoundedButton(
            self.formulario_usuario_frame, text="Crear Usuario", command=self.guardar_usuario,
            radius=20, btn_color="#184079", hover_color="#0056b3",
            text_color="white", hover_text_color="#1C86AA", border_color="white",
            selected_border_color="#1C86AA"
        )
        btn_crear_usuario.grid(row=14, column=1, pady=20, padx=10, sticky="e")


        # Mantener una referencia a los widgets para evitar el recolector de basura
        self.form_widgets = [title, self.entry_usuario, self.entry_contrasena, self.combo_rol, self.entry_num_identificacion, self.entry_telefono, self.entry_correo, btn_crear_usuario]

        # Establecer el foco en el primer campo de entrada
        self.entry_usuario.focus()

    def guardar_usuario(self):
        """Guarda el nuevo usuario en el JSON."""
        nombre_usuario = self.entry_usuario.get().strip()
        contrasena = self.entry_contrasena.get().strip()
        rol = self.combo_rol.get().strip()
        num_identificacion = self.entry_num_identificacion.get().strip()
        telefono = self.entry_telefono.get().strip()
        email = self.entry_correo.get().strip()

        if not all([nombre_usuario, contrasena, rol, num_identificacion, telefono, email]):
            messagebox.showerror("Error", "Todos los campos son obligatorios.")
            return

        if agregar_usuario(email, contrasena, rol, nombre_usuario, num_identificacion, telefono):
            messagebox.showinfo("Éxito", "Usuario creado exitosamente en JSON.")
            self.formulario_usuario_frame.grid_remove()  # Ocultar el formulario después de guardar
        else:
            messagebox.showwarning("Advertencia", "El usuario ya existe en JSON.")


    def cerrar_sesion(self):
        self.controller.mostrar_pagina("PaginaLogin")

if __name__ == "__main__":
    app = Aplicacion()
    app.mainloop()