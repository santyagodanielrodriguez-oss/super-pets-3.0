import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from PIL import Image, ImageTk
import csv
import os
import urllib.request  # Para descargar la imagen desde la URL
import io              # Para procesar los bytes de la imagen en memoria

# ==========================================
# 1. CAPA DE LÓGICA (POO)
# ==========================================

class Persona:
    def __init__(self, nombre, telephone):
        self.nombre = nombre
        self.telefono = telephone

class Veterinario(Persona):
    def __init__(self, nombre, telefono, especialidad, ID_heroe):
        super().__init__(nombre, telephone=telefono)
        self.especialidad = especialidad
        self.ID_heroe = ID_heroe

class Mascota:
    def __init__(self, nombre, especie_raza, edad, dueño, foto_ruta="por_defecto"):
        self.nombre = nombre
        self.especie = especie_raza  
        self.edad = edad
        self.dueño = dueño
        self.foto_ruta = foto_ruta  

class HistorialClinico:
    def __init__(self, diagnostico, tratamiento, tipo_servicio="Solo Diagnóstico"):
        self.diagnostico = diagnostico
        self.tratamiento = tratamiento
        self.tipo_servicio = tipo_servicio 

class Cita:
    def __init__(self, fecha, hora, mascota, veterinario, diagnostico, tratamiento, tipo_servicio="Solo Diagnóstico", estado="Pendiente"):
        self.fecha = fecha
        self.hora = hora
        self.mascota = mascota        
        self.veterinario = veterinario  
        self.historial = HistorialClinico(diagnostico, tratamiento, tipo_servicio)
        self.estado = estado  

class ClinicaSuperPets:
    def __init__(self):
        self.lista_mascotas = []
        self.lista_veterinarios = []
        self.lista_citas = []
        self.archivo_excel = "registros_veterinaria.csv"
        self.inicializar_excel()

    def registrar_mascota(self, mascota):
        self.lista_mascotas.append(mascota)
        self.guardar_en_excel("MASCOTA", [mascota.nombre, mascota.especie, str(mascota.edad), mascota.dueño, mascota.foto_ruta])

    def registrar_veterinario(self, vet):
        self.lista_veterinarios.append(vet)
        self.guardar_en_excel("VETERINARIO", [vet.ID_heroe, vet.nombre, vet.especialidad, vet.telefono])
        
    def agendar_cita(self, cita):
        self.lista_citas.append(cita)
        self.actualizar_todas_las_citas_excel()

    def inicializar_excel(self):
        if not os.path.exists(self.archivo_excel):
            with open(self.archivo_excel, mode='w', newline='', encoding='utf-8') as f:
                writer = csv.writer(f)
                writer.writerow(["TIPO_REGISTRO", "DATO_1", "DATO_2", "DATO_3", "DATO_4", "DATO_5", "DATO_6"])

    def guardar_en_excel(self, tipo, datos):
        with open(self.archivo_excel, mode='a', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow([tipo] + datos)

    def actualizar_todas_las_citas_excel(self):
        lineas_no_citas = []
        if os.path.exists(self.archivo_excel):
            with open(self.archivo_excel, mode='r', encoding='utf-8') as f:
                reader = csv.reader(f)
                lineas_no_citas = [row for row in reader if row and row[0] != "CITA"]
        else:
            lineas_no_citas = [["TIPO_REGISTRO", "DATO_1", "DATO_2", "DATO_3", "DATO_4", "DATO_5", "DATO_6"]]

        with open(self.archivo_excel, mode='w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerows(lineas_no_citas)
            for c in self.lista_citas:
                writer.writerow(["CITA", c.mascota.nombre, c.veterinario.ID_heroe, c.historial.diagnostico, c.historial.tratamiento, c.historial.tipo_servicio, c.estado])

sistema_clinica = ClinicaSuperPets()

# ==========================================
# 2. PANTALLA DE LOGIN CON CONTRASEÑA
# ==========================================

class VentanaLogin(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SuperPets Pro - Autenticación")
        self.geometry("380x300")
        self.configure(bg="#0F172A")
        self.resizable(False, False)

        self.usuario_correcto = "admin"
        self.password_correcto = "1234"

        tk.Label(self, text="🔑 CONTROL DE ACCESO", fg="#F59E0B", bg="#0F172A", font=("Segoe UI", 16, "bold")).pack(pady=20)

        tk.Label(self, text="Usuario de Héroe:", fg="#94A3B8", bg="#0F172A", font=("Segoe UI", 10)).pack(pady=2)
        self.entry_user = tk.Entry(self, font=("Segoe UI", 11), width=22, justify="center")
        self.entry_user.pack(pady=5)
        self.entry_user.insert(0, "admin")

        tk.Label(self, text="Contraseña Secreta:", fg="#94A3B8", bg="#0F172A", font=("Segoe UI", 10)).pack(pady=2)
        self.entry_pass = tk.Entry(self, font=("Segoe UI", 11), width=22, show="*", justify="center")
        self.entry_pass.pack(pady=5)

        btn_entrar = tk.Button(self, text="Ingresar al Sistema", bg="#10B981", fg="white", font=("Segoe UI", 11, "bold"),
                               relief="flat", width=18, cursor="hand2", command=self.validar_login)
        btn_entrar.pack(pady=20)

    def validar_login(self):
        u = self.entry_user.get()
        p = self.entry_pass.get()

        if u == self.usuario_correcto and p == self.password_correcto:
            self.destroy() 
            app_principal = AppSuperPets() 
            app_principal.mainloop()
        else:
            messagebox.showerror("Error de Acceso", "Usuario o Contraseña incorrectos.\nIntenta con admin / 1234")


# ==========================================
# 3. INTERFAZ GRÁFICA PRINCIPAL
# ==========================================

class AppSuperPets(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SuperPets Pro - Panel Principal")
        self.geometry("880x750")  
        self.configure(bg="#0F172A")
        
        self.fuente_titulo = ("Segoe UI", 24, "bold")
        self.fuente_sub = ("Segoe UI Semibold", 11, "italic")
        self.fuente_boton = ("Segoe UI", 12, "bold")
        self.fuente_texto = ("Segoe UI", 10)

        self.archivo_razas_custom = "razas_guardadas.txt"

        # CATÁLOGO FIJO (Sistema base)
        self.razas_defecto = {
            "Perros": [
                {"nombre": "Pastor Alemán", "ruta": "pastor.png"}, {"nombre": "Golden Retriever", "ruta": "golden.png"}, 
                {"nombre": "Husky Siberiano", "ruta": "husky.png"}, {"nombre": "Poodle", "ruta": "poodle.png"}, 
                {"nombre": "Pug", "ruta": "pug.png"}, {"nombre": "Chihuahua", "ruta": "chihuahua.png"},
                {"nombre": "Bóxer", "ruta": "boxer.png"}, {"nombre": "Rottweiler", "ruta": "rottweiler.png"}, 
                {"nombre": "Dóberman", "ruta": "doberman.png"}, {"nombre": "Dálmata", "ruta": "dalmata.png"}
            ],
            "Gatos": [
                {"nombre": "Siamés", "ruta": "siames.png"}, {"nombre": "Persa", "ruta": "persa.png"}, 
                {"nombre": "Bengala", "ruta": "bengala.png"}, {"nombre": "Angora", "ruta": "angora.png"}, 
                {"nombre": "Maine Coon", "ruta": "maine_coon.png"}, {"nombre": "Esfinge", "ruta": "esfinge.png"},
                {"nombre": "Ragdoll", "ruta": "ragdoll.png"}, {"nombre": "Azul Ruso", "ruta": "azul_ruso.png"}, 
                {"nombre": "Bombay", "ruta": "bombay.png"}, {"nombre": "Mestizo Gato", "ruta": "mestizo_gato.png"}
            ],
            "Exóticos": [
                {"nombre": "Conejo", "ruta": "conejo.png"}, {"nombre": "Hámster", "ruta": "hamster.png"}, 
                {"nombre": "Hurón", "ruta": "huron.png"}, {"nombre": "Tortuga", "ruta": "tortuga.png"}, 
                {"nombre": "Perico", "ruta": "perico.png"}, {"nombre": "Iguana", "ruta": "iguana.png"},
                {"nombre": "Chinchilla", "ruta": "chinchilla.png"}, {"nombre": "Mini Pig", "ruta": "mini_pig.png"}, 
                {"nombre": "Capibara", "ruta": "capibara.png"}, {"nombre": "Erizo", "ruta": "erizo.png"}
            ]
        }
        
        # Cargar las razas personalizadas guardadas previamente de forma persistente
        self.razas_personalizadas = self.cargar_razas_desde_archivo()

        self.contenedor_vistas = tk.Frame(self, bg="#0F172A")
        self.contenedor_vistas.pack(fill="both", expand=True)

        self.mostrar_menu_principal()

    # --- FUNCIONES DE PERSISTENCIA TEXTO ---
    def cargar_razas_desde_archivo(self):
        estructura = {"Perros": [], "Gatos": [], "Exóticos": []}
        if os.path.exists(self.archivo_razas_custom):
            with open(self.archivo_razas_custom, "r", encoding="utf-8") as f:
                for linea in f:
                    linea = linea.strip()
                    if linea and "," in linea:
                        parts = linea.split(",", 2)
                        if len(parts) == 3:
                            cat, nombre, ruta = parts
                            if cat in estructura:
                                estructura[cat].append({"nombre": nombre, "ruta": ruta})
        return estructura

    def guardar_razas_en_archivo(self):
        with open(self.archivo_razas_custom, "w", encoding="utf-8") as f:
            for cat, lista in self.razas_personalizadas.items():
                for item in lista:
                    f.write(f"{cat},{item['nombre']},{item['ruta']}\n")

    def limpiar_pantalla(self):
        for widget in self.contenedor_vistas.winfo_children():
            widget.destroy()

    def añadir_efecto_hover(self, boton, color_hover, color_original):
        boton.bind("<Enter>", lambda e: boton.config(bg=color_hover))
        boton.bind("<Leave>", lambda e: boton.config(bg=color_original))

    def mostrar_menu_principal(self):
        self.limpiar_pantalla()
        self.configure(bg="#0F172A")

        lbl_titulo = tk.Label(self.contenedor_vistas, text="⚡ SUPERPETS VETERINARIA ⚡",
                               font=self.fuente_titulo, fg="#F59E0B", bg="#0F172A")
        lbl_titulo.pack(pady=20)
        
        try:
            imagen_original = Image.open("logo.png")
            imagen_rediseño = imagen_original.resize((130, 130), Image.Resampling.LANCZOS)
            self.foto_logo = ImageTk.PhotoImage(imagen_rediseño)
            lbl_logo = tk.Label(self.contenedor_vistas, image=self.foto_logo, bg="#0F172A")
            lbl_logo.pack(pady=5)
        except Exception:
            lbl_logo_error = tk.Label(self.contenedor_vistas, text="[ Logo SuperPets ]", fg="#F59E0B", bg="#0F172A", font=self.fuente_boton)
            lbl_logo_error.pack(pady=5)

        lbl_subtitulo = tk.Label(self.contenedor_vistas, text="Atención médica con el poder de los héroes",
                                font=self.fuente_sub, fg="#94A3B8", bg="#0F172A")
        lbl_subtitulo.pack(pady=5)

        frame_menu = tk.Frame(self.contenedor_vistas, bg="#0F172A")
        frame_menu.pack(pady=15)

        btn_mascotas = tk.Button(frame_menu, text="🐾 Registro de Mascotas", width=35, height=1,
                                 bg="#EF4444", fg="white", font=self.fuente_boton,
                                 relief="flat", cursor="hand2", command=self.abrir_ventana_mascotas)
        btn_mascotas.pack(pady=6)
        self.añadir_efecto_hover(btn_mascotas, "#DC2626", "#EF4444")

        btn_vets = tk.Button(frame_menu, text="👨‍⚕️ Gestión de Veterinarios", width=35, height=1,
                             bg="#3B82F6", fg="white", font=self.fuente_boton,
                             relief="flat", cursor="hand2", command=self.abrir_ventana_vets)
        btn_vets.pack(pady=6)
        self.añadir_efecto_hover(btn_vets, "#2563EB", "#3B82F6")

        btn_citas = tk.Button(frame_menu, text="📅 Agenda de Citas & Historial", width=35, height=1,
                              bg="#10B981", fg="white", font=self.fuente_boton,
                              relief="flat", cursor="hand2", command=self.abrir_ventana_citas)
        btn_citas.pack(pady=6)
        self.añadir_efecto_hover(btn_citas, "#059669", "#10B981")

        btn_aseo = tk.Button(frame_menu, text="✂️ Registro de Aseo y Estética", width=35, height=1,
                             bg="#8B5CF6", fg="white", font=self.fuente_boton,
                             relief="flat", cursor="hand2", command=self.abrir_ventana_aseo)
        btn_aseo.pack(pady=6)
        self.añadir_efecto_hover(btn_aseo, "#7C3AED", "#8B5CF6")

        btn_tienda = tk.Button(frame_menu, text="🛒 Mini Tienda & Accesorios", width=35, height=1,
                              bg="#EC4899", fg="white", font=self.fuente_boton,
                              relief="flat", cursor="hand2", command=self.abrir_ventana_tienda)
        btn_tienda.pack(pady=6)
        self.añadir_efecto_hover(btn_tienda, "#DB2777", "#EC4899")


    # --- SECCIÓN: REGISTRO DE MASCOTAS ---
    def abrir_ventana_mascotas(self):
        self.limpiar_pantalla()
        
        vista = tk.Frame(self.contenedor_vistas, bg="#1E293B")
        vista.pack(fill="both", expand=True)

        self.raza_seleccionada = "Pastor Alemán"
        self.ruta_foto_mascota = "pastor.png"

        tk.Label(vista, text="🤖 MENÚ DE SELECCIÓN DE PERSONAJE (GUARDADO ILIMITADO) 🤖", fg="#F59E0B", bg="#1E293B", font=("Segoe UI", 14, "bold")).pack(pady=10)
       
        frame_superior = tk.Frame(vista, bg="#1E293B")
        frame_superior.pack(pady=5, fill="x", padx=20)

        frame_datos = tk.Frame(frame_superior, bg="#1E293B")
        frame_datos.pack(side="left", padx=10)
       
        tk.Label(frame_datos, text="Nombre de la Mascota:", fg="white", bg="#1E293B", font=self.fuente_texto).grid(row=0, column=0, padx=5, pady=5, sticky="w")
        entry_nom = tk.Entry(frame_datos, font=self.fuente_texto, width=25)
        entry_nom.grid(row=0, column=1, padx=5, pady=5)

        lbl_status_raza = tk.Label(frame_datos, text="Seleccionado: Pastor Alemán", fg="#10B981", bg="#1E293B", font=("Segoe UI", 12, "bold"))
        lbl_status_raza.grid(row=1, column=0, columnspan=2, pady=5, sticky="w")

        frame_preview = tk.LabelFrame(frame_superior, text="Avatar Activo", fg="#94A3B8", bg="#1E293B", width=110, height=110)
        frame_preview.pack(side="right", padx=20)
        frame_preview.pack_propagate(False)
        lbl_avatar_live = tk.Label(frame_preview, text="Sin Foto", bg="#1E293B", fg="white")
        lbl_avatar_live.pack(fill="both", expand=True)

        # Pestañas de categorías
        estilo_tabs = ttk.Style()
        estilo_tabs.configure("TNotebook", background="#1E293B", borderwidth=0)
        estilo_tabs.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"), padding=[15, 4])
       
        notebook = ttk.Notebook(vista)
        notebook.pack(pady=5, fill="both", expand=True, padx=20)

        self.diccionario_pestañas = {}
        self.pos_grid = {"Perros": {"fila": 0, "columna": 0}, 
                         "Gatos": {"fila": 0, "columna": 0}, 
                         "Exóticos": {"fila": 0, "columna": 0}}

        iconos = {"Perros": "🐾 Perros", "Gatos": "🐱 Gatos", "Exóticos": "🐾 Exóticos"}

        for cat in ["Perros", "Gatos", "Exóticos"]:
            tab_base = tk.Frame(notebook, bg="#334155")
            notebook.add(tab_base, text=f" {iconos[cat]} ")
            
            canvas = tk.Canvas(tab_base, bg="#334155", highlightthickness=0, height=220)
            scrollbar = ttk.Scrollbar(tab_base, orient="vertical", command=canvas.yview)
            scrollable_frame = tk.Frame(canvas, bg="#334155")

            scrollable_frame.bind("<Configure>", lambda e, c=canvas: c.configure(scrollregion=c.bbox("all")))
            canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
            canvas.configure(yscrollcommand=scrollbar.set)

            canvas.pack(side="left", fill="both", expand=True)
            scrollbar.pack(side="right", fill="y")

            self.diccionario_pestañas[cat] = scrollable_frame

        self.fotos_cache = []
        self.preview_cache = None  

        def actualizar_preview_avatar(origen_tipo, ruta_o_data):
            try:
                if origen_tipo == "url":
                    headers = {'User-Agent': 'Mozilla/5.0'}
                    req = urllib.request.Request(ruta_o_data, headers=headers)
                    with urllib.request.urlopen(req, timeout=5) as resp:
                        bytes_img = resp.read()
                    img = Image.open(io.BytesIO(bytes_img))
                else:
                    img = Image.open(ruta_o_data)
                
                img_res = img.resize((100, 100), Image.Resampling.LANCZOS)
                self.preview_cache = ImageTk.PhotoImage(img_res)
                lbl_avatar_live.config(image=self.preview_cache, text="")
            except Exception:
                lbl_avatar_live.config(image="", text="[ Sin Avatar ]")

        def seleccionar_avatar(raza, archivo):
            self.raza_seleccionada = raza
            self.ruta_foto_mascota = archivo
            lbl_status_raza.config(text=f"Seleccionado: {raza}")
            if archivo.startswith("http://") or archivo.startswith("https://"):
                actualizar_preview_avatar("url", archivo)
            else:
                actualizar_preview_avatar("local", archivo)

        # FUNCIÓN DE ARMADO: Grid dinámico e independiente
        def armar_tarjeta_dinamica(contenedor, nombre, ruta_o_link, cat, es_personalizada=False):
            card = tk.Frame(contenedor, bg="#475569", bd=1, relief="ridge")
            card.grid(row=self.pos_grid[cat]["fila"], column=self.pos_grid[cat]["columna"], padx=8, pady=5)

            try:
                if ruta_o_link.startswith("http://") or ruta_o_link.startswith("https://"):
                    headers = {'User-Agent': 'Mozilla/5.0'}
                    req = urllib.request.Request(ruta_o_link, headers=headers)
                    with urllib.request.urlopen(req, timeout=5) as resp:
                        bytes_img = resp.read()
                    img = Image.open(io.BytesIO(bytes_img)).resize((75, 75), Image.Resampling.LANCZOS)
                else:
                    img = Image.open(ruta_o_link).resize((75, 75), Image.Resampling.LANCZOS)
                
                foto = ImageTk.PhotoImage(img)
                self.fotos_cache.append(foto)
                btn = tk.Button(card, image=foto, bg="#475569", relief="flat", cursor="hand2", command=lambda: seleccionar_avatar(nombre, ruta_o_link))
                btn.pack(padx=3, pady=3)
            except Exception:
                btn = tk.Button(card, text=nombre.split()[0], font=("Segoe UI", 8, "bold"), bg="#1E293B", fg="#FFD700", width=9, height=4, cursor="hand2", command=lambda: seleccionar_avatar(nombre, ruta_o_link))
                btn.pack(padx=3, pady=3)

            frame_controles = tk.Frame(card, bg="#475569")
            frame_controles.pack(fill="x", padx=4, pady=2)

            lbl_n = tk.Label(frame_controles, text=nombre, bg="#475569", fg="white", font=("Segoe UI", 8, "bold"), anchor="w", wraplength=55)
            lbl_n.pack(side="left", fill="x", expand=True)

            # LÓGICA DE BORRADO PERSISTENTE
            def borrar_tarjeta():
                if messagebox.askyesno("Eliminar", f"¿Eliminar la raza {nombre} del catálogo?"):
                    if es_personalizada:
                        self.razas_personalizadas[cat] = [t for t in self.razas_personalizadas[cat] if t["nombre"] != nombre]
                        self.guardar_razas_en_archivo()  
                    card.destroy()

            btn_del = tk.Button(frame_controles, text="🗑", bg="#EF4444", fg="white", font=("Segoe UI", 7, "bold"), relief="flat", bd=0, padx=4, cursor="hand2", command=borrar_tarjeta)
            btn_del.pack(side="right", padx=2)

            # Avanzar coordenadas del Grid
            self.pos_grid[cat]["columna"] += 1
            if self.pos_grid[cat]["columna"] > 4:
                self.pos_grid[cat]["columna"] = 0
                self.pos_grid[cat]["fila"] += 1

        # DIBUJAR: 1. Primero las de fábrica
        for categoria in ["Perros", "Gatos", "Exóticos"]:
            for t in self.razas_defecto[categoria]:
                armar_tarjeta_dinamica(self.diccionario_pestañas[categoria], t["nombre"], t["ruta"], categoria, es_personalizada=False)

        # DIBUJAR: 2. Después tus imágenes cargadas desde el archivo de texto
        for categoria in ["Perros", "Gatos", "Exóticos"]:
            for t in self.razas_personalizadas[categoria]:
                armar_tarjeta_dinamica(self.diccionario_pestañas[categoria], t["nombre"], t["ruta"], categoria, es_personalizada=True)


        # --- PANEL EXTERNO CONFIGURABLE ---
        frame_custom = tk.LabelFrame(vista, text="¿Deseas usar una Imagen Externa o Raza Personalizada?", fg="#94A3B8", bg="#1E293B", padx=10, pady=5)
        frame_custom.pack(pady=5, fill="x", padx=20)

        tk.Label(frame_custom, text="Raza:", fg="white", bg="#1E293B").grid(row=0, column=0, sticky="w")
        entry_custom_raza = tk.Entry(frame_custom, font=self.fuente_texto, width=20)
        entry_custom_raza.grid(row=0, column=1, padx=5, sticky="w")

        tk.Label(frame_custom, text="Categoría Pestaña:", fg="white", bg="#1E293B").grid(row=0, column=2, padx=5, sticky="w")
        cb_categoria_destino = ttk.Combobox(frame_custom, values=["Perros", "Gatos", "Exóticos"], state="readonly", width=12)
        cb_categoria_destino.grid(row=0, column=3, padx=5, sticky="w")
        cb_categoria_destino.current(1) 

        def examinar_foto_propia():
            ruta = filedialog.askopenfilename(title="Selecciona una imagen", filetypes=[("Imágenes", "*.png *.jpg *.jpeg")])
            if not ruta:
                return
            nombre = entry_custom_raza.get().strip()
            categoria = cb_categoria_destino.get()
            if nombre == "":
                nombre = os.path.basename(ruta).split('.')[0]

            self.razas_personalizadas[categoria].append({"nombre": nombre, "ruta": ruta})
            self.guardar_razas_en_archivo()
            
            armar_tarjeta_dinamica(self.diccionario_pestañas[categoria], nombre, ruta, categoria, es_personalizada=True)
            seleccionar_avatar(nombre, ruta)
            entry_custom_raza.delete(0, tk.END)

        btn_buscar_foto = tk.Button(frame_custom, text="📁 Cargar Archivo Local y Añadir", bg="#475569", fg="white", font=("Segoe UI", 9), relief="flat", command=examinar_foto_propia)
        btn_buscar_foto.grid(row=0, column=4, padx=5, sticky="w")

        tk.Label(frame_custom, text="Dirección URL Imagen:", fg="#F59E0B", bg="#1E293B").grid(row=1, column=0, sticky="w", pady=5)
        entry_url_foto = tk.Entry(frame_custom, font=self.fuente_texto, width=40)
        entry_url_foto.grid(row=1, column=1, columnspan=2, padx=5, sticky="w")

        def probar_y_agregar_url():
            link = entry_url_foto.get().strip()
            nombre = entry_custom_raza.get().strip()
            categoria = cb_categoria_destino.get()

            if not link:
                messagebox.showwarning("Vacío", "Por favor ingresa una URL primero.")
                return
            if not nombre:
                nombre = f"Url Extra {len(self.razas_personalizadas[categoria]) + 1}"

            self.razas_personalizadas[categoria].append({"nombre": nombre, "ruta": link})
            self.guardar_razas_en_archivo()
            
            armar_tarjeta_dinamica(self.diccionario_pestañas[categoria], nombre, link, categoria, es_personalizada=True)
            seleccionar_avatar(nombre, link)
            entry_custom_raza.delete(0, tk.END)
            entry_url_foto.delete(0, tk.END)

        btn_probar_url = tk.Button(frame_custom, text="🌐 Cargar URL y Añadir", bg="#10B981", fg="white", font=("Segoe UI", 9, "bold"), relief="flat", command=probar_y_agregar_url)
        btn_probar_url.grid(row=1, column=3, columnspan=2, padx=5, sticky="w")

        def finalizar_registro():
            nombre = entry_nom.get().strip()
            if nombre:
                nueva_m = Mascota(nombre, self.raza_seleccionada, 2, "Particular", self.ruta_foto_mascota)
                sistema_clinica.registrar_mascota(nueva_m)
                messagebox.showinfo("¡Registro Exitoso!", f"La mascota {nombre} se guardó correctamente.")
                self.mostrar_menu_principal()
            else:
                messagebox.showwarning("Atención", "Por favor escribe el nombre de la mascota.")

        frame_botones_fin = tk.Frame(vista, bg="#1E293B")
        frame_botones_fin.pack(pady=10)

        btn_guardar_todo = tk.Button(frame_botones_fin, text="🔥 Confirmar e Inscribir", bg="#EF4444", fg="white", font=self.fuente_boton, relief="flat", command=finalizar_registro)
        btn_guardar_todo.grid(row=0, column=0, padx=10)

        btn_volver = tk.Button(frame_botones_fin, text="↩ Volver al Menú Principal", bg="#475569", fg="white", font=self.fuente_boton, relief="flat", command=self.mostrar_menu_principal)
        btn_volver.grid(row=0, column=1, padx=10)

        actualizar_preview_avatar("local", self.ruta_foto_mascota)

    # --- SECCIÓN: GESTIÓN DE VETERINARIOS ---
    def abrir_ventana_vets(self):
        self.limpiar_pantalla()
        vista = tk.Frame(self.contenedor_vistas, bg="#1E293B")
        vista.pack(fill="both", expand=True)
       
        tk.Label(vista, text="👨‍⚕️ REGISTRO DE NUEVO VETERINARIO", fg="#3B82F6", bg="#1E293B", font=("Segoe UI", 16, "bold")).pack(pady=25)

        tk.Label(vista, text="Nombre del Veterinario:", fg="#E2E8F0", bg="#1E293B", font=self.fuente_texto).pack(pady=8)
        entry_nom = tk.Entry(vista, font=self.fuente_texto, width=30, justify="center")
        entry_nom.pack()
       
        tk.Label(vista, text="Clave / ID de Héroe:", fg="#E2E8F0", bg="#1E293B", font=self.fuente_texto).pack(pady=8)
        entry_id = tk.Entry(vista, font=self.fuente_texto, width=30, justify="center")
        entry_id.pack()

        def guardar_vet():
            if entry_nom.get() and entry_id.get():
                nuevo_vet = Veterinario(entry_nom.get(), "555-4321", "General", entry_id.get())
                sistema_clinica.registrar_veterinario(nuevo_vet)
                messagebox.showinfo("¡Éxito!", f"Veterinario {entry_id.get()} guardado.")
                self.mostrar_menu_principal()
            else:
                messagebox.showwarning("Atención", "Completa todos los campos.")

        btn_g = tk.Button(vista, text="Registrar Veterinario", bg="#3B82F6", fg="white", font=self.fuente_boton, relief="flat", command=guardar_vet)
        btn_g.pack(pady=25)

        btn_volver = tk.Button(vista, text="↩ Volver al Menú Principal", bg="#475569", fg="white", font=self.fuente_boton, relief="flat", command=self.mostrar_menu_principal)
        btn_volver.pack(pady=5)

    # --- SECCIÓN: GESTOR DE CITAS Y HISTORIAL ---
    def abrir_ventana_citas(self):
        self.limpiar_pantalla()
        vista = tk.Frame(self.contenedor_vistas, bg="#1E293B")
        vista.pack(fill="both", expand=True)
       
        tk.Label(vista, text="📅 Citas Médicas Activas", fg="#F59E0B", bg="#1E293B", font=("Segoe UI", 16, "bold")).pack(pady=15)
       
        frame_form = tk.Frame(vista, bg="#1E293B")
        frame_form.pack(pady=5)
       
        nombres_mascotas = [m.nombre for m in sistema_clinica.lista_mascotas] if sistema_clinica.lista_mascotas else ["Krypto (Ejemplo)"]
        nombres_vets = [v.ID_heroe for v in sistema_clinica.lista_veterinarios] if sistema_clinica.lista_veterinarios else ["Vet-Batman (Ejemplo)"]
       
        tk.Label(frame_form, text="Mascota:", fg="white", bg="#1E293B", font=self.fuente_texto).grid(row=0, column=0, padx=5, pady=5)
        cb_mascota = ttk.Combobox(frame_form, values=nombres_mascotas, state="readonly", width=18)
        cb_mascota.grid(row=0, column=1, padx=5, pady=5)
        cb_mascota.current(0)
       
        tk.Label(frame_form, text="Veterinario:", fg="white", bg="#1E293B", font=self.fuente_texto).grid(row=0, column=2, padx=5, pady=5)
        cb_vet = ttk.Combobox(frame_form, values=nombres_vets, state="readonly", width=18)
        cb_vet.grid(row=0, column=3, padx=5, pady=5)
        cb_vet.current(0)
       
        tk.Label(frame_form, text="Diagnóstico:", fg="white", bg="#1E293B", font=self.fuente_texto).grid(row=1, column=0, padx=5, pady=5)
        entry_diag = tk.Entry(frame_form, width=20, font=self.fuente_texto)
        entry_diag.grid(row=1, column=1, padx=5, pady=5)
       
        tk.Label(frame_form, text="Tratamiento:", fg="white", bg="#1E293B", font=self.fuente_texto).grid(row=1, column=2, padx=5, pady=5)
        entry_trat = tk.Entry(frame_form, width=20, font=self.fuente_texto)
        entry_trat.grid(row=1, column=3, padx=5, pady=5)

        tk.Label(frame_form, text="Tipo de Servicio:", fg="#FFD700", bg="#1E293B", font=self.fuente_texto).grid(row=2, column=0, columnspan=2, padx=5, pady=8, sticky="e")
        cb_tipo_servicio = ttk.Combobox(frame_form, values=["Solo Diagnóstico", "Servicio de Baño"], state="readonly", width=22)
        cb_tipo_servicio.grid(row=2, column=2, columnspan=2, padx=5, pady=8, sticky="w")
        cb_tipo_servicio.current(0)

        frame_tabla = tk.Frame(vista)
        frame_tabla.pack(pady=10, fill="both", expand=True, padx=20)
       
        columnas = ("ID", "Mascota", "Veterinario", "Diagnóstico", "Servicio", "Estado")
        tabla = ttk.Treeview(frame_tabla, columns=columnas, show="headings", height=8)
        tabla.pack(side="left", fill="both", expand=True)
       
        scroller = ttk.Scrollbar(frame_tabla, orient="vertical", command=tabla.yview)
        scroller.pack(side="right", fill="y")
        tabla.configure(yscrollcommand=scroller.set)
       
        for col in columnas:
            tabla.heading(col, text=col)
        tabla.column("ID", width=40, anchor="center")
        tabla.column("Mascota", width=100)
        tabla.column("Veterinario", width=100)
        tabla.column("Diagnóstico", width=180)
        tabla.column("Servicio", width=130, anchor="center")
        tabla.column("Estado", width=100, anchor="center")

        def actualizar_tabla():
            for item in tabla.get_children():
                tabla.delete(item)
            sistema_clinica.lista_citas = [] 
            if os.path.exists(sistema_clinica.archivo_excel):
                with open(sistema_clinica.archivo_excel, mode='r', encoding='utf-8') as f:
                    reader = csv.reader(f)
                    next(reader, None) 
                    for row in reader:
                        if row and row[0] == "CITA":
                            m_obj = Mascota(row[1], "Desconocida", 2, "Particular")
                            v_obj = Veterinario("Médico", "1", "G", row[2])
                            c_obj = Cita("30/05/2026", "18:00", m_obj, v_obj, row[3], row[4], row[5], row[6])
                            sistema_clinica.lista_citas.append(c_obj)

            if not sistema_clinica.lista_citas:
                m_back = Mascota("Krypto", "Perro", 2, "Clark")
                v_back = Veterinario("Dr. Can", "1", "G", "Vet-Batman")
                c_back = Cita("30/05", "12", m_back, v_back, "Revisión de Capa", "Ninguno", "Solo Diagnóstico", "Pendiente")
                sistema_clinica.lista_citas.append(c_back)
               
            for i, cita in enumerate(sistema_clinica.lista_citas):
                tabla.insert("", tk.END, iid=str(i), values=(str(i), str(cita.mascota.nombre), str(cita.veterinario.ID_heroe), str(cita.historial.diagnostico), str(cita.historial.tipo_servicio), str(cita.estado)))

        def agregar_cita_nueva():
            d = entry_diag.get()
            t = entry_trat.get()
            s = cb_tipo_servicio.get()
            if d and t:
                m_obj = sistema_clinica.lista_mascotas[cb_mascota.current()] if sistema_clinica.lista_mascotas else Mascota("Krypto", "Perro", 2, "Clark")
                v_obj = sistema_clinica.lista_veterinarios[cb_vet.current()] if sistema_clinica.lista_veterinarios else Veterinario("Dr. Can", "1", "G", "Vet-Batman")
               
                nueva = Cita("30/05/2026", "18:00", m_obj, v_obj, d, t, s)
                sistema_clinica.agendar_cita(nueva)
                entry_diag.delete(0, tk.END)
                entry_trat.delete(0, tk.END)
                actualizar_tabla()
                messagebox.showinfo("Éxito", f"Cita para [{s}] registrada.")
            else:
                messagebox.showwarning("Atención", "Ecribe el diagnóstico y tratamiento.")

        btn_agregar = tk.Button(vista, text="💥 Agendar Cita", bg="#10B981", fg="white", font=self.fuente_texto, relief="flat", command=agregar_cita_nueva)
        btn_agregar.pack(pady=5)

        frame_acciones = tk.Frame(vista, bg="#1E293B")
        frame_acciones.pack(pady=10)

        def marcar_realizada():
            seleccion = tabla.selection()
            if seleccion:
                indice = int(seleccion[0])
                sistema_clinica.lista_citas[indice].estado = "Realizada"
                sistema_clinica.actualizar_todas_las_citas_excel()
                actualizar_tabla()
                messagebox.showinfo("Actualizado", "Estado cambiado a 'Realizada'.")
            else:
                messagebox.showwarning("Atención", "Selecciona una cita primero.")

        def eliminar_cita():
            seleccion = tabla.selection()
            if seleccion:
                indice = int(seleccion[0])
                del sistema_clinica.lista_citas[indice]
                sistema_clinica.actualizar_todas_las_citas_excel()
                actualizar_tabla()
                messagebox.showinfo("Eliminado", "La cita ha sido eliminada.")
            else:
                messagebox.showwarning("Atención", "Selecciona una cita primero.")

        btn_ok = tk.Button(frame_acciones, text="✓ Realizada", bg="#F59E0B", fg="black", font=self.fuente_texto, width=15, relief="flat", command=marcar_realizada)
        btn_ok.grid(row=0, column=0, padx=5)

        btn_del = tk.Button(frame_acciones, text="✗ Eliminar", bg="#EF4444", fg="white", font=self.fuente_texto, width=15, relief="flat", command=eliminar_cita)
        btn_del.grid(row=0, column=1, padx=5)

        btn_volver = tk.Button(frame_acciones, text="↩ Volver al Menú", bg="#475569", fg="white", font=self.fuente_texto, width=15, relief="flat", command=self.mostrar_menu_principal)
        btn_volver.grid(row=0, column=2, padx=5)

        actualizar_tabla()

    # --- SECCIÓN: REGISTRO DE ASEO ---
    def abrir_ventana_aseo(self):
        self.limpiar_pantalla()
        vista = tk.Frame(self.contenedor_vistas, bg="#1E293B")
        vista.pack(fill="both", expand=True)

        tk.Label(vista, text="✂️ SERVICIO DE ASEO Y ESTÉTICA", fg="#8B5CF6", bg="#1E293B", font=("Segoe UI", 16, "bold")).pack(pady=25)

        nombres_mascotas = [m.nombre for m in sistema_clinica.lista_mascotas] if sistema_clinica.lista_mascotas else ["Krypto (Ejemplo)"]

        tk.Label(vista, text="Selecciona la Mascota:", fg="white", bg="#1E293B", font=self.fuente_texto).pack(pady=5)
        cb_m_aseo = ttk.Combobox(vista, values=nombres_mascotas, state="readonly", width=25)
        cb_m_aseo.pack(pady=5)
        cb_m_aseo.current(0)

        tk.Label(vista, text="Tipo de Baño:", fg="white", bg="#1E293B", font=self.fuente_texto).pack(pady=5)
        cb_tipo_baño = ttk.Combobox(vista, values=["Baño Normal Héroe", "Baño Anti-Pulgas Mutantes", "Spa Relajante Premium"], state="readonly", width=25)
        cb_tipo_baño.pack(pady=5)
        cb_tipo_baño.current(0)

        tk.Label(vista, text="¿Incluye Corte de Pelo/Garras?:", fg="white", bg="#1E293B", font=self.fuente_texto).pack(pady=5)
        cb_corte = ttk.Combobox(vista, values=["Sí, Estilo Melena", "No, solo cepillado"], state="readonly", width=25)
        cb_corte.pack(pady=5)
        cb_corte.current(0)

        def registrar_aseo_excel():
            mascota_sel = cb_m_aseo.get()
            baño_sel = cb_tipo_baño.get()
            corte_sel = cb_corte.get()
            sistema_clinica.guardar_en_excel("ASEO", [mascota_sel, baño_sel, corte_sel, "Costo: $250", "Completado"])
            messagebox.showinfo("¡Servicio Exitoso!", f"El servicio de Aseo para {mascota_sel} se guardó.")
            self.mostrar_menu_principal()

        btn_guardar_aseo = tk.Button(vista, text="Completar y Registrar Aseo", bg="#8B5CF6", fg="white", font=self.fuente_boton, relief="flat", command=registrar_aseo_excel)
        btn_guardar_aseo.pack(pady=20)

        btn_volver = tk.Button(vista, text="↩ Volver al Menú Principal", bg="#475569", fg="white", font=self.fuente_boton, relief="flat", command=self.mostrar_menu_principal)
        btn_volver.pack(pady=5)

    # --- SECCIÓN: MINI TIENDA ---
    def abrir_ventana_tienda(self):
        self.limpiar_pantalla()
        vista = tk.Frame(self.contenedor_vistas, bg="#1E293B")
        vista.pack(fill="both", expand=True)

        tk.Label(vista, text="🛒 TIENDA DE PRODUCTOS Y ACCESORIOS", fg="#EC4899", bg="#1E293B", font=("Segoe UI", 16, "bold")).pack(pady=25)

        frame_combos = tk.Frame(vista, bg="#1E293B")
        frame_combos.pack(pady=5)

        tk.Label(frame_combos, text="💊 Productos Médicos y Alimentos:", fg="white", bg="#1E293B", font=self.fuente_texto).grid(row=0, column=0, padx=10, pady=10, sticky="w")
        cb_prod_med = ttk.Combobox(frame_combos, values=[
            "Ninguno ($0)", "Croquetas Super-Nutrición ($450)", "Shampoo Brillo Galáctico ($160)", "Snacks Médicos Fortificados ($95)", "Vitaminas Fuerza Héroe ($210)"
        ], state="readonly", width=28)
        cb_prod_med.grid(row=0, column=1, padx=10, pady=10)
        cb_prod_med.current(1)

        tk.Label(frame_combos, text="🛡️ Accesorios y Equipo Geek:", fg="white", bg="#1E293B", font=self.fuente_texto).grid(row=1, column=0, padx=10, pady=10, sticky="w")
        cb_accesorio = ttk.Combobox(frame_combos, values=[
            "Ninguno ($0)", "Capa de Superhéroe Ajustable ($280)", "Juguete Pollo de Hule Chillón ($120)", "Placa de Identificación Grabada ($85)", "Correa Retráctil de Titanio ($310)"
        ], state="readonly", width=28)
        cb_accesorio.grid(row=1, column=1, padx=10, pady=10)
        cb_accesorio.current(1)

        tk.Label(vista, text="Nombre del Comprador (Dueño/Mascota):", fg="white", bg="#1E293B", font=self.fuente_texto).pack(pady=8)
        entry_cliente = tk.Entry(vista, font=self.fuente_texto, width=25, justify="center")
        entry_cliente.pack(pady=2)
        entry_cliente.insert(0, "Particular")

        def registrar_compra_excel():
            pm = cb_prod_med.get()
            acc = cb_accesorio.get()
            cliente = entry_cliente.get() if entry_cliente.get() else "Anónimo"
            
            if pm == "Ninguno ($0)" and acc == "Ninguno ($0)":
                messagebox.showwarning("Atención", "Selecciona por lo menos un artículo.")
                return

            sistema_clinica.guardar_en_excel("TIENDA", [cliente, f"Prod: {pm}", f"Acc: {acc}", "Compra Combinada", "Aprobado"])
            messagebox.showinfo("¡Compra Registrada!", f"¡Venta procesada para {cliente}!")
            self.mostrar_menu_principal()

        btn_comprar = tk.Button(vista, text="Finalizar Compra y Guardar", bg="#EC4899", fg="white", font=self.fuente_boton, relief="flat", command=registrar_compra_excel)
        btn_comprar.pack(pady=20)

        btn_volver = tk.Button(vista, text="↩ Volver al Menú Principal", bg="#475569", fg="white", font=self.fuente_boton, relief="flat", command=self.mostrar_menu_principal)
        btn_volver.pack(pady=5)


# ==========================================
# 4. EJECUCIÓN DEL SISTEMA
# ==========================================
if __name__ == "__main__":
    app_login = VentanaLogin()
    app_login.mainloop()