import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
from datetime import datetime
import hashlib
import logging
import os
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False


class InventarioDB:
    def __init__(self, db_name='inventario.db'):
        self.db_name = db_name
        self.init_db()
    
    def get_connection(self):
        return sqlite3.connect(self.db_name)
    
    def init_db(self):
        conn = self.get_connection()
        cursor = conn.cursor()
        
        # Verificar si la tabla antigua existe
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='inventario'")
        tabla_existe = cursor.fetchone()
        
        if tabla_existe:
            # Verificar si necesita migración (si tiene el campo 'id' como TEXT)
            cursor.execute("PRAGMA table_info(inventario)")
            columnas = cursor.fetchall()
            nombres_columnas = [col[1] for col in columnas]
            necesita_migracion = any(col[1] == 'id' and col[2].upper() == 'TEXT' for col in columnas)
            
            if necesita_migracion:
                # Crear tabla temporal con nueva estructura
                cursor.execute('''
                    CREATE TABLE inventario_nueva (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        numero_serie TEXT UNIQUE NOT NULL,
                        hardware TEXT,
                        marca TEXT,
                        modelo TEXT,
                        capacidad_disco TEXT,
                        microprocesador TEXT,
                        memoria TEXT,
                        sucursal TEXT,
                        sector TEXT,
                        piso TEXT,
                        usuario TEXT,
                        antiguedad_equipo TEXT,
                        observacion TEXT,
                        fecha_registro TEXT
                    )
                ''')
                
                # Migrar datos existentes (sin el ID, que será autoincremental)
                cursor.execute('''
                    INSERT INTO inventario_nueva 
                    (numero_serie, hardware, marca, modelo, capacidad_disco, microprocesador, 
                     memoria, sucursal, sector, piso, usuario, antiguedad_equipo, observacion, fecha_registro)
                    SELECT 
                        COALESCE(serial_number, ''),
                        COALESCE(tipo, ''),
                        COALESCE(marca, ''),
                        COALESCE(modelo, ''),
                        '',
                        '',
                        '',
                        COALESCE(ubicacion, ''),
                        '',
                        '',
                        COALESCE(nombre, ''),
                        COALESCE(fecha_adquisicion, ''),
                        '',
                        COALESCE(fecha_registro, datetime('now'))
                    FROM inventario
                ''')
                
                # Eliminar tabla antigua y renombrar la nueva
                cursor.execute('DROP TABLE inventario')
                cursor.execute('ALTER TABLE inventario_nueva RENAME TO inventario')
            else:
                # La tabla ya tiene la estructura nueva, verificar si tiene el campo observacion
                if 'observacion' not in nombres_columnas:
                    # Agregar el campo observacion si no existe
                    cursor.execute('ALTER TABLE inventario ADD COLUMN observacion TEXT')
                
                # Asegurar que la tabla existe con todos los campos
                cursor.execute('''
                    CREATE TABLE IF NOT EXISTS inventario (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        numero_serie TEXT UNIQUE NOT NULL,
                        hardware TEXT,
                        marca TEXT,
                        modelo TEXT,
                        capacidad_disco TEXT,
                        microprocesador TEXT,
                        memoria TEXT,
                        sucursal TEXT,
                        sector TEXT,
                        piso TEXT,
                        usuario TEXT,
                        antiguedad_equipo TEXT,
                        observacion TEXT,
                        fecha_registro TEXT
                    )
                ''')
        else:
            # Crear tabla nueva
            cursor.execute('''
                CREATE TABLE inventario (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    numero_serie TEXT UNIQUE NOT NULL,
                    hardware TEXT,
                    marca TEXT,
                    modelo TEXT,
                    capacidad_disco TEXT,
                    microprocesador TEXT,
                    memoria TEXT,
                    sucursal TEXT,
                    sector TEXT,
                    piso TEXT,
                    usuario TEXT,
                    antiguedad_equipo TEXT,
                    observacion TEXT,
                    fecha_registro TEXT
                )
            ''')
        
        # Crear tabla de usuarios
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS usuarios (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre_usuario TEXT UNIQUE NOT NULL,
                contraseña TEXT NOT NULL,
                fecha_creacion TEXT
            )
        ''')
        
        # Crear tabla de logs
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                usuario TEXT NOT NULL,
                accion TEXT NOT NULL,
                detalle TEXT,
                fecha_hora TEXT NOT NULL
            )
        ''')
        
        conn.commit()
        conn.close()
    
    def agregar(self, datos):
        conn = self.get_connection()
        cursor = conn.cursor()
        try:
            cursor.execute('''
                INSERT INTO inventario 
                (numero_serie, hardware, marca, modelo, capacidad_disco, microprocesador, 
                 memoria, sucursal, sector, piso, usuario, antiguedad_equipo, observacion, fecha_registro)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', datos)
            conn.commit()
            return True
        except sqlite3.IntegrityError as e:
            return False
        finally:
            conn.close()
    
    def obtener_todos(self):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT * FROM inventario ORDER BY id DESC')
        resultados = cursor.fetchall()
        conn.close()
        return resultados
    
    def buscar_por_id(self, id):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT * FROM inventario WHERE id = ?', (id,))
        resultado = cursor.fetchone()
        conn.close()
        return resultado
    
    def actualizar(self, datos):
        conn = self.get_connection()
        cursor = conn.cursor()
        try:
            cursor.execute('''
                UPDATE inventario 
                SET numero_serie=?, hardware=?, marca=?, modelo=?, capacidad_disco=?, 
                    microprocesador=?, memoria=?, sucursal=?, sector=?, piso=?, 
                    usuario=?, antiguedad_equipo=?, observacion=?
                WHERE id=?
            ''', datos)
            conn.commit()
            return True
        except sqlite3.IntegrityError:
            return False
        finally:
            conn.close()
    
    def eliminar(self, id):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('DELETE FROM inventario WHERE id = ?', (id,))
        conn.commit()
        conn.close()
    
    # Métodos para usuarios
    def crear_usuario(self, nombre_usuario, contraseña):
        conn = self.get_connection()
        cursor = conn.cursor()
        try:
            # Verificar límite de 10 usuarios
            cursor.execute('SELECT COUNT(*) FROM usuarios')
            count = cursor.fetchone()[0]
            if count >= 10:
                conn.close()
                return False, "Se ha alcanzado el límite de 10 usuarios"
            
            # Hash de la contraseña
            contraseña_hash = hashlib.sha256(contraseña.encode()).hexdigest()
            fecha_creacion = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            
            cursor.execute('''
                INSERT INTO usuarios (nombre_usuario, contraseña, fecha_creacion)
                VALUES (?, ?, ?)
            ''', (nombre_usuario, contraseña_hash, fecha_creacion))
            conn.commit()
            conn.close()
            return True, "Usuario creado correctamente"
        except sqlite3.IntegrityError:
            conn.close()
            return False, "El nombre de usuario ya existe"
        except Exception as e:
            conn.close()
            return False, f"Error al crear usuario: {str(e)}"
    
    def verificar_usuario(self, nombre_usuario, contraseña):
        conn = self.get_connection()
        cursor = conn.cursor()
        contraseña_hash = hashlib.sha256(contraseña.encode()).hexdigest()
        cursor.execute('''
            SELECT id, nombre_usuario FROM usuarios 
            WHERE nombre_usuario = ? AND contraseña = ?
        ''', (nombre_usuario, contraseña_hash))
        resultado = cursor.fetchone()
        conn.close()
        return resultado
    
    def verificar_usuario_sin_contraseña(self, nombre_usuario):
        """Verificar si un usuario existe (sin validar contraseña)"""
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('''
            SELECT id, nombre_usuario FROM usuarios 
            WHERE nombre_usuario = ?
        ''', (nombre_usuario,))
        resultado = cursor.fetchone()
        conn.close()
        return resultado
    
    def obtener_usuarios(self):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('SELECT id, nombre_usuario, fecha_creacion FROM usuarios ORDER BY nombre_usuario')
        resultados = cursor.fetchall()
        conn.close()
        return resultados
    
    def eliminar_usuario(self, id):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('DELETE FROM usuarios WHERE id = ?', (id,))
        conn.commit()
        conn.close()
    
    def cambiar_contraseña(self, id, nueva_contraseña):
        conn = self.get_connection()
        cursor = conn.cursor()
        contraseña_hash = hashlib.sha256(nueva_contraseña.encode()).hexdigest()
        cursor.execute('UPDATE usuarios SET contraseña = ? WHERE id = ?', (contraseña_hash, id))
        conn.commit()
        conn.close()
    
    # Métodos para logs
    def registrar_log(self, usuario, accion, detalle=""):
        conn = self.get_connection()
        cursor = conn.cursor()
        fecha_hora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cursor.execute('''
            INSERT INTO logs (usuario, accion, detalle, fecha_hora)
            VALUES (?, ?, ?, ?)
        ''', (usuario, accion, detalle, fecha_hora))
        conn.commit()
        conn.close()
    
    def obtener_logs(self, limite=100):
        conn = self.get_connection()
        cursor = conn.cursor()
        cursor.execute('''
            SELECT usuario, accion, detalle, fecha_hora 
            FROM logs 
            ORDER BY fecha_hora DESC 
            LIMIT ?
        ''', (limite,))
        resultados = cursor.fetchall()
        conn.close()
        return resultados

class LoginWindow:
    def __init__(self, root, db):
        self.root = root
        self.db = db
        self.usuario_actual = None
        self.login_exitoso = False
        
        self.root.title("Login - Sistema de Inventario")
        self.root.geometry("450x220")
        self.root.resizable(False, False)
        
        # Centrar ventana
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth() // 2) - (450 // 2)
        y = (self.root.winfo_screenheight() // 2) - (220 // 2)
        self.root.geometry(f"450x220+{x}+{y}")
        
        self.crear_interfaz()
    
    def crear_interfaz(self):
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Título
        titulo = ttk.Label(main_frame, text="Sistema de Inventario", font=("Arial", 14, "bold"))
        titulo.pack(pady=(0, 15))
        
        # Usuario
        ttk.Label(main_frame, text="Usuario:").pack(anchor=tk.W, pady=(0, 5))
        self.entry_usuario = ttk.Entry(main_frame, width=25)
        self.entry_usuario.pack(pady=(0, 10))
        self.entry_usuario.focus()
        self.entry_usuario.bind("<Return>", lambda e: self.login())
    
    def login(self):
        usuario = self.entry_usuario.get().strip()
        
        if not usuario:
            messagebox.showerror("Error", "Por favor, ingrese un nombre de usuario")
            return
        
        # Simplemente usar el nombre ingresado como usuario actual
        self.usuario_actual = usuario
        self.login_exitoso = True
        self.db.registrar_log(self.usuario_actual, "LOGIN", "Usuario inició sesión")
        self.root.destroy()

class UserManager:
    def __init__(self, root, db):
        self.root = root
        self.db = db
        
        self.root.title("Administración de Usuarios")
        self.root.geometry("600x500")
        self.root.resizable(False, False)
        
        # Centrar ventana
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth() // 2) - (600 // 2)
        y = (self.root.winfo_screenheight() // 2) - (500 // 2)
        self.root.geometry(f"600x500+{x}+{y}")
        
        self.crear_interfaz()
        self.cargar_usuarios()
    
    def crear_interfaz(self):
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Frame de formulario
        form_frame = ttk.LabelFrame(main_frame, text="Nuevo Usuario", padding="10")
        form_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(form_frame, text="Nombre de Usuario:").grid(row=0, column=0, sticky=tk.W, pady=5)
        self.entry_nombre = ttk.Entry(form_frame, width=30)
        self.entry_nombre.grid(row=0, column=1, pady=5, padx=5)
        
        ttk.Label(form_frame, text="Contraseña:").grid(row=1, column=0, sticky=tk.W, pady=5)
        self.entry_contraseña = ttk.Entry(form_frame, width=30, show="*")
        self.entry_contraseña.grid(row=1, column=1, pady=5, padx=5)
        
        btn_form_frame = ttk.Frame(form_frame)
        btn_form_frame.grid(row=2, column=0, columnspan=2, pady=10)
        
        ttk.Button(btn_form_frame, text="Agregar Usuario", command=self.agregar_usuario).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_form_frame, text="Cambiar Contraseña", command=self.cambiar_contraseña).pack(side=tk.LEFT, padx=5)
        
        # Frame de lista
        list_frame = ttk.LabelFrame(main_frame, text="Usuarios Registrados (Máximo 10)", padding="10")
        list_frame.pack(fill=tk.BOTH, expand=True)
        
        # Treeview
        columns = ("ID", "Usuario", "Fecha Creación")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=10)
        
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=150)
        
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.tree.bind("<<TreeviewSelect>>", self.on_seleccion)
        
        # Botones
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(pady=10)
        
        ttk.Button(btn_frame, text="Eliminar Usuario", command=self.eliminar_usuario).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="Cerrar", command=self.root.destroy).pack(side=tk.LEFT, padx=5)
    
    def cargar_usuarios(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        usuarios = self.db.obtener_usuarios()
        for usuario in usuarios:
            self.tree.insert("", tk.END, values=usuario)
    
    def on_seleccion(self, event):
        pass
    
    def agregar_usuario(self):
        nombre = self.entry_nombre.get().strip()
        contraseña = self.entry_contraseña.get()
        
        if not nombre or not contraseña:
            messagebox.showerror("Error", "Por favor, complete todos los campos")
            return
        
        if len(contraseña) < 4:
            messagebox.showerror("Error", "La contraseña debe tener al menos 4 caracteres")
            return
        
        exito, mensaje = self.db.crear_usuario(nombre, contraseña)
        if exito:
            messagebox.showinfo("Éxito", mensaje)
            self.entry_nombre.delete(0, tk.END)
            self.entry_contraseña.delete(0, tk.END)
            self.cargar_usuarios()
        else:
            messagebox.showerror("Error", mensaje)
    
    def cambiar_contraseña(self):
        seleccion = self.tree.selection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Por favor, seleccione un usuario")
            return
        
        item = self.tree.item(seleccion[0])
        id_usuario = item['values'][0]
        nombre_usuario = item['values'][1]
        
        nueva_contraseña = simpledialog.askstring(
            "Cambiar Contraseña",
            f"Nueva contraseña para {nombre_usuario}:",
            show="*"
        )
        
        if nueva_contraseña:
            if len(nueva_contraseña) < 4:
                messagebox.showerror("Error", "La contraseña debe tener al menos 4 caracteres")
                return
            
            self.db.cambiar_contraseña(id_usuario, nueva_contraseña)
            messagebox.showinfo("Éxito", "Contraseña actualizada correctamente")
    
    def eliminar_usuario(self):
        seleccion = self.tree.selection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Por favor, seleccione un usuario")
            return
        
        item = self.tree.item(seleccion[0])
        id_usuario = item['values'][0]
        nombre_usuario = item['values'][1]
        
        respuesta = messagebox.askyesno(
            "Confirmar Eliminación",
            f"¿Está seguro de eliminar el usuario '{nombre_usuario}'?\n\nEsta acción no se puede deshacer."
        )
        
        if respuesta:
            self.db.eliminar_usuario(id_usuario)
            messagebox.showinfo("Éxito", "Usuario eliminado correctamente")
            self.cargar_usuarios()

class InventarioApp:
    def __init__(self, root, usuario_actual):
        self.root = root
        self.usuario_actual = usuario_actual
        self.root.title(f"Sistema de Inventario de Hardware - Usuario: {usuario_actual}")
        self.root.geometry("1200x700")
        
        self.db = InventarioDB()
        self.modo_edicion = False
        self.id_actual = None
        
        # Configurar logging a archivo
        self.configurar_logging()
        
        self.crear_interfaz()
        self.cargar_datos()
    
    def configurar_logging(self):
        """Configurar logging a archivo"""
        log_dir = "logs"
        if not os.path.exists(log_dir):
            os.makedirs(log_dir)
        
        log_file = os.path.join(log_dir, f"inventario_{datetime.now().strftime('%Y%m%d')}.log")
        
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(log_file, encoding='utf-8'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
    
    def crear_interfaz(self):
        # Frame principal
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configurar grid
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(1, weight=1)
        
        # Frame de formulario (izquierda)
        form_frame = ttk.LabelFrame(main_frame, text="Datos del Hardware", padding="10")
        form_frame.grid(row=0, column=0, rowspan=2, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 10))
        
        # Campos del formulario
        campos = [
            ("N° Serie:", "numero_serie"),
            ("Hardware:", "hardware"),
            ("Marca:", "marca"),
            ("Modelo:", "modelo"),
            ("Capacidad Disco:", "capacidad_disco"),
            ("Microprocesador:", "microprocesador"),
            ("Memoria:", "memoria"),
            ("Sucursal:", "sucursal"),
            ("Sector:", "sector"),
            ("Piso:", "piso"),
            ("Usuario:", "usuario"),
            ("Fecha Compra Hardware(Aprox.):", "antiguedad_equipo"),
            ("Observación:", "observacion")
        ]
        
        self.entries = {}
        for i, (label, key) in enumerate(campos):
            ttk.Label(form_frame, text=label).grid(row=i, column=0, sticky=tk.W, pady=5)
            if key == "observacion":
                # Usar Text widget para observación (permite múltiples líneas)
                entry = tk.Text(form_frame, width=30, height=4, wrap=tk.WORD)
                entry.grid(row=i, column=1, sticky=(tk.W, tk.E), pady=5)
            else:
                entry = ttk.Entry(form_frame, width=30)
                entry.grid(row=i, column=1, sticky=(tk.W, tk.E), pady=5)
            self.entries[key] = entry
        
        # Configurar scrollbar para el formulario si es necesario
        form_frame.columnconfigure(1, weight=1)
        
        # Botones del formulario
        btn_frame = ttk.Frame(form_frame)
        btn_frame.grid(row=len(campos), column=0, columnspan=2, pady=10)
        
        self.btn_guardar = ttk.Button(btn_frame, text="Guardar", command=self.guardar)
        self.btn_guardar.pack(side=tk.LEFT, padx=5)
        
        self.btn_editar = ttk.Button(btn_frame, text="Editar", command=self.editar_seleccionado, state=tk.DISABLED)
        self.btn_editar.pack(side=tk.LEFT, padx=5)
        
        self.btn_eliminar = ttk.Button(btn_frame, text="Eliminar", command=self.eliminar_seleccionado, state=tk.DISABLED)
        self.btn_eliminar.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(btn_frame, text="Limpiar", command=self.limpiar_formulario).pack(side=tk.LEFT, padx=5)
        
        # Frame de lista (derecha)
        list_frame = ttk.LabelFrame(main_frame, text="Inventario", padding="10")
        list_frame.grid(row=0, column=1, sticky=(tk.W, tk.E, tk.N, tk.S))
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)
        
        # Treeview para mostrar datos
        columns = ("ID", "N° Serie", "Hardware", "Marca", "Modelo", "Cap. Disco", "Micro", "Memoria", "Sucursal", "Usuario")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=20)
        
        # Configurar anchos de columnas
        anchos = {
            "ID": 50,
            "N° Serie": 100,
            "Hardware": 100,
            "Marca": 80,
            "Modelo": 100,
            "Cap. Disco": 80,
            "Micro": 100,
            "Memoria": 80,
            "Sucursal": 100,
            "Usuario": 100
        }
        
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=anchos.get(col, 120))
        
        # Scrollbar
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        
        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
        
        # Bind para selección y doble clic
        self.tree.bind("<<TreeviewSelect>>", self.on_seleccion)
        self.tree.bind("<Double-1>", lambda e: self.editar_seleccionado())
        
        # Frame de búsqueda
        search_frame = ttk.Frame(main_frame)
        search_frame.grid(row=1, column=1, sticky=(tk.W, tk.E), pady=(10, 0))
        
        ttk.Label(search_frame, text="Buscar:").pack(side=tk.LEFT, padx=5)
        self.search_entry = ttk.Entry(search_frame, width=30)
        self.search_entry.pack(side=tk.LEFT, padx=5)
        self.search_entry.bind("<KeyRelease>", self.buscar)
        
        ttk.Button(search_frame, text="Actualizar", command=self.cargar_datos).pack(side=tk.LEFT, padx=5)
        if OPENPYXL_AVAILABLE:
            ttk.Button(search_frame, text="Exportar a Excel", command=self.exportar_excel).pack(side=tk.LEFT, padx=5)
        ttk.Button(search_frame, text="Exportar a CSV", command=self.exportar_csv).pack(side=tk.LEFT, padx=5)
        ttk.Button(search_frame, text="Ver Logs", command=self.ver_logs).pack(side=tk.LEFT, padx=5)
    
    def limpiar_formulario(self):
        for key, entry in self.entries.items():
            if key == "observacion":
                # Para Text widget, usar delete con índices
                entry.delete("1.0", tk.END)
            else:
                entry.delete(0, tk.END)
        self.modo_edicion = False
        self.id_actual = None
        self.btn_guardar.config(text="Guardar")
        self.btn_editar.config(state=tk.DISABLED)
        self.btn_eliminar.config(state=tk.DISABLED)
        # Limpiar selección del tree
        for item in self.tree.selection():
            self.tree.selection_remove(item)
    
    def obtener_datos_formulario(self):
        datos = {}
        for key, entry in self.entries.items():
            if key == "observacion":
                # Para Text widget, usar get con índices
                datos[key] = entry.get("1.0", tk.END).strip()
            else:
                datos[key] = entry.get().strip()
        return datos
    
    def guardar(self):
        datos = self.obtener_datos_formulario()
        
        # Validación
        if not datos["numero_serie"]:
            messagebox.showerror("Error", "El N° Serie es obligatorio")
            return
        
        # Convertir todos los campos de texto a mayúsculas
        for key in datos:
            if datos[key]:  # Solo convertir si hay valor
                datos[key] = datos[key].upper()
        
        fecha_registro = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        if self.modo_edicion:
            # Actualizar
            if not self.id_actual:
                messagebox.showerror("Error", "No hay un registro seleccionado para editar")
                return
            
            valores = (
                datos["numero_serie"],
                datos["hardware"],
                datos["marca"],
                datos["modelo"],
                datos["capacidad_disco"],
                datos["microprocesador"],
                datos["memoria"],
                datos["sucursal"],
                datos["sector"],
                datos["piso"],
                datos["usuario"],
                datos["antiguedad_equipo"],
                datos["observacion"],
                self.id_actual
            )
            if self.db.actualizar(valores):
                detalle = f"Actualizó registro ID: {self.id_actual}, N° Serie: {datos['numero_serie']}"
                self.db.registrar_log(self.usuario_actual, "ACTUALIZAR", detalle)
                self.logger.info(f"Usuario {self.usuario_actual} - {detalle}")
                messagebox.showinfo("Éxito", "Registro actualizado correctamente")
                self.limpiar_formulario()
                self.cargar_datos()
            else:
                messagebox.showerror("Error", "El número de serie ya existe en otro registro")
        else:
            # Agregar nuevo
            valores = (
                datos["numero_serie"],
                datos["hardware"],
                datos["marca"],
                datos["modelo"],
                datos["capacidad_disco"],
                datos["microprocesador"],
                datos["memoria"],
                datos["sucursal"],
                datos["sector"],
                datos["piso"],
                datos["usuario"],
                datos["antiguedad_equipo"],
                datos["observacion"],
                fecha_registro
            )
            if self.db.agregar(valores):
                detalle = f"Agregó nuevo registro, N° Serie: {datos['numero_serie']}"
                self.db.registrar_log(self.usuario_actual, "AGREGAR", detalle)
                self.logger.info(f"Usuario {self.usuario_actual} - {detalle}")
                messagebox.showinfo("Éxito", "Registro agregado correctamente")
                self.limpiar_formulario()
                self.cargar_datos()
            else:
                messagebox.showerror("Error", "El número de serie ya existe")
    
    def on_seleccion(self, event):
        seleccion = self.tree.selection()
        if seleccion:
            self.btn_editar.config(state=tk.NORMAL)
            self.btn_eliminar.config(state=tk.NORMAL)
        else:
            self.btn_editar.config(state=tk.DISABLED)
            self.btn_eliminar.config(state=tk.DISABLED)
    
    def editar_seleccionado(self):
        seleccion = self.tree.selection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Por favor, seleccione un registro de la tabla para editar")
            return
        
        try:
            item = self.tree.item(seleccion[0])
            # El ID en el treeview está formateado, necesitamos convertirlo a entero
            id_formateado = item['values'][0]
            
            if id_formateado is None:
                messagebox.showerror("Error", "No se pudo obtener el ID del registro seleccionado")
                return
            
            # Convertir el ID formateado (ej: "0001") a entero
            id_seleccionado = int(str(id_formateado).strip())
            
            registro = self.db.buscar_por_id(id_seleccionado)
            if registro:
                self.modo_edicion = True
                self.id_actual = registro[0]
                
                # Llenar formulario - orden de campos en la BD: id, numero_serie, hardware, marca, modelo, 
                # capacidad_disco, microprocesador, memoria, sucursal, sector, piso, usuario, antiguedad_equipo, observacion, fecha_registro
                campos = ["numero_serie", "hardware", "marca", "modelo", "capacidad_disco", 
                         "microprocesador", "memoria", "sucursal", "sector", "piso", "usuario", "antiguedad_equipo", "observacion"]
                
                for i, key in enumerate(campos):
                    valor = registro[i + 1] if registro[i + 1] else ""  # +1 porque el primer campo es el ID
                    if key == "observacion":
                        # Para Text widget, usar delete e insert con índices
                        self.entries[key].delete("1.0", tk.END)
                        self.entries[key].insert("1.0", str(valor))
                    else:
                        self.entries[key].delete(0, tk.END)
                        self.entries[key].insert(0, str(valor))
                
                self.btn_guardar.config(text="Actualizar")
                
                # Registrar edición iniciada
                detalle = f"Inició edición de registro ID: {id_formateado}, N° Serie: {registro[1]}"
                self.db.registrar_log(self.usuario_actual, "EDITAR_INICIO", detalle)
                self.logger.info(f"Usuario {self.usuario_actual} - {detalle}")
                
                # Scroll al formulario
                self.root.update()
            else:
                messagebox.showerror("Error", f"No se pudo encontrar el registro con ID: {id_seleccionado}")
        except ValueError as e:
            messagebox.showerror("Error", f"Error al procesar el ID del registro: {str(e)}")
        except Exception as e:
            messagebox.showerror("Error", f"Error al editar el registro: {str(e)}")
    
    def eliminar_seleccionado(self):
        seleccion = self.tree.selection()
        if not seleccion:
            messagebox.showwarning("Advertencia", "Por favor, seleccione un registro de la tabla para eliminar")
            return
        
        try:
            item = self.tree.item(seleccion[0])
            # El ID en el treeview está formateado, necesitamos convertirlo a entero
            id_formateado = item['values'][0]
            
            if id_formateado is None:
                messagebox.showerror("Error", "No se pudo obtener el ID del registro seleccionado")
                return
            
            # Convertir el ID formateado (ej: "0001") a entero
            id_seleccionado = int(str(id_formateado).strip())
            numero_serie = item['values'][1] if len(item['values']) > 1 else "desconocido"
            
            respuesta = messagebox.askyesno(
                "Confirmar Eliminación", 
                f"¿Está seguro de eliminar el registro?\n\nID: {id_formateado}\nN° Serie: {numero_serie}\n\nEsta acción no se puede deshacer."
            )
            if respuesta:
                self.db.eliminar(id_seleccionado)
                detalle = f"Eliminó registro ID: {id_formateado}, N° Serie: {numero_serie}"
                self.db.registrar_log(self.usuario_actual, "ELIMINAR", detalle)
                self.logger.info(f"Usuario {self.usuario_actual} - {detalle}")
                messagebox.showinfo("Éxito", "Registro eliminado correctamente")
                self.limpiar_formulario()
                self.cargar_datos()
        except ValueError as e:
            messagebox.showerror("Error", f"Error al procesar el ID del registro: {str(e)}")
        except Exception as e:
            messagebox.showerror("Error", f"Error al eliminar el registro: {str(e)}")
    
    def cargar_datos(self):
        # Limpiar tree
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Cargar datos
        # Orden de campos: id, numero_serie, hardware, marca, modelo, capacidad_disco, 
        # microprocesador, memoria, sucursal, sector, piso, usuario, antiguedad_equipo, observacion, fecha_registro
        registros = self.db.obtener_todos()
        for registro in registros:
            # Formatear ID con 4 dígitos (0000)
            id_formateado = str(registro[0]).zfill(4)
            self.tree.insert("", tk.END, values=(
                id_formateado,  # ID formateado
                registro[1],  # N° Serie
                registro[2],  # Hardware
                registro[3],  # Marca
                registro[4],  # Modelo
                registro[5],  # Capacidad Disco
                registro[6],  # Microprocesador
                registro[7],  # Memoria
                registro[8],  # Sucursal
                registro[11]  # Usuario
            ))
        
        # Registrar consulta
        self.db.registrar_log(self.usuario_actual, "CONSULTAR", f"Consultó inventario, Total registros: {len(registros)}")
        self.logger.info(f"Usuario {self.usuario_actual} - Consultó inventario, Total registros: {len(registros)}")
    
    def buscar(self, event=None):
        termino = self.search_entry.get().lower()
        
        # Limpiar tree
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Buscar y cargar resultados
        registros = self.db.obtener_todos()
        resultados_encontrados = 0
        for registro in registros:
            # Formatear ID con 4 dígitos (0000) para búsqueda
            id_formateado = str(registro[0]).zfill(4)
            id_sin_formato = str(registro[0])
            
            # Buscar en todos los campos, incluyendo ID formateado y sin formatear
            texto_busqueda = " ".join([str(r) or "" for r in registro]).lower()
            # Agregar también el ID formateado para que se pueda buscar por "0001", "0002", etc.
            texto_busqueda += " " + id_formateado.lower() + " " + id_sin_formato.lower()
            
            if termino in texto_busqueda:
                resultados_encontrados += 1
                self.tree.insert("", tk.END, values=(
                    id_formateado,  # ID formateado
                    registro[1],  # N° Serie
                    registro[2],  # Hardware
                    registro[3],  # Marca
                    registro[4],  # Modelo
                    registro[5],  # Capacidad Disco
                    registro[6],  # Microprocesador
                    registro[7],  # Memoria
                    registro[8],  # Sucursal
                    registro[11]  # Usuario
                ))
        
        # Registrar búsqueda solo si hay término
        if termino:
            self.db.registrar_log(self.usuario_actual, "BUSCAR", f"Buscó: '{termino}', Resultados: {resultados_encontrados}")
            self.logger.info(f"Usuario {self.usuario_actual} - Buscó: '{termino}', Resultados: {resultados_encontrados}")
    
    def exportar_excel(self):
        if not OPENPYXL_AVAILABLE:
            messagebox.showerror(
                "Error", 
                "La librería openpyxl no está instalada.\n\n"
                "Por favor, instálela ejecutando:\n"
                "pip install openpyxl"
            )
            return
        
        # Obtener todos los registros
        registros = self.db.obtener_todos()
        
        if not registros:
            messagebox.showwarning("Advertencia", "No hay registros para exportar")
            return
        
        # Diálogo para guardar archivo
        nombre_archivo = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Archivos Excel", "*.xlsx"), ("Todos los archivos", "*.*")],
            title="Guardar inventario como Excel",
            initialfile=f"inventario_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        
        if not nombre_archivo:
            return  # Usuario canceló
        
        try:
            # Crear workbook
            wb = Workbook()
            ws = wb.active
            ws.title = "Inventario"
            
            # Encabezados
            encabezados = [
                "ID", "N° Serie", "Hardware", "Marca", "Modelo", 
                "Capacidad Disco", "Microprocesador", "Memoria", 
                "Sucursal", "Sector", "Piso", "Usuario", 
                "Fecha Compra Hardware(Aprox.)", "Observación", "Fecha Registro"
            ]
            
            # Estilo para encabezados
            header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF", size=11)
            header_alignment = Alignment(horizontal="center", vertical="center")
            
            # Escribir encabezados
            for col, encabezado in enumerate(encabezados, start=1):
                cell = ws.cell(row=1, column=col, value=encabezado)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = header_alignment
            
            # Escribir datos
            # Orden de campos: id, numero_serie, hardware, marca, modelo, capacidad_disco, 
            # microprocesador, memoria, sucursal, sector, piso, usuario, antiguedad_equipo, observacion, fecha_registro
            for row, registro in enumerate(registros, start=2):
                # Formatear ID con 4 dígitos (0000) solo en la primera columna
                id_formateado = str(registro[0]).zfill(4) if registro[0] else ""
                ws.cell(row=row, column=1, value=id_formateado).alignment = Alignment(vertical="top", wrap_text=True)
                
                # Escribir el resto de los campos (saltando el ID que ya escribimos)
                for col_idx, valor in enumerate(registro[1:], start=2):
                    cell = ws.cell(row=row, column=col_idx, value=valor if valor else "")
                    cell.alignment = Alignment(vertical="top", wrap_text=True)
            
            # Ajustar ancho de columnas
            column_widths = {
                'A': 10,  # ID
                'B': 20,  # N° Serie
                'C': 20,  # Hardware
                'D': 15,  # Marca
                'E': 20,  # Modelo
                'F': 18,  # Capacidad Disco
                'G': 20,  # Microprocesador
                'H': 15,  # Memoria
                'I': 20,  # Sucursal
                'J': 15,  # Sector
                'K': 10,  # Piso
                'L': 20,  # Usuario
                'M': 25,  # Fecha Compra Hardware(Aprox.)
                'N': 30,  # Observación
                'O': 20   # Fecha Registro
            }
            
            for col, width in column_widths.items():
                ws.column_dimensions[col].width = width
            
            # Congelar primera fila
            ws.freeze_panes = "A2"
            
            # Guardar archivo
            wb.save(nombre_archivo)
            detalle = f"Exportó a Excel: {nombre_archivo}, Registros: {len(registros)}"
            self.db.registrar_log(self.usuario_actual, "EXPORTAR_EXCEL", detalle)
            self.logger.info(f"Usuario {self.usuario_actual} - {detalle}")
            messagebox.showinfo(
                "Éxito", 
                f"Inventario exportado correctamente a:\n{nombre_archivo}\n\n"
                f"Total de registros: {len(registros)}"
            )
        except Exception as e:
            messagebox.showerror("Error", f"Error al exportar a Excel:\n{str(e)}")
    
    def exportar_csv(self):
        """Exportar inventario a CSV (no requiere dependencias adicionales)"""
        import csv
        
        # Obtener todos los registros
        registros = self.db.obtener_todos()
        
        if not registros:
            messagebox.showwarning("Advertencia", "No hay registros para exportar")
            return
        
        # Diálogo para guardar archivo
        nombre_archivo = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("Archivos CSV", "*.csv"), ("Todos los archivos", "*.*")],
            title="Guardar inventario como CSV",
            initialfile=f"inventario_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
        )
        
        if not nombre_archivo:
            return  # Usuario canceló
        
        try:
            # Escribir archivo CSV
            with open(nombre_archivo, 'w', newline='', encoding='utf-8-sig') as csvfile:
                writer = csv.writer(csvfile, delimiter=',', quotechar='"', quoting=csv.QUOTE_MINIMAL)
                
                # Escribir encabezados
                encabezados = [
                    "ID", "N° Serie", "Hardware", "Marca", "Modelo", 
                    "Capacidad Disco", "Microprocesador", "Memoria", 
                    "Sucursal", "Sector", "Piso", "Usuario", 
                    "Fecha Compra Hardware(Aprox.)", "Observación", "Fecha Registro"
                ]
                writer.writerow(encabezados)
                
                # Escribir datos
                # Orden de campos: id, numero_serie, hardware, marca, modelo, capacidad_disco, 
                # microprocesador, memoria, sucursal, sector, piso, usuario, antiguedad_equipo, observacion, fecha_registro
                for registro in registros:
                    # Formatear ID con 4 dígitos (0000) en el primer campo
                    valores = [str(registro[0]).zfill(4) if registro[0] else ""] + [valor if valor else "" for valor in registro[1:]]
                    writer.writerow(valores)
            
            detalle = f"Exportó a CSV: {nombre_archivo}, Registros: {len(registros)}"
            self.db.registrar_log(self.usuario_actual, "EXPORTAR_CSV", detalle)
            self.logger.info(f"Usuario {self.usuario_actual} - {detalle}")
            messagebox.showinfo(
                "Éxito", 
                f"Inventario exportado correctamente a:\n{nombre_archivo}\n\n"
                f"Total de registros: {len(registros)}\n\n"
                f"Nota: El archivo CSV se puede abrir en Excel u otras hojas de cálculo."
            )
        except Exception as e:
            messagebox.showerror("Error", f"Error al exportar a CSV:\n{str(e)}")
    
    def ver_logs(self):
        """Mostrar ventana con los logs de actividad"""
        # Registrar visualización de logs
        self.db.registrar_log(self.usuario_actual, "VER_LOGS", "Visualizó logs de actividad")
        self.logger.info(f"Usuario {self.usuario_actual} - Visualizó logs de actividad")
        
        ventana_logs = tk.Toplevel(self.root)
        ventana_logs.title("Logs de Actividad")
        ventana_logs.geometry("900x600")
        
        main_frame = ttk.Frame(ventana_logs, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Frame de búsqueda
        search_frame = ttk.Frame(main_frame)
        search_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(search_frame, text="Buscar:").pack(side=tk.LEFT, padx=5)
        search_entry = ttk.Entry(search_frame, width=30)
        search_entry.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(search_frame, text="Actualizar", command=lambda: self.cargar_logs_tree(tree)).pack(side=tk.LEFT, padx=5)
        
        # Treeview
        columns = ("Usuario", "Acción", "Detalle", "Fecha/Hora")
        tree = ttk.Treeview(main_frame, columns=columns, show="headings", height=25)
        
        for col in columns:
            tree.heading(col, text=col)
            if col == "Detalle":
                tree.column(col, width=300)
            elif col == "Fecha/Hora":
                tree.column(col, width=180)
            else:
                tree.column(col, width=120)
        
        scrollbar = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        # Función de búsqueda
        def buscar_logs(event=None):
            termino = search_entry.get().lower()
            for item in tree.get_children():
                tree.delete(item)
            
            logs = self.db.obtener_logs(limite=1000)
            for log in logs:
                texto_busqueda = " ".join([str(l) or "" for l in log]).lower()
                if termino in texto_busqueda:
                    tree.insert("", tk.END, values=log)
        
        search_entry.bind("<KeyRelease>", buscar_logs)
        
        # Cargar logs iniciales
        self.cargar_logs_tree(tree)
        
        ttk.Button(main_frame, text="Cerrar", command=ventana_logs.destroy).pack(pady=10)
    
    def cargar_logs_tree(self, tree):
        for item in tree.get_children():
            tree.delete(item)
        
        logs = self.db.obtener_logs(limite=1000)
        for log in logs:
            tree.insert("", tk.END, values=log)

if __name__ == "__main__":
    root = tk.Tk()
    db = InventarioDB()
    
    # Mostrar login
    login_window = LoginWindow(root, db)
    root.mainloop()
    
    # Si el login fue exitoso, abrir la aplicación principal
    if login_window.login_exitoso:
        root = tk.Tk()
        app = InventarioApp(root, login_window.usuario_actual)
        
        # Función para registrar cierre de sesión
        def on_closing():
            db.registrar_log(login_window.usuario_actual, "LOGOUT", "Usuario cerró sesión")
            logging.info(f"Usuario {login_window.usuario_actual} - Cerró sesión")
            root.destroy()
        
        root.protocol("WM_DELETE_WINDOW", on_closing)
        root.mainloop()

