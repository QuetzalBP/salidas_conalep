import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
from datetime import datetime
import os
from PIL import Image, ImageTk
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

class DatabaseManager:
    def __init__(self):
        self.conn = sqlite3.connect('registro_salidas.db')
        self.create_tables()
    
    def create_tables(self):
        cursor = self.conn.cursor()
        
        # Tabla profesores
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS profesores (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT NOT NULL,
                matricula TEXT UNIQUE NOT NULL,
                aulas TEXT
            )
        ''')
        
        # Tabla salones
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS salones (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                grado TEXT NOT NULL,
                grupo TEXT NOT NULL,
                especialidad TEXT NOT NULL,
                ciclo_escolar TEXT NOT NULL,
                UNIQUE(grado, grupo, ciclo_escolar)
            )
        ''')
        
        # Tabla alumnos
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS alumnos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                nombre TEXT NOT NULL,
                carrera TEXT NOT NULL,
                grado TEXT NOT NULL,
                grupo TEXT NOT NULL,
                salon_id INTEGER,
                FOREIGN KEY (salon_id) REFERENCES salones(id)
            )
        ''')
        
        # Tabla registros de salidas
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS registros_salidas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                alumno_id INTEGER NOT NULL,
                profesor_id INTEGER NOT NULL,
                salon_id INTEGER NOT NULL,
                fecha DATE NOT NULL,
                hora_salida TIME NOT NULL,
                hora_regreso TIME,
                tiempo_total INTEGER,
                FOREIGN KEY (alumno_id) REFERENCES alumnos(id),
                FOREIGN KEY (profesor_id) REFERENCES profesores(id),
                FOREIGN KEY (salon_id) REFERENCES salones(id)
            )
        ''')
        
        self.conn.commit()
    
    def close(self):
        self.conn.close()


class SistemaRegistroSalidas:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Registro de Salidas - CONALEP")
        self.root.geometry("1200x700")
        self.root.configure(bg='#f0f0f0')
        
        self.db = DatabaseManager()
        self.timers = {}  # Diccionario para guardar los timers activos
        
        self.show_main_menu()
    
    def clear_window(self):
        for widget in self.root.winfo_children():
            widget.destroy()
    
    def show_main_menu(self):
        self.clear_window()
        
        # Frame principal
        main_frame = tk.Frame(self.root, bg='#f0f0f0')
        main_frame.pack(expand=True, fill='both', padx=20, pady=20)
        
        # Logo
        try:
            if os.path.exists('cona.webp'):
                img = Image.open('cona.webp')
                img = img.resize((200, 100), Image.Resampling.LANCZOS)
                logo = ImageTk.PhotoImage(img)
                logo_label = tk.Label(main_frame, image=logo, bg='#f0f0f0')
                logo_label.image = logo
                logo_label.pack(pady=20)
            else:
                tk.Label(main_frame, text="CONALEP", font=('Arial', 24, 'bold'), 
                        bg='#f0f0f0', fg='#8B0000').pack(pady=20)
        except:
            tk.Label(main_frame, text="CONALEP", font=('Arial', 24, 'bold'), 
                    bg='#f0f0f0', fg='#8B0000').pack(pady=20)
        
        # Título
        tk.Label(main_frame, text="Sistema de Registro de Salidas al Baño CONALEP", 
                font=('Arial', 18, 'bold'), bg='#f0f0f0').pack(pady=10)
        
        # Frame de botones
        button_frame = tk.Frame(main_frame, bg='#f0f0f0')
        button_frame.pack(pady=30)
        
        # Botones principales
        buttons = [
            ("Registrar Profesor", self.show_register_teacher),
            ("Registrar Salón", self.show_register_classroom),
            ("Registrar Alumnos", self.show_register_students),
            ("Tabla de Salidas", self.show_exit_table),
            ("Ver Registros", self.show_records),
            ("Gestionar Salones", self.show_manage_classrooms),
            ("Descargar Registros", self.download_records)
        ]
        
        for i, (text, command) in enumerate(buttons):
            btn = tk.Button(button_frame, text=text, command=command,
                          width=25, height=2, font=('Arial', 12, 'bold'),
                          bg='#8B0000', fg='white', cursor='hand2',
                          relief='raised', bd=3)
            btn.grid(row=i//2, column=i%2, padx=15, pady=15)
    
    def show_register_teacher(self):
        self.clear_window()
        
        frame = tk.Frame(self.root, bg='#f0f0f0')
        frame.pack(expand=True, fill='both', padx=50, pady=50)
        
        tk.Label(frame, text="Registrar Profesor", font=('Arial', 20, 'bold'),
                bg='#f0f0f0').pack(pady=20)
        
        # Formulario
        form_frame = tk.Frame(frame, bg='#f0f0f0')
        form_frame.pack(pady=20)
        
        tk.Label(form_frame, text="Nombre:", font=('Arial', 12), bg='#f0f0f0').grid(row=0, column=0, sticky='e', padx=10, pady=10)
        nombre_entry = tk.Entry(form_frame, font=('Arial', 12), width=30)
        nombre_entry.grid(row=0, column=1, padx=10, pady=10)
        
        tk.Label(form_frame, text="Matrícula:", font=('Arial', 12), bg='#f0f0f0').grid(row=1, column=0, sticky='e', padx=10, pady=10)
        matricula_entry = tk.Entry(form_frame, font=('Arial', 12), width=30)
        matricula_entry.grid(row=1, column=1, padx=10, pady=10)
        
        tk.Label(form_frame, text="Aulas a impartir:", font=('Arial', 12), bg='#f0f0f0').grid(row=2, column=0, sticky='e', padx=10, pady=10)
        aulas_entry = tk.Entry(form_frame, font=('Arial', 12), width=30)
        aulas_entry.grid(row=2, column=1, padx=10, pady=10)
        tk.Label(form_frame, text="(separadas por coma)", font=('Arial', 9), bg='#f0f0f0', fg='gray').grid(row=2, column=2, sticky='w')
        
        def save_teacher():
            nombre = nombre_entry.get().strip()
            matricula = matricula_entry.get().strip()
            aulas = aulas_entry.get().strip()
            
            if not nombre or not matricula:
                messagebox.showerror("Error", "Nombre y matrícula son obligatorios")
                return
            
            try:
                cursor = self.db.conn.cursor()
                cursor.execute("INSERT INTO profesores (nombre, matricula, aulas) VALUES (?, ?, ?)",
                             (nombre, matricula, aulas))
                self.db.conn.commit()
                messagebox.showinfo("Éxito", "Profesor registrado correctamente")
                nombre_entry.delete(0, tk.END)
                matricula_entry.delete(0, tk.END)
                aulas_entry.delete(0, tk.END)
            except sqlite3.IntegrityError:
                messagebox.showerror("Error", "La matrícula ya está registrada")
        
        # Botones
        btn_frame = tk.Frame(frame, bg='#f0f0f0')
        btn_frame.pack(pady=20)
        
        tk.Button(btn_frame, text="Guardar", command=save_teacher, width=15,
                 font=('Arial', 12, 'bold'), bg='#006400', fg='white').grid(row=0, column=0, padx=10)
        tk.Button(btn_frame, text="Volver", command=self.show_main_menu, width=15,
                 font=('Arial', 12, 'bold'), bg='#8B0000', fg='white').grid(row=0, column=1, padx=10)
    
    def show_register_classroom(self):
        self.clear_window()
        
        frame = tk.Frame(self.root, bg='#f0f0f0')
        frame.pack(expand=True, fill='both', padx=50, pady=50)
        
        tk.Label(frame, text="Registrar Salón", font=('Arial', 20, 'bold'),
                bg='#f0f0f0').pack(pady=20)
        
        form_frame = tk.Frame(frame, bg='#f0f0f0')
        form_frame.pack(pady=20)
        
        tk.Label(form_frame, text="Grado:", font=('Arial', 12), bg='#f0f0f0').grid(row=0, column=0, sticky='e', padx=10, pady=10)
        grado_entry = tk.Entry(form_frame, font=('Arial', 12), width=30)
        grado_entry.grid(row=0, column=1, padx=10, pady=10)
        
        tk.Label(form_frame, text="Grupo:", font=('Arial', 12), bg='#f0f0f0').grid(row=1, column=0, sticky='e', padx=10, pady=10)
        grupo_entry = tk.Entry(form_frame, font=('Arial', 12), width=30)
        grupo_entry.grid(row=1, column=1, padx=10, pady=10)
        
        tk.Label(form_frame, text="Especialidad:", font=('Arial', 12), bg='#f0f0f0').grid(row=2, column=0, sticky='e', padx=10, pady=10)
        especialidad_entry = tk.Entry(form_frame, font=('Arial', 12), width=30)
        especialidad_entry.grid(row=2, column=1, padx=10, pady=10)
        
        tk.Label(form_frame, text="Ciclo Escolar:", font=('Arial', 12), bg='#f0f0f0').grid(row=3, column=0, sticky='e', padx=10, pady=10)
        ciclo_entry = tk.Entry(form_frame, font=('Arial', 12), width=30)
        ciclo_entry.grid(row=3, column=1, padx=10, pady=10)
        tk.Label(form_frame, text="(ej: 2024-2025)", font=('Arial', 9), bg='#f0f0f0', fg='gray').grid(row=3, column=2, sticky='w')
        
        def save_classroom():
            grado = grado_entry.get().strip()
            grupo = grupo_entry.get().strip()
            especialidad = especialidad_entry.get().strip()
            ciclo = ciclo_entry.get().strip()
            
            if not all([grado, grupo, especialidad, ciclo]):
                messagebox.showerror("Error", "Todos los campos son obligatorios")
                return
            
            try:
                cursor = self.db.conn.cursor()
                cursor.execute("INSERT INTO salones (grado, grupo, especialidad, ciclo_escolar) VALUES (?, ?, ?, ?)",
                             (grado, grupo, especialidad, ciclo))
                self.db.conn.commit()
                messagebox.showinfo("Éxito", "Salón registrado correctamente")
                grado_entry.delete(0, tk.END)
                grupo_entry.delete(0, tk.END)
                especialidad_entry.delete(0, tk.END)
                ciclo_entry.delete(0, tk.END)
            except sqlite3.IntegrityError:
                messagebox.showerror("Error", "Ya existe un salón con ese grado, grupo y ciclo escolar")
        
        btn_frame = tk.Frame(frame, bg='#f0f0f0')
        btn_frame.pack(pady=20)
        
        tk.Button(btn_frame, text="Guardar", command=save_classroom, width=15,
                 font=('Arial', 12, 'bold'), bg='#006400', fg='white').grid(row=0, column=0, padx=10)
        tk.Button(btn_frame, text="Volver", command=self.show_main_menu, width=15,
                 font=('Arial', 12, 'bold'), bg='#8B0000', fg='white').grid(row=0, column=1, padx=10)
    
    def show_register_students(self):
        self.clear_window()
        
        frame = tk.Frame(self.root, bg='#f0f0f0')
        frame.pack(expand=True, fill='both', padx=30, pady=30)
        
        tk.Label(frame, text="Registrar Alumnos", font=('Arial', 20, 'bold'),
                bg='#f0f0f0').pack(pady=10)
        
        # Selección de salón
        salon_frame = tk.Frame(frame, bg='#f0f0f0')
        salon_frame.pack(pady=10)
        
        tk.Label(salon_frame, text="Seleccionar Salón:", font=('Arial', 12, 'bold'), bg='#f0f0f0').pack(side='left', padx=5)
        
        cursor = self.db.conn.cursor()
        cursor.execute("SELECT id, grado, grupo, especialidad, ciclo_escolar FROM salones")
        salones = cursor.fetchall()
        
        salon_options = [f"{s[1]}° {s[2]} - {s[3]} ({s[4]})" for s in salones]
        salon_ids = {f"{s[1]}° {s[2]} - {s[3]} ({s[4]})": s[0] for s in salones}
        
        salon_var = tk.StringVar()
        salon_combo = ttk.Combobox(salon_frame, textvariable=salon_var, values=salon_options, 
                                   width=40, font=('Arial', 11), state='readonly')
        salon_combo.pack(side='left', padx=5)
        
        # Formulario
        form_frame = tk.Frame(frame, bg='#f0f0f0')
        form_frame.pack(pady=10)
        
        tk.Label(form_frame, text="Nombre:", font=('Arial', 12), bg='#f0f0f0').grid(row=0, column=0, sticky='e', padx=10, pady=5)
        nombre_entry = tk.Entry(form_frame, font=('Arial', 12), width=35)
        nombre_entry.grid(row=0, column=1, padx=10, pady=5)
        
        tk.Label(form_frame, text="Carrera:", font=('Arial', 12), bg='#f0f0f0').grid(row=1, column=0, sticky='e', padx=10, pady=5)
        carrera_entry = tk.Entry(form_frame, font=('Arial', 12), width=35)
        carrera_entry.grid(row=1, column=1, padx=10, pady=5)
        
        def save_student():
            if not salon_var.get():
                messagebox.showerror("Error", "Debe seleccionar un salón")
                return
            
            nombre = nombre_entry.get().strip()
            carrera = carrera_entry.get().strip()
            
            if not nombre or not carrera:
                messagebox.showerror("Error", "Todos los campos son obligatorios")
                return
            
            salon_id = salon_ids[salon_var.get()]
            
            # Obtener grado y grupo del salón
            cursor = self.db.conn.cursor()
            cursor.execute("SELECT grado, grupo FROM salones WHERE id = ?", (salon_id,))
            salon_data = cursor.fetchone()
            grado, grupo = salon_data
            
            cursor.execute("INSERT INTO alumnos (nombre, carrera, grado, grupo, salon_id) VALUES (?, ?, ?, ?, ?)",
                         (nombre, carrera, grado, grupo, salon_id))
            self.db.conn.commit()
            messagebox.showinfo("Éxito", "Alumno registrado correctamente")
            nombre_entry.delete(0, tk.END)
            carrera_entry.delete(0, tk.END)
            refresh_student_list()
        
        btn_frame = tk.Frame(form_frame, bg='#f0f0f0')
        btn_frame.grid(row=2, column=0, columnspan=2, pady=15)
        
        tk.Button(btn_frame, text="Agregar Alumno", command=save_student, width=15,
                 font=('Arial', 11, 'bold'), bg='#006400', fg='white').pack(side='left', padx=5)
        tk.Button(btn_frame, text="Volver", command=self.show_main_menu, width=15,
                 font=('Arial', 11, 'bold'), bg='#8B0000', fg='white').pack(side='left', padx=5)
        
        # Lista de alumnos
        list_frame = tk.Frame(frame, bg='white', relief='solid', bd=1)
        list_frame.pack(pady=10, fill='both', expand=True)
        
        tk.Label(list_frame, text="Alumnos Registrados", font=('Arial', 14, 'bold'), bg='white').pack(pady=5)
        
        tree_frame = tk.Frame(list_frame)
        tree_frame.pack(fill='both', expand=True, padx=10, pady=5)
        
        scrollbar = ttk.Scrollbar(tree_frame)
        scrollbar.pack(side='right', fill='y')
        
        tree = ttk.Treeview(tree_frame, columns=('ID', 'Nombre', 'Carrera', 'Grado', 'Grupo'), 
                           show='headings', yscrollcommand=scrollbar.set, height=10)
        scrollbar.config(command=tree.yview)
        
        tree.heading('ID', text='ID')
        tree.heading('Nombre', text='Nombre')
        tree.heading('Carrera', text='Carrera')
        tree.heading('Grado', text='Grado')
        tree.heading('Grupo', text='Grupo')
        
        tree.column('ID', width=50, anchor='center')
        tree.column('Nombre', width=250, anchor='w')
        tree.column('Carrera', width=200, anchor='w')
        tree.column('Grado', width=80, anchor='center')
        tree.column('Grupo', width=80, anchor='center')
        
        tree.pack(fill='both', expand=True)
        
        def refresh_student_list():
            for item in tree.get_children():
                tree.delete(item)
            
            if salon_var.get():
                salon_id = salon_ids[salon_var.get()]
                cursor = self.db.conn.cursor()
                cursor.execute("""
                    SELECT id, nombre, carrera, grado, grupo 
                    FROM alumnos 
                    WHERE salon_id = ? 
                    ORDER BY nombre
                """, (salon_id,))
                students = cursor.fetchall()
                
                for student in students:
                    tree.insert('', 'end', values=student)
        
        salon_combo.bind('<<ComboboxSelected>>', lambda e: refresh_student_list())
    
    def show_exit_table(self):
        self.clear_window()
        
        frame = tk.Frame(self.root, bg='#f0f0f0')
        frame.pack(expand=True, fill='both', padx=20, pady=20)
        
        tk.Label(frame, text="Tabla de Salidas", font=('Arial', 20, 'bold'),
                bg='#f0f0f0').pack(pady=10)
        
        # Selección de profesor y salón
        selection_frame = tk.Frame(frame, bg='#f0f0f0')
        selection_frame.pack(pady=10)
        
        # Profesor
        tk.Label(selection_frame, text="Profesor:", font=('Arial', 11, 'bold'), bg='#f0f0f0').grid(row=0, column=0, padx=5, pady=5, sticky='e')
        
        cursor = self.db.conn.cursor()
        cursor.execute("SELECT id, nombre, matricula FROM profesores")
        profesores = cursor.fetchall()
        
        profesor_options = [f"{p[1]} ({p[2]})" for p in profesores]
        profesor_ids = {f"{p[1]} ({p[2]})": p[0] for p in profesores}
        
        profesor_var = tk.StringVar()
        profesor_combo = ttk.Combobox(selection_frame, textvariable=profesor_var, values=profesor_options, 
                                     width=30, font=('Arial', 10), state='readonly')
        profesor_combo.grid(row=0, column=1, padx=5, pady=5)
        
        # Salón
        tk.Label(selection_frame, text="Salón:", font=('Arial', 11, 'bold'), bg='#f0f0f0').grid(row=0, column=2, padx=5, pady=5, sticky='e')
        
        cursor.execute("SELECT id, grado, grupo, especialidad, ciclo_escolar FROM salones")
        salones = cursor.fetchall()
        
        salon_options = [f"{s[1]}° {s[2]} - {s[3]} ({s[4]})" for s in salones]
        salon_ids = {f"{s[1]}° {s[2]} - {s[3]} ({s[4]})": s[0] for s in salones}
        
        salon_var = tk.StringVar()
        salon_combo = ttk.Combobox(selection_frame, textvariable=salon_var, values=salon_options, 
                                   width=40, font=('Arial', 10), state='readonly')
        salon_combo.grid(row=0, column=3, padx=5, pady=5)
        
        # Información del grupo
        info_frame = tk.Frame(frame, bg='white', relief='solid', bd=2)
        info_frame.pack(pady=10, fill='x')
        
        info_label = tk.Label(info_frame, text="Seleccione un profesor y salón", 
                             font=('Arial', 12), bg='white', fg='#333')
        info_label.pack(pady=10)
        
        # Tabla de alumnos
        table_frame = tk.Frame(frame, bg='white')
        table_frame.pack(pady=10, fill='both', expand=True)
        
        scrollbar = ttk.Scrollbar(table_frame)
        scrollbar.pack(side='right', fill='y')
        
        tree = ttk.Treeview(table_frame, columns=('ID', 'Nombre', 'Carrera', 'Estado', 'Tiempo'), 
                           show='headings', yscrollcommand=scrollbar.set)
        scrollbar.config(command=tree.yview)
        
        tree.heading('ID', text='ID')
        tree.heading('Nombre', text='Nombre')
        tree.heading('Carrera', text='Carrera')
        tree.heading('Estado', text='Estado')
        tree.heading('Tiempo', text='Tiempo Fuera')
        
        tree.column('ID', width=50, anchor='center')
        tree.column('Nombre', width=300, anchor='w')
        tree.column('Carrera', width=250, anchor='w')
        tree.column('Estado', width=150, anchor='center')
        tree.column('Tiempo', width=150, anchor='center')
        
        tree.pack(fill='both', expand=True)
        
        # Configurar colores
        tree.tag_configure('fuera', background='#90EE90')
        tree.tag_configure('dentro', background='white')
        
        def load_students():
            if not profesor_var.get() or not salon_var.get():
                messagebox.showwarning("Advertencia", "Debe seleccionar un profesor y un salón")
                return
            
            # Limpiar tabla y timers
            for item in tree.get_children():
                tree.delete(item)
            self.timers.clear()
            
            salon_id = salon_ids[salon_var.get()]
            
            # Actualizar información
            cursor = self.db.conn.cursor()
            cursor.execute("SELECT grado, grupo, especialidad, ciclo_escolar FROM salones WHERE id = ?", (salon_id,))
            salon_data = cursor.fetchone()
            
            fecha_actual = datetime.now().strftime("%d/%m/%Y")
            info_text = f"Fecha: {fecha_actual} | Profesor: {profesor_var.get()} | Grupo: {salon_data[0]}° {salon_data[1]} - {salon_data[2]} | Ciclo: {salon_data[3]}"
            info_label.config(text=info_text)
            
            # Cargar alumnos (ordenados alfabéticamente)
            cursor.execute("""
                SELECT id, nombre, carrera 
                FROM alumnos 
                WHERE salon_id = ? 
                ORDER BY nombre
            """, (salon_id,))
            students = cursor.fetchall()
            
            for student in students:
                tree.insert('', 'end', values=(student[0], student[1], student[2], 'En clase', '00:00:00'),
                           tags=('dentro',))
        
        def toggle_student_status(event):
            if not profesor_var.get() or not salon_var.get():
                return
            
            selection = tree.selection()
            if not selection:
                return
            
            item = selection[0]
            values = tree.item(item, 'values')
            alumno_id = values[0]
            estado = values[3]
            
            if estado == 'En clase':
                # Registrar salida
                hora_salida = datetime.now()
                tree.item(item, values=(values[0], values[1], values[2], 'Fuera', '00:00:00'), tags=('fuera',))
                
                # Iniciar timer
                self.timers[alumno_id] = {
                    'inicio': hora_salida,
                    'item': item,
                    'profesor_id': profesor_ids[profesor_var.get()],
                    'salon_id': salon_ids[salon_var.get()]
                }
                update_timer(alumno_id)
                
            else:
                # Registrar regreso
                if alumno_id in self.timers:
                    timer_data = self.timers[alumno_id]
                    hora_regreso = datetime.now()
                    tiempo_total = int((hora_regreso - timer_data['inicio']).total_seconds())
                    
                    # Guardar en base de datos
                    cursor = self.db.conn.cursor()
                    cursor.execute("""
                        INSERT INTO registros_salidas 
                        (alumno_id, profesor_id, salon_id, fecha, hora_salida, hora_regreso, tiempo_total)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                    """, (alumno_id, timer_data['profesor_id'], timer_data['salon_id'],
                         timer_data['inicio'].strftime("%Y-%m-%d"),
                         timer_data['inicio'].strftime("%H:%M:%S"),
                         hora_regreso.strftime("%H:%M:%S"),
                         tiempo_total))
                    self.db.conn.commit()
                    
                    tree.item(item, values=(values[0], values[1], values[2], 'En clase', '00:00:00'), tags=('dentro',))
                    del self.timers[alumno_id]
                    
                    messagebox.showinfo("Registro", f"Salida registrada: {tiempo_total // 60} minutos {tiempo_total % 60} segundos")
        
        def update_timer(alumno_id):
            if alumno_id in self.timers:
                timer_data = self.timers[alumno_id]
                elapsed = datetime.now() - timer_data['inicio']
                hours = int(elapsed.total_seconds() // 3600)
                minutes = int((elapsed.total_seconds() % 3600) // 60)
                seconds = int(elapsed.total_seconds() % 60)
                
                tiempo_str = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
                
                item = timer_data['item']
                values = tree.item(item, 'values')
                tree.item(item, values=(values[0], values[1], values[2], values[3], tiempo_str))
                
                # Actualizar cada segundo
                self.root.after(1000, lambda: update_timer(alumno_id))
        
        tree.bind('<Double-Button-1>', toggle_student_status)
        
        # Botones
        btn_frame = tk.Frame(frame, bg='#f0f0f0')
        btn_frame.pack(pady=10)
        
        tk.Button(btn_frame, text="Cargar Alumnos", command=load_students, width=15,
                 font=('Arial', 11, 'bold'), bg='#006400', fg='white').pack(side='left', padx=5)
        tk.Button(btn_frame, text="Volver", command=self.show_main_menu, width=15,
                 font=('Arial', 11, 'bold'), bg='#8B0000', fg='white').pack(side='left', padx=5)
        
        tk.Label(frame, text="Doble click en un alumno para autorizar salida/regreso", 
                font=('Arial', 10, 'italic'), bg='#f0f0f0', fg='#666').pack()
    
    def show_records(self):
        self.clear_window()
        
        frame = tk.Frame(self.root, bg='#f0f0f0')
        frame.pack(expand=True, fill='both', padx=20, pady=20)
        
        tk.Label(frame, text="Ver Registros", font=('Arial', 20, 'bold'),
                bg='#f0f0f0').pack(pady=10)
        
        # Filtros
        filter_frame = tk.Frame(frame, bg='#f0f0f0')
        filter_frame.pack(pady=10)
        
        tk.Label(filter_frame, text="Filtrar por:", font=('Arial', 11, 'bold'), bg='#f0f0f0').grid(row=0, column=0, padx=5)
        
        filter_type = tk.StringVar(value="todos")
        tk.Radiobutton(filter_frame, text="Todos", variable=filter_type, value="todos", 
                      bg='#f0f0f0', font=('Arial', 10)).grid(row=0, column=1, padx=5)
        tk.Radiobutton(filter_frame, text="Fecha", variable=filter_type, value="fecha", 
                      bg='#f0f0f0', font=('Arial', 10)).grid(row=0, column=2, padx=5)
        tk.Radiobutton(filter_frame, text="Grupo", variable=filter_type, value="grupo", 
                      bg='#f0f0f0', font=('Arial', 10)).grid(row=0, column=3, padx=5)
        tk.Radiobutton(filter_frame, text="Alumno", variable=filter_type, value="alumno", 
                      bg='#f0f0f0', font=('Arial', 10)).grid(row=0, column=4, padx=5)
        
        # Campos de filtro
        filter_input_frame = tk.Frame(frame, bg='#f0f0f0')
        filter_input_frame.pack(pady=5)
        
        tk.Label(filter_input_frame, text="Valor:", font=('Arial', 10), bg='#f0f0f0').pack(side='left', padx=5)
        filter_entry = tk.Entry(filter_input_frame, font=('Arial', 10), width=30)
        filter_entry.pack(side='left', padx=5)
        tk.Label(filter_input_frame, text="(Fecha: YYYY-MM-DD, Grupo: ej. 3A)", 
                font=('Arial', 9), bg='#f0f0f0', fg='gray').pack(side='left', padx=5)
        
        # Tabla de registros
        table_frame = tk.Frame(frame, bg='white')
        table_frame.pack(pady=10, fill='both', expand=True)
        
        scrollbar_y = ttk.Scrollbar(table_frame)
        scrollbar_y.pack(side='right', fill='y')
        
        scrollbar_x = ttk.Scrollbar(table_frame, orient='horizontal')
        scrollbar_x.pack(side='bottom', fill='x')
        
        tree = ttk.Treeview(table_frame, 
                           columns=('ID', 'Alumno', 'Grupo', 'Carrera', 'Profesor', 'Fecha', 'Hora Salida', 'Hora Regreso', 'Tiempo Total'), 
                           show='headings', 
                           yscrollcommand=scrollbar_y.set,
                           xscrollcommand=scrollbar_x.set)
        
        scrollbar_y.config(command=tree.yview)
        scrollbar_x.config(command=tree.xview)
        
        tree.heading('ID', text='ID')
        tree.heading('Alumno', text='Alumno')
        tree.heading('Grupo', text='Grupo')
        tree.heading('Carrera', text='Carrera')
        tree.heading('Profesor', text='Profesor')
        tree.heading('Fecha', text='Fecha')
        tree.heading('Hora Salida', text='Hora Salida')
        tree.heading('Hora Regreso', text='Hora Regreso')
        tree.heading('Tiempo Total', text='Tiempo Total')
        
        tree.column('ID', width=50, anchor='center')
        tree.column('Alumno', width=200, anchor='w')
        tree.column('Grupo', width=80, anchor='center')
        tree.column('Carrera', width=150, anchor='w')
        tree.column('Profesor', width=150, anchor='w')
        tree.column('Fecha', width=100, anchor='center')
        tree.column('Hora Salida', width=100, anchor='center')
        tree.column('Hora Regreso', width=100, anchor='center')
        tree.column('Tiempo Total', width=100, anchor='center')
        
        tree.pack(fill='both', expand=True)
        
        def load_records():
            for item in tree.get_children():
                tree.delete(item)
            
            cursor = self.db.conn.cursor()
            filter_val = filter_entry.get().strip()
            
            if filter_type.get() == "todos":
                query = """
                    SELECT r.id, a.nombre, a.grado || a.grupo, a.carrera, p.nombre,
                           r.fecha, r.hora_salida, r.hora_regreso, r.tiempo_total
                    FROM registros_salidas r
                    JOIN alumnos a ON r.alumno_id = a.id
                    JOIN profesores p ON r.profesor_id = p.id
                    ORDER BY r.fecha DESC, r.hora_salida DESC
                """
                cursor.execute(query)
            elif filter_type.get() == "fecha":
                if not filter_val:
                    messagebox.showwarning("Advertencia", "Ingrese una fecha (YYYY-MM-DD)")
                    return
                query = """
                    SELECT r.id, a.nombre, a.grado || a.grupo, a.carrera, p.nombre,
                           r.fecha, r.hora_salida, r.hora_regreso, r.tiempo_total
                    FROM registros_salidas r
                    JOIN alumnos a ON r.alumno_id = a.id
                    JOIN profesores p ON r.profesor_id = p.id
                    WHERE r.fecha = ?
                    ORDER BY r.hora_salida DESC
                """
                cursor.execute(query, (filter_val,))
            elif filter_type.get() == "grupo":
                if not filter_val:
                    messagebox.showwarning("Advertencia", "Ingrese un grupo (ej: 3A)")
                    return
                grado = filter_val[0]
                grupo = filter_val[1:]
                query = """
                    SELECT r.id, a.nombre, a.grado || a.grupo, a.carrera, p.nombre,
                           r.fecha, r.hora_salida, r.hora_regreso, r.tiempo_total
                    FROM registros_salidas r
                    JOIN alumnos a ON r.alumno_id = a.id
                    JOIN profesores p ON r.profesor_id = p.id
                    WHERE a.grado = ? AND a.grupo = ?
                    ORDER BY r.fecha DESC, r.hora_salida DESC
                """
                cursor.execute(query, (grado, grupo))
            elif filter_type.get() == "alumno":
                if not filter_val:
                    messagebox.showwarning("Advertencia", "Ingrese el nombre del alumno")
                    return
                query = """
                    SELECT r.id, a.nombre, a.grado || a.grupo, a.carrera, p.nombre,
                           r.fecha, r.hora_salida, r.hora_regreso, r.tiempo_total
                    FROM registros_salidas r
                    JOIN alumnos a ON r.alumno_id = a.id
                    JOIN profesores p ON r.profesor_id = p.id
                    WHERE a.nombre LIKE ?
                    ORDER BY r.fecha DESC, r.hora_salida DESC
                """
                cursor.execute(query, (f"%{filter_val}%",))
            
            records = cursor.fetchall()
            
            for record in records:
                # Convertir tiempo total de segundos a formato legible
                tiempo_seg = record[8] if record[8] else 0
                horas = tiempo_seg // 3600
                minutos = (tiempo_seg % 3600) // 60
                segundos = tiempo_seg % 60
                tiempo_str = f"{horas:02d}:{minutos:02d}:{segundos:02d}"
                
                tree.insert('', 'end', values=(
                    record[0], record[1], record[2], record[3], record[4],
                    record[5], record[6], record[7] if record[7] else 'En curso', tiempo_str
                ))
            
            if not records:
                messagebox.showinfo("Info", "No se encontraron registros")
        
        # Botones
        btn_frame = tk.Frame(frame, bg='#f0f0f0')
        btn_frame.pack(pady=10)
        
        tk.Button(btn_frame, text="Buscar", command=load_records, width=15,
                 font=('Arial', 11, 'bold'), bg='#006400', fg='white').pack(side='left', padx=5)
        tk.Button(btn_frame, text="Volver", command=self.show_main_menu, width=15,
                 font=('Arial', 11, 'bold'), bg='#8B0000', fg='white').pack(side='left', padx=5)
        
        # Cargar todos los registros por defecto
        load_records()
    
    def show_manage_classrooms(self):
        self.clear_window()
        
        frame = tk.Frame(self.root, bg='#f0f0f0')
        frame.pack(expand=True, fill='both', padx=30, pady=30)
        
        tk.Label(frame, text="Gestionar Salones", font=('Arial', 20, 'bold'),
                bg='#f0f0f0').pack(pady=10)
        
        # Tabla de salones
        table_frame = tk.Frame(frame, bg='white')
        table_frame.pack(pady=10, fill='both', expand=True)
        
        scrollbar = ttk.Scrollbar(table_frame)
        scrollbar.pack(side='right', fill='y')
        
        tree = ttk.Treeview(table_frame, 
                           columns=('ID', 'Grado', 'Grupo', 'Especialidad', 'Ciclo Escolar'), 
                           show='headings', 
                           yscrollcommand=scrollbar.set)
        scrollbar.config(command=tree.yview)
        
        tree.heading('ID', text='ID')
        tree.heading('Grado', text='Grado')
        tree.heading('Grupo', text='Grupo')
        tree.heading('Especialidad', text='Especialidad')
        tree.heading('Ciclo Escolar', text='Ciclo Escolar')
        
        tree.column('ID', width=50, anchor='center')
        tree.column('Grado', width=100, anchor='center')
        tree.column('Grupo', width=100, anchor='center')
        tree.column('Especialidad', width=300, anchor='w')
        tree.column('Ciclo Escolar', width=150, anchor='center')
        
        tree.pack(fill='both', expand=True)
        
        def load_classrooms():
            for item in tree.get_children():
                tree.delete(item)
            
            cursor = self.db.conn.cursor()
            cursor.execute("SELECT id, grado, grupo, especialidad, ciclo_escolar FROM salones ORDER BY grado, grupo")
            salones = cursor.fetchall()
            
            for salon in salones:
                tree.insert('', 'end', values=salon)
        
        def delete_classroom():
            selection = tree.selection()
            if not selection:
                messagebox.showwarning("Advertencia", "Seleccione un salón para eliminar")
                return
            
            item = selection[0]
            values = tree.item(item, 'values')
            salon_id = values[0]
            
            respuesta = messagebox.askyesno("Confirmar", 
                f"¿Está seguro de eliminar el salón {values[1]}° {values[2]}?\nEsto también eliminará todos los alumnos asociados.")
            
            if respuesta:
                cursor = self.db.conn.cursor()
                cursor.execute("DELETE FROM alumnos WHERE salon_id = ?", (salon_id,))
                cursor.execute("DELETE FROM salones WHERE id = ?", (salon_id,))
                self.db.conn.commit()
                messagebox.showinfo("Éxito", "Salón eliminado correctamente")
                load_classrooms()
        
        def edit_classroom():
            selection = tree.selection()
            if not selection:
                messagebox.showwarning("Advertencia", "Seleccione un salón para editar")
                return
            
            item = selection[0]
            values = tree.item(item, 'values')
            salon_id = values[0]
            
            # Ventana de edición
            edit_window = tk.Toplevel(self.root)
            edit_window.title("Editar Salón")
            edit_window.geometry("400x300")
            edit_window.configure(bg='#f0f0f0')
            
            tk.Label(edit_window, text="Editar Salón", font=('Arial', 16, 'bold'),
                    bg='#f0f0f0').pack(pady=20)
            
            form_frame = tk.Frame(edit_window, bg='#f0f0f0')
            form_frame.pack(pady=10)
            
            tk.Label(form_frame, text="Grado:", font=('Arial', 11), bg='#f0f0f0').grid(row=0, column=0, sticky='e', padx=10, pady=10)
            grado_entry = tk.Entry(form_frame, font=('Arial', 11), width=25)
            grado_entry.insert(0, values[1])
            grado_entry.grid(row=0, column=1, padx=10, pady=10)
            
            tk.Label(form_frame, text="Grupo:", font=('Arial', 11), bg='#f0f0f0').grid(row=1, column=0, sticky='e', padx=10, pady=10)
            grupo_entry = tk.Entry(form_frame, font=('Arial', 11), width=25)
            grupo_entry.insert(0, values[2])
            grupo_entry.grid(row=1, column=1, padx=10, pady=10)
            
            tk.Label(form_frame, text="Especialidad:", font=('Arial', 11), bg='#f0f0f0').grid(row=2, column=0, sticky='e', padx=10, pady=10)
            especialidad_entry = tk.Entry(form_frame, font=('Arial', 11), width=25)
            especialidad_entry.insert(0, values[3])
            especialidad_entry.grid(row=2, column=1, padx=10, pady=10)
            
            tk.Label(form_frame, text="Ciclo Escolar:", font=('Arial', 11), bg='#f0f0f0').grid(row=3, column=0, sticky='e', padx=10, pady=10)
            ciclo_entry = tk.Entry(form_frame, font=('Arial', 11), width=25)
            ciclo_entry.insert(0, values[4])
            ciclo_entry.grid(row=3, column=1, padx=10, pady=10)
            
            def save_changes():
                grado = grado_entry.get().strip()
                grupo = grupo_entry.get().strip()
                especialidad = especialidad_entry.get().strip()
                ciclo = ciclo_entry.get().strip()
                
                if not all([grado, grupo, especialidad, ciclo]):
                    messagebox.showerror("Error", "Todos los campos son obligatorios")
                    return
                
                cursor = self.db.conn.cursor()
                cursor.execute("""
                    UPDATE salones 
                    SET grado = ?, grupo = ?, especialidad = ?, ciclo_escolar = ?
                    WHERE id = ?
                """, (grado, grupo, especialidad, ciclo, salon_id))
                
                # Actualizar también los alumnos
                cursor.execute("""
                    UPDATE alumnos 
                    SET grado = ?, grupo = ?
                    WHERE salon_id = ?
                """, (grado, grupo, salon_id))
                
                self.db.conn.commit()
                messagebox.showinfo("Éxito", "Salón actualizado correctamente")
                edit_window.destroy()
                load_classrooms()
            
            tk.Button(edit_window, text="Guardar", command=save_changes, width=12,
                     font=('Arial', 11, 'bold'), bg='#006400', fg='white').pack(pady=10)
        
        # Botones
        btn_frame = tk.Frame(frame, bg='#f0f0f0')
        btn_frame.pack(pady=10)
        
        tk.Button(btn_frame, text="Editar", command=edit_classroom, width=12,
                 font=('Arial', 11, 'bold'), bg='#FF8C00', fg='white').pack(side='left', padx=5)
        tk.Button(btn_frame, text="Eliminar", command=delete_classroom, width=12,
                 font=('Arial', 11, 'bold'), bg='#DC143C', fg='white').pack(side='left', padx=5)
        tk.Button(btn_frame, text="Actualizar", command=load_classrooms, width=12,
                 font=('Arial', 11, 'bold'), bg='#006400', fg='white').pack(side='left', padx=5)
        tk.Button(btn_frame, text="Volver", command=self.show_main_menu, width=12,
                 font=('Arial', 11, 'bold'), bg='#8B0000', fg='white').pack(side='left', padx=5)
        
        load_classrooms()
    
    def download_records(self):
        cursor = self.db.conn.cursor()
        cursor.execute("""
            SELECT r.id, a.nombre, a.grado || a.grupo as grupo, a.carrera, p.nombre,
                   r.fecha, r.hora_salida, r.hora_regreso, r.tiempo_total
            FROM registros_salidas r
            JOIN alumnos a ON r.alumno_id = a.id
            JOIN profesores p ON r.profesor_id = p.id
            ORDER BY r.fecha DESC, r.hora_salida DESC
        """)
        records = cursor.fetchall()
        
        if not records:
            messagebox.showinfo("Info", "No hay registros para descargar")
            return
        
        # Seleccionar ubicación del archivo
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=f"registros_salidas_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        
        if not file_path:
            return
        
        # Crear archivo Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Registros de Salidas"
        
        # Encabezados
        headers = ['ID', 'Alumno', 'Grupo', 'Carrera', 'Profesor', 'Fecha', 'Hora Salida', 'Hora Regreso', 'Tiempo Total']
        ws.append(headers)
        
        # Estilo para encabezados
        header_fill = PatternFill(start_color="8B0000", end_color="8B0000", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF", size=12)
        
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        # Datos
        for record in records:
            # Convertir tiempo total
            tiempo_seg = record[8] if record[8] else 0
            horas = tiempo_seg // 3600
            minutos = (tiempo_seg % 3600) // 60
            segundos = tiempo_seg % 60
            tiempo_str = f"{horas:02d}:{minutos:02d}:{segundos:02d}"
            
            row_data = list(record[:8]) + [tiempo_str]
            ws.append(row_data)
        
        # Ajustar ancho de columnas
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Guardar archivo
        wb.save(file_path)
        messagebox.showinfo("Éxito", f"Registros descargados exitosamente en:\n{file_path}")
    
    def on_closing(self):
        self.db.close()
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    app = SistemaRegistroSalidas(root)
    root.protocol("WM_DELETE_WINDOW", app.on_closing)
    root.mainloop()