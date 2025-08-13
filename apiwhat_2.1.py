import sqlite3
import requests
import json
from datetime import date, datetime
import tkinter as tk
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, NamedStyle
from tkinter import ttk, messagebox, filedialog, simpledialog
import os

#Variables para DB
db_name= "db1_colaboradores"
table_name= "colaboradores"
nombre= "nombre"
fecha_nacimiento="fecha_nacimiento"
nro_telefono = "nro_telefono"
activo ="activo"

# list_a_enviar
list_a_enviar=[]

#Iniciar la conexion con la DB para poder interacturar con la DB
conexion= sqlite3.connect(f"{db_name}.db")
cursor= conexion.cursor()

#######Se crea la tabla y IF NOT EXISTS sirve para simplemente crear la tabla
conexion.execute(f"""CREATE TABLE IF NOT EXISTS {table_name}(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            {nombre} TEXT NOT NULL,
            {fecha_nacimiento} DATE NOT NULL,
            {nro_telefono} TEXT NOT NULL UNIQUE,
            {activo} BOOLEAN DEFAULT 1 NOT NULL,
            cuenta BOOLEAN DEFAULT 1 NOT NULL
        )""")

#####Función para generar plantilla con ejemplos
def crear_plantilla_carga():
    # Crear ventana invisible de tkinter para el diálogo
    root = tk.Tk()
    root.withdraw()  # Oculta la ventana principal
    root.wm_attributes('-topmost', 1)  # Mantiene el diálogo al frente
    
    # Abrir diálogo para guardar archivo
    ruta_archivo = filedialog.asksaveasfilename(
        title="Guardar plantilla de colaboradores",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")],
        initialfile="plantilla_colaboradores.xlsx"
    )
    
    # Destruir la ventana de tkinter
    root.destroy()
    
    # Si el usuario canceló, salir de la función
    if not ruta_archivo:
        return
    
    try:
        libro = Workbook()
        hoja = libro.active
        hoja.title = "Plantilla para insertar"

        # Columnas referente a DB
        hoja['A1'] = "nombre"
        hoja['B1'] = "fecha_nacimiento"
        hoja['C1'] = "nro_telefono"

        # PreConfigura los estilos
        font_title = Font(bold=True, color="FFFFFF")
        bg_azul = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")

        # Se aplica formato a las celdas
        hoja['A1'].font = font_title
        hoja['A1'].fill = bg_azul
        hoja['B1'].font = font_title
        hoja['B1'].fill = bg_azul
        hoja['C1'].font = font_title
        hoja['C1'].fill = bg_azul

        # Cantidad predefinida de caracteres
        hoja.column_dimensions["A"].width = 25
        hoja.column_dimensions["B"].width = 15
        hoja.column_dimensions["C"].width = 15

        # Filas de ejemplo
        hoja.append(["Juan Pérez", "1990-05-15", "0981234567"])
        hoja.append(["María López", "1985-12-03", "0971234568"])

        # FORMATEO DATOS EN COLUMNAS
        date_style = NamedStyle(name="fecha_personalizada")
        date_style.number_format = "YYYY-MM-DD"

        # Columna fecha
        for fila in range(2, 1000):
            hoja.cell(row=fila, column=2).style = date_style

        # Columna nro_telefono
        for fila in range(2, 1000):
            hoja.cell(row=fila, column=3).number_format = "@"

        # Guardar el archivo en la ubicación seleccionada
        libro.save(ruta_archivo)
        print(f"Plantilla creada exitosamente en: {ruta_archivo}")
            
    except Exception as e:
        print(f"Error al crear la plantilla: {str(e)}")


def validar_datos(nombre_val, fecha_val, telefono_val):
    
    if not nombre_val or not nombre_val.strip():
        return False, "El nombre no puede estar vacío"
    #Valida la fecha
    try:
        # Convertir a string si es necesario
        fecha_str = str(fecha_val).strip()
        if fecha_str == "None" or not fecha_str:
            return False, "La fecha no puede estar vacía"
        
        # Si viene como fecha de excel convertirla
        if isinstance(fecha_val, datetime):
            fecha_str = fecha_val.strftime("%Y-%m-%d")
        
        # Validar formato de fecha
        datetime.strptime(fecha_str, "%Y-%m-%d")
        fecha_validada = fecha_str
    except (ValueError, AttributeError):
        return False, f"La fecha '{fecha_val}' debe estar en formato AAAA-MM-DD"
    
    # Validar teléfono
    telefono_str = str(telefono_val).strip()
    if not telefono_str.isdigit():
        return False, f"El número '{telefono_str}' debe contener solo dígitos"
    
    if len(telefono_str) != 10:
        return False, f"El número '{telefono_str}' debe tener exactamente 10 dígitos"
    
    # Validar que el teléfono no exista en la DB
    conexion = sqlite3.connect(f"{db_name}.db")
    cursor = conexion.cursor()
    cursor.execute(f"SELECT COUNT(*) FROM {table_name} WHERE nro_telefono = ?", (telefono_str,))
    existe = cursor.fetchone()[0]
    conexion.close()
    
    if existe > 0:
        return False, f"El número '{telefono_str}' ya está registrado"
    
    return True, ""


######Funcion para insertar y al inicio llama a validar datos
def insertar_colaborador(nombre_val, fecha_val, telefono_val):

    # Validar datos llamando a la funcion insertar_colaborador
    es_valido, error = validar_datos(nombre_val, fecha_val, telefono_val)
    if not es_valido:
        return False, error
    
    nombre_limpio = nombre_val.strip()
    
    # Convertir fecha si es necesario
    if isinstance(fecha_val, datetime):
        fecha_limpia = fecha_val.strftime("%Y-%m-%d")
    else:
        fecha_limpia = str(fecha_val).strip()
    
    telefono_limpio = str(telefono_val).strip()
    
    # Insertar en base de datos
    try:
        conexion = sqlite3.connect(f"{db_name}.db")
        cursor = conexion.cursor()
        cursor.execute(f"""
            INSERT INTO {table_name} (nombre, fecha_nacimiento, nro_telefono)
            VALUES (?, ?, ?)""", (nombre_limpio, fecha_limpia, telefono_limpio))
        conexion.commit()
        conexion.close()
        return True, "Colaborador insertado correctamente"
    except Exception as e:
        return False, f"Error al insertar en base de datos: {str(e)}"


######Para cargar archivo excel y llama a insertar_colaborador
def cargar_desde_excel(archivo_excel=None):

    # Abrir explorador de windows para seleccionar archivo
    archivo_excel = filedialog.askopenfilename(
        title="Seleccionar archivo Excel con colaboradores",
        filetypes=[("Excel files", "*.xlsx"), ("Excel files", "*.xls"), ("All files", "*.*")]
    )
    
    # Verificar si existe el archivo
    if not os.path.exists(archivo_excel):
        print(f" Error: No se encontró el archivo '{archivo_excel}'")
        return
    
    try:
        # Cargar el archivo Excel
        libro = load_workbook(archivo_excel)
        hoja = libro.active
        
        # Leer datos (empezar desde fila 2, la 1 son encabezados)
        for fila_num in range(2, hoja.max_row + 1):
            # Leer celdas
            celda_nombre = hoja.cell(row=fila_num, column=1)
            celda_fecha = hoja.cell(row=fila_num, column=2)
            celda_telefono = hoja.cell(row=fila_num, column=3)
            
            # Obtener valores
            nombre_excel = celda_nombre.value
            fecha_excel = celda_fecha.value
            telefono_excel = celda_telefono.value
            
            # Saltar filas vacías
            if not nombre_excel and not fecha_excel and not telefono_excel:
                continue
            
            insertar_colaborador(nombre_excel, fecha_excel, telefono_excel)
                
    except Exception as e:
        print(f"❌ Error al leer el archivo Excel: {str(e)}")


###Variable global telefono_sin_cero
def verificar_fecha_estado ():

    hoy = date.today()
    dia_mes_hoy = hoy.strftime("%m-%d")

    cursor.execute(f"""
                SELECT nombre, fecha_nacimiento, activo, SUBSTR(nro_telefono, 2) as telefono_sin_cero FROM {table_name} WHERE strftime('%m-%d', fecha_nacimiento) = ? AND activo = 1
    """, (dia_mes_hoy,)) 
    nombre_fecha_estado = cursor.fetchall()
    #print(nombre_y_fecha)

    if not nombre_fecha_estado:
       print("No hay cumpleaños hoy")
       return []

    global nombre
    for nombre, fecha_nacimiento, activo, nro_telefono in nombre_fecha_estado:
      fecha_nacimiento = datetime.strptime(str(fecha_nacimiento), "%Y-%m-%d").date()

    for nombre, fecha_nacimiento, activo, nro_telefono in nombre_fecha_estado:
        telefono_sin_cero = nro_telefono
        if activo == 1:
            
            #print(f"El cumpleañero {nombre} es un funcionario activo")
            list_a_enviar.append((telefono_sin_cero, nombre))

        else:
            print(f"El cumpleañero {nombre} es un funcionario inactivo")
    
    #print(nombre_fecha_estado)
    #print(list_a_enviar)
    
###Función enviar mensaje con argumento telefono_sin_cero
def enviar_mensaje(phone_remitente, nombre_cumpleaños):
    acces_token = "EAAVWxrtl2F0BPFvxTOyI94tBxapV7HA10umXsBAA6aK07keRz3xbAKZC3gnVuwGiK7JhtqhqpB9uUOemCrOnaVUrgZBP5nbTrsqCm78NF69JxsQKibrtZACyx4ephAhYJMYcZAV5EOho4Wqe5tgME1gJeVP8r7YAMgWJiAZCpWEYnRtyjl8M1CY047IQH0EzfdAioMvSyNTsDOZCvUrQDA9S8gdK0WGRef3xkFpgGH"
    id_api_phone= "779968791859664"
    url_api= f"https://graph.facebook.com/v22.0/{id_api_phone}/messages"
    phone_remitente= f"595{phone_remitente}"
    nombre_a_enviar= nombre_cumpleaños
    headers = {
        'Authorization': f'Bearer {acces_token}',
        'Content-Type': 'application/json'
    }
    
    body = {
            "messaging_product": "whatsapp",
            "to": phone_remitente,
            "type": "text",
            "text": {
                "body": f"¡Hola ! {nombre_a_enviar} \nEn este día tan especial, todo el equipo de CodeStorm te desea un muy feliz cumpleaños 🎂\nQue este nuevo año de vida esté lleno de logros, alegría y momentos inolvidables junto a tus seres queridos.\n¡Pásala genial! ✨\nSaludos cordiales😊\nCodeStrom"
            }
        }

   #Se realiza la fun
    requests.post(url_api, headers=headers, data=json.dumps(body))


def agregar(nombre, fecha_nacimiento, nro_telefono):
    # --- Validar nombre ---
    if not nombre.strip():
        messagebox.showerror("Error", "El nombre no puede estar vacío.")
        return

    # --- Validar fecha ---
    try:
        datetime.strptime(fecha_nacimiento, "%Y-%m-%d")
    except ValueError:
        messagebox.showerror("Error", "La fecha debe estar en formato AAAA-MM-DD y ser válida.")
        return

    # --- Conexión a la base de datos ---
    conexion = sqlite3.connect(f"{db_name}.db")
    cursor = conexion.cursor()

    # --- Validar teléfono ---
    if not nro_telefono.isdigit():
        messagebox.showerror("Error", "El número debe contener solo dígitos.")
        conexion.close()
        return
    if len(nro_telefono) != 10:
        messagebox.showerror("Error", "El número debe tener exactamente 10 dígitos.")
        conexion.close()
        return

    # Validar que no exista ya
    cursor.execute(f"SELECT COUNT(*) FROM {table_name} WHERE nro_telefono = ?", (nro_telefono,))
    existe = cursor.fetchone()[0]
    if existe > 0:
        messagebox.showerror("Error", "Este número ya fue registrado. Ingresa uno diferente.")
        conexion.close()
        return

    # Insertar en base de datos
    cursor.execute(f"""
        INSERT INTO {table_name} (nombre, fecha_nacimiento, nro_telefono)
        VALUES (?, ?, ?)""", (nombre, fecha_nacimiento, nro_telefono))
    conexion.commit()
    conexion.close()

    messagebox.showinfo("Éxito", "✅ Contacto guardado correctamente.")


def abrir_ventana_agregar():
    def guardar():
        nombre = entry_nombre.get().strip()
        fecha = entry_fecha.get().strip()
        telefono = entry_telefono.get().strip()

        agregar(nombre, fecha, telefono)
        root.destroy()

    root = tk.Toplevel()
    root.title("Agregar Funcionario")
    root.geometry("300x200")

    tk.Label(root, text="Nombre y Apellido:").pack()
    entry_nombre = tk.Entry(root)
    entry_nombre.pack()

    tk.Label(root, text="Fecha de Nacimiento (AAAA-MM-DD):").pack()
    entry_fecha = tk.Entry(root)
    entry_fecha.pack()

    tk.Label(root, text="Número de Celular:").pack()
    entry_telefono = tk.Entry(root)
    entry_telefono.pack()
    tk.Button(root, text="Guardar", command=guardar).pack(pady=10)

def ejecutar_app ():
    verificar_fecha_estado()
    print(list_a_enviar)
    for nro, nombre_a_enviar in list_a_enviar:
        enviar_mensaje(nro, nombre_a_enviar)


def dar_de_baja():
    # Pedir ID con ventana emergente simple
    nro_funcionario = simpledialog.askstring("Dar de baja", "Ingrese el telefono del funcionario a dar de baja:")
    if nro_funcionario is None:  # Usuario canceló
        return

    if not nro_funcionario.isdigit():
        messagebox.showerror("Error", "Telefono inválido. Debe ser un número.")
        return

    conexion = sqlite3.connect(f"{db_name}.db")
    cursor = conexion.cursor()

    # Buscar funcionario con ese ID
    cursor.execute(f"SELECT nombre, {nro_telefono} FROM {table_name} WHERE {nro_telefono} = ?", (nro_funcionario,))
    resultado = cursor.fetchone()

    if resultado is None:
        messagebox.showerror("Error", "ID no existe.")
        conexion.close()
        return

    nombre, activo = resultado

    if activo == 0:
        messagebox.showinfo("Info", f"{nombre} ya está dado de baja.")
        conexion.close()
        return

    # Actualizar activo a 0 (baja)
    cursor.execute(f"UPDATE {table_name} SET activo = 0 WHERE {nro_telefono} = ?", (nro_funcionario,))
    conexion.commit()
    conexion.close()

    messagebox.showinfo("Éxito", f"{nombre} ha sido dado de baja.")



main_window = tk.Tk()
main_window.title("AutoBirthDay")
main_window.resizable(False, False)
main_window.geometry("850x250")  # ancho x alto

frame_titulo = tk.Frame(main_window, bg="lightblue", height=60)
frame_titulo.pack(fill="x", pady=5)  # fill="x" hace que se extienda horizontalmente
frame_titulo.pack_propagate(False)  # Mantiene la altura fija

titulo = tk.Label(frame_titulo, text="CodeStorm", font=("Arial", 16, "bold"), bg="lightblue")
titulo.pack(pady=15)

# Frame del medio
frame_medio = tk.Frame(main_window, bg="lightgray", padx=20, pady=15)
frame_medio.pack(fill="both", expand=True, pady=5)

#Frama de botones
frame_botones = tk.Frame(frame_medio, bg="white", height=150)
frame_botones.pack(fill="x", side="top", pady=30)
frame_botones.pack_propagate(False)


#Verificar cumpleaños
btn_verify_cumple = tk.Button(frame_botones, text="Verificar Cumpleaños", command=ejecutar_app, bg="green", fg="white")
btn_verify_cumple.pack(side="left", padx=25, pady=20)


#Boton Generar planilla excel
btn_generar_plantilla = tk.Button(frame_botones, text="Generar plantilla", command=crear_plantilla_carga, bg="green", fg="white")
btn_generar_plantilla.pack(side="left", padx=25, pady=20)


#Boton cargar planilla excel
btn_cargar_plantilla = tk.Button(frame_botones, text="Cargar plantilla", command=cargar_desde_excel, bg="green", fg="white")
btn_cargar_plantilla.pack(side="left", padx=25, pady=20)


#Boton cargar planilla excel
btn_cargar_plantilla = tk.Button(frame_botones, text="Agregar Funcionario", command=abrir_ventana_agregar, bg="green", fg="white")
btn_cargar_plantilla.pack(side="left", padx=25, pady=20)

#Boton cargar planilla excel
btn_cargar_plantilla = tk.Button(frame_botones, text="Dar de baja Funcionario", command=dar_de_baja, bg="green", fg="white")
btn_cargar_plantilla.pack(side="left", padx=25, pady=20)

main_window.mainloop()