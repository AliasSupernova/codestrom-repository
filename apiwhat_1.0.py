import sqlite3
import requests
import json
from datetime import date, datetime

db_name= "db1_colaboradores"
table_name= "colaboradores"
#Variables para DB
nombre= "nombre"
fecha_nacimiento="fecha_nacimiento"
nro_telefono = "nro_telefono"
activo ="activo"
#global list_a_enviar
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
            
            print(f"El cumpleañero {nombre} es un funcionario activo")
            list_a_enviar.append((telefono_sin_cero, nombre))

        else:
            print(f"El cumpleañero {nombre} es un funcionario inactivo")
    
    #print(nombre_fecha_estado)
    print(list_a_enviar)
    
verificar_fecha_estado()
###Función enviar mensaje con argumento telefono_sin_cero
def enviar_mensaje(phone_remitente, nombre_cumpleaños):
    acces_token = "EAAVWxrtl2F0BPFvxTOyI94tBxapV7HA10umXsBAA6aK07keRz3xbAKZC3gnVuwGiK7JhtqhqpB9uUOemCrOnaVUrgZBP5nbTrsqCm78NF69JxsQKibrtZACyx4ephAhYJMYcZAV5EOho4Wqe5tgME1gJeVP8r7YAMgWJiAZCpWEYnRtyjl8M1CY047IQH0EzfdAioMvSyNTsDOZCvUrQDA9S8gdK0WGRef3xkFpgGH"
    id_api_phone= "779968791859664"
    url_api= f"https://graph.facebook.com/v22.0/{id_api_phone}/messages"
    phone_remitente= f"595{nro}"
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
                "body": f"¡Hola ! {nombre_a_enviar} \nEn este día tan especial, todo el equipo de CodeStorm te desea un muy feliz cumpleaños 🎂\nQue este nuevo año de vida esté lleno de logros, alegría y momentos inolvidables junto a tus seres queridos.\n¡Pásala genial! ✨\nSaludos cordiales😊\nCodeStrom\nMENSAJE DESDE PROGRAMADOR DE TAREAS"
            }
        }

   #Se realiza la fun
    ejecutar_api= requests.post(url_api, headers=headers, data=json.dumps(body))

for nro, nombre_a_enviar in list_a_enviar:
    
    enviar_mensaje(nro, nombre_a_enviar)