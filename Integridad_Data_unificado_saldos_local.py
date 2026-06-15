# -*- coding: utf-8 -*-
"""
Created on Thu Dec 18 10:57:50 2025

@author: mrisso
"""

import pandas as pd
import requests
from datetime import datetime
from datetime import date
import warnings
from datetime import datetime, timedelta, date
from office365.runtime.auth.client_credential import ClientCredential
from office365.sharepoint.client_context import ClientContext
import io
import time

warnings.simplefilter(action='ignore')

# --- CONFIGURACIÓN DE REINTENTOS --- ##
MAX_RETRIES = 3 
RETRY_DELAY = 60 # Segundos de espera entre intentos
success = False
se_cayo_en_lectura_df = False
attempts = 0
# ------------------------------------------------------------------------------------------------ #

def get_graph_token(tenant_id: str, client_id: str, client_secret: str) -> str:
    url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
    data = {
        "client_id": client_id,
        "client_secret": client_secret,
        "grant_type": "client_credentials",
        "scope": "https://graph.microsoft.com/.default",
    }
    r = requests.post(url, data=data, timeout=60)
    r.raise_for_status()
    return r.json()["access_token"]

def read_excel_graph_to_df(tenant_id, client_id,client_secret,drive_id,item_id,sheet_name=0,chunk_size: int = 1024 * 1024,**read_excel_kwargs):
    token = get_graph_token(tenant_id, client_id, client_secret)

    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
    headers = {"Authorization": f"Bearer {token}"}

    # Descargar a MEMORIA (no a disco) en chunks
    buf = io.BytesIO()
    with requests.get(url, headers=headers, stream=True, timeout=300, allow_redirects=True) as r:
        r.raise_for_status()
        for chunk in r.iter_content(chunk_size=chunk_size):
            if chunk:
                buf.write(chunk)

    buf.seek(0)  # ahora sí es seekable
    return pd.read_excel(buf, engine="openpyxl", sheet_name=sheet_name, **read_excel_kwargs)


    

def enviar_correo_exito_diffdata (cantidad_registros_discocompartido, cantidad_registros_sharepoint, suma_columna_saldo_contable_discocompartido, suma_columna_saldo_contable_sharepoint, suma_columna_saldo_disponible_discocompartido, suma_columna_saldo_disponible_sharepoint, suma_columna_saldo_retenciones_discocompartido, suma_columna_saldo_retenciones_sharepoint, suma_columna_cuenta_discocompartido, suma_columna_cuenta_sharepoint):

    import requests
    import base64
    from datetime import datetime, timedelta
    from dateutil.relativedelta import relativedelta
    
    # ==== CONFIGURACIÓN ====
    tenant_id = ""
    client_id = ""
    client_secret = ""
    
    # Buzón desde el cual se enviará el correo
    sender_email = ""
    
    # Obtener la fecha para adjuntar en el cuerpo del correo #
    hoy = datetime.today()
    
    
    # ==== Obtener token (client_credentials) ====
    def get_access_token():
        url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        data = {
            "client_id": client_id,
            "scope": "https://graph.microsoft.com/.default",
            "client_secret": client_secret,
            "grant_type": "client_credentials"
        }
    
        response = requests.post(url, data=data)
        response.raise_for_status()
        return response.json()["access_token"]
    
    
    # ==== Convertir archivo a base64 ====
    def file_to_base64(path):
        with open(path, "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")
    
    
    # ==== Enviar correo con adjuntos, CC, BCC ====
    def send_email(access_token):
        url = f"https://graph.microsoft.com/v1.0/users/{sender_email}/sendMail"
    
        
    
        email_message = {
            "message": {
                "subject": f"",
                "body": {
                    "contentType": "HTML",
                    "content":   f"""
                <p>Estimados,</p>

                <p>
                Se informa que el Script de Integridad de Datos de Saldos se ha ejecutado de forma exitosa el día {hoy},identificando diferencias en los datos, tanto en origen como en destino.
                </p>

                <p><strong>Resultados de validación:</strong></p>

                <p>• Cantidad registros Disco Compartido: <strong>{cantidad_registros_discocompartido}</strong></p>
                <p>• Cantidad registros SharePoint: <strong>{cantidad_registros_sharepoint}</strong></p>

                <p>• Suma saldo contable Disco Compartido: <strong>{suma_columna_saldo_contable_discocompartido}</strong></p>
                <p>• Suma saldo contable SharePoint: <strong>{suma_columna_saldo_contable_sharepoint}</strong></p>

                <p>• Suma saldo disponible Disco Compartido: <strong>{suma_columna_saldo_disponible_discocompartido}</strong></p>
                <p>• Suma saldo disponible SharePoint: <strong>{suma_columna_saldo_disponible_sharepoint}</strong></p>

                <p>• Suma saldo retenciones Disco Compartido: <strong>{suma_columna_saldo_retenciones_discocompartido}</strong></p>
                <p>• Suma saldo retenciones SharePoint: <strong>{suma_columna_saldo_retenciones_sharepoint}</strong></p>

                <p>• Suma cuenta Disco Compartido: <strong>{suma_columna_cuenta_discocompartido}</strong></p>
                <p>• Suma cuenta SharePoint: <strong>{suma_columna_cuenta_sharepoint}</strong></p>

                <p>Saludos cordiales,<br>
                Sistema de Control de Integridad</p>
                """
                },
                "toRecipients": [
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}}
                ],
                "ccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "bccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "attachments": []
            },
            "saveToSentItems": "true"
        }
    
        headers = {
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json"
        }
    
        response = requests.post(url, headers=headers, json=email_message)
        response.raise_for_status()
    
        print("Correo enviado exitosamente")
        
    token = get_access_token()
    send_email(token)  
    
def enviar_correo_exitoso (cantidad_registros_discocompartido, cantidad_registros_sharepoint, suma_columna_saldo_contable_discocompartido, suma_columna_saldo_contable_sharepoint, suma_columna_saldo_disponible_discocompartido, suma_columna_saldo_disponible_sharepoint, suma_columna_saldo_retenciones_discocompartido, suma_columna_saldo_retenciones_sharepoint, suma_columna_cuenta_discocompartido, suma_columna_cuenta_sharepoint):

    import requests
    import base64
    from datetime import datetime, timedelta
    from dateutil.relativedelta import relativedelta
    
    # ==== CONFIGURACIÓN ====
    tenant_id = ""
    client_id = ""
    client_secret = ""
    
    # Buzón desde el cual se enviará el correo
    sender_email = ""
    
    # Obtener la fecha para adjuntar en el cuerpo del correo #
    hoy = datetime.today()
    
    
    # ==== Obtener token (client_credentials) ====
    def get_access_token():
        url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        data = {
            "client_id": client_id,
            "scope": "https://graph.microsoft.com/.default",
            "client_secret": client_secret,
            "grant_type": "client_credentials"
        }
    
        response = requests.post(url, data=data)
        response.raise_for_status()
        return response.json()["access_token"]
    
    
    # ==== Convertir archivo a base64 ====
    def file_to_base64(path):
        with open(path, "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")
    
    
    # ==== Enviar correo con adjuntos, CC, BCC ====
    def send_email(access_token):
        url = f"https://graph.microsoft.com/v1.0/users/{sender_email}/sendMail"
    
        
    
        email_message = {
            "message": {
                "subject": f"",
                "body": {
                    "contentType": "HTML",
                    "content":   f"""
                <p>Estimados,</p>

                <p>
                Se informa que el Script de Integridad de Datos de Saldos se ha ejecutado de forma exitosa el día {hoy},no encontrando diferencias en la data.
                </p>

                <p><strong>Resultados de validación:</strong></p>

                <p>• Cantidad registros Disco Compartido: <strong>{cantidad_registros_discocompartido}</strong></p>
                <p>• Cantidad registros SharePoint: <strong>{cantidad_registros_sharepoint}</strong></p>

                <p>• Suma saldo contable Disco Compartido: <strong>{suma_columna_saldo_contable_discocompartido}</strong></p>
                <p>• Suma saldo contable SharePoint: <strong>{suma_columna_saldo_contable_sharepoint}</strong></p>

                <p>• Suma saldo disponible Disco Compartido: <strong>{suma_columna_saldo_disponible_discocompartido}</strong></p>
                <p>• Suma saldo disponible SharePoint: <strong>{suma_columna_saldo_disponible_sharepoint}</strong></p>

                <p>• Suma saldo retenciones Disco Compartido: <strong>{suma_columna_saldo_retenciones_discocompartido}</strong></p>
                <p>• Suma saldo retenciones SharePoint: <strong>{suma_columna_saldo_retenciones_sharepoint}</strong></p>

                <p>• Suma cuenta Disco Compartido: <strong>{suma_columna_cuenta_discocompartido}</strong></p>
                <p>• Suma cuenta SharePoint: <strong>{suma_columna_cuenta_sharepoint}</strong></p>

                <p>Saludos cordiales,<br>
                Sistema de Control de Integridad</p>
                """
                },
                "toRecipients": [
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}}
                ],
                "ccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "bccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "attachments": []
            },
            "saveToSentItems": "true"
        }
    
        headers = {
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json"
        }
    
        response = requests.post(url, headers=headers, json=email_message)
        response.raise_for_status()
    
        print("Correo enviado exitosamente")
        
    token = get_access_token()
    send_email(token) 
    
def enviar_correo_fracaso(e):

    import requests
    import base64
    from datetime import datetime, timedelta
    from dateutil.relativedelta import relativedelta
    
    # ==== CONFIGURACIÓN ====
    tenant_id = ""
    client_id = ""
    client_secret = ""
    
    # Buzón desde el cual se enviará el correo
    sender_email = ""
    
    # Obtener la fecha para adjuntar en el cuerpo del correo #
    hoy = datetime.today()
    
    
    # ==== Obtener token (client_credentials) ====
    def get_access_token():
        url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        data = {
            "client_id": client_id,
            "scope": "https://graph.microsoft.com/.default",
            "client_secret": client_secret,
            "grant_type": "client_credentials"
        }
    
        response = requests.post(url, data=data)
        response.raise_for_status()
        return response.json()["access_token"]
    
    
    # ==== Convertir archivo a base64 ====
    def file_to_base64(path):
        with open(path, "rb") as f:
            return base64.b64encode(f.read()).decode("utf-8")
    
    
    # ==== Enviar correo con adjuntos, CC, BCC ====
    def send_email(access_token):
        url = f"https://graph.microsoft.com/v1.0/users/{sender_email}/sendMail"
    
        
    
        email_message = {
            "message": {
                "subject": f"",
                "body": {
                    "contentType": "HTML",
                    "content":   f"""
                <p>Estimados,</p>

                <p>
                Se informa que el Script de Integridad de Datos de Saldos se ha ejecutado de forma errónea el día {hoy},presentando el siguiente error {e}.
                </p>

                """
                },
                "toRecipients": [
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}},
                    {"emailAddress": {"address": ""}}
                ],
                "ccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "bccRecipients": [
                    {"emailAddress": {"address": ""}}
                ],
                "attachments": []
            },
            "saveToSentItems": "true"
        }
    
        headers = {
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json"
        }
    
        response = requests.post(url, headers=headers, json=email_message)
        response.raise_for_status()
    
        print("Correo enviado exitosamente")
        
    token = get_access_token()
    send_email(token)  

#############Lógica que rescata los valores del origen (Disco compartido)##############    
def integridad_data_disco_compartido():
       
    table_name = ""
    drive_id = ""
    item_id = ""
    tenant = ""
    client_id = ""
    client_secret = ""
    url_token = f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token"
    data = {
        "client_id": client_id,
        "client_secret": client_secret,
        "grant_type": "client_credentials",
        "scope": "https://graph.microsoft.com/.default"
    }
    
    token = requests.post(url_token, data=data).json()["access_token"]
    
    # -------------------------------------------------------------------
    # CREAR SESIÓN PERSISTENTE (OBLIGATORIO PARA EVITAR 504)
    # -------------------------------------------------------------------
    
    session_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/workbook/createSession"
    
    session_resp = requests.post(
        session_url,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json"
        },
        json={"persistChanges": True}
    )
    
    session_id = session_resp.json()["id"]
    
    # agregar la sesión a los headers
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
        "workbook-session-id": session_id
    }
    
    # -------------------------------------------------------------------
    # DATOS A INSERTAR (MÚLTIPLES FILAS AL MISMO TIEMPO)
    # -------------------------------------------------------------------
    print("Ejecutando tarea programada...")
    ##Obtener la fecha actual para rescatar el archivo correcto##
    hoy = datetime.now()
    fecha_actual = date.today()
    fecha_actual = fecha_actual.isoformat()
    nombre_archivo = hoy.strftime("%Y%d%m")
    year_actual = hoy.strftime("%Y")
    year_month_actual = hoy.strftime("%Y-%m")
    ##Leer el archivo excel##
    ruta_base = r""
    file_path = fr"{ruta_base}\{year_actual}\{year_month_actual}\{nombre_archivo}.xlsx"
    df = pd.read_excel(file_path)
    
    
    cant_registros = 0
    suma_columna_saldo_contable = 0
    suma_columna_saldo_disponible = 0
    suma_columna_retenciones = 0
    suma_columna_cuenta = 0
    
    list_of_lists = []
    data_enviar = []
    columnas = ['', '', '', '', '']
    
    for _, fila in df[columnas].iterrows():
        
        
        if fila.isnull().all():
            break
        
        if pd.isna(fila[""]):
            fila[""] = 0
            
        if pd.isna(fila[""]):
            fila[""] = 0
            
        if pd.isna(fila[""]):
            fila[""] = 0
            
        if pd.isna(fila[""]):
            fila[""] = 0
            
        if pd.isna(fila[""]):
            fila[""] = 0
            
        
            
        fila = fila.tolist()
        
        cant_registros += 1
        suma_columna_saldo_contable += fila[2]
        suma_columna_saldo_disponible += fila[3]
        suma_columna_retenciones += fila[4]
        suma_columna_cuenta += fila[1]
        
    
    data_enviar.append("")
    data_enviar.append(cant_registros)
    data_enviar.append(suma_columna_saldo_contable)
    data_enviar.append(suma_columna_saldo_disponible)
    data_enviar.append(suma_columna_retenciones)
    data_enviar.append(suma_columna_cuenta)
    data_enviar.append(fecha_actual)
    list_of_lists.append(data_enviar)
    
        
    
    body = {"values": list_of_lists}
    
    # -------------------------------------------------------------------
    # APPEND AL FINAL DE LA TABLA — MODO MASIVO
    # -------------------------------------------------------------------
    
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/workbook/tables('{table_name}')/rows/add"
    
    resp = requests.post(url, headers=headers, json=body)
    
def actualizar_lista_scripts_punto_control(identificador):
    
    ahora = datetime.now()
    
    fecha_str = ahora.strftime("%d/%m/%Y %H:%M:%S")
    # URL del sitio de SharePoint
    site_url = ""
    
    # Datos de la app registrada en Azure
    client_id = ""
    client_secret = ""
    
    # Autenticación
    credentials = ClientCredential(client_id, client_secret)
    ctx = ClientContext(site_url).with_credentials(credentials)
    
    #List name
    list_name = ""
    
    list_obj = ctx.web.lists.get_by_title(list_name)
    
    
    item = list_obj.get_item_by_id(identificador)  
    ctx.load(item)
    ctx.execute_query()
    
    # Actualizar columnas
    item.set_property("HoraP_x002e_Control", fecha_str)# Fecha actual
    item.update()
    ctx.execute_query()
    
def integridad_data_sharepoint():
    
    fecha_formateada_hoy = date.today().strftime("%Y-%m-%d")
    fecha_actual = date.today()
    fecha_actual = fecha_actual.isoformat()
    
    def get_graph_token(tenant_id, client_id, client_secret):
        url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        data = {
            "client_id": client_id,
            "client_secret": client_secret,
            "grant_type": "client_credentials",
            "scope": "https://graph.microsoft.com/.default",
        }
        r = requests.post(url, data=data, timeout=60)
        r.raise_for_status()
        return r.json()["access_token"]
    
    def read_excel_graph_to_df(tenant_id, client_id ,client_secret, drive_id, item_id,sheet_name=0,chunk_size = 1024 * 1024,**read_excel_kwargs):
        token = get_graph_token(tenant_id, client_id, client_secret)
    
        url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
        headers = {"Authorization": f"Bearer {token}"}
    
        # Descargar a MEMORIA (no a disco) en chunks
        buf = io.BytesIO()
        with requests.get(url, headers=headers, stream=True, timeout=300, allow_redirects=True) as r:
            r.raise_for_status()
            for chunk in r.iter_content(chunk_size=chunk_size):
                if chunk:
                    buf.write(chunk)
    
        buf.seek(0)  # ahora sí es seekable
        return pd.read_excel(buf, engine="openpyxl", sheet_name=sheet_name, **read_excel_kwargs)
    
    
    # --- uso ---
    TENANT_ID = ""
    CLIENT_ID = ""
    CLIENT_SECRET = ""
    DRIVE_ID = ""
    ITEM_ID = ""
    
    df = read_excel_graph_to_df(TENANT_ID, CLIENT_ID, CLIENT_SECRET,DRIVE_ID, ITEM_ID,sheet_name="")
    
    df = df[df[""] == fecha_formateada_hoy]
    
    list_of_lists = []
    data_enviar = []
    columnas = ['', '', '', '']
    
    cant_registros = 0
    suma_columna_saldo_contable = 0
    suma_columna_saldo_disponible = 0
    suma_columna_retenciones = 0
    suma_columna_cuenta = 0
    
    for _, fila in df[columnas].iterrows():
        
        
        if fila.isnull().all():
            break
        
            
        if pd.isna(fila[""]):
            fila[""] = 0
            
        if pd.isna(fila[""]):
            fila[""] = 0
            
        if pd.isna(fila[""]):
            fila[""] = 0
            
        if pd.isna(fila[""]):
            fila[""] = 0
            
        
            
        fila = fila.tolist()
        
        cant_registros += 1
        suma_columna_saldo_contable += fila[1]
        suma_columna_saldo_disponible += fila[2]
        suma_columna_retenciones += fila[3]
        suma_columna_cuenta += fila[0]
        
    data_enviar.append("")
    data_enviar.append(cant_registros)
    data_enviar.append(suma_columna_saldo_contable)
    data_enviar.append(suma_columna_saldo_disponible)
    data_enviar.append(suma_columna_retenciones)
    data_enviar.append(suma_columna_cuenta)
    data_enviar.append(fecha_actual)
    list_of_lists.append(data_enviar)
    
    table_name = ""
    # Valores de la conexión
    drive_id = ""
    item_id = ""
    tenant = ""
    client_id = ""
    client_secret = ""
    
    url_token = f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token"
    data = {
        "client_id": client_id,
        "client_secret": client_secret,
        "grant_type": "client_credentials",
        "scope": "https://graph.microsoft.com/.default"
    }
    
    token = requests.post(url_token, data=data).json()["access_token"]
    
    # -------------------------------------------------------------------
    # CREAR SESIÓN PERSISTENTE (OBLIGATORIO PARA EVITAR 504)
    # -------------------------------------------------------------------
    
    session_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/workbook/createSession"
    
    session_resp = requests.post(
        session_url,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json"
        },
        json={"persistChanges": True}
    )
    
    session_id = session_resp.json()["id"]
    
    # agregar la sesión a los headers
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
        "workbook-session-id": session_id
    }
    
    # -------------------------------------------------------------------
    # DATOS A INSERTAR (MÚLTIPLES FILAS AL MISMO TIEMPO)
    # -------------------------------------------------------------------
    
    body = {"values": list_of_lists}
    
    # -------------------------------------------------------------------
    # APPEND AL FINAL DE LA TABLA — MODO MASIVO
    # -------------------------------------------------------------------
    
    url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/workbook/tables('{table_name}')/rows/add"
    
    resp = requests.post(url, headers=headers, json=body)
    
    
def verificar_integridad_y_avisar(success, se_cayo_en_lectura_df):

    fecha_formateada_hoy = date.today().strftime("%Y-%m-%d")
    fecha_actual = date.today()
    fecha_actual = fecha_actual.isoformat()
    
    # --- uso ---
    TENANT_ID = ""
    CLIENT_ID = ""
    CLIENT_SECRET = ""
    DRIVE_ID = ""
    ITEM_ID = ""
    
    try:
        
        df = read_excel_graph_to_df(TENANT_ID, CLIENT_ID, CLIENT_SECRET,DRIVE_ID, ITEM_ID,sheet_name="")
        
        time.sleep(10)
        
        df_1 = df[(df[""] == "") & (df[""] == fecha_actual)]
        
        time.sleep(10)
     
        df_2 = df[(df[""] == "") & (df[""] == fecha_actual)]
        
        time.sleep(10)
        
        cantidad_registros_discocompartido = df_1[""].values[0]
        cantidad_registros_sharepoint = df_2[""].values[0]
        
        suma_columna_saldo_contable_discocompartido = df_1[""].values[0]
        suma_columna_saldo_contable_sharepoint = df_2[""].values[0]
        
        suma_columna_saldo_disponible_discocompartido = df_1[""].values[0]
        suma_columna_saldo_disponible_sharepoint = df_2[""].values[0]
        
        suma_columna_saldo_retenciones_discocompartido = df_1[""].values[0]
        suma_columna_saldo_retenciones_sharepoint = df_2[""].values[0]
        
        suma_columna_cuenta_discocompartido = df_1[""].values[0]
        suma_columna_cuenta_sharepoint = df_2[""].values[0]
        
    except Exception as e:
        
        se_cayo_en_lectura_df = True
        print("pasoxaca")
        return success, se_cayo_en_lectura_df
    
    
    if cantidad_registros_discocompartido == cantidad_registros_sharepoint and suma_columna_saldo_contable_discocompartido == suma_columna_saldo_contable_sharepoint and suma_columna_saldo_disponible_discocompartido == suma_columna_saldo_disponible_sharepoint and suma_columna_saldo_retenciones_discocompartido == suma_columna_saldo_retenciones_sharepoint and suma_columna_cuenta_discocompartido == suma_columna_cuenta_sharepoint:
        
        identificador = 2
        actualizar_lista_scripts_punto_control(identificador)
        enviar_correo_exitoso(cantidad_registros_discocompartido, cantidad_registros_sharepoint, suma_columna_saldo_contable_discocompartido, suma_columna_saldo_contable_sharepoint, suma_columna_saldo_disponible_discocompartido, suma_columna_saldo_disponible_sharepoint, suma_columna_saldo_retenciones_discocompartido, suma_columna_saldo_retenciones_sharepoint, suma_columna_cuenta_discocompartido, suma_columna_cuenta_sharepoint)
        
        print("Validada la data por cantidad de datos y suma de columnas correspondientes")
        
        success = True
        return success, se_cayo_en_lectura_df
        
    else:
        
        enviar_correo_exito_diffdata(cantidad_registros_discocompartido, cantidad_registros_sharepoint, suma_columna_saldo_contable_discocompartido, suma_columna_saldo_contable_sharepoint, suma_columna_saldo_disponible_discocompartido, suma_columna_saldo_disponible_sharepoint, suma_columna_saldo_retenciones_discocompartido, suma_columna_saldo_retenciones_sharepoint, suma_columna_cuenta_discocompartido, suma_columna_cuenta_sharepoint)
        
        print("No cuadra la cantidad de datos, pero aún así se ejecutó correctamente el Script")
        success = True
        return success, se_cayo_en_lectura_df
    

        
if __name__ == "__main__":
    
    while attempts < MAX_RETRIES and not success:
        
        try:
            
            if not se_cayo_en_lectura_df:
        
                integridad_data_disco_compartido()
                
                integridad_data_sharepoint()
                
                success, se_cayo_en_lectura_df = verificar_integridad_y_avisar(success, se_cayo_en_lectura_df)
                
            else:
                
                success, se_cayo_en_lectura_df = verificar_integridad_y_avisar(success, se_cayo_en_lectura_df)
                
                
        except Exception as e:
            
            attempts += 1
            
            print(e)
            
            if attempts < MAX_RETRIES:
                time.sleep(RETRY_DELAY)
                print(f"Intentado el intento, {attempts}")
                
            else:
                print(f"No se pudo ejecutar por algún motivo, presentando el error {e}")
                enviar_correo_fracaso(e)
                
                
            
        
        
        
        
        
        
    
    
        
        
        

        
        

    
    