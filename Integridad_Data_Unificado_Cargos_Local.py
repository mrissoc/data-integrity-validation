# -*- coding: utf-8 -*-
"""
Created on Fri Dec 19 12:50:30 2025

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

# --- CONFIGURACIÓN DE REINTENTOS ---
MAX_RETRIES = 3 
RETRY_DELAY = 60 # Segundos de espera entre intentos
success = False
attempts = 0
# ------------------------------------------------------------------------------------------------ #
def enviar_correo_exito_diffdata(cantidad_registros_discocompartido, cantidad_registros_sharepoint, suma_columna_cantidad_pagos_discocompartido, suma_columna_cantidad_pagos_sharepoint, suma_columna_MontoaPagar_discocompartido, suma_columna_MontoaPagar_sharepoint, suma_columna_MM_discocompartido, suma_columna_MM_sharepoint, suma_columna_nroGP_discocompartido, suma_columna_nroGP_sharepoint, suma_columna_secuencia_discocompartido, suma_columna_secuencia_sharepoint, suma_columna_codigoproceso_discocompartido, suma_columna_codigoproceso_sharepoint, suma_columna_IdctaBanco_discocompartido, suma_columna_IdctaBanco_sharepoint, suma_columna_hoy_discocompartido, suma_columna_hoy_sharepoint):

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
                    <p>Estimados</p>
                    
                    <p>Se informa que el Script de Validación de Data Cargos no ha encontrado igualdad, identificando diferencias en los datos, tanto en origen como en destino </p>
                    
                    <p><strong>Resultados de validación:</strong></p>
    
                    <p>• Cantidad registros Disco Compartido: <strong>{cantidad_registros_discocompartido}</strong></p>
                    <p>• Cantidad registros SharePoint: <strong>{cantidad_registros_sharepoint}</strong></p>
    
                    <p>• Suma Columna Cantidad de Pagos Disco Compartido: <strong>{suma_columna_cantidad_pagos_discocompartido}</strong></p>
                    <p>• Suma Columna Cantidad de Pagos SharePoint: <strong>{suma_columna_cantidad_pagos_sharepoint}</strong></p>
    
                    <p>• Suma Columna Monto a Pagar Disco Compartido: <strong>{suma_columna_MontoaPagar_discocompartido}</strong></p>
                    <p>• Suma Columna Monto a Pagar SharePoint: <strong>{suma_columna_MontoaPagar_sharepoint}</strong></p>
    
                    <p>• Suma Columna MM$ Disco Compartido: <strong>{suma_columna_MM_discocompartido}</strong></p>
                    <p>• Suma Columna MM$ SharePoint: <strong>{suma_columna_MM_sharepoint}</strong></p>
    
                    <p>• Suma Columna nro. G/P Disco Compartido: <strong>{suma_columna_nroGP_discocompartido}</strong></p>
                    <p>• Suma Columna nro. G/P SharePoint: <strong>{suma_columna_nroGP_sharepoint}</strong></p>
    
                    <p>• Suma Columna Secuencia Disco Compartido: <strong>{suma_columna_secuencia_discocompartido}</strong></p>
                    <p>• Suma Columna Secuencia SharePoint: <strong>{suma_columna_secuencia_sharepoint}</strong></p>
    
                    <p>• Suma Columna Código Proceso Disco Compartido: <strong>{suma_columna_codigoproceso_discocompartido}</strong></p>
                    <p>• Suma Columna Código Proceso SharePoint: <strong>{suma_columna_codigoproceso_sharepoint}</strong></p>
    
                    <p>• Suma Columna Id. cta. Banco Disco Compartido: <strong>{suma_columna_IdctaBanco_discocompartido}</strong></p>
                    <p>• Suma Columna Id. cta. Banco SharePoint: <strong>{suma_columna_IdctaBanco_sharepoint}</strong></p>
    
                    <p>• Suma Columna HOY Disco Compartido: <strong>{suma_columna_hoy_discocompartido}</strong></p>
                    <p>• Suma Columna HOY SharePoint: <strong>{suma_columna_hoy_sharepoint}</strong></p>
    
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
    
def enviar_correo_exitoso (cantidad_registros_discocompartido, cantidad_registros_sharepoint, suma_columna_cantidad_pagos_discocompartido, suma_columna_cantidad_pagos_sharepoint, suma_columna_MontoaPagar_discocompartido, suma_columna_MontoaPagar_sharepoint, suma_columna_MM_discocompartido, suma_columna_MM_sharepoint, suma_columna_nroGP_discocompartido, suma_columna_nroGP_sharepoint, suma_columna_secuencia_discocompartido, suma_columna_secuencia_sharepoint, suma_columna_codigoproceso_discocompartido, suma_columna_codigoproceso_sharepoint, suma_columna_IdctaBanco_discocompartido, suma_columna_IdctaBanco_sharepoint, suma_columna_hoy_discocompartido, suma_columna_hoy_sharepoint):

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
                Se informa que el Script de Integridad de Datos de Cargos se ha ejecutado de forma exitosa el día {hoy}, no encontrando diferencia en la data.
                </p>

                <p><strong>Resultados de validación:</strong></p>

                <p>• Cantidad registros Disco Compartido: <strong>{cantidad_registros_discocompartido}</strong></p>
                <p>• Cantidad registros SharePoint: <strong>{cantidad_registros_sharepoint}</strong></p>

                <p>• Suma Columna Cantidad de Pagos Disco Compartido: <strong>{suma_columna_cantidad_pagos_discocompartido}</strong></p>
                <p>• Suma Columna Cantidad de Pagos SharePoint: <strong>{suma_columna_cantidad_pagos_sharepoint}</strong></p>

                <p>• Suma Columna Monto a Pagar Disco Compartido: <strong>{suma_columna_MontoaPagar_discocompartido}</strong></p>
                <p>• Suma Columna Monto a Pagar SharePoint: <strong>{suma_columna_MontoaPagar_sharepoint}</strong></p>

                <p>• Suma Columna MM$ Disco Compartido: <strong>{suma_columna_MM_discocompartido}</strong></p>
                <p>• Suma Columna MM$ SharePoint: <strong>{suma_columna_MM_sharepoint}</strong></p>

                <p>• Suma Columna nro. G/P Disco Compartido: <strong>{suma_columna_nroGP_discocompartido}</strong></p>
                <p>• Suma Columna nro. G/P SharePoint: <strong>{suma_columna_nroGP_sharepoint}</strong></p>

                <p>• Suma Columna Secuencia Disco Compartido: <strong>{suma_columna_secuencia_discocompartido}</strong></p>
                <p>• Suma Columna Secuencia SharePoint: <strong>{suma_columna_secuencia_sharepoint}</strong></p>

                <p>• Suma Columna Código Proceso Disco Compartido: <strong>{suma_columna_codigoproceso_discocompartido}</strong></p>
                <p>• Suma Columna Código Proceso SharePoint: <strong>{suma_columna_codigoproceso_sharepoint}</strong></p>

                <p>• Suma Columna Id. cta. Banco Disco Compartido: <strong>{suma_columna_IdctaBanco_discocompartido}</strong></p>
                <p>• Suma Columna Id. cta. Banco SharePoint: <strong>{suma_columna_IdctaBanco_sharepoint}</strong></p>

                <p>• Suma Columna HOY Disco Compartido: <strong>{suma_columna_hoy_discocompartido}</strong></p>
                <p>• Suma Columna HOY SharePoint: <strong>{suma_columna_hoy_sharepoint}</strong></p>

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
    
    table_name = "Cargos"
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
    ##Leer el archivo excel##
    file_path = ruta = r""
    df = pd.read_excel(file_path, sheet_name = "")

    ##Filtrar el archivo excel##
    hoy = datetime.today() - timedelta(days=0)
    df[""] = pd.to_datetime(df[""])
    fecha_formateada_hoy = hoy.strftime("%Y-%m-%d")
    df = df[df[""] == fecha_formateada_hoy]


    fecha_actual = date.today()
    fecha_actual = fecha_actual.isoformat()

    list_of_lists = []
    data_enviar = []
    columnas = ['', '', '', '', '', '', '', '']
    df.columns = df.columns.str.strip()

    cant_registros = 0
    suma_columna_cantidad_pagos = 0
    suma_columna_monto_pagar = 0
    suma_columna_MM = 0
    suma_columna_nro_GP = 0
    suma_columna_secuencia = 0
    suma_columna_cod_proceso = 0
    suma_columna_idctabanco = 0
    suma_columna_hoy = 0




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
            
        if pd.isna(fila[""]):
             fila[""] = 0
             
             
        if pd.isna(fila[""]):
             fila[""] = 0
             
        if pd.isna(fila[""]):
              fila[""] = 0
               
        
        fila = fila.tolist()
        
        cant_registros += 1
        
        suma_columna_cantidad_pagos += fila[5]
        suma_columna_monto_pagar += fila[4]
        suma_columna_MM += fila[6]
        suma_columna_nro_GP += fila[2]
        suma_columna_secuencia += fila[1]
        suma_columna_cod_proceso += fila[0]
        suma_columna_idctabanco += fila[3]
        suma_columna_hoy += fila[7]
        
        
        
       
    data_enviar.append("")
    data_enviar.append(cant_registros)
    data_enviar.append(suma_columna_cantidad_pagos)
    data_enviar.append(suma_columna_monto_pagar)
    data_enviar.append(suma_columna_MM)
    data_enviar.append(suma_columna_nro_GP)
    data_enviar.append(suma_columna_secuencia)
    data_enviar.append(suma_columna_cod_proceso)
    data_enviar.append(suma_columna_idctabanco)
    data_enviar.append(suma_columna_hoy)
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
    
    
    item = list_obj.get_item_by_id(identificador)  # Cambia 5 por el ID real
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
    columnas = ['', '', '', '', '', '', '', '']

    cant_registros = 0
    suma_columna_cantidad_pagos = 0
    suma_columna_monto_pagar = 0
    suma_columna_MM = 0
    suma_columna_nro_GP = 0
    suma_columna_secuencia = 0
    suma_columna_cod_proceso = 0
    suma_columna_idctabanco = 0
    suma_columna_hoy = 0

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
            
        if pd.isna(fila[""]):
             fila[""] = 0
             
             
        if pd.isna(fila[""]):
             fila[""] = 0
             
        if pd.isna(fila[""]):
              fila[""] = 0
               
        
        fila = fila.tolist()
        
        
        cant_registros += 1
        suma_columna_cantidad_pagos += fila[5]
        suma_columna_monto_pagar += fila[4]
        suma_columna_MM += fila[6]
        suma_columna_nro_GP += fila[2]
        suma_columna_secuencia += fila[1]
        suma_columna_cod_proceso += fila[0]
        suma_columna_idctabanco += fila[3]
        suma_columna_hoy += fila[7]
        
    data_enviar.append("")
    data_enviar.append(cant_registros)
    data_enviar.append(suma_columna_cantidad_pagos)
    data_enviar.append(suma_columna_monto_pagar)
    data_enviar.append(suma_columna_MM)
    data_enviar.append(suma_columna_nro_GP)
    data_enviar.append(suma_columna_secuencia)
    data_enviar.append(suma_columna_cod_proceso)
    data_enviar.append(suma_columna_idctabanco)
    data_enviar.append(suma_columna_hoy)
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
    
    
    
    
    
def verificar_integridad_y_avisar():

    fecha_formateada_hoy = date.today().strftime("%Y-%m-%d")
    fecha_actual = date.today()
    fecha_actual = fecha_actual.isoformat()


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


    # --- uso ---
    TENANT_ID = ""
    CLIENT_ID = ""
    CLIENT_SECRET = ""
    DRIVE_ID = ""
    ITEM_ID = ""

    df = read_excel_graph_to_df(TENANT_ID, CLIENT_ID, CLIENT_SECRET,DRIVE_ID, ITEM_ID,sheet_name="")


    df_1 = df[(df[""] == "") & (df[""] == fecha_actual)]

    df_2 = df[(df[""] == "") & (df[""] == fecha_actual)]

    cantidad_registros_discocompartido = df_1[""].values[0]
    cantidad_registros_sharepoint = df_2[""].values[0]

    suma_columna_cantidad_pagos_discocompartido = df_1[""].values[0]
    suma_columna_cantidad_pagos_sharepoint = df_2[""].values[0]

    suma_columna_MontoaPagar_discocompartido = df_1[""].values[0]
    suma_columna_MontoaPagar_sharepoint = df_2[""].values[0]

    suma_columna_MM_discocompartido = df_1[""].values[0]
    suma_columna_MM_sharepoint = df_2[""].values[0]

    suma_columna_nroGP_discocompartido = df_1[""].values[0]
    suma_columna_nroGP_sharepoint = df_2[""].values[0]

    suma_columna_secuencia_discocompartido = df_1[""].values[0]
    suma_columna_secuencia_sharepoint = df_2[""].values[0]

    suma_columna_codigoproceso_discocompartido = df_1[""].values[0]
    suma_columna_codigoproceso_sharepoint = df_2[""].values[0]

    suma_columna_IdctaBanco_discocompartido = df_1[""].values[0]
    suma_columna_IdctaBanco_sharepoint = df_2[""].values[0]

    suma_columna_hoy_discocompartido = df_1[""].values[0]
    suma_columna_hoy_sharepoint = df_2[""].values[0]


    if cantidad_registros_discocompartido == cantidad_registros_sharepoint and suma_columna_cantidad_pagos_discocompartido == suma_columna_cantidad_pagos_sharepoint and suma_columna_MontoaPagar_discocompartido == suma_columna_MontoaPagar_sharepoint and suma_columna_MM_discocompartido == suma_columna_MM_sharepoint and suma_columna_nroGP_discocompartido == suma_columna_nroGP_sharepoint and suma_columna_secuencia_discocompartido == suma_columna_secuencia_sharepoint and suma_columna_codigoproceso_discocompartido == suma_columna_codigoproceso_sharepoint and suma_columna_IdctaBanco_discocompartido == suma_columna_IdctaBanco_sharepoint and suma_columna_hoy_discocompartido == suma_columna_hoy_sharepoint:
        
        identificador = 3
            
        actualizar_lista_scripts_punto_control(identificador)
        
        
        enviar_correo_exitoso(cantidad_registros_discocompartido, cantidad_registros_sharepoint, suma_columna_cantidad_pagos_discocompartido, suma_columna_cantidad_pagos_sharepoint, suma_columna_MontoaPagar_discocompartido, suma_columna_MontoaPagar_sharepoint, suma_columna_MM_discocompartido, suma_columna_MM_sharepoint, suma_columna_nroGP_discocompartido, suma_columna_nroGP_sharepoint, suma_columna_secuencia_discocompartido, suma_columna_secuencia_sharepoint, suma_columna_codigoproceso_discocompartido, suma_columna_codigoproceso_sharepoint, suma_columna_IdctaBanco_discocompartido, suma_columna_IdctaBanco_sharepoint, suma_columna_hoy_discocompartido, suma_columna_hoy_sharepoint)
        success = True
        return success
        
        print("Validada la data por cantidad de datos y suma de columnas correspondientes")
        
    else:
        
        enviar_correo_exito_diffdata(cantidad_registros_discocompartido, cantidad_registros_sharepoint, suma_columna_cantidad_pagos_discocompartido, suma_columna_cantidad_pagos_sharepoint, suma_columna_MontoaPagar_discocompartido, suma_columna_MontoaPagar_sharepoint, suma_columna_MM_discocompartido, suma_columna_MM_sharepoint, suma_columna_nroGP_discocompartido, suma_columna_nroGP_sharepoint, suma_columna_secuencia_discocompartido, suma_columna_secuencia_sharepoint, suma_columna_codigoproceso_discocompartido, suma_columna_codigoproceso_sharepoint, suma_columna_IdctaBanco_discocompartido, suma_columna_IdctaBanco_sharepoint, suma_columna_hoy_discocompartido, suma_columna_hoy_sharepoint)
        
        success = True
        return success
        
        print("No cuadra la cantidad de datos")
        
if __name__ == "__main__":
    
    while attempts < MAX_RETRIES and not success:
        
        try:
        
            integridad_data_disco_compartido()
            
            integridad_data_sharepoint()
            
            success = verificar_integridad_y_avisar()
            
            
            
        except Exception as e:
            
            attempts += 1
            
            if attempts < MAX_RETRIES:
                time.sleep(RETRY_DELAY)
                print(f"Intentado el intento, {attempts}")
                
            else:
                print("No se pudo ejecutar por algún motivo")
                enviar_correo_fracaso(e)
                


                