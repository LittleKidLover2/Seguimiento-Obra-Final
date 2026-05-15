# ====================================================================
# MÓDULO PARA ENVÍO DE CORREOS
# Envía archivos por correo electrónico usando SMTP de Gmail
# ====================================================================

import smtplib
import streamlit as st
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
import os

# ====================================================================
# CONSTANTES
# ====================================================================

GMAIL_SMTP_SERVER = "smtp.gmail.com"
GMAIL_SMTP_PORT = 587

# ====================================================================
# FUNCIONES PRINCIPALES
# ====================================================================

def obtener_credenciales_gmail() -> tuple:
    """
    Obtiene las credenciales de Gmail desde st.secrets o variables de entorno.
    
    Returns:
        tuple: (email_user, email_password, email_destino) o (None, None, None) si no existen
    """
    try:
        # Intentar obtener de st.secrets primero
        if hasattr(st, 'secrets'):
            try:
                email_user = st.secrets.get("EMAIL_USER")
                email_password = st.secrets.get("EMAIL_PASSWORD")
                email_destino = st.secrets.get("EMAIL_DESTINO")
                
                if email_user and email_password and email_destino:
                    return email_user, email_password, email_destino
            except:
                pass
        
        # Fallback a variables de entorno
        email_user = os.getenv("EMAIL_USER")
        email_password = os.getenv("EMAIL_PASSWORD")
        email_destino = os.getenv("EMAIL_DESTINO")
        
        if email_user and email_password and email_destino:
            return email_user, email_password, email_destino
        
        return None, None, None
    
    except Exception as e:
        print(f"Error al obtener credenciales: {str(e)}")
        return None, None, None

def validar_credenciales_gmail() -> bool:
    """
    Valida que las credenciales de Gmail sean correctas intentando conectar.
    
    Returns:
        bool: True si las credenciales son válidas, False en caso contrario
    """
    try:
        email_user, email_password, email_destino = obtener_credenciales_gmail()
        
        if not email_user or not email_password:
            return False
        
        # Intentar conectar al servidor SMTP
        servidor = smtplib.SMTP(GMAIL_SMTP_SERVER, GMAIL_SMTP_PORT)
        servidor.starttls()
        servidor.login(email_user, email_password)
        servidor.quit()
        
        return True
    
    except smtplib.SMTPAuthenticationError:
        return False
    except smtplib.SMTPException:
        return False
    except Exception as e:
        print(f"Error al validar credenciales: {str(e)}")
        return False

def enviar_excel_por_correo(
    archivo_excel: str,
    email_destino: str,
    asunto: str = "Seguimiento de Presupuesto",
    mensaje: str = ""
) -> bool:
    """
    Envía el archivo Excel por correo electrónico usando SMTP de Gmail.
    
    Args:
        archivo_excel (str): Ruta completa del archivo Excel
        email_destino (str): Correo destinatario
        asunto (str): Asunto del correo
        mensaje (str): Mensaje adicional en el cuerpo del correo
    
    Returns:
        bool: True si se envió correctamente, False en caso contrario
    """
    try:
        # Obtener credenciales
        email_user, email_password, _ = obtener_credenciales_gmail()
        
        # Validar que las credenciales existan
        if not email_user or not email_password:
            print("Error: Credenciales de Gmail no configuradas")
            return False
        
        # Validar que el archivo exista
        if not os.path.exists(archivo_excel):
            print(f"Error: Archivo no encontrado: {archivo_excel}")
            return False
        
        # Crear mensaje
        msg = MIMEMultipart()
        msg['From'] = email_user
        msg['To'] = email_destino
        msg['Subject'] = asunto
        
        # Cuerpo del mensaje
        cuerpo = mensaje if mensaje else "Se adjunta el archivo con el seguimiento de presupuesto de obra."
        cuerpo += "\n\n---\nEste mensaje fue enviado automáticamente por la Aplicación de Seguimiento de Obra."
        
        msg.attach(MIMEText(cuerpo, 'plain', 'utf-8'))
        
        # Adjuntar archivo Excel
        try:
            with open(archivo_excel, 'rb') as adjunto:
                parte = MIMEBase('application', 'octet-stream')
                parte.set_payload(adjunto.read())
            
            encoders.encode_base64(parte)
            nombre_archivo = os.path.basename(archivo_excel)
            parte.add_header('Content-Disposition', 'attachment', filename=nombre_archivo)
            msg.attach(parte)
        
        except Exception as e:
            print(f"Error al adjuntar archivo: {str(e)}")
            return False
        
        # Conectar y enviar
        try:
            servidor = smtplib.SMTP(GMAIL_SMTP_SERVER, GMAIL_SMTP_PORT)
            servidor.starttls()
            servidor.login(email_user, email_password)
            servidor.send_message(msg)
            servidor.quit()
            
            print(f"Correo enviado exitosamente a {email_destino}")
            return True
        
        except smtplib.SMTPAuthenticationError:
            print("Error: Credenciales de Gmail inválidas")
            return False
        
        except smtplib.SMTPException as e:
            print(f"Error SMTP: {str(e)}")
            return False
    
    except Exception as e:
        print(f"Error al enviar correo: {str(e)}")
        return False

def validar_email(email: str) -> bool:
    """
    Valida que el formato del correo electrónico sea correcto.
    
    Args:
        email (str): Correo electrónico a validar
    
    Returns:
        bool: True si el formato es válido, False en caso contrario
    """
    try:
        # Validación básica
        if not email or "@" not in email or "." not in email.split("@")[1]:
            return False
        
        email_parts = email.split("@")
        if len(email_parts) != 2:
            return False
        
        usuario, dominio = email_parts
        
        # Validar que usuario no esté vacío
        if not usuario or len(usuario) < 1:
            return False
        
        # Validar que dominio tenga formato correcto
        if not dominio or len(dominio) < 3 or "." not in dominio:
            return False
        
        return True
    
    except Exception:
        return False

# ====================================================================
# FIN DEL MÓDULO
# ====================================================================
