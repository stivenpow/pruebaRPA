# main.py - Script para procesar clientes y enviar reporte por email
# Requerimientos: pandas, openpyxl, python-dotenv
import os  # manejo de rutas y variables de entorno
import sys  # acceso a argumentos de línea de comando y salida
from datetime import datetime  # manejo de fechas y tiempos
from dotenv import load_dotenv  # carga variables desde archivo .env
import pandas as pd  # manejo de datos (DataFrame y lectura de Excel)
import smtplib  # envío de correo SMTP
from email.mime.multipart import MIMEMultipart  # para cuerpo de email con HTML
from email.mime.text import MIMEText  # para el contenido HTML del email
import traceback  # para capturar stack trace en caso de error

# Cargar variables de entorno desde .env si existe
load_dotenv()  # lee archivo .env en el directorio actual y carga variables

# Obtener rutas/variables desde argumentos o .env (prioridad a args)
def get_env_or_arg(key, arg_index=None):  # función auxiliar para obtener valores
    if arg_index is not None and len(sys.argv) > arg_index:  # si se pasó por args
        return sys.argv[arg_index]  # devolver argumento de línea de comando
    return os.getenv(key)  # si no, devolver de .env o entorno del sistema

EXCEL_PATH = get_env_or_arg('EXCEL_PATH', 1)  # ruta del archivo clientes.xlsx
LOG_PATH = get_env_or_arg('LOG_PATH', 2) or 'log.txt'  # ruta del archivo log
SMTP_HOST = os.getenv('SMTP_HOST')  # host SMTP
SMTP_PORT = int(os.getenv('SMTP_PORT') or 0)  # puerto SMTP (int)
SMTP_USER = os.getenv('SMTP_USER')  # usuario SMTP
SMTP_PASSWORD = os.getenv('SMTP_PASSWORD')  # contraseña SMTP
EMAIL_FROM = os.getenv('EMAIL_FROM')  # remitente
EMAIL_TO = os.getenv('EMAIL_TO')  # destinatarios (comma-separated)
SUBJECT_TEMPLATE = os.getenv('SUBJECT_TEMPLATE') or 'Reporte Clientes Activos - {date} - {count} clientes - Total ${total}'  # asunto

# Función para escribir una línea de log con timestamp
def write_log(message):  # escribe mensajes al archivo de log
    try:
        ts = datetime.now().isoformat()  # timestamp ISO
        with open(LOG_PATH, 'a', encoding='utf-8') as f:  # abrir archivo en modo append
            f.write(f"{ts} - {message}\n")  # escribir línea formateada
    except Exception:  # en caso de fallo al escribir log
        print("Fallo al escribir el log:", traceback.format_exc())  # imprimir en consola

# Función para enviar email con cuerpo HTML
def send_email(subject, html_body):  # recibe asunto y cuerpo HTML
    msg = MIMEMultipart('alternative')  # crear mensaje multipart/alternative
    msg['Subject'] = subject  # asignar asunto
    msg['From'] = EMAIL_FROM  # asignar remitente
    msg['To'] = EMAIL_TO  # asignar destinatario(s)
    part = MIMEText(html_body, 'html')  # crear parte HTML
    msg.attach(part)  # adjuntar parte HTML al mensaje

    # Enviar por SMTP con TLS si el puerto es 587, si no asumir SSL en 465
    if not SMTP_HOST or not SMTP_PORT:  # validar configuración básica
        raise ValueError('SMTP_HOST y SMTP_PORT deben estar configurados para enviar correo')

    if SMTP_PORT == 587:  # puerto TLS típico
        server = smtplib.SMTP(SMTP_HOST, SMTP_PORT)  # crear conexión SMTP
        server.starttls()  # iniciar TLS
    else:
        server = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT)  # conectar vía SSL si otro puerto

    try:
        if SMTP_USER and SMTP_PASSWORD:  # si hay credenciales
            server.login(SMTP_USER, SMTP_PASSWORD)  # autenticación SMTP
        recipients = [x.strip() for x in EMAIL_TO.split(',')] if EMAIL_TO else []  # lista de destinatarios
        if not recipients:  # validar lista
            raise ValueError('EMAIL_TO no configurado o vacío')  # error si no hay destinatarios
        server.sendmail(EMAIL_FROM, recipients, msg.as_string())  # enviar mensaje
    finally:
        server.quit()  # cerrar conexión SMTP

# Función principal
def main():  # punto de entrada principal
    start_time = datetime.now()  # registrar inicio
    write_log(f"START - main.py - excel={EXCEL_PATH}")  # escribir inicio en log

    try:
        if not EXCEL_PATH or not os.path.isfile(EXCEL_PATH):  # validar existencia de archivo
            raise FileNotFoundError(f"Archivo no encontrado: {EXCEL_PATH}")  # lanzar error si falta

        # Leer Excel con pandas (openpyxl)
        df = pd.read_excel(EXCEL_PATH, engine='openpyxl')  # lectura del archivo Excel

        # Normalizar nombres de columnas a minúscula para robustez
        df.columns = [c.strip().lower() for c in df.columns]  # limpiar y bajar a minúsculas

        # Asegurar columnas obligatorias
        required = {'nombre', 'correo', 'monto', 'estado'}  # conjunto de columnas requeridas
        if not required.issubset(set(df.columns)):  # verificar si faltan columnas
            missing = required - set(df.columns)  # columnas faltantes
            raise ValueError(f"Faltan columnas requeridas: {missing}")  # error si faltan

        # Filtrar solo clientes activos (ignorar mayúsculas/minúsculas)
        df['estado'] = df['estado'].astype(str)  # asegurar tipo str para columna estado
        active_df = df[df['estado'].str.upper() == 'ACTIVO'].copy()  # seleccionar solo activos

        # Asegurar que monto sea numérico
        active_df['monto'] = pd.to_numeric(active_df['monto'], errors='coerce').fillna(0)  # convertir a número
        total = float(active_df['monto'].sum())  # sumar montos y forzar float
        count = int(len(active_df))  # contar clientes procesados

        write_log(f"INFO - Filtrados {count} clientes activos. Total: {total}")  # log de conteo y total

        # Generar tabla HTML (solo columnas relevantes en orden)
        html_table = active_df[['nombre', 'correo', 'monto']].to_html(index=False, classes='table', border=1)  # tabla HTML

        # Construir cuerpo HTML completo con totales
        now_str = datetime.now().strftime('%Y-%m-%d')  # fecha formateada
        html_body = f"""
        <html>
          <body>
            <h2>Reporte de Clientes Activos</h2>
            <p>Fecha: {now_str}</p>
            <p>Clientes procesados: <b>{count}</b> — Total: <b>${total:,.2f}</b></p>
            {html_table}
          </body>
        </html>
        """  # cuerpo HTML final

        # Formatear asunto dinámico desde plantilla
        subject = SUBJECT_TEMPLATE.format(date=now_str, count=count, total=f"{total:,.2f}")  # asunto

        # Enviar correo (si se configuró destinatario)
        if EMAIL_TO:  # validar que exista destinatario
            send_email(subject, html_body)  # enviar email
            write_log(f"INFO - Email enviado a: {EMAIL_TO}")  # log envío
        else:
            write_log("WARN - No se envió email: EMAIL_TO no configurado")  # advertencia si no hay destinatario

        end_time = datetime.now()  # registrar fin
        duration = (end_time - start_time).total_seconds()  # duración en segundos
        write_log(f"END - main.py - duration: {duration:.2f}s")  # escribir fin en log

    except Exception as e:  # captura de errores generales
        err_msg = f"ERROR - {str(e)}\n{traceback.format_exc()}"  # mensaje con stack trace
        write_log(err_msg)  # escribir error en log
        print(err_msg)  # imprimir mensaje para visibilidad en consola
        sys.exit(1)  # salir con código 1 para indicar error

# Ejecutar si se llama directamente
if __name__ == '__main__':
    main()  # invocar función principal
