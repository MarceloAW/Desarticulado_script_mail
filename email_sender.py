import os
import time
import random
import logging
from datetime import datetime
import pandas as pd
from dotenv import load_dotenv

# ===============================
# IMPORTAR LOS TEMPLATES EXTERNOS
# ===============================
from templates.saludos import SALUDOS
from templates.introducciones import INTRODUCCIONES
from templates.propuestas import PROPUESTAS
from templates.llamadas_accion import LLAMADAS_ACCION
from templates.despedidas import DESPEDIDAS
from templates.asuntos import ASUNTOS

# ===============================
# CARGAR CONFIGURACIÓN DEL ARCHIVO .ENV
# ===============================
load_dotenv()

SMTP_SERVER = os.getenv("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", 587))
SMTP_USER = os.getenv("SMTP_USER")
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD")
SENDER_NAME = os.getenv("SENDER_NAME", "AplicacionesWeb.cl")
REPLY_TO = os.getenv("REPLY_TO", SMTP_USER)
LEADS_FILE = os.getenv("LEADS_FILE", "leads.xlsx")
LOG_DIR = os.getenv("LOG_DIR", "logs")

EMAIL_DELAY_MIN = float(os.getenv("EMAIL_DELAY_MIN", 30))
EMAIL_DELAY_MAX = float(os.getenv("EMAIL_DELAY_MAX", 40))
MAX_EMAILS_PER_RUN = int(os.getenv("MAX_EMAILS_PER_RUN", 100))
DEBUG = os.getenv("DEBUG", "False").lower() == "true"
TEST_MODE = os.getenv("TEST_MODE", "True").lower() == "true"

# ===============================
# CONFIGURAR LOGS
# ===============================
if not os.path.exists(LOG_DIR):
    os.makedirs(LOG_DIR)

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

logging.basicConfig(
    level=logging.DEBUG if DEBUG else logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.FileHandler(os.path.join(LOG_DIR, f"email_log_{timestamp}.log"), encoding="utf-8"),
        logging.StreamHandler()
    ]
)

# ===============================
# FUNCIONES DE MENSAJE
# ===============================
def crear_mensaje_aleatorio(nombre, empresa):
    saludo = random.choice(SALUDOS).format(nombre=nombre)
    introduccion = random.choice(INTRODUCCIONES).format(empresa=empresa)
    propuesta = random.choice(PROPUESTAS).format(empresa=empresa)
    llamada = random.choice(LLAMADAS_ACCION).format(empresa=empresa)
    despedida = random.choice(DESPEDIDAS)
    return f"{saludo}\n\n{introduccion}\n\n{propuesta}\n\n{llamada}\n\n{despedida}"

def crear_asunto_aleatorio(empresa):
    return random.choice(ASUNTOS).format(empresa=empresa)

def asegurar_leads_ejemplo(path):
    """Si no existe leads.xlsx, crea uno de ejemplo para probar."""
    if os.path.exists(path):
        return
    df = pd.DataFrame([{
        "Nombre": "Ejemplo",
        "Correo de Contacto": "test@example.com",
        "Empresa": "Empresa Demo"
    }])
    df.to_excel(path, index=False)
    logging.info(f"🧾 Se creó archivo de prueba: {path}")

# ===============================
# FUNCIÓN PRINCIPAL
# ===============================
def enviar_correos():
    asegurar_leads_ejemplo(LEADS_FILE)

    try:
        df = pd.read_excel(LEADS_FILE)
    except Exception as e:
        logging.error(f"❌ Error leyendo {LEADS_FILE}: {e}")
        return

    required_columns = ["Nombre", "Correo de Contacto", "Empresa"]
    for col in required_columns:
        if col not in df.columns:
            logging.error(f"❌ Falta columna '{col}' en el Excel.")
            return

    df = df.dropna(subset=["Correo de Contacto"]).fillna({"Nombre": "Estimado/a", "Empresa": "su empresa"})
    total = min(len(df), MAX_EMAILS_PER_RUN)
    logging.info(f"📊 Correos a procesar: {total} (Modo prueba: {TEST_MODE})")

    # En modo prueba no se envía nada, solo se muestra
    if TEST_MODE:
        for i, fila in df.head(total).iterrows():
            nombre = fila["Nombre"]
            correo = fila["Correo de Contacto"]
            empresa = fila["Empresa"]
            asunto = crear_asunto_aleatorio(empresa)
            cuerpo = crear_mensaje_aleatorio(nombre, empresa)
            logging.info(f"[PRUEBA] {i+1}/{total} -> Para: {correo} | Asunto: {asunto}")
            logging.debug(f"--- CUERPO ---\n{cuerpo}\n--- FIN CUERPO ---")
            time.sleep(random.uniform(0.5, 1.5))
        logging.info("✅ Prueba completada. No se enviaron correos.")
        return

    # Envío real
    try:
        import smtplib
        from email.mime.text import MIMEText
        from email.mime.multipart import MIMEMultipart

        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(SMTP_USER, SMTP_PASSWORD)
        logging.info("✅ Conexión SMTP establecida correctamente")

        for i, fila in df.head(total).iterrows():
            nombre = fila["Nombre"]
            correo = fila["Correo de Contacto"]
            empresa = fila["Empresa"]

            asunto = crear_asunto_aleatorio(empresa)
            cuerpo = crear_mensaje_aleatorio(nombre, empresa)

            msg = MIMEMultipart("alternative")
            msg["From"] = f"{SENDER_NAME} <{SMTP_USER}>"
            msg["To"] = correo
            msg["Subject"] = asunto
            msg["Reply-To"] = REPLY_TO
            msg.attach(MIMEText(cuerpo, "plain", "utf-8"))

            try:
                server.sendmail(SMTP_USER, correo, msg.as_string())
                logging.info(f"[{i+1}/{total}] ✅ Enviado a {correo}")
            except Exception as e:
                logging.error(f"[{i+1}/{total}] ❌ Error con {correo}: {e}")

            delay = random.uniform(EMAIL_DELAY_MIN, EMAIL_DELAY_MAX)
            logging.info(f"⏳ Esperando {int(delay)} segundos antes del siguiente envío...")
            time.sleep(delay)

        server.quit()
        logging.info("🔌 Conexión SMTP cerrada correctamente")

    except Exception as e:
        logging.error(f"❌ Error general en el envío: {e}")

# ===============================
# PUNTO DE ENTRADA
# ===============================
if __name__ == "__main__":
    logging.info("🚀 Iniciando proceso de envío...")
    enviar_correos()
    logging.info("🏁 Proceso finalizado.")
