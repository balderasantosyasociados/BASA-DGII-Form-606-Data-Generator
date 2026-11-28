import os
import json
import hashlib
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="BASA DGII Form 606 Data Generator",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilo limpio en modo claro (fondo blanco, texto negro) y ajuste de altura completa
st.markdown("""
<style>
    .stApp {
        background-color: #FFFFFF;
        color: #111827;
    }
    section[data-testid="stSidebar"] {
        background-color: #F3F4F6;
        color: #111827;
    }
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 1rem;
        max-width: 100%;
    }
</style>
""", unsafe_allow_html=True)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CREDS_FILE = os.path.join(BASE_DIR, "master_credentials.json")

# --- GESTIÓN DE CREDENCIALES MASTER ---
def hash_text(text: str) -> str:
    return hashlib.sha256(text.strip().encode("utf-8")).hexdigest()

def load_credentials():
    if os.path.exists(CREDS_FILE):
        with open(CREDS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    # Credenciales iniciales por defecto
    default_data = {
        "username": "master",
        "password_hash": hash_text("BASA2026"),
        "recovery_key_hash": hash_text("BASA-RECUPERAR-606")
    }
    save_credentials(default_data)
    return default_data

def save_credentials(data: dict):
    with open(CREDS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)

creds = load_credentials()

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

# --- PANTALLA DE ACCESO MASTER ---
if not st.session_state.authenticated:
    st.title("BASA - Generador de Datos Formulario 606 (DGII)")
    st.subheader("Acceso Restringido - Usuario Master")

    tab_login, tab_change, tab_recover = st.tabs([
        "Iniciar Sesión",
        "Cambiar Clave",
        "¿Olvidaste tu Clave?"
    ])

    with tab_login:
        with st.form("login_form"):
            user_input = st.text_input("Usuario Master", placeholder="Ingrese su usuario")
            pass_input = st.text_input("Contraseña", type="password", placeholder="Ingrese su clave")
            submitted = st.form_submit_button("Entrar al Sistema")

            if submitted:
                if user_input.strip() == creds["username"] and hash_text(pass_input) == creds["password_hash"]:
                    st.session_state.authenticated = True
                    st.rerun()
                else:
                    st.error("Usuario o contraseña incorrectos.")

        st.info("Acceso inicial por defecto — Usuario: `master` | Clave: `BASA2026` | Código de recuperación: `BASA-RECUPERAR-606` (cámbialos en la pestaña siguiente).")

    with tab_change:
        with st.form("change_pass_form"):
            curr_user = st.text_input("Usuario actual")
            curr_pass = st.text_input("Clave actual", type="password")
            new_user = st.text_input("Nuevo nombre de usuario (opcional, dejar igual si no cambia)", value=creds["username"])
            new_pass = st.text_input("Nueva clave", type="password")
            confirm_pass = st.text_input("Confirmar nueva clave", type="password")
            new_recovery = st.text_input("Nuevo código maestro de recuperación (opcional)", type="password")
            btn_change = st.form_submit_button("Guardar Cambios")

            if btn_change:
                if curr_user.strip() != creds["username"] or hash_text(curr_pass) != creds["password_hash"]:
                    st.error("El usuario o la clave actual no son válidos.")
                elif len(new_pass) < 4:
                    st.warning("La nueva clave debe tener al menos 4 caracteres.")
                elif new_pass != confirm_pass:
                    st.error("La nueva clave y su confirmación no coinciden.")
                else:
                    creds["username"] = new_user.strip() or creds["username"]
                    creds["password_hash"] = hash_text(new_pass)
                    if new_recovery.strip():
                        creds["recovery_key_hash"] = hash_text(new_recovery)
                    save_credentials(creds)
                    st.success("Credenciales Master actualizadas correctamente.")

    with tab_recover:
        with st.form("recover_form"):
            rec_code = st.text_input("Código Maestro de Recuperación", type="password")
            reset_pass = st.text_input("Nueva clave", type="password")
            reset_confirm = st.text_input("Confirmar nueva clave", type="password")
            btn_recover = st.form_submit_button("Restablecer Acceso")

            if btn_recover:
                if hash_text(rec_code) != creds["recovery_key_hash"]:
                    st.error("Código maestro de recuperación inválido.")
                elif len(reset_pass) < 4 or reset_pass != reset_confirm:
                    st.error("Verifica que la nueva clave tenga al menos 4 caracteres y coincida.")
                else:
                    creds["password_hash"] = hash_text(reset_pass)
                    save_credentials(creds)
                    st.success("Clave restablecida. Ya puedes iniciar sesión en la primera pestaña.")

    st.stop()

# --- PANEL LATERAL CON AUTOGUÍA Y CONTROL DE SESIÓN ---
with st.sidebar:
    st.markdown(f"**Usuario activo:** `{creds['username']}`")
    if st.button("Cerrar Sesión", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()

    st.divider()
    st.subheader("Autoguía del Sistema")
    st.markdown("""
    **¿Para qué sirve esta herramienta?**  
    Genera y estructura líneas de registros compatibles con el **Formato de Envío 606 (Compras de Bienes y Servicios)** de la DGII, creando archivos listos para validación y carga.

    **Descripción de Funciones:**
    - **Iniciar:** Arranca el motor de procesamiento (`generatorLine.js`), construye las líneas del formato 606 con los parámetros configurados y registra cada operación en pantalla.
    - **Descargar log:** Exporta el historial completo de líneas generadas y eventos de ejecución a un archivo descargable para auditoría o carga.
    - **Limpiar log:** Borra la consola de salida en pantalla para iniciar una nueva corrida limpia sin residuos anteriores.

    **Flujo recomendado:**
    1. Presiona **Iniciar** para generar las líneas.
    2. Verifica el resultado completo en el visor central.
    3. Haz clic en **Descargar log** para guardar tu respaldo.
    4. Usa **Limpiar log** antes de procesar un nuevo lote.
    """)

# --- INTERFAZ PRINCIPAL FULL SCREEN ---
st.subheader("Panel de Generación - Formato 606 DGII")

with st.expander("Ver Guía Rápida y Descripción de Controles", expanded=False):
    col1, col2, col3 = st.columns(3)
    with col1:
        st.markdown("**1. Iniciar**\n\nEjecuta la rutina de generación de líneas del Formato 606 y muestra el detalle en tiempo real.")
    with col2:
        st.markdown("**2. Descargar log**\n\nDescarga el archivo generado con las líneas y el registro de auditoría del proceso.")
    with col3:
        st.markdown("**3. Limpiar log**\n\nRestablece el área de visualización para comenzar una nueva generación desde cero.")

html_path = os.path.join(BASE_DIR, "index.html")
js_path = os.path.join(BASE_DIR, "generatorLine.js")

with open(html_path, "r", encoding="utf-8") as f:
    html_content = f.read()

if os.path.exists(js_path):
    with open(js_path, "r", encoding="utf-8") as f:
        js_content = f.read()
    html_content = html_content.replace(
        '<script src="generatorLine.js"></script>',
        f"<script>{js_content}</script>"
    ).replace(
        "<script src='generatorLine.js'></script>",
        f"<script>{js_content}</script>"
    )

# Renderizado completo sin recortes
components.html(html_content, height=900, scrolling=True)
