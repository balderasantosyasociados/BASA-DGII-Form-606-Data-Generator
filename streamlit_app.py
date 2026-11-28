import os
import hashlib
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="BASA DGII Form 606 Data Generator",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilo limpio en modo claro (fondo blanco/gris suave, texto oscuro) y ajuste de pantalla completa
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

# --- GESTIÓN DE CREDENCIALES MASTER CON ST.SECRETS ---
def hash_text(text: str) -> str:
    return hashlib.sha256(text.strip().encode("utf-8")).hexdigest()

def init_master_credentials():
    # Lee desde st.secrets["master_auth"] si está configurado en Streamlit Cloud;
    # si aún no se configura, usa valores iniciales seguros de respaldo.
    auth_secrets = st.secrets.get("master_auth", {})
    default_user = str(auth_secrets.get("username", "master")).strip()
    default_pass = str(auth_secrets.get("password", "BASA2026")).strip()
    default_recovery = str(auth_secrets.get("recovery_code", "BASA-RECUPERAR-606")).strip()

    if "active_username" not in st.session_state:
        st.session_state.active_username = default_user
    if "active_password_hash" not in st.session_state:
        st.session_state.active_password_hash = hash_text(default_pass)
    if "active_recovery_hash" not in st.session_state:
        st.session_state.active_recovery_hash = hash_text(default_recovery)

init_master_credentials()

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
                if (
                    user_input.strip() == st.session_state.active_username
                    and hash_text(pass_input) == st.session_state.active_password_hash
                ):
                    st.session_state.authenticated = True
                    st.rerun()
                else:
                    st.error("Usuario o contraseña incorrectos.")

        if "master_auth" not in st.secrets:
            st.info("Modo respaldo activo — Usuario: `master` | Clave: `BASA2026` | Código de recuperación: `BASA-RECUPERAR-606`. Configura `[master_auth]` en Streamlit Secrets para hacerlo permanente.")

    with tab_change:
        with st.form("change_pass_form"):
            curr_user = st.text_input("Usuario actual")
            curr_pass = st.text_input("Clave actual", type="password")
            new_user = st.text_input("Nuevo nombre de usuario (opcional)", value=st.session_state.active_username)
            new_pass = st.text_input("Nueva clave", type="password")
            confirm_pass = st.text_input("Confirmar nueva clave", type="password")
            new_recovery = st.text_input("Nuevo código maestro de recuperación (opcional)", type="password")
            btn_change = st.form_submit_button("Guardar Cambios en Sesión")

            if btn_change:
                if (
                    curr_user.strip() != st.session_state.active_username
                    or hash_text(curr_pass) != st.session_state.active_password_hash
                ):
                    st.error("El usuario o la clave actual no son válidos.")
                elif len(new_pass) < 4:
                    st.warning("La nueva clave debe tener al menos 4 caracteres.")
                elif new_pass != confirm_pass:
                    st.error("La nueva clave y su confirmación no coinciden.")
                else:
                    st.session_state.active_username = new_user.strip() or st.session_state.active_username
                    st.session_state.active_password_hash = hash_text(new_pass)
                    if new_recovery.strip():
                        st.session_state.active_recovery_hash = hash_text(new_recovery)
                    st.success("Clave actualizada para esta sesión. Para que el cambio sobreviva a reinicios del servidor, actualiza también [master_auth] en Settings > Secrets de Streamlit Cloud.")

    with tab_recover:
        with st.form("recover_form"):
            rec_code = st.text_input("Código Maestro de Recuperación", type="password")
            reset_pass = st.text_input("Nueva clave", type="password")
            reset_confirm = st.text_input("Confirmar nueva clave", type="password")
            btn_recover = st.form_submit_button("Restablecer Acceso")

            if btn_recover:
                if hash_text(rec_code) != st.session_state.active_recovery_hash:
                    st.error("Código maestro de recuperación inválido.")
                elif len(reset_pass) < 4 or reset_pass != reset_confirm:
                    st.error("Verifica que la nueva clave tenga al menos 4 caracteres y coincida.")
                else:
                    st.session_state.active_password_hash = hash_text(reset_pass)
                    st.success("Clave restablecida para esta sesión. Ya puedes iniciar sesión en la primera pestaña (recuerda actualizarla en Settings > Secrets si deseas que sea permanente).")

    st.stop()

# --- PANEL LATERAL CON AUTOGUÍA Y CONTROL DE SESIÓN ---
with st.sidebar:
    st.markdown(f"**Usuario activo:** `{st.session_state.active_username}`")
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
