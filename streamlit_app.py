import os
import re
import io
import sqlite3
import hashlib
from datetime import datetime
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

# Motores opcionales de lectura multiformato (PDF, Word, OCR Imágenes)
try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None

try:
    import docx
except Exception:
    docx = None

try:
    from PIL import Image
    from rapidocr_onnxruntime import RapidOCR
    ocr_engine = RapidOCR()
except Exception:
    Image = None
    ocr_engine = None

st.set_page_config(
    page_title="BASA DGII Form 606 Enterprise",
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- ESTILO MODO CLARO (FONDO BLANCO / GRIS SUAVE Y TEXTO OSCURO) ---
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
        padding-top: 1.4rem;
        padding-bottom: 1.5rem;
        max-width: 100%;
    }
    div[data-testid="stMetric"] {
        background-color: #F9FAFB;
        border: 1px solid #E5E7EB;
        padding: 12px;
        border-radius: 8px;
    }
</style>
""", unsafe_allow_html=True)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "basa_606_enterprise.db")

# --- CATÁLOGOS OFICIALES DGII FORMATO 606 ---
TIPOS_BIENES_SERVICIOS_606 = {
    "01": "01 - Gastos de Personal",
    "02": "02 - Gastos por Trabajos, Suministros y Servicios",
    "03": "03 - Arrendamientos",
    "04": "04 - Gastos de Activos Fijos",
    "05": "05 - Gastos de Representación",
    "06": "06 - Otras Deducciones Admitidas",
    "07": "07 - Gastos Financieros",
    "08": "08 - Gastos Extraordinarios",
    "09": "09 - Compras y Gastos que formarán parte del Costo de Venta",
    "10": "10 - Adquisiciones de Activos",
    "11": "11 - Gastos de Seguros",
}

FORMAS_PAGO_606 = {
    "01": "01 - Efectivo",
    "02": "02 - Cheques/Transferencias/Depósito",
    "03": "03 - Tarjeta Crédito/Débito",
    "04": "04 - Compra a Crédito",
    "05": "05 - Permuta",
    "06": "06 - Nota de Crédito",
    "07": "07 - Mixto",
}

TIPOS_RETENCION_ISR_606 = {
    "01": "01 - Alquileres (10%)",
    "02": "02 - Honorarios por Servicios (10%)",
    "03": "03 - Otras Rentas (2%)",
    "04": "04 - Otras Rentas (2% Presuntas)",
    "05": "05 - Intereses Pagados a Personas Jurídicas (10%)",
    "06": "06 - Intereses Pagados a Personas Físicas (10%)",
    "07": "07 - Retención por Proveedores del Estado (5%)",
    "08": "08 - Juegos Telefónicos (5%)",
}

# Las 23 columnas exactas requeridas por la Oficina Virtual DGII para el TXT 606
COLS_OFICIALES_TXT = [
    "RNC_Cedula",
    "Tipo_Id",
    "Tipo_Bienes_Servicios",
    "NCF",
    "NCF_Modificado",
    "Fecha_Comprobante",
    "Fecha_Pago",
    "Monto_Facturado_Servicios",
    "Monto_Facturado_Bienes",
    "Total_Monto_Facturado",
    "ITBIS_Facturado",
    "ITBIS_Retenido",
    "ITBIS_Sujeto_Proporcionalidad",
    "ITBIS_Llevado_al_Costo",
    "ITBIS_por_Adelantar",
    "ITBIS_Percibido_Compras",
    "Tipo_Retencion_ISR",
    "Monto_Retencion_Renta",
    "ISR_Percibido_Compras",
    "Impuesto_Selectivo_Consumo",
    "Otros_Impuestos_Tasas",
    "Monto_Propina_Legal",
    "Forma_Pago",
]

# Columnas en mesa de trabajo (incluye Nombre_Suplidor y Archivo_Origen para auditoría visual)
COLUMNAS_MATRIZ_606 = [
    "RNC_Cedula",
    "Nombre_Suplidor",
    "Tipo_Id",
    "Tipo_Bienes_Servicios",
    "NCF",
    "NCF_Modificado",
    "Fecha_Comprobante",
    "Fecha_Pago",
    "Monto_Facturado_Servicios",
    "Monto_Facturado_Bienes",
    "Total_Monto_Facturado",
    "ITBIS_Facturado",
    "ITBIS_Retenido",
    "ITBIS_Sujeto_Proporcionalidad",
    "ITBIS_Llevado_al_Costo",
    "ITBIS_por_Adelantar",
    "ITBIS_Percibido_Compras",
    "Tipo_Retencion_ISR",
    "Monto_Retencion_Renta",
    "ISR_Percibido_Compras",
    "Impuesto_Selectivo_Consumo",
    "Otros_Impuestos_Tasas",
    "Monto_Propina_Legal",
    "Forma_Pago",
    "Archivo_Origen",
]

# --- SEGURIDAD MASTER CON ST.SECRETS ---
def hash_text(text: str) -> str:
    return hashlib.sha256(text.strip().encode("utf-8")).hexdigest()

def init_master_credentials():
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

# --- BASE DE DATOS MULTIEMPRESA, HISTÓRICO Y SUPLIDORES ---
def init_db():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS empresas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            rnc TEXT UNIQUE NOT NULL,
            razon_social TEXT NOT NULL,
            actividad TEXT DEFAULT '',
            creado_en TEXT NOT NULL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS historico_606 (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_rnc TEXT NOT NULL,
            periodo TEXT NOT NULL,
            tipo_registro TEXT NOT NULL,
            etiqueta TEXT NOT NULL,
            total_registros INTEGER NOT NULL,
            total_facturado REAL NOT NULL,
            total_itbis REAL NOT NULL,
            datos_json TEXT NOT NULL,
            guardado_en TEXT NOT NULL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS ingresos_egresos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_rnc TEXT NOT NULL,
            periodo TEXT NOT NULL,
            tipo_movimiento TEXT NOT NULL,
            concepto TEXT NOT NULL,
            categoria_dgii TEXT NOT NULL,
            monto REAL NOT NULL,
            itbis REAL NOT NULL,
            fecha TEXT NOT NULL,
            referencia TEXT DEFAULT ''
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS suplidores_frecuentes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            empresa_rnc TEXT NOT NULL,
            suplidor_rnc TEXT NOT NULL,
            razon_social TEXT NOT NULL,
            tipo_bienes_servicios TEXT NOT NULL DEFAULT '02',
            forma_pago TEXT NOT NULL DEFAULT '02',
            pct_retencion_itbis REAL NOT NULL DEFAULT 0.0,
            tipo_retencion_isr TEXT NOT NULL DEFAULT '',
            pct_retencion_isr REAL NOT NULL DEFAULT 0.0,
            actualizado_en TEXT NOT NULL,
            UNIQUE(empresa_rnc, suplidor_rnc)
        )
    """)
    cur.execute("SELECT COUNT(*) FROM empresas")
    if cur.fetchone()[0] == 0:
        cur.execute(
            "INSERT INTO empresas (rnc, razon_social, actividad, creado_en) VALUES (?, ?, ?, ?)",
            ("133378711", "BALDERA SANTOS Y ASOCIADOS, SRL", "Contabilidad, Auditoría Forense y Consultoría Fiscal", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        )
    conn.commit()
    conn.close()

init_db()

def get_empresas():
    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql_query("SELECT id, rnc, razon_social, actividad, creado_en FROM empresas ORDER BY razon_social", conn)
    conn.close()
    return df

def add_empresa(rnc: str, razon_social: str, actividad: str):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute(
        "INSERT OR REPLACE INTO empresas (rnc, razon_social, actividad, creado_en) VALUES (?, ?, ?, ?)",
        (re.sub(r"\D", "", rnc), razon_social.strip().upper(), actividad.strip(), datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    )
    conn.commit()
    conn.close()

def get_suplidores_empresa(empresa_rnc: str) -> pd.DataFrame:
    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql_query(
        """
        SELECT id, suplidor_rnc, razon_social, tipo_bienes_servicios, forma_pago,
               pct_retencion_itbis, tipo_retencion_isr, pct_retencion_isr, actualizado_en
        FROM suplidores_frecuentes
        WHERE empresa_rnc = ?
        ORDER BY razon_social
        """,
        conn,
        params=(empresa_rnc,)
    )
    conn.close()
    return df

def upsert_suplidor_frecuente(
    empresa_rnc: str,
    suplidor_rnc: str,
    razon_social: str,
    tipo_bs: str,
    forma_pago: str,
    pct_itbis: float,
    tipo_isr: str,
    pct_isr: float
):
    rnc_clean = re.sub(r"\D", "", suplidor_rnc)
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO suplidores_frecuentes (
            empresa_rnc, suplidor_rnc, razon_social, tipo_bienes_servicios,
            forma_pago, pct_retencion_itbis, tipo_retencion_isr, pct_retencion_isr, actualizado_en
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(empresa_rnc, suplidor_rnc) DO UPDATE SET
            razon_social = excluded.razon_social,
            tipo_bienes_servicios = excluded.tipo_bienes_servicios,
            forma_pago = excluded.forma_pago,
            pct_retencion_itbis = excluded.pct_retencion_itbis,
            tipo_retencion_isr = excluded.tipo_retencion_isr,
            pct_retencion_isr = excluded.pct_retencion_isr,
            actualizado_en = excluded.actualizado_en
    """, (
        empresa_rnc,
        rnc_clean,
        razon_social.strip().upper(),
        tipo_bs.strip()[:2],
        forma_pago.strip()[:2],
        float(pct_itbis),
        tipo_isr.strip()[:2] if tipo_isr else "",
        float(pct_isr),
        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ))
    conn.commit()
    conn.close()

def delete_suplidor_frecuente(suplidor_id: int):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("DELETE FROM suplidores_frecuentes WHERE id = ?", (suplidor_id,))
    conn.commit()
    conn.close()

def save_historico_lote(empresa_rnc: str, periodo: str, tipo_registro: str, etiqueta: str, df: pd.DataFrame):
    df_clean = df.fillna("")
    total_fact = pd.to_numeric(df_clean["Total_Monto_Facturado"], errors="coerce").fillna(0).sum()
    total_itbis = pd.to_numeric(df_clean["ITBIS_Facturado"], errors="coerce").fillna(0).sum()
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        INSERT INTO historico_606 (
            empresa_rnc, periodo, tipo_registro, etiqueta,
            total_registros, total_facturado, total_itbis, datos_json, guardado_en
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        empresa_rnc,
        periodo,
        tipo_registro,
        etiqueta,
        len(df_clean),
        float(total_fact),
        float(total_itbis),
        df_clean.to_json(orient="records", force_ascii=False),
        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ))
    conn.commit()
    conn.close()

def update_historico_lote(lote_id: int, etiqueta: str, df: pd.DataFrame):
    df_clean = df.fillna("")
    total_fact = pd.to_numeric(df_clean["Total_Monto_Facturado"], errors="coerce").fillna(0).sum()
    total_itbis = pd.to_numeric(df_clean["ITBIS_Facturado"], errors="coerce").fillna(0).sum()
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        UPDATE historico_606
        SET etiqueta = ?, total_registros = ?, total_facturado = ?, total_itbis = ?, datos_json = ?, guardado_en = ?
        WHERE id = ?
    """, (
        etiqueta,
        len(df_clean),
        float(total_fact),
        float(total_itbis),
        df_clean.to_json(orient="records", force_ascii=False),
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        lote_id
    ))
    conn.commit()
    conn.close()

def delete_historico_lote(lote_id: int):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("DELETE FROM historico_606 WHERE id = ?", (lote_id,))
    conn.commit()
    conn.close()

def get_historico_empresa(empresa_rnc: str):
    conn = sqlite3.connect(DB_PATH)
    df = pd.read_sql_query(
        "SELECT id, periodo, tipo_registro, etiqueta, total_registros, total_facturado, total_itbis, datos_json, guardado_en FROM historico_606 WHERE empresa_rnc = ? ORDER BY periodo DESC, id DESC",
        conn,
        params=(empresa_rnc,)
    )
    conn.close()
    return df

# --- UTILIDADES DE PARSEO Y OCR ESPECIALIZADO REPÚBLICA DOMINICANA ---
def empty_row(origen="Manual"):
    return {
        "RNC_Cedula": "",
        "Nombre_Suplidor": "",
        "Tipo_Id": "1",
        "Tipo_Bienes_Servicios": "02",
        "NCF": "",
        "NCF_Modificado": "",
        "Fecha_Comprobante": datetime.now().strftime("%Y%m%d"),
        "Fecha_Pago": datetime.now().strftime("%Y%m%d"),
        "Monto_Facturado_Servicios": 0.0,
        "Monto_Facturado_Bienes": 0.0,
        "Total_Monto_Facturado": 0.0,
        "ITBIS_Facturado": 0.0,
        "ITBIS_Retenido": 0.0,
        "ITBIS_Sujeto_Proporcionalidad": 0.0,
        "ITBIS_Llevado_al_Costo": 0.0,
        "ITBIS_por_Adelantar": 0.0,
        "ITBIS_Percibido_Compras": 0.0,
        "Tipo_Retencion_ISR": "",
        "Monto_Retencion_Renta": 0.0,
        "ISR_Percibido_Compras": 0.0,
        "Impuesto_Selectivo_Consumo": 0.0,
        "Otros_Impuestos_Tasas": 0.0,
        "Monto_Propina_Legal": 0.0,
        "Forma_Pago": "02",
        "Archivo_Origen": origen,
    }

def parse_amount_rd(raw_str: str) -> float:
    if not raw_str:
        return 0.0
    clean = re.sub(r"[^\d.,]", "", str(raw_str).strip())
    if not clean:
        return 0.0
    if "," in clean and "." in clean:
        if clean.rfind(",") > clean.rfind("."):
            clean = clean.replace(".", "").replace(",", ".")
        else:
            clean = clean.replace(",", "")
    elif "," in clean:
        parts = clean.split(",")
        if len(parts[-1]) == 2:
            clean = clean.replace(",", ".")
        else:
            clean = clean.replace(",", "")
    try:
        return round(float(clean), 2)
    except ValueError:
        return 0.0

def normalize_ncf_ocr(raw_ncf: str) -> str:
    s = re.sub(r"[\s\-]", "", raw_ncf.upper())
    if len(s) >= 11:
        prefix = s[:3].replace("O", "0").replace("I", "1").replace("L", "1")
        body = s[3:].replace("O", "0").replace("I", "1").replace("L", "1").replace("S", "5").replace("B", "8")
        return prefix + body
    return s

def parse_text_to_606_rows(text: str, filename: str) -> list:
    rows = []

    # 1. Detectar si es un archivo TXT oficial DGII delimitado por |
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    pipe_lines = [ln for ln in lines if ln.count("|") >= 10]
    if pipe_lines:
        for ln in pipe_lines:
            if ln.startswith("606|"):
                continue
            parts = ln.split("|")
            r = empty_row(filename)
            for idx, k in enumerate(COLS_OFICIALES_TXT):
                if idx < len(parts):
                    val = parts[idx].strip()
                    if any(k.startswith(p) for p in ("Monto_", "Total_", "ITBIS_", "ISR_", "Impuesto_", "Otros_")):
                        r[k] = parse_amount_rd(val)
                    else:
                        r[k] = val
            if r["Total_Monto_Facturado"] == 0.0:
                r["Total_Monto_Facturado"] = round(r["Monto_Facturado_Servicios"] + r["Monto_Facturado_Bienes"], 2)
            if r["ITBIS_por_Adelantar"] == 0.0 and r["ITBIS_Facturado"] > 0:
                r["ITBIS_por_Adelantar"] = max(0.0, round(r["ITBIS_Facturado"] - r["ITBIS_Retenido"], 2))
            rows.append(r)
        if rows:
            return rows

    # 2. Extracción OCR especializada para facturas dominicanas (e-CF, NCF, ITBIS 18%, Propina 10%, ISC)
    r = empty_row(filename)
    text_upper = text.upper()

    # A) RNC o Cédula del proveedor
    rnc_labeled = re.search(
        r"(?:R\.?\s*N\.?\s*C\.?|C[EÉ]DULA)\s*[:#\-]?\s*(\d[\d\-]{7,12}\d)",
        text_upper
    )
    if rnc_labeled:
        rnc_digits = re.sub(r"\D", "", rnc_labeled.group(1))
        if len(rnc_digits) in (9, 11):
            r["RNC_Cedula"] = rnc_digits
            r["Tipo_Id"] = "1" if len(rnc_digits) == 9 else "2"
    else:
        rnc_any = re.findall(r"\b(\d{9}|\d{11})\b", text_upper)
        if rnc_any:
            r["RNC_Cedula"] = rnc_any[0]
            r["Tipo_Id"] = "1" if len(rnc_any[0]) == 9 else "2"

    # B) NCF Electrónico (e-CF: E31..E45) y NCF Tradicional (B01..B15)
    ncf_pattern = re.compile(
        r"(?:E[\-\s]?(?:3[1-4]|4[1345])[\-\s]?[\dOILSB]{10}|B[\-\s]?(?:0[1-4]|1[1345])[\-\s]?[\dOILSB]{8})"
    )
    ncf_found = ncf_pattern.findall(text_upper)
    if ncf_found:
        r["NCF"] = normalize_ncf_ocr(ncf_found[0])
        if r["NCF"][:3] in ("E33", "E34", "B03", "B04") and len(ncf_found) > 1:
            r["NCF_Modificado"] = normalize_ncf_ocr(ncf_found[1])

    # C) Fecha de Comprobante
    date_match = re.search(
        r"(?:FECHA(?:\s+EMISI[OÓ]N|\s+COMPROBANTE)?\s*[:\-]?\s*)?(20\d{2}[-/]\d{2}[-/]\d{2}|\d{2}[-/]\d{2}[-/]20\d{2}|20\d{6})",
        text_upper
    )
    if date_match:
        raw_d = re.sub(r"\D", "", date_match.group(1))
        if len(raw_d) == 8:
            r["Fecha_Comprobante"] = raw_d if raw_d.startswith("20") else (raw_d[4:8] + raw_d[2:4] + raw_d[0:2])
            r["Fecha_Pago"] = r["Fecha_Comprobante"]

    # D) Impuestos y cargos específicos RD
    itbis_match = re.search(
        r"(?:TOTAL\s+)?I\.?\s*T\.?\s*B\.?\s*I\.?\s*S\.?(?:\s*\(?18\s*%?\)?)?\s*[:\-]?\s*(?:RD\$|\$)?\s*([\d.,]+)",
        text_upper
    )
    itbis_val = parse_amount_rd(itbis_match.group(1)) if itbis_match else 0.0

    propina_match = re.search(
        r"(?:PROPINA(?:\s+LEGAL)?(?:\s*\(?10\s*%?\)?)?|10%\s*PROPINA|LEY\s*54[\-\s]?32)\s*[:\-]?\s*(?:RD\$|\$)?\s*([\d.,]+)",
        text_upper
    )
    propina_val = parse_amount_rd(propina_match.group(1)) if propina_match else 0.0

    isc_match = re.search(
        r"(?:I\.?\s*S\.?\s*C\.?|IMP(?:UESTO)?\.?\s*SELECTIVO(?:\s+AL\s+CONSUMO)?)\s*[:\-]?\s*(?:RD\$|\$)?\s*([\d.,]+)",
        text_upper
    )
    isc_val = parse_amount_rd(isc_match.group(1)) if isc_match else 0.0

    otros_imp_match = re.search(
        r"(?:OTROS\s+IMP(?:UESTOS)?|C\.?\s*D\.?\s*T\.?\s*(?:2%)?|CONTRIBUCI[OÓ]N\s+ESPECIAL)\s*[:\-]?\s*(?:RD\$|\$)?\s*([\d.,]+)",
        text_upper
    )
    otros_imp_val = parse_amount_rd(otros_imp_match.group(1)) if otros_imp_match else 0.0

    subtotal_match = re.search(
        r"(?:SUB[\-\s]?TOTAL|MONTO\s+GRAVADO|BASE\s+IMPONIBLE|IMPORTE\s+NETO)\s*[:\-]?\s*(?:RD\$|\$)?\s*([\d.,]+)",
        text_upper
    )
    total_match = re.search(
        r"(?:TOTAL\s+(?:GENERAL|A\s+PAGAR|FACTURADO|NETO|RD\$)|MONTO\s+TOTAL)\s*[:\-]?\s*(?:RD\$|\$)?\s*([\d.,]+)",
        text_upper
    )

    subtotal_val = parse_amount_rd(subtotal_match.group(1)) if subtotal_match else 0.0
    total_general_val = parse_amount_rd(total_match.group(1)) if total_match else 0.0

    if subtotal_val > 0:
        base_facturada = subtotal_val
    elif total_general_val > 0:
        base_facturada = round(max(0.0, total_general_val - itbis_val - propina_val - isc_val - otros_imp_val), 2)
    else:
        raw_money = re.findall(r"(?:RD\$|\$)?\s*(\d{1,3}(?:,\d{3})*(?:\.\d{2})|\d+\.\d{2})", text_upper)
        nums = sorted({parse_amount_rd(x) for x in raw_money if parse_amount_rd(x) > 0}, reverse=True)
        if nums:
            mayor = nums[0]
            if itbis_val == 0.0:
                for cand in nums[1:]:
                    if abs(cand - round((mayor - cand) * 0.18, 2)) <= max(2.0, mayor * 0.03):
                        itbis_val = cand
                        break
            base_facturada = round(max(0.0, mayor - itbis_val - propina_val - isc_val - otros_imp_val), 2)
        else:
            base_facturada = 0.0

    if itbis_val == 0.0 and base_facturada > 0 and re.search(r"ITBIS|18\s*%", text_upper):
        if total_general_val > base_facturada and abs((total_general_val - base_facturada) - round(base_facturada * 0.18, 2)) <= 2.0:
            itbis_val = round(total_general_val - base_facturada, 2)

    if propina_val > 0 or re.search(r"RESTAURANTE|COMEDOR|HOTEL|ALMUERZO|CENA", text_upper):
        r["Tipo_Bienes_Servicios"] = "02"
        r["Monto_Facturado_Servicios"] = base_facturada
    elif isc_val > 0 or re.search(r"CLARO|ALTICE|VIVA|TELECOM|SEGURO|ARS|AFP", text_upper):
        r["Tipo_Bienes_Servicios"] = "11" if re.search(r"SEGURO|P[OÓ]LIZA", text_upper) else "02"
        r["Monto_Facturado_Servicios"] = base_facturada
    elif re.search(r"FERRETER[IÍ]A|SUPERMERCADO|MATERIALES|SUMINISTROS|COMPRA", text_upper):
        r["Monto_Facturado_Bienes"] = base_facturada
        r["Monto_Facturado_Servicios"] = 0.0
    else:
        r["Monto_Facturado_Servicios"] = base_facturada
        r["Monto_Facturado_Bienes"] = 0.0

    r["Total_Monto_Facturado"] = base_facturada
    r["ITBIS_Facturado"] = itbis_val
    r["ITBIS_por_Adelantar"] = itbis_val
    r["Monto_Propina_Legal"] = propina_val
    r["Impuesto_Selectivo_Consumo"] = isc_val
    r["Otros_Impuestos_Tasas"] = otros_imp_val

    rows.append(r)
    return rows

def autocompletar_con_suplidores(df: pd.DataFrame, empresa_rnc: str) -> pd.DataFrame:
    if df.empty:
        return df
    df_sup = get_suplidores_empresa(empresa_rnc)
    if df_sup.empty:
        return df

    mapa_sup = {
        re.sub(r"\D", "", str(row["suplidor_rnc"])): row
        for _, row in df_sup.iterrows()
    }

    df_out = df.copy()
    if "Nombre_Suplidor" not in df_out.columns:
        df_out.insert(1, "Nombre_Suplidor", "")

    for idx, row in df_out.iterrows():
        rnc_fila = re.sub(r"\D", "", str(row.get("RNC_Cedula", "")))
        if rnc_fila in mapa_sup:
            sup = mapa_sup[rnc_fila]
            df_out.at[idx, "Nombre_Suplidor"] = sup["razon_social"]
            df_out.at[idx, "Tipo_Id"] = "1" if len(rnc_fila) == 9 else "2"
            df_out.at[idx, "Tipo_Bienes_Servicios"] = str(sup["tipo_bienes_servicios"]).zfill(2)
            df_out.at[idx, "Forma_Pago"] = str(sup["forma_pago"]).zfill(2)

            total = pd.to_numeric(row.get("Total_Monto_Facturado", 0), errors="coerce") or 0.0
            itbis = pd.to_numeric(row.get("ITBIS_Facturado", 0), errors="coerce") or 0.0

            pct_itbis = float(sup["pct_retencion_itbis"] or 0.0)
            if itbis > 0 and pct_itbis > 0:
                ret_itbis = round(itbis * (pct_itbis / 100.0), 2)
                df_out.at[idx, "ITBIS_Retenido"] = ret_itbis
                df_out.at[idx, "ITBIS_por_Adelantar"] = round(max(0.0, itbis - ret_itbis), 2)

            pct_isr = float(sup["pct_retencion_isr"] or 0.0)
            tipo_isr = str(sup["tipo_retencion_isr"] or "").strip()
            if total > 0 and pct_isr > 0:
                df_out.at[idx, "Tipo_Retencion_ISR"] = tipo_isr.zfill(2) if tipo_isr else ("02" if pct_isr == 10.0 else "03")
                df_out.at[idx, "Monto_Retencion_Renta"] = round(total * (pct_isr / 100.0), 2)

    return df_out

def process_uploaded_files(uploaded_files, empresa_rnc: str) -> pd.DataFrame:
    all_rows = []
    for f in uploaded_files:
        fname = f.name
        ext = os.path.splitext(fname)[1].lower()
        raw_bytes = f.read()

        if ext in [".xlsx", ".xls"]:
            df_in = pd.read_excel(io.BytesIO(raw_bytes))
            for _, row_in in df_in.iterrows():
                r = empty_row(fname)
                for col in df_in.columns:
                    c_norm = str(col).strip().lower()
                    val = row_in[col]
                    if pd.isna(val):
                        continue
                    if "rnc" in c_norm or "cedula" in c_norm:
                        r["RNC_Cedula"] = re.sub(r"\D", "", str(val))
                        r["Tipo_Id"] = "1" if len(r["RNC_Cedula"]) == 9 else "2"
                    elif "nombre" in c_norm or "suplidor" in c_norm or "razon" in c_norm:
                        r["Nombre_Suplidor"] = str(val).strip().upper()
                    elif "ncf" in c_norm and "mod" not in c_norm:
                        r["NCF"] = str(val).strip().upper()
                    elif "mod" in c_norm:
                        r["NCF_Modificado"] = str(val).strip().upper()
                    elif "fecha" in c_norm and "pago" not in c_norm:
                        r["Fecha_Comprobante"] = re.sub(r"\D", "", str(val))[:8]
                    elif "pago" in c_norm and "fecha" in c_norm:
                        r["Fecha_Pago"] = re.sub(r"\D", "", str(val))[:8]
                    elif "servicio" in c_norm:
                        r["Monto_Facturado_Servicios"] = parse_amount_rd(val)
                    elif "bien" in c_norm and "tipo" not in c_norm:
                        r["Monto_Facturado_Bienes"] = parse_amount_rd(val)
                    elif "total" in c_norm or "monto" in c_norm:
                        r["Total_Monto_Facturado"] = parse_amount_rd(val)
                    elif "itbis" in c_norm and "ret" not in c_norm:
                        r["ITBIS_Facturado"] = parse_amount_rd(val)
                        r["ITBIS_por_Adelantar"] = parse_amount_rd(val)
                    elif "reten" in c_norm and "itbis" in c_norm:
                        r["ITBIS_Retenido"] = parse_amount_rd(val)
                    elif "propina" in c_norm:
                        r["Monto_Propina_Legal"] = parse_amount_rd(val)
                    elif "isc" in c_norm or "selectivo" in c_norm:
                        r["Impuesto_Selectivo_Consumo"] = parse_amount_rd(val)
                    elif "tipo" in c_norm and ("bien" in c_norm or "gasto" in c_norm):
                        r["Tipo_Bienes_Servicios"] = str(val).strip().zfill(2)[:2]
                if r["Total_Monto_Facturado"] == 0.0:
                    r["Total_Monto_Facturado"] = round(r["Monto_Facturado_Servicios"] + r["Monto_Facturado_Bienes"], 2)
                if r["Monto_Facturado_Servicios"] == 0.0 and r["Monto_Facturado_Bienes"] == 0.0 and r["Total_Monto_Facturado"] > 0:
                    r["Monto_Facturado_Servicios"] = r["Total_Monto_Facturado"]
                all_rows.append(r)

        elif ext in [".csv", ".txt"]:
            text_plain = raw_bytes.decode("utf-8", errors="ignore")
            all_rows.extend(parse_text_to_606_rows(text_plain, fname))

        elif ext == ".pdf":
            extracted_text = ""
            if PdfReader is not None:
                reader = PdfReader(io.BytesIO(raw_bytes))
                for page in reader.pages:
                    extracted_text += (page.extract_text() or "") + "\n"
            all_rows.extend(parse_text_to_606_rows(extracted_text, fname))

        elif ext in [".docx", ".doc"]:
            extracted_text = ""
            if docx is not None and ext == ".docx":
                document = docx.Document(io.BytesIO(raw_bytes))
                extracted_text = "\n".join([p.text for p in document.paragraphs])
                for table in document.tables:
                    for trow in table.rows:
                        extracted_text += "\n" + " | ".join([c.text.strip() for c in trow.cells])
            else:
                extracted_text = raw_bytes.decode("utf-8", errors="ignore")
            all_rows.extend(parse_text_to_606_rows(extracted_text, fname))

        elif ext in [".jpg", ".jpeg", ".png", ".webp"]:
            extracted_text = ""
            if ocr_engine is not None and Image is not None:
                img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
                result, _ = ocr_engine(img)
                if result:
                    extracted_text = "\n".join([line[1] for line in result])
            all_rows.extend(parse_text_to_606_rows(extracted_text, fname))

    if not all_rows:
        return pd.DataFrame(columns=COLUMNAS_MATRIZ_606)

    df_result = pd.DataFrame(all_rows, columns=COLUMNAS_MATRIZ_606)
    return autocompletar_con_suplidores(df_result, empresa_rnc)

# --- VALIDADOR TRIBUTARIO DGII (ESTRUCTURA + RETENCIONES ITBIS 30%/100% E ISR 2%/10%) ---
def validar_matriz_606(df: pd.DataFrame) -> pd.DataFrame:
    incidencias = []
    if df.empty:
        return pd.DataFrame(columns=["Fila", "Archivo_Origen", "Campo", "Severidad", "Detalle_Error"])

    tolerancia = 1.50

    for idx, row in df.iterrows():
        fila_num = idx + 1
        origen = str(row.get("Archivo_Origen", ""))
        rnc = re.sub(r"\D", "", str(row.get("RNC_Cedula", "")))
        tipo_id = str(row.get("Tipo_Id", "")).strip()
        tipo_bs = str(row.get("Tipo_Bienes_Servicios", "")).strip()
        ncf = str(row.get("NCF", "")).strip().upper()
        fecha = re.sub(r"\D", "", str(row.get("Fecha_Comprobante", "")))

        monto_serv = pd.to_numeric(row.get("Monto_Facturado_Servicios", 0), errors="coerce") or 0.0
        total = pd.to_numeric(row.get("Total_Monto_Facturado", 0), errors="coerce") or 0.0
        itbis = pd.to_numeric(row.get("ITBIS_Facturado", 0), errors="coerce") or 0.0
        itbis_ret = pd.to_numeric(row.get("ITBIS_Retenido", 0), errors="coerce") or 0.0
        tipo_isr = str(row.get("Tipo_Retencion_ISR", "")).strip().zfill(2) if str(row.get("Tipo_Retencion_ISR", "")).strip() else ""
        monto_isr = pd.to_numeric(row.get("Monto_Retencion_Renta", 0), errors="coerce") or 0.0

        # 1. Estructura DGII
        if len(rnc) not in (9, 11):
            incidencias.append({
                "Fila": fila_num,
                "Archivo_Origen": origen,
                "Campo": "RNC_Cedula",
                "Severidad": "CRÍTICO",
                "Detalle_Error": f"RNC/Cédula '{rnc}' inválido (debe tener 9 u 11 dígitos)."
            })

        if not re.match(r"^(B01|B02|B03|B04|B11|B13|B14|B15|E31|E32|E33|E34|E41|E43|E44|E45)\d{8,10}$", ncf):
            incidencias.append({
                "Fila": fila_num,
                "Archivo_Origen": origen,
                "Campo": "NCF",
                "Severidad": "CRÍTICO",
                "Detalle_Error": f"NCF '{ncf}' no cumple estructura válida DGII (ej. B0100000001 o E310000000001)."
            })

        if len(fecha) != 8 or not fecha.startswith("20"):
            incidencias.append({
                "Fila": fila_num,
                "Archivo_Origen": origen,
                "Campo": "Fecha_Comprobante",
                "Severidad": "CRÍTICO",
                "Detalle_Error": f"Fecha '{fecha}' inválida (debe ser AAAAMMDD)."
            })

        if tipo_bs not in TIPOS_BIENES_SERVICIOS_606:
            incidencias.append({
                "Fila": fila_num,
                "Archivo_Origen": origen,
                "Campo": "Tipo_Bienes_Servicios",
                "Severidad": "ALERTA",
                "Detalle_Error": f"Código '{tipo_bs}' fuera de catálogo DGII (01 al 11)."
            })

        if total <= 0:
            incidencias.append({
                "Fila": fila_num,
                "Archivo_Origen": origen,
                "Campo": "Total_Monto_Facturado",
                "Severidad": "CRÍTICO",
                "Detalle_Error": "El monto facturado es 0.00; requiere revisión o captura manual."
            })

        if itbis > round(total * 0.185, 2) and total > 0:
            incidencias.append({
                "Fila": fila_num,
                "Archivo_Origen": origen,
                "Campo": "ITBIS_Facturado",
                "Severidad": "ALERTA",
                "Detalle_Error": f"ITBIS ({itbis:,.2f}) supera el 18% del monto facturado ({total:,.2f})."
            })

        # 2. Retención ITBIS (30% Servicios Profesionales Jurídicos / 100% Personas Físicas o B11/E41)
        es_persona_fisica = (len(rnc) == 11 or tipo_id == "2")
        es_compra_informal = ncf.startswith(("B11", "E41"))

        if itbis > 0:
            if es_persona_fisica or es_compra_informal:
                esperado_100 = round(itbis, 2)
                if abs(itbis_ret - esperado_100) > tolerancia:
                    incidencias.append({
                        "Fila": fila_num,
                        "Archivo_Origen": origen,
                        "Campo": "ITBIS_Retenido",
                        "Severidad": "CRÍTICO",
                        "Detalle_Error": f"Persona Física o NCF {ncf[:3]} exige retención del 100% ITBIS (Esperado: RD$ {esperado_100:,.2f} | Actual: RD$ {itbis_ret:,.2f})."
                    })
            elif monto_serv > 0 and itbis_ret > 0:
                esperado_30 = round(itbis * 0.30, 2)
                if abs(itbis_ret - esperado_30) > tolerancia and abs(itbis_ret - itbis) > tolerancia:
                    incidencias.append({
                        "Fila": fila_num,
                        "Archivo_Origen": origen,
                        "Campo": "ITBIS_Retenido",
                        "Severidad": "ALERTA",
                        "Detalle_Error": f"Retención ITBIS en servicio jurídico no coincide con 30% Norma 02-05 (Esperado: RD$ {esperado_30:,.2f} | Actual: RD$ {itbis_ret:,.2f})."
                    })
            elif monto_serv > 0 and tipo_bs in ("02", "03") and itbis_ret == 0:
                incidencias.append({
                    "Fila": fila_num,
                    "Archivo_Origen": origen,
                    "Campo": "ITBIS_Retenido",
                    "Severidad": "ALERTA",
                    "Detalle_Error": f"Servicio con ITBIS (RD$ {itbis:,.2f}) sin retención. Si es servicio profesional/alquiler, aplica 30% (RD$ {round(itbis * 0.30, 2):,.2f})."
                })

        # 3. Retención ISR (2% y 10%)
        if monto_isr > 0 and not tipo_isr:
            incidencias.append({
                "Fila": fila_num,
                "Archivo_Origen": origen,
                "Campo": "Tipo_Retencion_ISR",
                "Severidad": "CRÍTICO",
                "Detalle_Error": f"Existe retención ISR (RD$ {monto_isr:,.2f}) sin código Tipo_Retencion_ISR (01–08)."
            })

        if tipo_isr and tipo_isr not in TIPOS_RETENCION_ISR_606:
            incidencias.append({
                "Fila": fila_num,
                "Archivo_Origen": origen,
                "Campo": "Tipo_Retencion_ISR",
                "Severidad": "CRÍTICO",
                "Detalle_Error": f"Código Tipo_Retencion_ISR '{tipo_isr}' inválido (debe ser 01 al 08)."
            })

        if tipo_isr in ("01", "02") and total > 0:
            esperado_isr_10 = round(total * 0.10, 2)
            if abs(monto_isr - esperado_isr_10) > tolerancia:
                incidencias.append({
                    "Fila": fila_num,
                    "Archivo_Origen": origen,
                    "Campo": "Monto_Retencion_Renta",
                    "Severidad": "CRÍTICO",
                    "Detalle_Error": f"Retención ISR código {tipo_isr} exige 10% (Esperado: RD$ {esperado_isr_10:,.2f} | Actual: RD$ {monto_isr:,.2f})."
                })

        if tipo_isr in ("03", "04") and total > 0:
            esperado_isr_2 = round(total * 0.02, 2)
            if abs(monto_isr - esperado_isr_2) > tolerancia:
                incidencias.append({
                    "Fila": fila_num,
                    "Archivo_Origen": origen,
                    "Campo": "Monto_Retencion_Renta",
                    "Severidad": "CRÍTICO",
                    "Detalle_Error": f"Retención ISR código {tipo_isr} exige 2% (Esperado: RD$ {esperado_isr_2:,.2f} | Actual: RD$ {monto_isr:,.2f})."
                })

        if es_persona_fisica and (monto_serv > 0 or tipo_bs in ("02", "03")) and monto_isr == 0 and total > 0:
            incidencias.append({
                "Fila": fila_num,
                "Archivo_Origen": origen,
                "Campo": "Monto_Retencion_Renta",
                "Severidad": "ALERTA",
                "Detalle_Error": f"Persona Física ({rnc}) en servicio/alquiler sin retención ISR (10% = RD$ {round(total * 0.10, 2):,.2f} o 2% = RD$ {round(total * 0.02, 2):,.2f})."
            })

    return pd.DataFrame(incidencias)

def aplicar_retenciones_automaticas(df: pd.DataFrame, tasa_isr_pf: float = 0.10, aplicar_30_juridico: bool = True) -> pd.DataFrame:
    df_out = df.copy()
    for idx, row in df_out.iterrows():
        rnc = re.sub(r"\D", "", str(row.get("RNC_Cedula", "")))
        ncf = str(row.get("NCF", "")).strip().upper()
        tipo_bs = str(row.get("Tipo_Bienes_Servicios", "")).strip()
        monto_serv = pd.to_numeric(row.get("Monto_Facturado_Servicios", 0), errors="coerce") or 0.0
        total = pd.to_numeric(row.get("Total_Monto_Facturado", 0), errors="coerce") or 0.0
        itbis = pd.to_numeric(row.get("ITBIS_Facturado", 0), errors="coerce") or 0.0

        es_pf = (len(rnc) == 11 or str(row.get("Tipo_Id", "")).strip() == "2")
        es_informal = ncf.startswith(("B11", "E41"))

        if es_pf or es_informal:
            if itbis > 0:
                df_out.at[idx, "ITBIS_Retenido"] = round(itbis, 2)
                df_out.at[idx, "ITBIS_por_Adelantar"] = 0.0
            if total > 0 and (monto_serv > 0 or tipo_bs in ("02", "03")):
                if tipo_bs == "03":
                    df_out.at[idx, "Tipo_Retencion_ISR"] = "01"
                    df_out.at[idx, "Monto_Retencion_Renta"] = round(total * 0.10, 2)
                elif tasa_isr_pf == 0.10:
                    df_out.at[idx, "Tipo_Retencion_ISR"] = "02"
                    df_out.at[idx, "Monto_Retencion_Renta"] = round(total * 0.10, 2)
                else:
                    df_out.at[idx, "Tipo_Retencion_ISR"] = "03"
                    df_out.at[idx, "Monto_Retencion_Renta"] = round(total * 0.02, 2)
        elif aplicar_30_juridico and monto_serv > 0 and itbis > 0 and tipo_bs in ("02", "03"):
            ret_30 = round(itbis * 0.30, 2)
            df_out.at[idx, "ITBIS_Retenido"] = ret_30
            df_out.at[idx, "ITBIS_por_Adelantar"] = round(itbis - ret_30, 2)

    return df_out

# --- GENERACIÓN DE TXT OFICIAL DGII (23 COLUMNAS) Y MATRIZ EXCEL (.XLSX) ---
def generar_txt_dgii_606(empresa_rnc: str, periodo: str, df: pd.DataFrame) -> str:
    rnc_clean = re.sub(r"\D", "", empresa_rnc)
    periodo_clean = re.sub(r"\D", "", periodo)[:6]
    header = f"606|{rnc_clean}|{periodo_clean}|{len(df)}"
    lines = [header]
    for _, row in df.iterrows():
        vals = []
        for c in COLS_OFICIALES_TXT:
            v = row.get(c, "")
            if pd.isna(v):
                v = ""
            if any(c.startswith(p) for p in ("Monto_", "Total_", "ITBIS_", "ISR_", "Impuesto_", "Otros_")):
                num = pd.to_numeric(v, errors="coerce")
                vals.append(f"{0.0 if pd.isna(num) else num:.2f}")
            else:
                vals.append(str(v).strip())
        lines.append("|".join(vals))
    return "\n".join(lines)

def generar_excel_matriz_606(empresa_rnc: str, razon_social: str, periodo: str, df: pd.DataFrame, df_incidencias: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export = df.copy()
        df_export.insert(0, "Empresa_RNC", empresa_rnc)
        df_export.insert(1, "Empresa_Nombre", razon_social)
        df_export.insert(2, "Periodo_Fiscal", periodo)
        df_export.to_excel(writer, sheet_name="Matriz_DGII_606", index=False)

        df_calc = df.copy()
        df_calc["Total_Monto_Facturado"] = pd.to_numeric(df_calc["Total_Monto_Facturado"], errors="coerce").fillna(0.0)
        df_calc["ITBIS_Facturado"] = pd.to_numeric(df_calc["ITBIS_Facturado"], errors="coerce").fillna(0.0)
        df_calc["ITBIS_Retenido"] = pd.to_numeric(df_calc["ITBIS_Retenido"], errors="coerce").fillna(0.0)
        df_calc["Monto_Retencion_Renta"] = pd.to_numeric(df_calc["Monto_Retencion_Renta"], errors="coerce").fillna(0.0)
        df_calc["Concepto_DGII"] = df_calc["Tipo_Bienes_Servicios"].astype(str).map(TIPOS_BIENES_SERVICIOS_606).fillna("Sin Clasificar")

        resumen_gastos = (
            df_calc.groupby("Concepto_DGII", as_index=False)[
                ["Total_Monto_Facturado", "ITBIS_Facturado", "ITBIS_Retenido", "Monto_Retencion_Renta"]
            ]
            .sum()
        )
        resumen_gastos.to_excel(writer, sheet_name="Resumen_Gastos_Retenciones", index=False)

        if df_incidencias.empty:
            pd.DataFrame([{"Estado": "SIN INCIDENCIAS - LISTO PARA ENVÍO DGII"}]).to_excel(writer, sheet_name="Reporte_Incidencias", index=False)
        else:
            df_incidencias.to_excel(writer, sheet_name="Reporte_Incidencias", index=False)

    return output.getvalue()

# ==============================================================================
# PANTALLA DE ACCESO MASTER
# ==============================================================================
if not st.session_state.authenticated:
    st.title("BASA Enterprise - Sistema Multiempresa Formato 606 DGII")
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
            st.info("Modo respaldo activo — Usuario: `master` | Clave: `BASA2026` | Código recuperación: `BASA-RECUPERAR-606`. Configura `[master_auth]` en Streamlit Secrets para hacerlo permanente.")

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
                if curr_user.strip() != st.session_state.active_username or hash_text(curr_pass) != st.session_state.active_password_hash:
                    st.error("El usuario o la clave actual no son válidos.")
                elif len(new_pass) < 4 or new_pass != confirm_pass:
                    st.error("Verifica que la nueva clave tenga al menos 4 caracteres y coincida.")
                else:
                    st.session_state.active_username = new_user.strip() or st.session_state.active_username
                    st.session_state.active_password_hash = hash_text(new_pass)
                    if new_recovery.strip():
                        st.session_state.active_recovery_hash = hash_text(new_recovery)
                    st.success("Clave actualizada en esta sesión. Actualiza también `[master_auth]` en Settings > Secrets para permanencia total.")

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
                    st.success("Clave restablecida. Inicia sesión en la primera pestaña.")

    st.stop()

# ==============================================================================
# PANEL LATERAL: MULTIEMPRESA + PERÍODO FISCAL + AUTOGUÍA
# ==============================================================================
with st.sidebar:
    st.markdown(f"**Usuario Master:** `{st.session_state.active_username}`")
    if st.button("Cerrar Sesión", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()

    st.divider()
    st.subheader("1. Selector Multiempresa")
    df_empresas = get_empresas()
    opciones_emp = {
        f"{row['rnc']} - {row['razon_social']}": (row["rnc"], row["razon_social"])
        for _, row in df_empresas.iterrows()
    }
    emp_seleccionada_label = st.selectbox("Empresa activa (Caso):", list(opciones_emp.keys()))
    empresa_rnc_activa, empresa_nombre_activa = opciones_emp[emp_seleccionada_label]

    periodo_activo = st.text_input("Período Fiscal (AAAAMM):", value=datetime.now().strftime("%Y%m"), max_chars=6)

    with st.expander("Registrar / Editar Empresa", expanded=False):
        with st.form("form_nueva_empresa"):
            n_rnc = st.text_input("RNC de la Empresa (9 dígitos)")
            n_razon = st.text_input("Razón Social")
            n_act = st.text_input("Actividad Económica")
            if st.form_submit_button("Guardar Empresa"):
                if len(re.sub(r"\D", "", n_rnc)) in (9, 11) and n_razon.strip():
                    add_empresa(n_rnc, n_razon, n_act)
                    st.success("Empresa registrada.")
                    st.rerun()
                else:
                    st.error("Ingresa un RNC válido (9 u 11 dígitos) y la Razón Social.")

    st.divider()
    st.subheader("Autoguía del Sistema")
    st.markdown("""
    **Flujo Operativo Completo:**
    1. **Carga Multiformato + OCR RD:** Sube uno o varios archivos (**PDF, JPG, PNG, Excel, Word, CSV o TXT DGII**). Detecta e-CF (`E31`–`E45`), ITBIS 18%, Propina 10% e ISC.
    2. **Suplidores Frecuentes:** Autocompleta Razón Social, Gasto DGII y % de Retención por empresa.
    3. **Validador y Retenciones:** Audita retenciones de ITBIS (`30%`/`100%`) e ISR (`2%`/`10%`) y permite corregir en línea.
    4. **Exportación Oficial:** Descarga el `.txt` DGII (23 campos) y la Matriz Excel (`.xlsx`).
    5. **Histórico y Estados:** Guarda cierres mensuales, importa `.txt` enviados y emite el Estado de Ingresos y Egresos.
    6. **Consola Clásica JS:** Accede a **Iniciar**, **Descargar log** y **Limpiar log** en la pestaña 5.
    """)

# ==============================================================================
# CUERPO PRINCIPAL FULL SCREEN
# ==============================================================================
if "matriz_actual" not in st.session_state:
    st.session_state.matriz_actual = pd.DataFrame(columns=COLUMNAS_MATRIZ_606)

st.title(f"BASA 606 Enterprise — {empresa_nombre_activa}")
st.caption(f"RNC: {empresa_rnc_activa} | Período Activo: {periodo_activo}")

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "1. Carga Multiformato, Validación y Matriz 606",
    "2. Suplidores Frecuentes por Empresa",
    "3. Histórico Mensual e Importar TXT Enviados",
    "4. Estado de Ingresos y Egresos + Gastos DGII",
    "5. Consola Clásica (Iniciar / Descargar log / Limpiar log)"
])

# ------------------------------------------------------------------------------
# PESTAÑA 1: CARGA MULTIFORMATO + RETENCIONES + VALIDACIÓN + EDICIÓN EN LÍNEA
# ------------------------------------------------------------------------------
with tab1:
    st.subheader("Importación Multiarchivo y Multiformato (OCR Especializado RD)")
    archivos = st.file_uploader(
        "Selecciona uno o múltiples archivos (PDF, JPG, PNG, Excel, Word, CSV, TXT):",
        type=["pdf", "jpg", "jpeg", "png", "webp", "xlsx", "xls", "docx", "doc", "csv", "txt"],
        accept_multiple_files=True
    )

    col_imp1, col_imp2, col_imp3 = st.columns([2, 2, 2])
    with col_imp1:
        if st.button("Procesar e Importar Archivos Seleccionados", type="primary", use_container_width=True):
            if archivos:
                df_nuevo = process_uploaded_files(archivos, empresa_rnc_activa)
                if not df_nuevo.empty:
                    st.session_state.matriz_actual = pd.concat(
                        [st.session_state.matriz_actual, df_nuevo], ignore_index=True
                    )
                    st.success(f"Se importaron {len(df_nuevo)} registros desde {len(archivos)} archivo(s).")
                else:
                    st.warning("No se pudieron extraer registros estructurados de los archivos cargados.")
            else:
                st.warning("Selecciona primero uno o varios archivos.")

    with col_imp2:
        if st.button("Agregar Fila Manual Vacía", use_container_width=True):
            st.session_state.matriz_actual = pd.concat(
                [st.session_state.matriz_actual, pd.DataFrame([empty_row("Captura Manual")])],
                ignore_index=True
            )
            st.rerun()

    with col_imp3:
        if st.button("Vaciar Mesa de Trabajo Actual", use_container_width=True):
            st.session_state.matriz_actual = pd.DataFrame(columns=COLUMNAS_MATRIZ_606)
            st.rerun()

    with st.expander("Asistente Automático de Retenciones DGII (ITBIS 30%/100% e ISR 2%/10%)", expanded=False):
        c_ret1, c_ret2, c_ret3 = st.columns([2, 2, 2])
        with c_ret1:
            tasa_pf_sel = st.selectbox(
                "Tasa ISR por defecto para Personas Físicas:",
                [("10% Honorarios Profesionales (Código 02)", 0.10), ("2% Servicios Técnicos / Otras Rentas (Código 03)", 0.02)],
                format_func=lambda x: x[0]
            )
        with c_ret2:
            ret_30_check = st.checkbox("Aplicar 30% ITBIS a servicios de Personas Jurídicas (Norma 02-05)", value=True)
        with c_ret3:
            if st.button("Aplicar Retenciones a la Matriz Actual", use_container_width=True):
                if not st.session_state.matriz_actual.empty:
                    st.session_state.matriz_actual = aplicar_retenciones_automaticas(
                        st.session_state.matriz_actual,
                        tasa_isr_pf=tasa_pf_sel[1],
                        aplicar_30_juridico=ret_30_check
                    )
                    st.success("Retenciones calculadas y aplicadas según reglas DGII.")
                    st.rerun()

    st.divider()

    df_incidencias = validar_matriz_606(st.session_state.matriz_actual)

    m1, m2, m3, m4 = st.columns(4)
    total_regs = len(st.session_state.matriz_actual)
    total_fact_actual = pd.to_numeric(st.session_state.matriz_actual["Total_Monto_Facturado"], errors="coerce").fillna(0).sum() if total_regs else 0.0
    total_itbis_actual = pd.to_numeric(st.session_state.matriz_actual["ITBIS_Facturado"], errors="coerce").fillna(0).sum() if total_regs else 0.0
    total_errores = len(df_incidencias)

    m1.metric("Registros en Mesa", f"{total_regs}")
    m2.metric("Total Facturado (RD$)", f"{total_fact_actual:,.2f}")
    m3.metric("Total ITBIS (RD$)", f"{total_itbis_actual:,.2f}")
    m4.metric("Incidencias / Fallos", f"{total_errores}")

    if not df_incidencias.empty:
        with st.expander(f"Reporte de Incidencias y Fallos Detectados ({total_errores}) — Corrige en la tabla inferior", expanded=True):
            st.dataframe(df_incidencias, use_container_width=True, hide_index=True)
    elif total_regs > 0:
        st.success("Validación DGII superada: 0 incidencias detectadas en la matriz.")

    st.subheader("Editor en Línea de Matriz 606 (Edita celdas, agrega o borra filas)")
    df_editado = st.data_editor(
        st.session_state.matriz_actual,
        num_rows="dynamic",
        use_container_width=True,
        key="editor_matriz_606"
    )
    st.session_state.matriz_actual = df_editado

    df_incidencias_post = validar_matriz_606(st.session_state.matriz_actual)

    st.divider()
    st.subheader("Guardar en Histórico y Exportar Formatos Oficiales")
    col_exp1, col_exp2, col_exp3 = st.columns(3)

    with col_exp1:
        etiqueta_guardado = st.text_input("Nombre del lote / cierre mensual:", value=f"Cierre_606_{periodo_activo}")
        if st.button("Guardar Operación en Histórico Mensual", use_container_width=True):
            if not st.session_state.matriz_actual.empty:
                save_historico_lote(
                    empresa_rnc_activa,
                    periodo_activo,
                    "OPERACION_MENSUAL",
                    etiqueta_guardado,
                    st.session_state.matriz_actual
                )
                st.success("Operación guardada en el histórico de la empresa.")
            else:
                st.warning("La matriz está vacía.")

    with col_exp2:
        if not st.session_state.matriz_actual.empty:
            excel_bytes = generar_excel_matriz_606(
                empresa_rnc_activa,
                empresa_nombre_activa,
                periodo_activo,
                st.session_state.matriz_actual,
                df_incidencias_post
            )
            st.download_button(
                label="Descargar Matriz Excel 606 + Incidencias (.xlsx)",
                data=excel_bytes,
                file_name=f"Matriz_DGII_606_{empresa_rnc_activa}_{periodo_activo}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

    with col_exp3:
        if not st.session_state.matriz_actual.empty:
            txt_dgii = generar_txt_dgii_606(empresa_rnc_activa, periodo_activo, st.session_state.matriz_actual)
            st.download_button(
                label="Descargar Archivo Oficial DGII (.txt)",
                data=txt_dgii.encode("utf-8"),
                file_name=f"DGII_F_606_{empresa_rnc_activa}_{periodo_activo}.txt",
                mime="text/plain",
                use_container_width=True
            )

# ------------------------------------------------------------------------------
# PESTAÑA 2: CATÁLOGO DE SUPLIDORES FRECUENTES POR EMPRESA
# ------------------------------------------------------------------------------
with tab2:
    st.subheader(f"Catálogo de Suplidores Frecuentes — {empresa_nombre_activa}")
    st.caption("Cada factura importada cuyo RNC/Cédula coincida con este catálogo heredará automáticamente su Razón Social, Tipo de Gasto DGII y Retenciones.")

    with st.form("form_suplidor_frecuente"):
        c_s1, c_s2, c_s3 = st.columns([1.5, 2.5, 2])
        with c_s1:
            sup_rnc = st.text_input("RNC / Cédula del Suplidor:")
        with c_s2:
            sup_razon = st.text_input("Razón Social / Nombre del Suplidor:")
        with c_s3:
            sup_tipo_bs = st.selectbox(
                "Tipo de Gasto DGII (606):",
                list(TIPOS_BIENES_SERVICIOS_606.keys()),
                format_func=lambda k: TIPOS_BIENES_SERVICIOS_606[k],
                index=1
            )

        c_s4, c_s5, c_s6, c_s7 = st.columns([1.5, 1.5, 2, 1.5])
        with c_s4:
            sup_forma_pago = st.selectbox(
                "Forma de Pago Habitual:",
                list(FORMAS_PAGO_606.keys()),
                format_func=lambda k: FORMAS_PAGO_606[k],
                index=1
            )
        with c_s5:
            sup_pct_itbis = st.selectbox(
                "% Retención ITBIS:",
                [0.0, 30.0, 100.0],
                format_func=lambda x: f"{int(x)}%"
            )
        with c_s6:
            sup_tipo_isr = st.selectbox(
                "Código Retención ISR:",
                ["", "01", "02", "03", "04", "07"],
                format_func=lambda k: "Sin retención ISR" if k == "" else TIPOS_RETENCION_ISR_606[k]
            )
        with c_s7:
            sup_pct_isr = st.selectbox(
                "% Retención ISR:",
                [0.0, 2.0, 5.0, 10.0],
                format_func=lambda x: f"{int(x)}%"
            )

        if st.form_submit_button("Guardar / Actualizar Suplidor Frecuente", type="primary"):
            rnc_limpio = re.sub(r"\D", "", sup_rnc)
            if len(rnc_limpio) in (9, 11) and sup_razon.strip():
                upsert_suplidor_frecuente(
                    empresa_rnc_activa,
                    rnc_limpio,
                    sup_razon,
                    sup_tipo_bs,
                    sup_forma_pago,
                    sup_pct_itbis,
                    sup_tipo_isr,
                    sup_pct_isr
                )
                st.success(f"Suplidor '{sup_razon.upper()}' guardado para {empresa_nombre_activa}.")
                st.rerun()
            else:
                st.error("Verifica que el RNC/Cédula tenga 9 u 11 dígitos y que la Razón Social no esté vacía.")

    st.divider()
    df_sup_empresa = get_suplidores_empresa(empresa_rnc_activa)

    if df_sup_empresa.empty:
        st.info("Aún no hay suplidores frecuentes registrados para esta empresa.")
    else:
        st.dataframe(df_sup_empresa, use_container_width=True, hide_index=True)

        col_act1, col_act2, col_act3 = st.columns([2, 2, 2])
        with col_act1:
            if st.button("Aplicar Catálogo a Facturas en Mesa Actual", use_container_width=True):
                if not st.session_state.matriz_actual.empty:
                    st.session_state.matriz_actual = autocompletar_con_suplidores(
                        st.session_state.matriz_actual, empresa_rnc_activa
                    )
                    st.success("Mesa de trabajo actualizada con los datos del catálogo de suplidores.")
                else:
                    st.warning("No hay facturas cargadas en la mesa de trabajo.")

        with col_act2:
            out_sup = io.BytesIO()
            with pd.ExcelWriter(out_sup, engine="openpyxl") as writer:
                df_sup_empresa.to_excel(writer, sheet_name="Suplidores_Frecuentes", index=False)
            st.download_button(
                "Exportar Catálogo a Excel (.xlsx)",
                data=out_sup.getvalue(),
                file_name=f"Suplidores_606_{empresa_rnc_activa}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        with col_act3:
            sup_del_id = st.selectbox(
                "Eliminar suplidor (ID):",
                df_sup_empresa["id"].tolist(),
                format_func=lambda x: f"ID {x} - {df_sup_empresa[df_sup_empresa['id']==x]['razon_social'].values[0]}"
            )
            if st.button("Borrar Suplidor Seleccionado", use_container_width=True):
                delete_suplidor_frecuente(int(sup_del_id))
                st.warning("Suplidor eliminado.")
                st.rerun()

# ------------------------------------------------------------------------------
# PESTAÑA 3: HISTÓRICO MENSUAL, TRABAJOS VIEJOS E IMPORTAR TXT ENVIADO
# ------------------------------------------------------------------------------
with tab3:
    st.subheader("Importar Archivo TXT 606 Enviado Anteriormente (Trabajos Viejos)")
    col_old1, col_old2, col_old3 = st.columns([2, 2, 2])
    with col_old1:
        txt_viejo = st.file_uploader("Cargar archivo .TXT 606 enviado:", type=["txt"], key="upload_txt_viejo")
    with col_old2:
        periodo_viejo = st.text_input("Período del trabajo viejo (AAAAMM):", value="202610", max_chars=6)
    with col_old3:
        etiqueta_vieja = st.text_input("Descripción del trabajo viejo:", value="TXT Enviado DGII Histórico")

    if st.button("Importar y Guardar TXT Enviado en Histórico"):
        if txt_viejo is not None:
            contenido_txt = txt_viejo.read().decode("utf-8", errors="ignore")
            df_txt_old = pd.DataFrame(parse_text_to_606_rows(contenido_txt, txt_viejo.name), columns=COLUMNAS_MATRIZ_606)
            df_txt_old = autocompletar_con_suplidores(df_txt_old, empresa_rnc_activa)
            if not df_txt_old.empty:
                save_historico_lote(
                    empresa_rnc_activa,
                    periodo_viejo,
                    "TXT_ENVIADO_HISTORICO",
                    etiqueta_vieja,
                    df_txt_old
                )
                st.success(f"Archivo histórico guardado con {len(df_txt_old)} registros.")
            else:
                st.error("El archivo TXT no contiene líneas válidas del Formato 606.")
        else:
            st.warning("Selecciona un archivo .txt primero.")

    st.divider()
    st.subheader(f"Histórico de Operaciones Guardadas — {empresa_nombre_activa}")
    df_hist = get_historico_empresa(empresa_rnc_activa)

    if df_hist.empty:
        st.info("Esta empresa aún no tiene lotes guardados en su histórico.")
    else:
        st.dataframe(
            df_hist[["id", "periodo", "tipo_registro", "etiqueta", "total_registros", "total_facturado", "total_itbis", "guardado_en"]],
            use_container_width=True,
            hide_index=True
        )

        lote_ids = df_hist["id"].tolist()
        lote_sel_id = st.selectbox(
            "Selecciona el ID del lote histórico para editar en línea, cargar a la mesa de trabajo o eliminar:",
            lote_ids
        )
        fila_lote = df_hist[df_hist["id"] == lote_sel_id].iloc[0]
        df_lote_data = pd.read_json(io.StringIO(fila_lote["datos_json"]), orient="records")

        st.markdown(f"**Editando Lote #{lote_sel_id} — Período `{fila_lote['periodo']}` ({fila_lote['etiqueta']})**")
        df_lote_editado = st.data_editor(df_lote_data, num_rows="dynamic", use_container_width=True, key=f"hist_editor_{lote_sel_id}")

        col_h1, col_h2, col_h3, col_h4 = st.columns(4)
        with col_h1:
            if st.button("Guardar Cambios en este Histórico", use_container_width=True):
                update_historico_lote(int(lote_sel_id), fila_lote["etiqueta"], df_lote_editado)
                st.success("Histórico actualizado.")
                st.rerun()
        with col_h2:
            if st.button("Cargar Lote a Mesa Principal", use_container_width=True):
                st.session_state.matriz_actual = df_lote_editado
                st.success("Lote cargado en la pestaña 1.")
        with col_h3:
            excel_hist = generar_excel_matriz_606(
                empresa_rnc_activa,
                empresa_nombre_activa,
                fila_lote["periodo"],
                df_lote_editado,
                validar_matriz_606(df_lote_editado)
            )
            st.download_button(
                "Exportar Lote a Excel (.xlsx)",
                data=excel_hist,
                file_name=f"Historico_606_{empresa_rnc_activa}_{fila_lote['periodo']}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with col_h4:
            if st.button("Borrar este Lote Histórico", use_container_width=True):
                delete_historico_lote(int(lote_sel_id))
                st.warning("Lote eliminado del histórico.")
                st.rerun()

# ------------------------------------------------------------------------------
# PESTAÑA 4: ESTADO DE INGRESOS Y EGRESOS + ACUMULADO DE GASTOS SEGÚN DGII
# ------------------------------------------------------------------------------
with tab4:
    st.subheader("Registro de Ingresos y Egresos Complementarios")
    with st.form("form_movimiento_financiero"):
        c_m1, c_m2, c_m3, c_m4 = st.columns(4)
        with c_m1:
            tipo_mov = st.selectbox("Tipo:", ["INGRESO", "EGRESO"])
        with c_m2:
            concepto_mov = st.text_input("Concepto / Cliente / Suplidor:")
        with c_m3:
            cat_dgii_mov = st.selectbox("Categoría Gasto DGII (si aplica):", list(TIPOS_BIENES_SERVICIOS_606.values()))
        with c_m4:
            monto_mov = st.number_input("Monto (RD$):", min_value=0.0, step=100.0)
        itbis_mov = st.number_input("ITBIS Asociado (RD$):", min_value=0.0, step=10.0)

        if st.form_submit_button("Registrar Movimiento"):
            if concepto_mov.strip() and monto_mov > 0:
                conn = sqlite3.connect(DB_PATH)
                cur = conn.cursor()
                cur.execute("""
                    INSERT INTO ingresos_egresos (empresa_rnc, periodo, tipo_movimiento, concepto, categoria_dgii, monto, itbis, fecha)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """, (empresa_rnc_activa, periodo_activo, tipo_mov, concepto_mov.strip(), cat_dgii_mov, float(monto_mov), float(itbis_mov), datetime.now().strftime("%Y-%m-%d")))
                conn.commit()
                conn.close()
                st.success("Movimiento registrado.")
                st.rerun()

    conn = sqlite3.connect(DB_PATH)
    df_movs = pd.read_sql_query(
        "SELECT id, periodo, tipo_movimiento, concepto, categoria_dgii, monto, itbis, fecha FROM ingresos_egresos WHERE empresa_rnc = ?",
        conn,
        params=(empresa_rnc_activa,)
    )
    conn.close()

    df_hist_all = get_historico_empresa(empresa_rnc_activa)
    frames_606 = []
    for _, hrow in df_hist_all.iterrows():
        frames_606.append(pd.read_json(io.StringIO(hrow["datos_json"]), orient="records"))
    if not st.session_state.matriz_actual.empty:
        frames_606.append(st.session_state.matriz_actual)

    df_consolidado_606 = pd.concat(frames_606, ignore_index=True) if frames_606 else pd.DataFrame(columns=COLUMNAS_MATRIZ_606)

    total_ingresos = df_movs[df_movs["tipo_movimiento"] == "INGRESO"]["monto"].sum() if not df_movs.empty else 0.0
    egresos_manuales = df_movs[df_movs["tipo_movimiento"] == "EGRESO"]["monto"].sum() if not df_movs.empty else 0.0
    egresos_606 = pd.to_numeric(df_consolidado_606["Total_Monto_Facturado"], errors="coerce").fillna(0.0).sum() if not df_consolidado_606.empty else 0.0
    total_egresos = egresos_manuales + egresos_606
    resultado_neto = total_ingresos - total_egresos

    st.divider()
    st.subheader(f"Estado Consolidado de Ingresos y Egresos — {empresa_nombre_activa}")
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Ingresos (RD$)", f"{total_ingresos:,.2f}")
    k2.metric("Egresos Formato 606 (RD$)", f"{egresos_606:,.2f}")
    k3.metric("Total Egresos (RD$)", f"{total_egresos:,.2f}")
    k4.metric("Resultado Neto (RD$)", f"{resultado_neto:,.2f}")

    st.subheader("Acumulado de Gastos Clasificados según Categorías DGII (01 - 11)")
    if not df_consolidado_606.empty:
        df_consolidado_606["Total_Monto_Facturado"] = pd.to_numeric(df_consolidado_606["Total_Monto_Facturado"], errors="coerce").fillna(0.0)
        df_consolidado_606["ITBIS_Facturado"] = pd.to_numeric(df_consolidado_606["ITBIS_Facturado"], errors="coerce").fillna(0.0)
        df_consolidado_606["Categoria_DGII"] = df_consolidado_606["Tipo_Bienes_Servicios"].astype(str).map(TIPOS_BIENES_SERVICIOS_606).fillna("02 - Gastos por Trabajos, Suministros y Servicios")

        df_acum_dgii = (
            df_consolidado_606.groupby("Categoria_DGII", as_index=False)[["Total_Monto_Facturado", "ITBIS_Facturado"]]
            .sum()
            .rename(columns={"Total_Monto_Facturado": "Monto_Acumulado_RD", "ITBIS_Facturado": "ITBIS_Acumulado_RD"})
        )
        st.dataframe(df_acum_dgii, use_container_width=True, hide_index=True)

        out_estado = io.BytesIO()
        with pd.ExcelWriter(out_estado, engine="openpyxl") as writer:
            pd.DataFrame([
                {"Rubro": "Total Ingresos", "Monto_RD": total_ingresos},
                {"Rubro": "Egresos Compras/Gastos 606", "Monto_RD": egresos_606},
                {"Rubro": "Otros Egresos Registrados", "Monto_RD": egresos_manuales},
                {"Rubro": "Total Egresos", "Monto_RD": total_egresos},
                {"Rubro": "Resultado Neto", "Monto_RD": resultado_neto},
            ]).to_excel(writer, sheet_name="Estado_Ingresos_Egresos", index=False)
            df_acum_dgii.to_excel(writer, sheet_name="Gastos_Acumulados_DGII", index=False)
            if not df_movs.empty:
                df_movs.to_excel(writer, sheet_name="Detalle_Movimientos", index=False)

        st.download_button(
            "Descargar Estado de Ingresos y Egresos + Gastos DGII (.xlsx)",
            data=out_estado.getvalue(),
            file_name=f"Estado_Ingresos_Egresos_{empresa_rnc_activa}_{periodo_activo}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.info("No hay gastos registrados aún para acumular por categoría DGII.")

# ------------------------------------------------------------------------------
# PESTAÑA 5: CONSOLA CLÁSICA (INICIAR / DESCARGAR LOG / LIMPIAR LOG)
# ------------------------------------------------------------------------------
with tab5:
    st.subheader("Generador Clásico en Tiempo Real (index.html + generatorLine.js)")
    html_path = os.path.join(BASE_DIR, "index.html")
    js_path = os.path.join(BASE_DIR, "generatorLine.js")

    if os.path.exists(html_path):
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
        components.html(html_content, height=700, scrolling=True)
