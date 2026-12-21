from __future__ import annotations

import base64
import csv
import difflib
import html
import io
import numbers
import os
import re
import smtplib
import ssl
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
import uuid
from contextlib import contextmanager
from types import SimpleNamespace
from datetime import date, datetime, timedelta, timezone
from email import policy as _policy
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from supabase import create_client, Client

# ==============================================================================
# CONFIGURACIÓN DE PÁGINA (ESTILO OFICIAL ECIEM · UCN)
# ==============================================================================
st.set_page_config(
    page_title="Gestión de Inasistencias · ECIEM UCN",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ==============================================================================
# CARGA DE IMÁGENES DESDE assets/ (LOGO UCN + FONDO CAMPUS)
# ==============================================================================
def cargar_imagen_base64(rutas_posibles):
    for ruta in rutas_posibles:
        if os.path.exists(ruta):
            with open(ruta, "rb") as f:
                ext = os.path.splitext(ruta)[1].lower().lstrip(".")
                mime = "png" if ext == "png" else ("jpeg" if ext in ("jpg", "jpeg") else "svg+xml")
                b64 = base64.b64encode(f.read()).decode("utf-8")
                return f"data:image/{mime};base64,{b64}"
    return None

LOGO_UCN_B64 = cargar_imagen_base64(
    ["assets/logo_ucn.png", "assets/logo_ucn.jpg", "logo_ucn.png"]
)
FONDO_CAMPUS_B64 = cargar_imagen_base64(
    ["assets/fondo_campus.jpg", "assets/fondo_campus.png", "assets/fondo_campus.jpeg", "fondo_campus.jpg", "fondo_campus.png"]
)

CARRERAS_OFICIALES = [
    "Ingeniería Comercial",
    "Ingeniería en Información y Control de Gestión",
]

# Cada Jefatura de Carrera ve únicamente a los estudiantes de su carrera.
# Para agregar otro usuario, basta con sumar su correo a este diccionario.
CARRERA_POR_CORREO = {
    "jc.iicg.cqbo@ucn.cl": "Ingeniería en Información y Control de Gestión",
    "jc.ico.cqbo@ucn.cl": "Ingeniería Comercial",
}

def carrera_del_usuario(user: dict):
    """Carrera asignada al usuario (None = sin restricción).
    Si la sesión trae una carrera explícita (login Google en modo prueba) se usa esa;
    si no, se busca por correo en CARRERA_POR_CORREO."""
    user = user or {}
    if user.get("carrera"):
        return user["carrera"]
    correo = str(user.get("email", "")).strip().lower()
    return CARRERA_POR_CORREO.get(correo)

# ==============================================================================
# ACCESO CON GOOGLE (OIDC) · MODO PRUEBA: LISTA CERRADA DE CORREOS
# ==============================================================================
# Solo estos correos pueden entrar. Cualquier otra cuenta Google es rechazada.
# Cada correo se asigna a UN perfil. Un mismo correo no debería repetirse en dos perfiles:
# al entrar con Google, la app lo envía directo a la pantalla de su perfil.
CORREOS_POR_PERFIL = {
    "Secretaría": {"jonathan.gonzalez@alumnos.ucn.cl"},
    "Jefatura de Carrera": set(),   # ej.: {"jc.iicg.cqbo@ucn.cl"}
    "Docente": set(),               # ej.: {"carlos.silva@ucn.cl"}
}
CORREOS_AUTORIZADOS_GOOGLE = set().union(*CORREOS_POR_PERFIL.values())

# Docentes: no van en la lista fija. Entran solo si Secretaría registró y confirmó su correo
# en "Gestionar docentes" (dim_docente): correo real (no «pendiente»), cuenta activa.
ACCESO_DOCENTES_POR_SECRETARIA = True

@st.cache_data(ttl=20, show_spinner=False)
def _docente_por_correo(correo: str):
    try:
        filas = supabase.table("dim_docente").select("id_docente,nombre_docente,email,activo").execute().data or []
    except Exception:
        return None
    for d in filas:
        if str(d.get("email", "")).strip().lower() == correo:
            return dict(d)
    return None

def docente_confirmado(correo: str):
    """Fila del docente si Secretaría confirmó su correo y la cuenta está activa; si no, None."""
    correo = (correo or "").strip().lower()
    if not ACCESO_DOCENTES_POR_SECRETARIA or not correo:
        return None
    if correo.endswith("@" + DOMINIO_DOCENTE_PENDIENTE):
        return None
    d = _docente_por_correo(correo)
    return d if d and d.get("activo", True) else None

def perfiles_permitidos(correo: str) -> list:
    correo = (correo or "").strip().lower()
    perfiles = [p for p, mails in CORREOS_POR_PERFIL.items()
                if correo in {m.strip().lower() for m in mails}]
    if "Docente" not in perfiles and docente_confirmado(correo):
        perfiles.append("Docente")
    return perfiles
# Carrera con la que actúa cada correo autorizado cuando entra como Jefatura de Carrera.
CARRERA_GOOGLE_PRUEBA = {
    "jonathan.gonzalez@alumnos.ucn.cl": "Ingeniería en Información y Control de Gestión",
}
# Tabla de funcionarios (Secretaría / Jefatura) en Supabase. Ajusta si se llama distinto.
TABLA_FUNCIONARIOS = "dim_funcionario"
PERFILES_LOGIN = ["Secretaría", "Jefatura de Carrera", "Docente"]

GOOGLE_G_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 48 48">'
    '<path fill="#EA4335" d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"/>'
    '<path fill="#4285F4" d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"/>'
    '<path fill="#FBBC05" d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"/>'
    '<path fill="#34A853" d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"/>'
    '</svg>'
)
GOOGLE_G_B64 = base64.b64encode(GOOGLE_G_SVG.encode("utf-8")).decode("utf-8")

def css_boton_google(key: str) -> str:
    """Estilo del botón oficial 'Sign in with Google' aplicado a un st.button con esa key."""
    return f"""
    <style>
    .st-key-{key} button {{
        background: #FFFFFF url('data:image/svg+xml;base64,{GOOGLE_G_B64}') no-repeat 16px center !important;
        background-size: 20px 20px !important;
        border: 1px solid #DADCE0 !important;
        border-radius: 6px !important;
        color: #3C4043 !important;
        font-family: 'Roboto', 'Segoe UI', Arial, sans-serif !important;
        font-size: 16px !important;
        font-weight: 500 !important;
        min-height: 46px !important;
        padding-left: 44px !important;
        box-shadow: none !important;
    }}
    .st-key-{key} button:hover {{
        background-color: #F8FAFF !important;
        border-color: #D2E3FC !important;
        box-shadow: 0 1px 3px rgba(60,64,67,.25) !important;
    }}
    .st-key-{key} button p {{ color: #3C4043 !important; font-weight: 500 !important; }}
    </style>
    """

def guardar_perfil_en_cookie(perfil: str):
    """Guarda el perfil elegido en una cookie del navegador: al volver de Google la sesión de
    Streamlit se reinicia y esta cookie es la única forma de recordar qué perfil se eligió."""
    components.html(
        f"<script>try{{window.parent.document.cookie='perfil_login='+encodeURIComponent({perfil!r})+"
        f"'; path=/; max-age=900; SameSite=Lax';}}catch(e){{}}</script>",
        height=0,
    )

def perfil_desde_cookie():
    try:
        p = st.context.cookies.get("perfil_login")
    except Exception:
        return None
    if p:
        from urllib.parse import unquote
        p = unquote(p)
    return p if p in PERFILES_LOGIN else None

def usuario_google_actual():
    """Devuelve (correo, estado) del usuario Google en st.user.
    estado: 'sin_sesion' | 'no_verificado' | 'no_autorizado' | 'ok'"""
    try:
        if not st.user.is_logged_in:
            return "", "sin_sesion"
        correo = str(st.user.get("email") or "").strip().lower()
        verificado = st.user.get("email_verified", True)
    except Exception:
        return "", "sin_sesion"
    if verificado is False:
        return correo, "no_verificado"
    if correo not in {c.strip().lower() for c in CORREOS_AUTORIZADOS_GOOGLE} and not docente_confirmado(correo):
        return correo, "no_autorizado"
    return correo, "ok"

ESTADOS_OFICIALES = ["En proceso", "Aceptado", "Rechazado"]

NIVELES_MAPA = {
    "Nivel 1 (1° Semestre)": 1,
    "Nivel 2 (2° Semestre)": 2,
    "Nivel 3 (3° Semestre)": 3,
    "Nivel 4 (4° Semestre)": 4,
    "Nivel 5 (5° Semestre)": 5,
    "Nivel 6 (6° Semestre)": 6,
}

# ==============================================================================
# PERÍODOS DINÁMICOS (ESCALABLE EN EL TIEMPO SIN TOCAR CÓDIGO)
# ==============================================================================
def periodo_de_fecha(f) -> str:
    """Semestre 1 = enero a julio; semestre 2 = agosto a diciembre."""
    return f"{f.year}-{1 if f.month <= 7 else 2}"

MAX_DIAS_JUSTIFICACION = 30  # días corridos; ajustar según el reglamento

def error_periodo(periodo: str, f_ini, f_ter):
    if (f_ter - f_ini).days + 1 > MAX_DIAS_JUSTIFICACION:
        return f"La inasistencia supera el máximo de {MAX_DIAS_JUSTIFICACION} días corridos."
    if periodo_de_fecha(f_ini) != str(periodo) or periodo_de_fecha(f_ter) != str(periodo):
        return (f"Las fechas de inasistencia ({f_ini.strftime('%d/%m/%Y')} al {f_ter.strftime('%d/%m/%Y')}) "
                f"no corresponden al período {periodo} (semestre 1: enero–julio; semestre 2: agosto–diciembre).")
    return None

def periodo_vigente_actual() -> str:
    hoy = date.today()
    sem = 1 if hoy.month <= 7 else 2
    return f"{hoy.year}-{sem}"

def obtener_periodos_dinamicos(df_hechos: pd.DataFrame = None, ofertas: list = None) -> list:
    hoy = date.today()
    vigente = periodo_vigente_actual()
    sem_actual = 1 if hoy.month <= 7 else 2
    siguiente = f"{hoy.year}-2" if sem_actual == 1 else f"{hoy.year + 1}-1"
    anterior = f"{hoy.year - 1}-2" if sem_actual == 1 else f"{hoy.year}-1"

    periodos_set = {vigente, siguiente, anterior}
    if df_hechos is not None and not df_hechos.empty and "periodo" in df_hechos.columns:
        periodos_set.update(p for p in df_hechos["periodo"].dropna().astype(str).tolist() if p.strip())
    if ofertas:
        periodos_set.update(str(o["periodo"]) for o in ofertas if o.get("periodo"))

    def clave_orden(p_str: str):
        m = re.match(r"^(\d{4})-(\d+)$", p_str.strip())
        if m:
            return (int(m.group(1)), int(m.group(2)))
        return (0, 0)

    ordenados = sorted(periodos_set, key=clave_orden, reverse=True)
    if vigente in ordenados:
        ordenados.remove(vigente)
        ordenados.insert(0, vigente)
    return ordenados

# ==============================================================================
# ESTILOS CSS (MODO CLARO BLINDADO + ESTÉTICA OFICIAL ECIEM UCN)
# ==============================================================================
CSS_BASE = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

:root, html, body, .stApp, [data-testid="stAppViewContainer"] {
    color-scheme: light !important;
    --primary-color: #003A70 !important;
    --background-color: #F5F8FC !important;
    --secondary-background-color: #FFFFFF !important;
    --text-color: #0F172A !important;
    --ucn-navy-dark: #002D72;
    --ucn-navy: #003A70;
    --eciem-slate: #4E73A3;
    --eciem-pill-bg: #EEF3F8;
    --ucn-gold: #E6B800;
}

[data-testid="stSidebar"],
[data-testid="collapsedControl"],
#MainMenu,
footer,
header[data-testid="stHeader"],
[data-testid="stToolbar"],
[data-testid="stDecoration"] {
    display: none !important;
    height: 0 !important;
}

html, body, [class*="css"], .stApp {
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif !important;
    color: #0F172A !important;
    margin: 0 !important;
    padding: 0 !important;
}

[data-testid="stAppViewContainer"],
[data-testid="stMain"],
section.main {
    padding-top: 0 !important;
    margin-top: 0 !important;
}

.stApp {
    background: #F5F8FC !important;
}

.block-container {
    max-width: 1180px !important;
    padding-top: 1rem !important;
    padding-bottom: 3rem !important;
    padding-left: 1.5rem !important;
    padding-right: 1.5rem !important;
}

/* TARJETAS BLANCAS SÓLIDAS */
html body div[data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"] .ucn-solid-card),
html body div[data-testid="stVerticalBlock"]:has(> .element-container .ucn-solid-card),
html body [data-testid="stVerticalBlockBorderWrapper"] {
    background-color: #FFFFFF !important;
    border: 1px solid #DCE5F0 !important;
    border-radius: 16px !important;
    padding: 1.5rem 1.75rem !important;
    box-shadow: 0 8px 26px rgba(0, 28, 70, 0.08) !important;
}

/* ENCABEZADO SUPERIOR */
.ucn-header-bar {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 14px;
    padding: 10px 22px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
    min-height: 60px;
}
.ucn-brand-group {
    display: flex;
    align-items: center;
    gap: 14px;
}
.ucn-logo-box {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    height: 40px;
}
.ucn-brand-logo {
    max-height: 38px;
    width: auto;
    object-fit: contain;
    display: block;
}
.ucn-brand-divider {
    width: 1px;
    height: 28px;
    background: #CBD5E1;
    flex-shrink: 0;
}
.ucn-unit-title {
    font-size: 13.5px;
    font-weight: 700;
    color: #003A70;
    line-height: 1.2;
}
.ucn-unit-sub {
    font-size: 11.5px;
    font-weight: 500;
    color: #475569;
    line-height: 1.2;
}
.ucn-role-pill {
    display: inline-flex;
    align-items: center;
    height: 28px;
    font-size: 12.5px;
    font-weight: 600;
    color: #003A70;
    background: #EEF3F8;
    padding: 0 13px;
    border-radius: 999px;
    white-space: nowrap;
}
.ucn-campus-tag {
    font-size: 13.5px;
    font-weight: 600;
    color: #003A70;
    white-space: nowrap;
}

/* BANNER INSTITUCIONAL */
.ucn-banner {
    background: linear-gradient(100deg, #002D72 0%, #004488 65%, #1E5A99 100%);
    border-left: 6px solid #E6B800;
    border-radius: 14px;
    padding: 18px 26px;
    margin-top: 10px;
    margin-bottom: 16px;
    color: #FFFFFF;
    box-shadow: 0 4px 14px rgba(0, 45, 114, 0.08);
    display: flex;
    align-items: center;
    justify-content: space-between;
}
.ucn-banner h1 {
    margin: 0 0 3px 0 !important;
    font-size: 24px !important;
    font-weight: 700 !important;
    color: #FFFFFF !important;
    line-height: 1.2 !important;
}
.ucn-banner p {
    margin: 0 !important;
    font-size: 13.5px !important;
    color: #E2ECF7 !important;
    font-weight: 400 !important;
}
.ucn-banner-tag {
    background: rgba(255, 255, 255, 0.14);
    border: 1px solid rgba(255, 255, 255, 0.22);
    color: #FFFFFF;
    font-size: 12px;
    font-weight: 600;
    padding: 6px 14px;
    border-radius: 999px;
    white-space: nowrap;
}

/* BOTONES TIPO PÍLDORA ECIEM / UCN */
html body div.stButton > button,
html body div.stDownloadButton > button,
html body div.stFormSubmitButton > button {
    border-radius: 999px !important;
    min-height: 42px !important;
    height: 42px !important;
    font-weight: 600 !important;
    font-size: 13.5px !important;
    padding: 0 18px !important;
    transition: all 0.16s ease !important;
    box-shadow: none !important;
    margin: 0 !important;
}

html body div.stButton > button[kind="primary"],
html body div.stButton > button[data-testid="stBaseButton-primary"],
html body div.stDownloadButton > button[kind="primary"],
html body div.stDownloadButton > button[data-testid="stBaseButton-primary"],
html body div.stFormSubmitButton > button,
html body div.stFormSubmitButton > button[kind="primary"],
html body div.stFormSubmitButton > button[data-testid="stBaseButton-primaryFormSubmit"] {
    background-color: #003A70 !important;
    border: 1px solid #003A70 !important;
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
}
html body div.stButton > button[kind="primary"]:hover,
html body div.stButton > button[data-testid="stBaseButton-primary"]:hover,
html body div.stDownloadButton > button[kind="primary"]:hover,
html body div.stFormSubmitButton > button:hover,
html body div.stFormSubmitButton > button[data-testid="stBaseButton-primaryFormSubmit"]:hover {
    background-color: #002D72 !important;
    border-color: #002D72 !important;
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
}

html body div.stButton > button[kind="secondary"],
html body div.stButton > button[data-testid="stBaseButton-secondary"],
html body div.stDownloadButton > button[kind="secondary"],
html body div.stFormSubmitButton > button[kind="secondary"] {
    background-color: #EEF3F8 !important;
    border: 1px solid #CBD5E1 !important;
    color: #0F172A !important;
    -webkit-text-fill-color: #0F172A !important;
}
html body div.stButton > button[kind="secondary"]:hover,
html body div.stButton > button[data-testid="stBaseButton-secondary"]:hover {
    background-color: #E1EAF4 !important;
    border-color: #003A70 !important;
    color: #003A70 !important;
    -webkit-text-fill-color: #003A70 !important;
}

/* BLINDAJE MODO CLARO EN INPUTS, SELECTS, TEXTAREAS Y CALENDARIOS */
html body [data-testid="stTextInput"] div,
html body [data-testid="stDateInput"] div,
html body [data-testid="stSelectbox"] div,
html body [data-testid="stTextArea"] div,
html body div[data-baseweb="input"],
html body div[data-baseweb="input"] div,
html body div[data-baseweb="base-input"],
html body div[data-baseweb="base-input"] div,
html body div[data-baseweb="select"],
html body div[data-baseweb="select"] div {
    background-color: #FFFFFF !important;
    color: #0F172A !important;
}

html body [data-testid="stTextInput"] div[data-baseweb="input"] > div,
html body [data-testid="stDateInput"] div[data-baseweb="input"] > div,
html body [data-testid="stSelectbox"] div[data-baseweb="select"] > div,
html body [data-testid="stTextArea"] textarea {
    border: 1px solid #CBD5E1 !important;
    border-radius: 10px !important;
    min-height: 42px !important;
    background-color: #FFFFFF !important;
}

html body div[data-baseweb="base-input"],
html body div[data-baseweb="base-input"] > div,
html body div[data-baseweb="select"] > div > div {
    border: none !important;
}

html body [data-testid="stTextInput"] input,
html body [data-testid="stDateInput"] input,
html body [data-testid="stSelectbox"] span,
html body [data-testid="stSelectbox"] div,
html body [data-testid="stSelectbox"] input,
html body [data-testid="stTextArea"] textarea,
html body div[data-baseweb="input"] input,
html body div[data-baseweb="base-input"] input,
html body div[data-baseweb="select"] span,
html body div[data-baseweb="select"] div {
    color: #0F172A !important;
    -webkit-text-fill-color: #0F172A !important;
    opacity: 1 !important;
    font-size: 14px !important;
    font-weight: 500 !important;
}

html body input::selection,
html body textarea::selection {
    background-color: #003A70 !important;
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
}

html body input::placeholder,
html body textarea::placeholder {
    color: #64748B !important;
    -webkit-text-fill-color: #64748B !important;
    opacity: 1 !important;
    font-weight: 400 !important;
}

html body [data-testid="stSelectbox"] svg,
html body [data-testid="stDateInput"] svg,
html body [data-testid="stTextInput"] svg,
html body div[data-baseweb="select"] svg,
html body div[data-baseweb="input"] svg {
    fill: #334155 !important;
    color: #334155 !important;
    opacity: 1 !important;
}

html body div[data-baseweb="input"] > div:focus-within,
html body div[data-baseweb="select"] > div:focus-within,
html body [data-testid="stTextArea"] textarea:focus {
    border-color: #003A70 !important;
    box-shadow: 0 0 0 1.5px #003A70 !important;
}

/* POPOVERS Y CALENDARIO EMERGENTE */
html body div[data-baseweb="popover"],
html body div[data-baseweb="popover"] div,
html body div[data-baseweb="popover"] ul,
html body div[data-baseweb="popover"] li,
html body div[data-baseweb="popover"] table,
html body div[data-baseweb="popover"] thead,
html body div[data-baseweb="popover"] tbody,
html body div[data-baseweb="popover"] tr,
html body div[data-baseweb="popover"] th,
html body div[data-baseweb="popover"] td,
html body div[data-baseweb="calendar"],
html body div[data-baseweb="calendar"] div,
html body div[data-baseweb="menu"],
html body ul[role="listbox"],
html body ul[role="listbox"] li {
    background-color: #FFFFFF !important;
    color: #0F172A !important;
    -webkit-text-fill-color: #0F172A !important;
    border-color: #E2E8F0 !important;
}

html body div[data-baseweb="popover"] *,
html body div[data-baseweb="calendar"] *,
html body ul[role="listbox"] * {
    color: #0F172A !important;
    -webkit-text-fill-color: #0F172A !important;
    opacity: 1 !important;
}

html body div[data-baseweb="calendar"] svg,
html body div[data-baseweb="popover"] svg {
    fill: #003A70 !important;
    color: #003A70 !important;
}

html body div[data-baseweb="calendar"] [aria-selected="true"],
html body div[data-baseweb="calendar"] [aria-selected="true"] *,
html body ul[role="listbox"] li:hover,
html body ul[role="listbox"] li:hover *,
html body ul[role="listbox"] li[aria-selected="true"],
html body ul[role="listbox"] li[aria-selected="true"] * {
    background-color: #003A70 !important;
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
    font-weight: 600 !important;
}

html body div[data-baseweb="calendar"] [role="gridcell"]:hover,
html body div[data-baseweb="calendar"] [role="gridcell"]:hover * {
    background-color: #EEF3F8 !important;
    color: #003A70 !important;
    -webkit-text-fill-color: #003A70 !important;
}

html body .stTextInput label,
html body .stSelectbox label,
html body .stDateInput label,
html body .stTextArea label,
html body .stFileUploader label,
html body .stTextInput label p,
html body .stSelectbox label p,
html body .stDateInput label p,
html body .stTextArea label p,
html body .stFileUploader label p {
    color: #1E293B !important;
    -webkit-text-fill-color: #1E293B !important;
    font-weight: 600 !important;
    font-size: 13.5px !important;
    margin-bottom: 4px !important;
}

html body [data-testid="stFileUploader"] section,
html body [data-testid="stFileUploaderDropzone"] {
    background-color: #F8FAFC !important;
    border: 1.5px dashed #CBD5E1 !important;
    border-radius: 12px !important;
    color: #1E293B !important;
}
html body [data-testid="stFileUploaderDropzone"] small,
html body [data-testid="stFileUploaderDropzone"] span,
html body [data-testid="stFileUploaderDropzone"] div {
    color: #475569 !important;
    -webkit-text-fill-color: #475569 !important;
}
html body [data-testid="stFileUploaderDropzone"] button {
    background-color: #FFFFFF !important;
    color: #003A70 !important;
    -webkit-text-fill-color: #003A70 !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 999px !important;
}

/* TARJETAS KPI */
.ucn-kpi-card {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-top: 4px solid #4E73A3;
    border-radius: 14px;
    padding: 18px 22px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.03);
    margin-bottom: 14px;
}
.ucn-kpi-card.gold-accent {
    border-top-color: #E6B800;
}
.ucn-kpi-card.green-accent {
    border-top-color: #256747;
}
.ucn-kpi-info-title {
    font-size: 13.5px;
    font-weight: 600;
    color: #475569;
    margin-bottom: 2px;
}
.ucn-kpi-info-sub {
    font-size: 12px;
    color: #64748B;
}
.ucn-kpi-number {
    font-size: 32px;
    font-weight: 800;
    color: #003A70;
    line-height: 1;
    background: #EEF3F8;
    padding: 10px 18px;
    border-radius: 12px;
}
.ucn-kpi-card.gold-accent .ucn-kpi-number {
    background: #FBF4E3;
    color: #825F1A;
}
.ucn-kpi-card.green-accent .ucn-kpi-number {
    background: #EAF5EE;
    color: #256747;
}

/* TABLAS MODERNAS */
.ucn-section-title {
    font-size: 16.5px;
    font-weight: 700;
    color: #1E293B;
    margin: 18px 0 10px 0;
    display: flex;
    align-items: center;
    gap: 8px;
}
.ucn-table-wrap {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 14px;
    overflow-x: auto;
    margin-bottom: 14px;
    box-shadow: 0 2px 10px rgba(15, 23, 42, 0.03);
}
table.ucn-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 13.5px;
    color: #334155;
    border: none;
}
table.ucn-table thead tr {
    background-color: #F8FAFC;
    border-bottom: 1px solid #E2E8F0;
}
table.ucn-table th {
    text-align: left;
    padding: 13px 18px;
    font-size: 12px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.4px;
    color: #64748B;
    white-space: nowrap;
    border: none !important;
}
table.ucn-table td {
    padding: 14px 18px;
    border-bottom: 1px solid #F1F5F9;
    border-left: none !important;
    border-right: none !important;
    vertical-align: middle;
}
table.ucn-table tbody tr:last-child td {
    border-bottom: none;
}
table.ucn-table tbody tr {
    transition: background-color 0.14s ease;
}
table.ucn-table tbody tr:hover {
    background-color: #F8FAFC;
}
table.ucn-table tbody tr.ucn-row-selected {
    background-color: #EEF3F8 !important;
}
.ucn-sol-id {
    font-weight: 700;
    color: #4E73A3;
    font-size: 14px;
}
.ucn-file-link {
    color: #B4691E;
    font-weight: 500;
    font-size: 13px;
}

.ucn-badge {
    display: inline-block;
    padding: 5px 14px;
    border-radius: 999px;
    font-size: 12px;
    font-weight: 600;
    text-align: center;
    min-width: 94px;
    white-space: nowrap;
}
.ucn-badge-proceso {
    background-color: #FBF4E3;
    color: #825F1A;
}
.ucn-badge-aceptado {
    background-color: #EAF5EE;
    color: #256747;
}
.ucn-badge-rechazado {
    background-color: #FCEEEE;
    color: #A73535;
}

/* PASOS NUMERADOS */
.ucn-step-header {
    display: flex;
    align-items: center;
    gap: 10px;
    margin: 0 0 14px 0;
    padding-bottom: 10px;
    border-bottom: 1px solid #F1F5F9;
}
.ucn-step-num {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 24px;
    height: 24px;
    border-radius: 999px;
    background: #003A70;
    color: #FFFFFF;
    font-size: 12px;
    font-weight: 700;
    flex-shrink: 0;
}
.ucn-step-title {
    font-size: 15px;
    font-weight: 700;
    color: #1E293B;
}
.ucn-step-sub {
    font-size: 12.5px;
    color: #64748B;
    margin-left: auto;
}

/* FRANJAS DE FEEDBACK */
.ucn-strip-ok {
    background: #EAF5EE;
    border: 1px solid #CBE6D5;
    color: #256747;
    border-radius: 10px;
    padding: 11px 16px;
    font-size: 13.5px;
    font-weight: 600;
    margin: 8px 0 12px 0;
}
.ucn-strip-err {
    background: #FCEEEE;
    border: 1px solid #F3CACA;
    color: #A73535;
    border-radius: 10px;
    padding: 11px 16px;
    font-size: 13px;
    font-weight: 600;
    margin: 8px 0 12px 0;
}
.ucn-strip-warn {
    background: #FBF4E3;
    border: 1px solid #EFE0B8;
    color: #825F1A;
    border-radius: 10px;
    padding: 11px 16px;
    font-size: 13px;
    font-weight: 500;
    margin: 8px 0 12px 0;
}
.ucn-strip-info {
    background: #EEF3F8;
    border: 1px solid #DCE5F0;
    color: #334155;
    border-radius: 10px;
    padding: 11px 16px;
    font-size: 13px;
    font-weight: 500;
    margin: 8px 0 12px 0;
}

.ucn-soft-box {
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    padding: 13px 16px;
    margin: 0;
}
.ucn-soft-box-title {
    font-size: 15px;
    font-weight: 700;
    color: #003A70;
    margin-bottom: 3px;
}
.ucn-soft-box-sub {
    font-size: 13px;
    color: #475569;
    line-height: 1.45;
}
.ucn-summary-bar {
    display: flex;
    flex-wrap: wrap;
    gap: 22px;
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    padding: 12px 18px;
    font-size: 13px;
    font-weight: 600;
    color: #003A70;
    margin-bottom: 12px;
}

/* TABLA CON BOTONES (consulta de Secretaría) */
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-head) {
    background: #F8FAFC;
    border-bottom: 1px solid #E2E8F0;
    border-radius: 10px 10px 0 0;
    padding: 10px 6px;
    margin: 0 !important;
}
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) {
    border-bottom: 1px solid #F1F5F9;
    padding: 8px 6px;
    margin: 0 !important;
    transition: background-color 0.14s ease;
}
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row):hover {
    background: #F8FAFC;
}
.ucn-grid-head-txt {
    font-size: 11.5px;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.4px;
    color: #64748B;
}
.ucn-grid-cell {
    font-size: 13px;
    color: #334155;
    line-height: 1.4;
    word-break: break-word;
}
.ucn-grid-lbl { display: none; }
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) div.stButton > button {
    min-height: 34px !important;
    height: auto !important;
    font-size: 12.5px !important;
    padding: 4px 8px !important;
    white-space: nowrap !important;
    min-width: 88px !important;
}
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) div.stButton > button p {
    white-space: nowrap !important;
    overflow: visible !important;
    text-overflow: clip !important;
}
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) .ucn-file-link {
    display: inline-block;
    margin: 1px 0;
    word-break: break-all;
}
</style>
"""
# ==============================================================================
# INTERFAZ MÓVIL (≤ 768 px): columnas apiladas, tablas en tarjetas,
# navegación inferior fija y controles táctiles. En escritorio no cambia nada.
# ==============================================================================
_COL = ':is(div[data-testid="stColumn"], div[data-testid="column"])'
CSS_MOVIL = """
<style>
/* Marcador invisible que identifica la fila de navegación principal */
div[data-testid="stElementContainer"]:has(.ucn-nav-marker),
.element-container:has(.ucn-nav-marker) { display: none !important; }

@media (max-width: 768px) {

    /* ---------- Contenedor general ---------- */
    .block-container {
        max-width: 100% !important;
        padding: 0.6rem 0.75rem 6.5rem 0.75rem !important;
    }
    .stApp:has(.ucn-login-fixedbar) .block-container {
        padding-top: 4.8rem !important;
        padding-bottom: 2rem !important;
    }

    /* ---------- Columnas apiladas (una debajo de otra) ---------- */
    div[data-testid="stHorizontalBlock"] {
        flex-wrap: wrap !important;
        gap: 0.6rem !important;
    }
    div[data-testid="stHorizontalBlock"] > §COL§ {
        flex: 1 1 100% !important;
        width: 100% !important;
        min-width: 100% !important;
    }
    /* Filas formadas solo por botones: dos por fila */
    div[data-testid="stHorizontalBlock"] > §COL§:has(.stButton, .stDownloadButton):not(:has(input, textarea, [data-baseweb="select"], [data-testid="stFileUploader"], [data-testid="stMarkdown"])) {
        flex: 1 1 calc(50% - 0.6rem) !important;
        min-width: calc(50% - 0.6rem) !important;
        width: auto !important;
    }

    /* ---------- Encabezado y banner compactos ---------- */
    .ucn-header-bar { padding: 8px 12px; min-height: 52px; flex-wrap: wrap; row-gap: 6px; }
    .ucn-brand-group { gap: 10px; flex-wrap: nowrap; }
    .ucn-brand-logo { max-height: 30px; }
    .ucn-logo-box { height: 32px; }
    .ucn-unit-title { font-size: 12px; }
    .ucn-unit-sub { display: none; }
    .ucn-role-pill { font-size: 11.5px; height: 24px; padding: 0 10px; }

    .ucn-banner { flex-direction: column; align-items: flex-start; gap: 8px; padding: 14px 16px; border-left-width: 5px; margin-bottom: 12px; }
    .ucn-banner h1 { font-size: 20px !important; }
    .ucn-banner p { font-size: 12.5px !important; }
    .ucn-banner-tag { font-size: 11px; padding: 4px 10px; }

    /* ---------- Tarjetas, KPI y títulos ---------- */
    html body [data-testid="stVerticalBlockBorderWrapper"],
    html body div[data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"] .ucn-solid-card),
    html body div[data-testid="stVerticalBlock"]:has(> .element-container .ucn-solid-card) {
        padding: 1rem !important;
        border-radius: 14px !important;
    }
    .ucn-kpi-card { padding: 14px 16px; margin-bottom: 8px; }
    .ucn-kpi-number { font-size: 26px; padding: 8px 14px; }
    .ucn-section-title { font-size: 15px; margin: 14px 0 8px 0; }
    .ucn-summary-bar { gap: 8px 16px; padding: 10px 14px; font-size: 12.5px; }

    /* ---------- Tablas convertidas en tarjetas ---------- */
    .ucn-table-wrap { background: transparent; border: none; box-shadow: none; overflow: visible; }
    table.ucn-table, table.ucn-table tbody, table.ucn-table tr, table.ucn-table td { display: block; width: 100%; box-sizing: border-box; }
    table.ucn-table thead { display: none; }
    table.ucn-table tbody tr {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 14px;
        padding: 6px 14px;
        margin-bottom: 10px;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
    }
    table.ucn-table td {
        position: relative;
        padding: 8px 0 8px 40% !important;
        min-height: 20px;
        border-bottom: 1px dashed #E8EEF5 !important;
        word-break: break-word;
    }
    table.ucn-table tbody tr td:last-child { border-bottom: none !important; }
    table.ucn-table td::before {
        content: attr(data-label);
        position: absolute;
        left: 0;
        top: 9px;
        width: 36%;
        font-size: 11px;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.3px;
        color: #64748B;
    }
    .ucn-badge { min-width: auto; }

    /* ---------- Tabla con botones convertida en tarjetas ---------- */
    div[data-testid="stHorizontalBlock"]:has(.ucn-grid-head) { display: none !important; }
    div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) {
        border: 1px solid #E2E8F0;
        border-radius: 14px;
        padding: 10px 12px !important;
        margin-bottom: 10px !important;
        gap: 0.35rem !important;
        background: #FFFFFF;
    }
    .ucn-grid-lbl {
        display: block;
        font-size: 10.5px;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.3px;
        color: #64748B;
        margin-bottom: 2px;
    }

    /* ---------- Controles táctiles ---------- */
    html body input, html body textarea { font-size: 16px !important; }
    html body div.stButton > button,
    html body div.stDownloadButton > button,
    html body div.stFormSubmitButton > button {
        min-height: 46px !important;
        height: auto !important;
        padding: 6px 14px !important;
    }

    /* ---------- Pantalla de inicio de sesión ---------- */
    .ucn-login-fixedbar { height: 56px !important; padding: 0 14px !important; }
    .ucn-login-fixedbar .ucn-campus-tag,
    .ucn-login-fixedbar .ucn-unit-sub { display: none !important; }
    .ucn-login-left-col {
        min-height: auto !important;
        border-right: none !important;
        border-bottom: 4px solid #E6B800 !important;
        padding: 0 0 18px 0 !important;
    }
    .ucn-hero-h1 { font-size: 28px !important; }
    .ucn-hero-p { font-size: 15px !important; margin-bottom: 14px !important; max-width: 100% !important; }

    /* ---------- Barra de navegación inferior fija ---------- */
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) {
        position: fixed !important;
        left: 0 !important;
        right: 0 !important;
        bottom: 0 !important;
        z-index: 9990 !important;
        width: 100% !important;
        margin: 0 !important;
        flex-wrap: nowrap !important;
        gap: 4px !important;
        background: #FFFFFF;
        border-top: 1px solid #DCE5F0;
        box-shadow: 0 -4px 16px rgba(0, 28, 70, 0.10);
        padding: 6px 6px calc(6px + env(safe-area-inset-bottom, 0px)) 6px !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) > §COL§:has(.stButton),
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) > §COL§ {
        flex: 1 1 0 !important;
        min-width: 0 !important;
        width: auto !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) > §COL§:not(:has(.stButton)) {
        display: none !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) div.stButton > button {
        height: 54px !important;
        min-height: 54px !important;
        padding: 2px 3px !important;
        border-radius: 12px !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) div.stButton > button p {
        font-size: 10.5px !important;
        line-height: 1.15 !important;
        white-space: normal !important;
        text-align: center !important;
    }
}
</style>
""".replace("§COL§", _COL)

st.markdown(CSS_BASE + CSS_MOVIL, unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# Tablas responsivas: agrega data-label (nombre de la columna) a cada <td> para
# que en el celular cada fila se muestre como una tarjeta "campo: valor".
# ------------------------------------------------------------------------------
def _agregar_data_labels(html_txt: str) -> str:
    def procesar_tabla(m):
        tabla = m.group(0)
        headers = [re.sub(r"<[^>]+>", "", h).strip() for h in re.findall(r"<th[^>]*>(.*?)</th>", tabla, flags=re.S)]
        if not headers:
            return tabla

        def procesar_fila(fm):
            fila = fm.group(0)
            if "<th" in fila:
                return fila
            contador = {"i": 0}

            def celda(cm):
                i = contador["i"]
                contador["i"] += 1
                etiqueta = headers[i] if i < len(headers) else ""
                return f'<td{cm.group(1)} data-label="{html.escape(etiqueta, quote=True)}">'

            return re.sub(r"<td([^>]*)>", celda, fila)

        return re.sub(r"<tr[^>]*>.*?</tr>", procesar_fila, tabla, flags=re.S)

    return re.sub(r'<table class="ucn-table">.*?</table>', procesar_tabla, html_txt, flags=re.S)

if not getattr(st.markdown, "_ucn_responsivo", False):
    _markdown_original = st.markdown

    def _markdown_responsivo(body, *args, **kwargs):
        if isinstance(body, str) and 'class="ucn-table"' in body:
            body = _agregar_data_labels(body)
        return _markdown_original(body, *args, **kwargs)

    _markdown_responsivo._ucn_responsivo = True
    st.markdown = _markdown_responsivo

# ==============================================================================
# CONEXIÓN A SUPABASE
# ==============================================================================
@st.cache_resource
def get_supabase_client() -> Client:
    url = st.secrets["SUPABASE_URL"]
    key = st.secrets["SUPABASE_KEY"]
    return create_client(url, key)

supabase: Client = get_supabase_client()

# ==============================================================================
# UTILIDADES DE TEXTO, RUT, DOCENTES, OFERTA SEMESTRAL Y EXCEL INSTITUCIONAL
# ==============================================================================
def esc(val) -> str:
    return html.escape("" if val is None else str(val))

def normalizar_texto_clave(texto: str) -> str:
    """Quita tildes, prefijos 'Prof.' y espacios extra para emparejar nombres de docentes."""
    t = str(texto or "").strip().lower()
    t = re.sub(r"^(prof\.?|profesor|profesora|dr\.?|dra\.?|mg\.?)\s+", "", t)
    t = unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", t).strip()

DOMINIO_DOCENTE_PENDIENTE = "pendiente.sin-correo"

def email_docente_provisorio(nombre_docente: str) -> str:
    clave = normalizar_texto_clave(nombre_docente)
    slug = re.sub(r"[^a-z0-9]+", ".", clave).strip(".") or "docente"
    return f"{slug}.{uuid.uuid4().hex[:6]}@{DOMINIO_DOCENTE_PENDIENTE}"

def docente_pendiente(doc: dict) -> bool:
    """True si la cuenta se creó automáticamente y Secretaría aún no completa sus datos."""
    return str((doc or {}).get("email", "")).lower().endswith("@" + DOMINIO_DOCENTE_PENDIENTE)

def existe_docente(nombre_docente: str, docentes: list) -> bool:
    clave = normalizar_texto_clave(nombre_docente)
    return any(normalizar_texto_clave(d["nombre_docente"]) == clave for d in docentes)

def generar_email_docente_auto(nombre_docente: str) -> str:
    clave = normalizar_texto_clave(nombre_docente)
    slug = re.sub(r"[^a-z0-9]+", ".", clave).strip(".") or "docente"
    return f"{slug}@ucn.cl"

def badge_estado_html(estado: str) -> str:
    e = (estado or "").strip()
    low = e.lower()
    if low == "aceptado":
        cls = "ucn-badge-aceptado"
    elif low == "rechazado":
        cls = "ucn-badge-rechazado"
    else:
        cls = "ucn-badge-proceso"
    return f'<span class="ucn-badge {cls}">{esc(e)}</span>'

def badge_validacion_html(texto: str) -> str:
    if texto == "Válida":
        return '<span class="ucn-badge ucn-badge-aceptado">Válida</span>'
    return f'<span class="ucn-badge ucn-badge-rechazado" style="min-width:auto;white-space:normal;text-align:left;">{esc(texto)}</span>'

def formatear_rango_inasistencia(f_ini: date, f_ter: date) -> str:
    if f_ini == f_ter:
        return f_ini.strftime("%d/%m/%Y")
    if f_ini.month == f_ter.month and f_ini.year == f_ter.year:
        return f"{f_ini.day:02d} al {f_ter.strftime('%d/%m/%Y')}"
    return f"{f_ini.strftime('%d/%m/%Y')} al {f_ter.strftime('%d/%m/%Y')}"

def limpiar_caracteres_rut(rut_str: str) -> str:
    return re.sub(r"[^0-9kK]", "", str(rut_str or "")).upper()

def normalizar_rut(rut_str: str) -> str:
    limpio = limpiar_caracteres_rut(rut_str)
    if len(limpio) >= 2:
        return f"{limpio[:-1]}-{limpio[-1]}"
    return limpio

def formatear_rut_visual(rut_str: str) -> str:
    limpio = limpiar_caracteres_rut(rut_str)
    if len(limpio) < 2:
        return str(rut_str or "").strip().upper()
    cuerpo, dv = limpio[:-1], limpio[-1]
    cuerpo_puntos = f"{int(cuerpo):,}".replace(",", ".") if cuerpo.isdigit() else cuerpo
    return f"{cuerpo_puntos}-{dv}"

def validar_rut_chileno(rut_str: str) -> bool:
    limpio = limpiar_caracteres_rut(rut_str)
    if len(limpio) < 2:
        return False
    cuerpo, dv = limpio[:-1], limpio[-1]
    if not cuerpo.isdigit() or not (100_000 <= int(cuerpo) <= 99_999_999):
        return False
    suma = 0
    multiplicador = 2
    for digito in reversed(cuerpo):
        suma += int(digito) * multiplicador
        multiplicador = 2 if multiplicador == 7 else multiplicador + 1
    resto = 11 - (suma % 11)
    dv_esperado = "0" if resto == 11 else ("K" if resto == 10 else str(resto))
    return dv == dv_esperado

def validar_email(correo: str) -> bool:
    return bool(re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", correo.strip()))

def mensaje_error_bd(exc: Exception) -> str:
    """Traduce los errores más comunes de Supabase a un mensaje entendible."""
    txt = str(exc).lower()
    if "uq_solicitud_asignatura_paralelo" in txt or "numero_solicitud" in txt and "duplicate" in txt:
        return ("Una misma solicitud no puede tener dos veces la misma asignatura con el mismo paralelo. "
                "Si son días distintos, amplía el rango de fechas o regístralo en otra solicitud.")
    if "uq_oferta_semestral" in txt or "oferta_docente" in txt and "duplicate" in txt:
        return "Ese curso (asignatura y paralelo) ya tiene un docente asignado en ese período."
    if "email" in txt and ("duplicate" in txt or "unique" in txt):
        return "Ese correo ya está registrado en otra cuenta."
    if "violates check constraint" in txt:
        return "Algún dato no cumple las reglas de la base de datos (revisa carrera, fechas y valores)."
    if "violates foreign key" in txt:
        return "Algún dato hace referencia a un registro que no existe (asignatura, estudiante o funcionario)."
    return f"Error de base de datos ({type(exc).__name__})."

def filtrar_por_texto(df: pd.DataFrame, consulta: str) -> pd.DataFrame:
    """Busca por nombre o por RUT, aunque el RUT esté incompleto o sin puntos ni guion."""
    q = str(consulta or "").strip()
    if df.empty or not q:
        return df
    q_low = q.lower()
    digitos = limpiar_caracteres_rut(q)
    mask = df["nombre_estudiante"].astype(str).str.lower().str.contains(q_low, na=False, regex=False)
    if len(digitos) >= 3:
        ruts = df["rut_bd"].astype(str).map(limpiar_caracteres_rut)
        mask = mask | ruts.str.contains(digitos, na=False, regex=False)
    return df[mask]

def filtrar_por_carrera_usuario(df: pd.DataFrame, user: dict) -> pd.DataFrame:
    """Cada Jefatura solo ve las solicitudes de estudiantes de su carrera."""
    if (user or {}).get("rol") != "Jefatura de Carrera" or df.empty:
        return df
    carrera = carrera_del_usuario(user)
    if not carrera:  # Jefatura sin carrera asignada: no ve nada (denegar por defecto)
        return df.iloc[0:0]
    return df[df["nombre_carrera"].astype(str).str.strip().str.lower() == carrera.strip().lower()]

def asegurar_fecha_en_dim_tiempo(fecha_obj: date) -> int:
    id_fecha = int(fecha_obj.strftime("%Y%m%d"))
    supabase.table("dim_tiempo").upsert(
        {
            "id_fecha": id_fecha,
            "fecha_completa": fecha_obj.isoformat(),
            "dia": fecha_obj.day,
            "mes": fecha_obj.month,
            "anio": fecha_obj.year,
        },
        on_conflict="id_fecha",
    ).execute()
    return id_fecha

def obtener_siguiente_numero_solicitud() -> int:
    """Número único tomado de la secuencia de Supabase: dos registros simultáneos nunca reciben el mismo."""
    try:
        r = supabase.rpc("siguiente_numero_solicitud", {}).execute()
        if r.data is not None:
            return int(r.data if not isinstance(r.data, list) else r.data[0])
    except Exception:
        pass  # respaldo: máximo + 1 (solo si la función no existe)
    res = (
        supabase.table("hechos_justificacion")
        .select("numero_solicitud")
        .order("numero_solicitud", desc=True)
        .limit(1)
        .execute()
    )
    if res.data:
        return int(res.data[0]["numero_solicitud"]) + 1
    return 1001

def _todas(consulta, paso: int = 1000) -> list:
    """Lee todas las filas por tramos: Supabase corta cada respuesta en 1000."""
    filas = []
    while True:
        tramo = consulta().range(len(filas), len(filas) + paso - 1).execute().data or []
        filas.extend(tramo)
        if len(tramo) < paso:
            return filas

@contextmanager
def cargando():
    """Indicador de carga único; solo se ve si la operación tarda más de 0,4 s."""
    if st.session_state.get("_cargando"):
        yield
        return
    st.session_state["_cargando"] = True
    hueco = st.empty()
    barras = "".join(
        f'<i style="transform:rotate({n * 30}deg) translateY(-19px);opacity:{(n + 1) / 12:.2f}"></i>'
        for n in range(12)
    )
    hueco.markdown(
        "<style>.carga{position:fixed;top:50%;left:50%;width:56px;height:56px;margin:-28px;z-index:999999;"
        "pointer-events:none;background:#fff;border-radius:12px;opacity:0;"
        "animation:carga-ver 0s .4s forwards,carga-giro 1s steps(12) infinite}"
        ".carga i{position:absolute;left:26px;top:21px;width:4px;height:14px;border-radius:2px;background:#222}"
        "@keyframes carga-ver{to{opacity:1}}@keyframes carga-giro{to{transform:rotate(360deg)}}</style>"
        f'<div class="carga" role="status" aria-label="Cargando">{barras}</div>',
        unsafe_allow_html=True,
    )
    try:
        yield
    finally:
        hueco.empty()
        st.session_state["_cargando"] = False

@cargando()
def cargar_catalogos():
    asignaturas = (
        supabase.table("dim_asignatura")
        .select("*")
        .order("carrera")
        .order("semestre")
        .order("id_asignatura")
        .execute()
        .data
    )
    estudiantes = _todas(lambda: supabase.table("dim_estudiante").select("*").order("rut"))
    docentes = supabase.table("dim_docente").select("*").order("nombre_docente").execute().data
    ofertas = (
        supabase.table("oferta_docente")
        .select("id_oferta, periodo, id_asignatura, paralelo, id_docente, dim_asignatura(carrera, semestre, nombre_asignatura), dim_docente(nombre_docente, email)")
        .execute()
        .data
    )
    return asignaturas, estudiantes, docentes, ofertas

def asegurar_docente_y_oferta(
    nombre_docente: str,
    periodo: str,
    id_asignatura: int,
    paralelo: str,
    docentes_cache: list,
):
    nom_limpio = str(nombre_docente or "").strip()
    if not nom_limpio:
        return None

    clave_busq = normalizar_texto_clave(nom_limpio)
    doc_encontrado = next(
        (d for d in docentes_cache if normalizar_texto_clave(d["nombre_docente"]) == clave_busq),
        None,
    )

    if doc_encontrado:
        id_doc = doc_encontrado["id_docente"]
    else:
        # Cuenta creada automáticamente solo con el nombre: queda inactiva, con un correo
        # provisorio y una contraseña aleatoria, hasta que Secretaría complete sus datos.
        ins = (
            supabase.table("dim_docente")
            .insert(
                {
                    "nombre_docente": nom_limpio,
                    "email": email_docente_provisorio(nom_limpio),
                    "contrasena": uuid.uuid4().hex,
                    "activo": False,
                }
            )
            .execute()
        )
        nuevo_doc = ins.data[0]
        docentes_cache.append(nuevo_doc)
        id_doc = nuevo_doc["id_docente"]

    par_norm = str(paralelo or "A").strip().upper()
    supabase.table("oferta_docente").upsert(
        {
            "periodo": periodo,
            "id_asignatura": int(id_asignatura),
            "paralelo": par_norm,
            "id_docente": int(id_doc),
        },
        on_conflict="periodo,id_asignatura,paralelo",
    ).execute()
    return id_doc

@cargando()
def cargar_hechos_detallados() -> pd.DataFrame:
    def _leer(con_ruta: bool):
        return SimpleNamespace(data=_todas(lambda: (
            supabase.table("hechos_justificacion")
            .select(
                "id_hecho, numero_solicitud, id_fecha_ingreso, id_fecha_resolucion, "
                "fecha_inicio_ausencia, fecha_termino_ausencia, rut_estudiante, "
                "id_asignatura, paralelo, estado, periodo, id_funcionario, "
                "dias_tramitacion, cantidad_documentos_adjuntos, tipo_documento, "
                "nombre_archivo, " + ("ruta_archivo, " if con_ruta else "") + "observacion_revision, "
                "dim_estudiante(rut, nombre_estudiante, nombre_carrera, anio_ingreso, estado_matricula, email), "
                "dim_asignatura(id_asignatura, carrera, semestre, codigo_asignatura, nombre_asignatura), "
                "dim_funcionario(id_funcionario, nombre_funcionario, rol)"
            )
            .order("numero_solicitud", desc=True)
            .order("id_hecho")
        )))

    try:
        res = _leer(True)
        st.session_state["col_ruta_ok"] = True
    except Exception:
        res = _leer(False)  # la columna ruta_archivo todavía no existe en la base
        st.session_state["col_ruta_ok"] = False
    if not res.data:
        return pd.DataFrame()

    filas = []
    for r in res.data:
        est = r.get("dim_estudiante") or {}
        asig = r.get("dim_asignatura") or {}
        func = r.get("dim_funcionario") or {}

        f_ing_str = str(r["id_fecha_ingreso"])
        fecha_ingreso = datetime.strptime(f_ing_str, "%Y%m%d").date() if len(f_ing_str) == 8 else None

        f_res_val = r.get("id_fecha_resolucion")
        fecha_resolucion = (
            datetime.strptime(str(f_res_val), "%Y%m%d").date()
            if f_res_val and len(str(f_res_val)) == 8
            else None
        )

        f_ini = datetime.strptime(r["fecha_inicio_ausencia"], "%Y-%m-%d").date()
        f_ter = datetime.strptime(r["fecha_termino_ausencia"], "%Y-%m-%d").date()
        dias_ausencia = (f_ter - f_ini).days + 1
        par_txt = (r.get("paralelo") or "A").strip().upper()
        nom_asig = asig.get("nombre_asignatura", "")

        filas.append(
            {
                "id_hecho": r["id_hecho"],
                "numero_solicitud": r["numero_solicitud"],
                "fecha_ingreso": fecha_ingreso,
                "fecha_resolucion": fecha_resolucion,
                "fecha_inicio_ausencia": f_ini,
                "fecha_termino_ausencia": f_ter,
                "dias_ausencia": dias_ausencia,
                "rut_bd": r["rut_estudiante"],
                "rut_estudiante": formatear_rut_visual(r["rut_estudiante"]),
                "nombre_estudiante": est.get("nombre_estudiante", ""),
                "email_estudiante": est.get("email", ""),
                "nombre_carrera": est.get("nombre_carrera", ""),
                "id_asignatura": r["id_asignatura"],
                "carrera_asignatura": asig.get("carrera", ""),
                "semestre": asig.get("semestre", 1),
                "codigo_asignatura": asig.get("codigo_asignatura", ""),
                "nombre_asignatura": nom_asig,
                "paralelo": par_txt,
                "estado": r.get("estado", "En proceso"),
                "periodo": r.get("periodo", periodo_vigente_actual()),
                "id_funcionario": r["id_funcionario"],
                "nombre_funcionario": func.get("nombre_funcionario", ""),
                "rol_funcionario": func.get("rol", ""),
                "dias_tramitacion": r.get("dias_tramitacion"),
                "cantidad_documentos_adjuntos": r.get("cantidad_documentos_adjuntos", 0),
                "tipo_documento": r.get("tipo_documento") or "",
                "nombre_archivo": r.get("nombre_archivo") or "",
                "ruta_archivo": r.get("ruta_archivo") or "",
                "observacion_revision": r.get("observacion_revision") or "",
            }
        )
    return pd.DataFrame(filas)

def verificar_duplicado_o_cruce(
    df_existente: pd.DataFrame,
    rut_bd: str,
    id_asignatura: int,
    paralelo: str,
    f_ini: date,
    f_ter: date,
):
    if df_existente.empty:
        return None

    par_norm = paralelo.strip().upper()
    activos = df_existente[
        (df_existente["rut_bd"] == rut_bd)
        & (df_existente["id_asignatura"] == int(id_asignatura))
        & (df_existente["estado"].isin(["En proceso", "Aceptado"]))
    ]
    for _, ex in activos.iterrows():
        ex_ini = ex["fecha_inicio_ausencia"]
        ex_ter = ex["fecha_termino_ausencia"]
        if f_ini <= ex_ter and f_ter >= ex_ini:
            tipo = "duplicado exacto" if (f_ini == ex_ini and f_ter == ex_ter) else "cruce de fechas"
            return (
                f"Se detectó un {tipo} con la Solicitud #{ex['numero_solicitud']} "
                f"({ex['estado']}) en {ex['nombre_asignatura']} (Par. {str(ex['paralelo']).upper()}, "
                f"{formatear_rango_inasistencia(ex_ini, ex_ter)})."
            )
    return None

def parsear_fecha_flexible(valor):
    """Fecha de Excel, número de serie o texto (dd/mm/aaaa, aaaa-mm-dd, ...) -> date. Ver py."""
    return parsear_fecha(valor)

def generar_excel_institucional(df_datos: pd.DataFrame, titulo_hoja: str, subtitulo: str) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Inasistencias"
    ws.views.sheetView[0].showGridLines = True

    fill_banner = PatternFill(start_color="002D72", end_color="002D72", fill_type="solid")
    fill_sub = PatternFill(start_color="EEF3F8", end_color="EEF3F8", fill_type="solid")
    fill_header = PatternFill(start_color="003A70", end_color="003A70", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    fill_white = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    fill_total = PatternFill(start_color="EEF3F8", end_color="EEF3F8", fill_type="solid")

    font_banner = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=10, italic=True, color="334155")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_body = Font(name="Calibri", size=10, color="1E293B")
    font_bold = Font(name="Calibri", size=10, bold=True, color="003A70")
    font_total = Font(name="Calibri", size=10, bold=True, color="002D72")

    thin_side = Side(border_style="thin", color="CBD5E1")
    gold_bottom = Side(border_style="medium", color="E6B800")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_banner = Border(bottom=gold_bottom)

    num_cols = len(df_datos.columns)
    last_col_letter = get_column_letter(num_cols)

    ws.merge_cells(f"A1:{last_col_letter}1")
    ws["A1"] = titulo_hoja
    ws["A1"].font = font_banner
    ws["A1"].fill = fill_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30
    for c in range(1, num_cols + 1):
        ws.cell(row=1, column=c).fill = fill_banner
        ws.cell(row=1, column=c).border = border_banner

    ws.merge_cells(f"A2:{last_col_letter}2")
    ws["A2"] = subtitulo
    ws["A2"].font = font_sub
    ws["A2"].fill = fill_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22
    for c in range(1, num_cols + 1):
        ws.cell(row=2, column=c).fill = fill_sub

    ws.row_dimensions[3].height = 8

    header_row = 4
    ws.row_dimensions[header_row].height = 26
    centered_cols = {"Solicitud", "RUT", "Paralelo", "Desde", "Hasta", "Días", "Estado", "Nivel"}

    for col_idx, col_name in enumerate(df_datos.columns, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=col_name)
        cell.font = font_header
        cell.fill = fill_header
        cell.border = border_cell
        cell.alignment = Alignment(
            horizontal="center" if col_name in centered_cols else "left",
            vertical="center",
        )

    for row_offset, (_, row) in enumerate(df_datos.iterrows(), start=1):
        r_idx = header_row + row_offset
        ws.row_dimensions[r_idx].height = 22
        row_fill = fill_zebra if row_offset % 2 == 0 else fill_white
        for col_idx, col_name in enumerate(df_datos.columns, start=1):
            cell = ws.cell(row=r_idx, column=col_idx, value=row[col_name])
            cell.fill = row_fill
            cell.border = border_cell
            cell.font = font_bold if col_name == "Solicitud" else font_body
            cell.alignment = Alignment(
                horizontal="center" if col_name in centered_cols else "left",
                vertical="center",
            )

    total_row = header_row + len(df_datos) + 1
    ws.row_dimensions[total_row].height = 24
    for col_idx, col_name in enumerate(df_datos.columns, start=1):
        cell = ws.cell(row=total_row, column=col_idx)
        cell.fill = fill_total
        cell.border = border_cell
        cell.font = font_total
        if col_idx == 1:
            cell.value = "Total"
            cell.alignment = Alignment(horizontal="center", vertical="center")
        elif col_idx == 2:
            cell.value = f"{len(df_datos)} registro(s)"
            cell.alignment = Alignment(horizontal="left", vertical="center")
        elif col_name == "Días":
            cell.value = int(df_datos["Días"].sum())
            cell.alignment = Alignment(horizontal="center", vertical="center")

    for col_idx, col_name in enumerate(df_datos.columns, start=1):
        max_len = max([len(str(col_name))] + [len(str(v)) for v in df_datos[col_name].tolist()])
        ws.column_dimensions[get_column_letter(col_idx)].width = max(min(max_len + 5, 48), 13)

    ws.freeze_panes = f"A{header_row + 1}"
    ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{header_row + len(df_datos)}"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

# ==============================================================================
# ENVÍO DE CORREOS POR SMTP (lógica)
# ==============================================================================
# Avisos por correo (SMTP) del sistema de Gestión de Inasistencias.
#
# No depende de Streamlit: recibe los secretos como diccionario (la app le pasa st.secrets).
#
# Claves en .streamlit/secrets.toml (ver secrets.toml.example):
#     SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASSWORD     obligatorias
#     SMTP_FROM          remitente visible (por defecto SMTP_USER)
#     SMTP_SECURITY      "starttls" | "ssl" | "none"  (por defecto: ssl si el puerto es 465, si no starttls)
#     NOTIFY_MODE        "prueba" (defecto) | "produccion"
#     NOTIFY_TEST_TO     correo(s) que reciben TODO mientras NOTIFY_MODE = "prueba"
#     NOTIFY_CC          correo(s) en copia cuando NOTIFY_MODE = "produccion"

PIE = ("Mensaje automático del sistema de Gestión de Inasistencias · ECIEM UCN. "
       "Ingresa a la plataforma para revisar el detalle.")


def _lista(valor) -> list:
    if not valor:
        return []
    if isinstance(valor, str):
        valor = valor.replace(";", ",").split(",")
    return [str(v).strip() for v in valor if str(v).strip()]


def config_desde(secretos) -> tuple:
    """Devuelve (config, None) o (None, motivo legible) a partir de un dict de secretos."""
    try:
        s = dict(secretos or {})
    except Exception:
        s = {}
    faltan = [k for k in ("SMTP_HOST", "SMTP_USER", "SMTP_PASSWORD") if not s.get(k)]
    if faltan:
        return None, "falta configurar " + ", ".join(faltan) + " en los secretos"
    try:
        puerto = int(s.get("SMTP_PORT", 587))
    except (TypeError, ValueError):
        return None, "SMTP_PORT debe ser un número (587 o 465)"
    seguridad = str(s.get("SMTP_SECURITY") or ("ssl" if puerto == 465 else "starttls")).lower()
    if seguridad not in ("starttls", "ssl", "none"):
        return None, "SMTP_SECURITY debe ser starttls, ssl o none"
    host = str(s["SMTP_HOST"]).strip()
    clave = str(s["SMTP_PASSWORD"])
    if "gmail" in host.lower():
        clave = clave.replace(" ", "")  # las contraseñas de aplicación de Google se copian con espacios
    modo = str(s.get("NOTIFY_MODE") or "prueba").strip().lower()
    modo = "produccion" if modo in ("produccion", "producción", "prod") else "prueba"
    return {
        "host": host,
        "port": puerto,
        "security": seguridad,
        "user": str(s["SMTP_USER"]).strip(),
        "password": clave,
        "from": str(s.get("SMTP_FROM") or s["SMTP_USER"]).strip(),
        "mode": modo,
        "test_to": _lista(s.get("NOTIFY_TEST_TO")),
        "cc": _lista(s.get("NOTIFY_CC")),
    }, None


def resolver_destinatarios(cfg: dict, correos_jefatura: list) -> list:
    """En modo prueba todo va a NOTIFY_TEST_TO; en producción a la jefatura + NOTIFY_CC."""
    if cfg["mode"] == "prueba":
        return list(dict.fromkeys(cfg["test_to"]))
    return list(dict.fromkeys(list(correos_jefatura) + cfg["cc"]))


PIE_ESTUDIANTE = ("Mensaje automático de la Escuela de Ciencias Empresariales · UCN Coquimbo. "
                  "Ante cualquier duda, acércate a la Secretaría de la Escuela.")


def _linea_html(linea) -> str:
    """Escapa la línea y conserva los saltos de línea (p. ej. observaciones de varias líneas)."""
    return html.escape(str(linea)).replace("\n", "<br>")


def construir_mensaje(cfg: dict, asunto: str, lineas: list, destinos: list, pie: str = PIE) -> EmailMessage:
    if cfg["mode"] == "prueba":
        asunto = f"[PRUEBA] {asunto}"
    cuerpo_html = (
        '<div style="font-family:Arial,sans-serif;color:#1E293B;font-size:14px;">'
        f'<h3 style="color:#003A70;margin:0 0 10px 0;">{html.escape(asunto)}</h3>'
        + "".join(f'<div style="margin:3px 0;">{_linea_html(l)}</div>' for l in lineas)
        + f'<p style="color:#64748B;font-size:12px;margin-top:16px;">{html.escape(pie)}</p></div>'
    )
    # Líneas de encabezado largas: evita un error de Python que borra el espacio
    # al partir asuntos con tildes en varias líneas.
    msg = EmailMessage(policy=_policy.SMTP.clone(max_line_length=998))
    msg["Subject"] = asunto
    msg["From"] = cfg["from"]
    msg["To"] = ", ".join(destinos)
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=(cfg["from"].split("@")[-1] or None))
    msg.set_content("\n".join(str(l) for l in lineas) + "\n\n" + pie)
    msg.add_alternative(cuerpo_html, subtype="html")
    return msg


def enviar(cfg: dict, msg: EmailMessage, timeout: int = 15) -> None:
    """Envía el mensaje; deja pasar la excepción para que quien llama la traduzca."""
    contexto = ssl.create_default_context()
    if cfg["security"] == "ssl":
        servidor = smtplib.SMTP_SSL(cfg["host"], cfg["port"], timeout=timeout, context=contexto)
    else:
        servidor = smtplib.SMTP(cfg["host"], cfg["port"], timeout=timeout)
    with servidor:
        if cfg["security"] == "starttls":
            servidor.starttls(context=contexto)
        if cfg["user"] and cfg["password"] and cfg["security"] != "none":
            servidor.login(cfg["user"], cfg["password"])
        servidor.send_message(msg)


def explicar_error(exc: Exception) -> str:
    if isinstance(exc, smtplib.SMTPAuthenticationError):
        return ("el servidor rechazó usuario/contraseña (en Gmail se necesita una contraseña de "
                "aplicación con verificación en 2 pasos activa)")
    if isinstance(exc, smtplib.SMTPRecipientsRefused):
        return "el servidor rechazó la dirección de destino"
    if isinstance(exc, (TimeoutError, OSError)) and not isinstance(exc, smtplib.SMTPException):
        return f"no se pudo conectar a {type(exc).__name__}: revisa SMTP_HOST/SMTP_PORT o la red"
    return type(exc).__name__


def enviar_aviso(secretos, asunto: str, lineas: list, correos_jefatura: list) -> tuple:
    """Punto de entrada usado por la app. Nunca lanza excepciones: devuelve (ok, mensaje)."""
    cfg, motivo = config_desde(secretos)
    if not cfg:
        return False, f"No se envió el aviso por correo: {motivo}."
    destinos = resolver_destinatarios(cfg, correos_jefatura)
    if not destinos:
        if cfg["mode"] == "prueba":
            return False, "No se envió el aviso por correo: modo prueba sin NOTIFY_TEST_TO configurado."
        return False, "No se envió el aviso por correo: no hay destinatarios configurados para la carrera."
    try:
        enviar(cfg, construir_mensaje(cfg, asunto, lineas, destinos))
    except Exception as exc:
        return False, (f"No se pudo enviar el aviso por correo ({explicar_error(exc)}). "
                       "El registro quedó guardado igualmente.")
    sufijo = " (modo prueba)" if cfg["mode"] == "prueba" else ""
    return True, f"Aviso enviado por correo a {', '.join(destinos)}{sufijo}."

# ==============================================================================
# AVISOS POR CORREO (SMTP) · se envían al registrar una solicitud o cargar una planilla
# ==============================================================================
# La lógica SMTP vive en py. El modo (prueba / producción) y los
# destinatarios se configuran en .streamlit/secrets.toml, sin tocar código:
#   NOTIFY_MODE = "prueba"      -> todo va a NOTIFY_TEST_TO (asunto con [PRUEBA])
#   NOTIFY_MODE = "produccion"  -> va a la Jefatura de la carrera (+ NOTIFY_CC)

def _secretos_dict() -> dict:
    try:
        return dict(st.secrets)
    except Exception:
        return {}

def correos_jefatura_por_carrera(carreras) -> list:
    """Correo de la Jefatura de cada carrera afectada (según CARRERA_POR_CORREO)."""
    inverso = {normalizar_texto_clave(v): k for k, v in CARRERA_POR_CORREO.items()}
    return sorted({inverso[normalizar_texto_clave(c)] for c in carreras if normalizar_texto_clave(c) in inverso})

@cargando()
def enviar_aviso_correo(asunto: str, lineas: list, carreras) -> tuple:
    """
    Envía un aviso a la Jefatura de la(s) carrera(s) afectada(s) (+ copias NOTIFY_CC).
    Nunca interrumpe la app: devuelve (ok, mensaje) y el registro ya quedó guardado.
    El correo no incluye RUT ni documentos adjuntos, solo un resumen.
    """
    return enviar_aviso(_secretos_dict(), asunto, lineas, correos_jefatura_por_carrera(carreras))

def render_aviso_correo():
    """Muestra bajo la confirmación si el correo salió o falló."""
    aviso = st.session_state.get("aviso_correo")
    if not aviso:
        return
    clase = "ucn-strip-ok" if aviso["ok"] else "ucn-strip-warn"
    icono = "✉️" if aviso["ok"] else "⚠️"
    st.markdown(f'<div class="{clase}">{icono} {esc(aviso["mensaje"])}</div>', unsafe_allow_html=True)


@cargando()
def enviar_notificacion_estudiante(email_estudiante: str, asunto: str, lineas: list) -> tuple:
    """
    Envía una notificación por correo al estudiante.
    En modo prueba, redirige a NOTIFY_TEST_TO.
    """
    email_estudiante = str(email_estudiante or "").strip()
    if not email_estudiante or not validar_email(email_estudiante):
        return False, ("No se avisó al estudiante: no tiene un correo válido registrado. "
                       "Secretaría puede agregarlo en «Consultar solicitudes → Editar solicitud».")
    cfg, motivo = config_desde(_secretos_dict())
    if not cfg:
        return False, f"No se envió el correo al estudiante: {motivo}."
    # En modo prueba, todo va a NOTIFY_TEST_TO; en producción va al correo del estudiante.
    destinos = list(dict.fromkeys(cfg["test_to"])) if cfg["mode"] == "prueba" else [email_estudiante]
    if not destinos:
        return False, "No se envió el correo al estudiante: no hay destinatarios configurados."
    try:
        enviar(cfg, construir_mensaje(cfg, asunto, lineas, destinos, pie=PIE_ESTUDIANTE))
    except Exception as exc:
        return False, (f"No se pudo enviar el correo al estudiante ({explicar_error(exc)}).")
    sufijo = " (modo prueba)" if cfg["mode"] == "prueba" else ""
    return True, f"Correo enviado al estudiante: {', '.join(destinos)}{sufijo}."


def render_aviso_correo_estudiante():
    """Muestra el resultado de la última resolución y si el correo al estudiante salió o falló."""
    aviso = st.session_state.pop("aviso_correo_estudiante", None)  # se muestra una sola vez
    if not aviso:
        return
    if aviso.get("estado_msg"):
        st.markdown(f'<div class="ucn-strip-ok">✓ {esc(aviso["estado_msg"])}</div>', unsafe_allow_html=True)
    clase = "ucn-strip-ok" if aviso["ok"] else "ucn-strip-warn"
    icono = "✉️" if aviso["ok"] else "⚠️"
    st.markdown(f'<div class="{clase}">{icono} {esc(aviso["mensaje"])}</div>', unsafe_allow_html=True)

# ==============================================================================
# RESPALDOS EN SUPABASE STORAGE (bucket privado)
# ==============================================================================
# El archivo se guarda en Storage y su ruta en hechos_justificacion.ruta_archivo.
# La Jefatura/Secretaría lo abren con un enlace firmado que caduca en 1 hora.
BUCKET_RESPALDOS = "respaldos"      # se puede cambiar con SUPABASE_BUCKET en los secretos
MAX_RESPALDO_MB = 5
TIPOS_RESPALDO = {"pdf": "application/pdf", "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}

def _bucket_respaldos() -> str:
    try:
        return str(st.secrets.get("SUPABASE_BUCKET") or BUCKET_RESPALDOS)
    except Exception:
        return BUCKET_RESPALDOS

def _nombre_archivo_seguro(nombre: str) -> str:
    """Quita tildes, espacios y símbolos: las rutas de Storage deben ser ASCII simple."""
    base = unicodedata.normalize("NFKD", str(nombre)).encode("ascii", "ignore").decode("ascii")
    base = re.sub(r"[^A-Za-z0-9._-]+", "_", base).strip("._") or "respaldo"
    return base[-80:]

def subir_respaldo(archivo, numero_solicitud) -> tuple:
    """Sube el respaldo a Storage. Devuelve (ruta, None) o (None, motivo legible)."""
    nombre = str(archivo.name)
    ext = nombre.rsplit(".", 1)[-1].lower() if "." in nombre else ""
    if ext not in TIPOS_RESPALDO:
        return None, "El respaldo debe ser PDF, PNG o JPG."
    datos = archivo.getvalue()
    if len(datos) > MAX_RESPALDO_MB * 1024 * 1024:
        return None, f"El respaldo pesa {len(datos) / 1024 / 1024:.1f} MB y el máximo es {MAX_RESPALDO_MB} MB."
    ruta = f"solicitudes/{numero_solicitud}/{uuid.uuid4().hex[:8]}_{_nombre_archivo_seguro(nombre)}"
    try:
        supabase.storage.from_(_bucket_respaldos()).upload(
            path=ruta, file=datos, file_options={"content-type": TIPOS_RESPALDO[ext]}
        )
    except Exception as exc:
        txt = str(exc).lower()
        if "bucket not found" in txt or "not_found" in txt:
            motivo = f"no existe el bucket '{_bucket_respaldos()}' en Supabase Storage (créalo como privado)"
        elif "row-level security" in txt or "unauthorized" in txt or "403" in txt:
            motivo = "faltan las políticas (RLS) que permiten subir archivos al bucket"
        else:
            motivo = type(exc).__name__
        return None, f"No se pudo guardar el respaldo en Supabase: {motivo}."
    return ruta, None

def url_respaldo(ruta, segundos: int = 3600):
    """Enlace temporal para abrir el respaldo (None si no hay archivo o falla)."""
    if not ruta:
        return None
    try:
        r = supabase.storage.from_(_bucket_respaldos()).create_signed_url(ruta, segundos)
        url = r.get("signedURL") or r.get("signedUrl") or r.get("signed_url")
        if url and url.startswith("/"):
            url = f"{str(st.secrets['SUPABASE_URL']).rstrip('/')}/storage/v1{url}"
        st.session_state["error_url_respaldo"] = "" if url else "Supabase no devolvió un enlace."
        return url
    except Exception as exc:
        st.session_state["error_url_respaldo"] = f"{type(exc).__name__}: {str(exc)[:160]}"
        return None

@st.cache_data(ttl=600, show_spinner=False, max_entries=20)
def _urls_firmadas(rutas: tuple, bucket: str, segundos: int = 3600) -> dict:
    """Firma varias rutas con UNA sola llamada a Storage. Devuelve {ruta: url}."""
    res = supabase.storage.from_(bucket).create_signed_urls(list(rutas), segundos)
    base = f"{str(st.secrets['SUPABASE_URL']).rstrip('/')}/storage/v1"
    urls = {}
    for item in res or []:
        url = item.get("signedURL") or item.get("signedUrl")
        ruta = item.get("path")
        if url and ruta and not item.get("error"):
            urls[ruta] = base + url if url.startswith("/") else url
    return urls

def urls_respaldos(rutas) -> dict:
    """Enlaces temporales para las tablas. Si falla, devuelve {} y deja el motivo en sesión."""
    rutas = tuple(sorted({r for r in rutas if r}))
    if not rutas:
        return {}
    try:
        return _urls_firmadas(rutas, _bucket_respaldos())
    except Exception as exc:
        st.session_state["error_url_respaldo"] = f"{type(exc).__name__}: {str(exc)[:160]}"
        return {}

def enlace_respaldo_html(url, texto: str) -> str:
    return (f'<a href="{esc(url)}" target="_blank" rel="noopener noreferrer" '
            f'class="ucn-file-link" style="text-decoration:underline;">{esc(texto)}</a>')

@st.cache_data(ttl=600, show_spinner=False, max_entries=20)
def _descargar_respaldo(ruta: str, bucket: str):
    return supabase.storage.from_(bucket).download(ruta)

AVISO_TABLA_RESPALDOS = (
    "Falta la tabla respaldo_solicitud en Supabase, por eso no se pueden guardar varios antecedentes por solicitud. "
    "Ejecuta el script migracion_antecedentes.sql en Supabase (SQL Editor)."
)

# ------------------------------------------------------------------------------
# ANTECEDENTES (0, 1 o más archivos por solicitud) · tabla respaldo_solicitud
# ------------------------------------------------------------------------------
# Cada archivo es una fila de respaldo_solicitud (numero_solicitud, nombre_archivo,
# ruta_archivo, tipo_documento, id_funcionario, fecha_subida). Los respaldos antiguos
# guardados en hechos_justificacion.ruta_archivo se siguen mostrando.
TZ_CHILE = ZoneInfo("America/Santiago")

def tabla_respaldos_disponible() -> bool:
    try:
        supabase.table("respaldo_solicitud").select("id_respaldo").limit(1).execute()
        st.session_state["tabla_respaldos_ok"] = True
        return True
    except Exception:
        st.session_state["tabla_respaldos_ok"] = False
        return False

def cargar_respaldos_por_solicitud(df: pd.DataFrame = None) -> dict:
    """{numero_solicitud: [respaldo, ...]} con los archivos de la tabla nueva + los antiguos."""
    mapa = {}
    try:
        res = SimpleNamespace(data=_todas(lambda: supabase.table("respaldo_solicitud").select("*").order("id_respaldo")))
        st.session_state["tabla_respaldos_ok"] = True
        for r in res.data or []:
            if r.get("ruta_archivo"):
                mapa.setdefault(int(r["numero_solicitud"]), []).append(r)
    except Exception:
        st.session_state["tabla_respaldos_ok"] = False

    if df is not None and not df.empty and "ruta_archivo" in df.columns:
        antiguos = df[df["ruta_archivo"] != ""].drop_duplicates(["numero_solicitud", "ruta_archivo"])
        for _, r in antiguos.iterrows():
            lista = mapa.setdefault(int(r["numero_solicitud"]), [])
            if not any(x["ruta_archivo"] == r["ruta_archivo"] for x in lista):
                lista.insert(0, {
                    "id_respaldo": None,
                    "numero_solicitud": int(r["numero_solicitud"]),
                    "nombre_archivo": r["nombre_archivo"] or str(r["ruta_archivo"]).rsplit("/", 1)[-1],
                    "ruta_archivo": r["ruta_archivo"],
                    "tipo_documento": r["tipo_documento"],
                    "fecha_subida": None,
                })
    return mapa

def validar_archivos_respaldo(archivos) -> list:
    errores = []
    vistos = set()
    for a in archivos or []:
        nombre = str(a.name)
        contenido = a.getvalue()
        if contenido in vistos:
            errores.append(f"«{nombre}» está repetido: es el mismo archivo que otro seleccionado.")
        vistos.add(contenido)
        ext = nombre.rsplit(".", 1)[-1].lower() if "." in nombre else ""
        if ext not in TIPOS_RESPALDO:
            errores.append(f"«{nombre}» no es PDF, PNG o JPG.")
        elif a.size > MAX_RESPALDO_MB * 1024 * 1024:
            errores.append(f"«{nombre}» pesa {a.size / 1024 / 1024:.1f} MB y el máximo es {MAX_RESPALDO_MB} MB.")
    return errores

def _borrar_de_storage(rutas) -> None:
    rutas = [r for r in rutas if r]
    if not rutas:
        return
    try:
        supabase.storage.from_(_bucket_respaldos()).remove(rutas)
    except Exception:
        pass  # el archivo queda huérfano en Storage, pero no bloquea a la usuaria

@cargando()
def guardar_respaldos(numero_solicitud, archivos, tipo_documento: str, id_funcionario) -> tuple:
    """Sube cada archivo y lo registra en respaldo_solicitud. Devuelve (guardados, errores)."""
    guardados, errores = [], []
    previos = set()
    try:
        filas = (supabase.table("respaldo_solicitud").select("ruta_archivo")
                 .eq("numero_solicitud", int(numero_solicitud)).execute().data or [])
        for f in filas:
            previos.add(supabase.storage.from_(_bucket_respaldos()).download(f["ruta_archivo"]))
    except Exception:
        pass  # si no se puede comparar, no se bloquea la subida
    for a in archivos or []:
        if a.getvalue() in previos:
            errores.append(f"{a.name}: ese archivo ya está adjunto en la solicitud.")
            continue
        previos.add(a.getvalue())
        ruta, err = subir_respaldo(a, numero_solicitud)
        if err:
            errores.append(f"{a.name}: {err}")
            continue
        fila = {
            "numero_solicitud": int(numero_solicitud),
            "nombre_archivo": str(a.name),
            "ruta_archivo": ruta,
            "tipo_documento": (tipo_documento or "").strip(),
            "id_funcionario": int(id_funcionario) if id_funcionario is not None else None,
        }
        try:
            supabase.table("respaldo_solicitud").insert(fila).execute()
            guardados.append(fila)
        except Exception as exc:
            _borrar_de_storage([ruta])
            errores.append(f"{a.name}: no se pudo registrar en la base ({type(exc).__name__}).")
    return guardados, errores

def eliminar_respaldo(numero_solicitud, respaldo: dict):
    """Quita un antecedente (de la tabla nueva o del registro antiguo) y borra el archivo. Devuelve error o None."""
    ruta = respaldo.get("ruta_archivo")
    if st.session_state.get("tabla_respaldos_ok", False):
        try:
            (supabase.table("respaldo_solicitud").delete()
             .eq("numero_solicitud", int(numero_solicitud)).eq("ruta_archivo", ruta).execute())
        except Exception as exc:
            return f"No se pudo quitar el antecedente ({type(exc).__name__})."
    if st.session_state.get("col_ruta_ok", False):
        try:
            (supabase.table("hechos_justificacion").update({"ruta_archivo": None})
             .eq("numero_solicitud", int(numero_solicitud)).eq("ruta_archivo", ruta).execute())
        except Exception:
            pass
    _borrar_de_storage([ruta])
    return None

def actualizar_conteo_respaldos(numero_solicitud, cantidad: int) -> None:
    try:
        (supabase.table("hechos_justificacion").update({"cantidad_documentos_adjuntos": int(max(0, cantidad))})
         .eq("numero_solicitud", int(numero_solicitud)).execute())
    except Exception:
        pass

def fecha_subida_txt(valor) -> str:
    if not valor:
        return ""
    try:
        return datetime.fromisoformat(str(valor).replace("Z", "+00:00")).astimezone(TZ_CHILE).strftime("%d/%m/%Y %H:%M")
    except Exception:
        return str(valor)[:10]

def celda_respaldos_html(lista: list, urls: dict, max_items=3) -> str:
    """Celda de tabla con enlaces a los antecedentes de una solicitud (max_items=None: todos)."""
    if not lista:
        return "<span style='color:#94A3B8;font-size:12.5px;'>Sin antecedentes</span>"
    if max_items is None:
        max_items = len(lista)
    partes = []
    for r in lista[:max_items]:
        txt = f"📄 {r.get('nombre_archivo') or 'archivo'}"
        url = urls.get(r["ruta_archivo"])
        partes.append(enlace_respaldo_html(url, txt + " ↗") if url else f"<span class='ucn-file-link'>{esc(txt)}</span>")
    if len(lista) > max_items:
        partes.append(f"<span style='font-size:12px;color:#64748B;'>+{len(lista) - max_items} más</span>")
    encabezado = (f"<span style='font-size:11.5px;color:#64748B;font-weight:600;'>{len(lista)} archivo(s)</span><br>"
                  if len(lista) > 1 else "")
    return encabezado + "<br>".join(partes)

def render_respaldo(ruta, nombre: str = ""):
    """Vista previa del respaldo dentro de la app (imágenes y PDF) + botón para abrirlo aparte."""
    if not ruta:
        return
    ext = str(ruta).rsplit(".", 1)[-1].lower()
    etiqueta = nombre or str(ruta).rsplit("/", 1)[-1]
    url = url_respaldo(ruta)
    with st.expander(f"📎 {etiqueta}", expanded=False):
        try:
            if ext in ("png", "jpg", "jpeg"):
                st.image(_descargar_respaldo(ruta, _bucket_respaldos()))
            elif ext == "pdf":
                mostrado = False
                if hasattr(st, "pdf"):  # Streamlit >= 1.49 con `pip install streamlit[pdf]`
                    try:
                        st.pdf(_descargar_respaldo(ruta, _bucket_respaldos()), height=600)
                        mostrado = True
                    except Exception:
                        mostrado = False
                if not mostrado and url:
                    components.iframe(url, height=600, scrolling=True)
        except Exception as exc:
            st.warning(f"No se pudo cargar la vista previa ({type(exc).__name__}: {str(exc)[:150]}). Prueba el botón para abrir el archivo.")
        if url:
            st.link_button("Abrir en una pestaña nueva", url)
        else:
            st.warning(
                "No se pudo generar el enlace del archivo. Revisa que el bucket exista y tenga la política de lectura. "
                + (st.session_state.get("error_url_respaldo") or "")
            )

# ==============================================================================
# COMPONENTES DE LAYOUT REUTILIZABLES
# ==============================================================================
def brand_logos_html() -> str:
    logo_img = (
        f'<div class="ucn-logo-box"><img src="{LOGO_UCN_B64}" class="ucn-brand-logo" alt="Universidad Católica del Norte" /></div>'
        if LOGO_UCN_B64
        else '<div class="ucn-unit-title">Universidad Católica del Norte</div>'
    )
    return (
        f"{logo_img}"
        '<div class="ucn-brand-divider"></div>'
        '<div>'
        '<div class="ucn-unit-title">Escuela de Ciencias Empresariales</div>'
        '<div class="ucn-unit-sub">Campus Guayacán · Coquimbo</div>'
        '</div>'
    )

def cerrar_sesion():
    """Borra TODO el estado de la sesión (filtros, formularios, avisos) para que el siguiente usuario parta de cero."""
    perfil = st.session_state.get("perfil_login", "Secretaría")
    for k in list(st.session_state.keys()):
        del st.session_state[k]
    st.session_state["perfil_login"] = perfil
    try:
        if st.user.is_logged_in:
            st.logout()  # cierra también la sesión Google (provoca su propio rerun)
            return
    except Exception:
        pass
    st.rerun()

def render_topbar(boton_izq_texto="Inicio"):
    user = st.session_state.usuario
    rol = user["rol"]
    if rol == "Docente":
        etiqueta_rol = f"Docente · {user['nombre_funcionario']}"
    elif rol == "Secretaría":
        etiqueta_rol = "Secretaría"
    else:
        etiqueta_rol = "Jefatura de Carrera"

    if rol == "Docente":
        col_brand, col_logout = st.columns([8.4, 1.6], vertical_alignment="center")
        with col_brand:
            st.markdown(
                f"""
                <div class="ucn-header-bar">
                    <div class="ucn-brand-group">
                        {brand_logos_html()}
                    </div>
                    <span class="ucn-role-pill">{esc(etiqueta_rol)}</span>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with col_logout:
            if st.button("Cerrar sesión", key="nav_top_logout_doc", type="secondary", use_container_width=True):
                cerrar_sesion()
        return

    col_brand, col_nav1, col_nav2 = st.columns([7.2, 1.3, 1.5], vertical_alignment="center")
    with col_brand:
        st.markdown(
            f"""
            <div class="ucn-header-bar">
                <div class="ucn-brand-group">
                    {brand_logos_html()}
                </div>
                <span class="ucn-role-pill">{esc(etiqueta_rol)}</span>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col_nav1:
        if st.button(boton_izq_texto, key=f"nav_top_{boton_izq_texto}", type="secondary", use_container_width=True):
            st.session_state.ultima_solicitud_guardada = None
            st.session_state.ultima_carga_confirmada = None
            st.session_state.reporte_listo = False
            st.session_state.pagina = "Inicio"
            st.rerun()
    with col_nav2:
        if st.button("Cerrar sesión", key="nav_top_logout", type="secondary", use_container_width=True):
            cerrar_sesion()

def render_banner(titulo: str, subtitulo: str, tag: str = "Gestión de Inasistencias"):
    st.markdown(
        f"""
        <div class="ucn-banner">
            <div>
                <h1>{esc(titulo)}</h1>
                <p>{esc(subtitulo)}</p>
            </div>
            <span class="ucn-banner-tag">{esc(tag)}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

def render_eciem_nav_pills(total_sol: int = 0, en_proc: int = 0):
    rol = st.session_state.usuario["rol"]
    pag = st.session_state.pagina

    if rol == "Secretaría":
        c1, c2, c3, c4, c5, c6, c7 = st.columns([1.0, 1.55, 1.8, 1.45, 1.45, 1.25, 1.55], gap="small")
        c1.markdown('<span class="ucn-nav-marker"></span>', unsafe_allow_html=True)
        if c1.button("🏠 Inicio", type="primary" if pag == "Inicio" else "secondary", use_container_width=True, key="pill_ini"):
            st.session_state.pagina = "Inicio"
            st.rerun()
        if c2.button("📝 Registrar solicitud", type="primary" if pag == "Registrar solicitud" else "secondary", use_container_width=True, key="pill_reg"):
            st.session_state.ultima_solicitud_guardada = None
            st.session_state.pagina = "Registrar solicitud"
            st.rerun()
        if c3.button(f"🔍 Consultar ({total_sol})", type="primary" if pag == "Consultar solicitudes" else "secondary", use_container_width=True, key="pill_con"):
            st.session_state.pagina = "Consultar solicitudes"
            st.rerun()
        if c4.button("📤 Cargar planilla", type="primary" if pag == "Cargar planilla" else "secondary", use_container_width=True, key="pill_car"):
            st.session_state.ultima_carga_confirmada = None
            st.session_state.pagina = "Cargar planilla"
            st.rerun()
        if c5.button("📊 Generar reporte", type="primary" if pag == "Generar reporte" else "secondary", use_container_width=True, key="pill_rep"):
            st.session_state.reporte_listo = False
            st.session_state.pagina = "Generar reporte"
            st.rerun()
        if c6.button("👥 Docentes", type="primary" if pag == "Gestionar docentes" else "secondary", use_container_width=True, key="pill_doc"):
            st.session_state.pagina = "Gestionar docentes"
            st.rerun()
        if c7.button(f"🔑 Solicitudes ({contar_solicitudes_pendientes()})", type="primary" if pag == "Solicitudes de acceso" else "secondary", use_container_width=True, key="pill_sol"):
            st.session_state.pagina = "Solicitudes de acceso"
            st.rerun()
    elif rol == "Jefatura de Carrera":
        c1, c2, c3, _ = st.columns([1.2, 2.2, 1.8, 4.8], gap="small")
        c1.markdown('<span class="ucn-nav-marker"></span>', unsafe_allow_html=True)
        if c1.button("🏠 Inicio", type="primary" if pag == "Inicio" else "secondary", use_container_width=True, key="pill_j_ini"):
            st.session_state.pagina = "Inicio"
            st.rerun()
        if c2.button(f"⚖️ Consultar y revisar ({en_proc})", type="primary" if pag == "Consultar y revisar" else "secondary", use_container_width=True, key="pill_j_rev"):
            st.session_state.pagina = "Consultar y revisar"
            st.rerun()
        if c3.button("📊 Generar reporte", type="primary" if pag == "Generar reporte" else "secondary", use_container_width=True, key="pill_j_rep"):
            st.session_state.reporte_listo = False
            st.session_state.pagina = "Generar reporte"
            st.rerun()

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

# ==============================================================================
# ESTADO DE SESIÓN
# ==============================================================================
defaults = {
    "usuario": None,
    "pagina": "Inicio",
    "perfil_login": "Secretaría",
    "modo_registro_docente": False,
    "detalles_pendientes": [],
    "ultima_solicitud_guardada": None,
    "ultima_carga_confirmada": None,
    "reporte_listo": False,
    "rep_filtros": {"periodo": periodo_vigente_actual(), "carrera": "Todas", "estado": "Aceptado"},
    "filtro_consulta_rut": "",
    "filtro_consulta_estado": "Todos",
    "filtro_revision_estado": "En proceso",
    "reg_rut_input": "",
    "reg_nombre_est": "",
    "reg_carrera_sel": CARRERAS_OFICIALES[0],
    "reg_email_est": "",
    "reg_uploader_n": 0,
    "aviso_correo_estudiante": None,
    "ultimo_rut_autodetectado": "",
    "limpiar_form_registro": False,
    "doc_curso_activo": "TODOS",
    "aviso_correo": None,
    "gs_fuente": None,
    "gs_aviso": None,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ==============================================================================
# SOLICITUDES DE ACCESO DOCENTE (el docente solicita · Secretaría autoriza)
# ==============================================================================
TABLA_SOLICITUDES = "solicitud_acceso_docente"
# Dominios que pueden enviar solicitud. En producción quita "@alumnos.ucn.cl" (solo para pruebas).
DOMINIOS_SOLICITUD_DOCENTE = ("@ucn.cl", "@alumnos.ucn.cl")

PIE_DOCENTE = ("Mensaje automático del sistema de Gestión de Inasistencias · ECIEM UCN. "
               "Ante cualquier duda, contacta a la Secretaría de la Escuela.")

@cargando()
def enviar_notificacion_docente(email_docente: str, asunto: str, lineas: list) -> tuple:
    """Correo al docente. En modo prueba se redirige a NOTIFY_TEST_TO (igual que los avisos a estudiantes)."""
    email_docente = str(email_docente or "").strip()
    if not validar_email(email_docente):
        return False, "No se avisó al docente: su correo no es válido."
    cfg, motivo = config_desde(_secretos_dict())
    if not cfg:
        return False, f"No se envió el correo al docente: {motivo}."
    destinos = list(dict.fromkeys(cfg["test_to"])) if cfg["mode"] == "prueba" else [email_docente]
    if not destinos:
        return False, "No se envió el correo al docente: no hay destinatarios configurados."
    try:
        enviar(cfg, construir_mensaje(cfg, asunto, lineas, destinos, pie=PIE_DOCENTE))
    except Exception as exc:
        return False, f"No se pudo enviar el correo al docente ({explicar_error(exc)})."
    sufijo = " (modo prueba)" if cfg["mode"] == "prueba" else ""
    return True, f"Correo enviado al docente: {', '.join(destinos)}{sufijo}."

@st.cache_data(ttl=15, show_spinner=False)
def contar_solicitudes_pendientes() -> int:
    try:
        r = supabase.table(TABLA_SOLICITUDES).select("id_solicitud", count="exact").eq("estado", "Pendiente").execute()
        return int(r.count if r.count is not None else len(r.data or []))
    except Exception:
        return 0

def ultima_solicitud_docente(correo: str):
    try:
        r = (supabase.table(TABLA_SOLICITUDES).select("*").eq("email", correo)
             .order("id_solicitud", desc=True).limit(1).execute().data)
    except Exception:
        return None
    return r[0] if r else None

@st.cache_data(ttl=300, show_spinner=False)
def _asignaturas_para_solicitud():
    try:
        return (supabase.table("dim_asignatura")
                .select("id_asignatura,nombre_asignatura,codigo_asignatura,carrera,semestre")
                .order("carrera").order("semestre").order("id_asignatura").execute().data or [])
    except Exception:
        return []

def _fecha_corta(iso) -> str:
    try:
        return datetime.strptime(str(iso)[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        return ""

def _boton_logout_google(key: str):
    if st.button("Cerrar sesión de Google", type="secondary", use_container_width=True, key=key):
        st.logout()

def _login_google_rechazado(correo_g: str, estado_g: str):
    """Google autenticó, pero el correo no tiene acceso: muestra la negativa o el formulario de solicitud docente."""
    if estado_g == "no_verificado":
        st.markdown('<div style="font-size:26px;font-weight:700;color:#0F172A;margin-bottom:8px;">Acceso denegado</div>', unsafe_allow_html=True)
        st.markdown('<div class="ucn-strip-err">Tu correo de Google no está verificado.</div>', unsafe_allow_html=True)
        _boton_logout_google("btn_logout_google_denegado")
        return

    perfil_cookie = perfil_desde_cookie()
    if perfil_cookie in ("Secretaría", "Jefatura de Carrera") or not correo_g.endswith(DOMINIOS_SOLICITUD_DOCENTE):
        st.markdown('<div style="font-size:26px;font-weight:700;color:#0F172A;margin-bottom:8px;">Acceso denegado</div>', unsafe_allow_html=True)
        st.markdown(f'<div class="ucn-strip-err">La cuenta {esc(correo_g or "(sin correo)")} no tiene acceso a esta aplicación.</div>', unsafe_allow_html=True)
        _boton_logout_google("btn_logout_google_denegado")
        return

    sol = ultima_solicitud_docente(correo_g)
    if sol and sol.get("estado") == "Pendiente":
        st.markdown('<div style="font-size:26px;font-weight:700;color:#0F172A;margin-bottom:8px;">Solicitud en revisión</div>', unsafe_allow_html=True)
        st.markdown(
            f'<div class="ucn-strip-info">Enviaste tu solicitud de acceso el {esc(_fecha_corta(sol.get("creada_en")))} con la cuenta '
            f'<strong>{esc(correo_g)}</strong>. Secretaría la está revisando y te avisará por correo cuando esté resuelta.</div>',
            unsafe_allow_html=True,
        )
        _boton_logout_google("btn_logout_google_pend")
        return

    st.markdown(
        """
        <div style="font-size:26px;font-weight:700;color:#0F172A;margin-bottom:4px;">Solicitar acceso como docente</div>
        <div style="font-size:14px;color:#475569;margin-bottom:12px;">Tu cuenta aún no está autorizada. Completa la solicitud: Secretaría la revisará y te avisará por correo.</div>
        """,
        unsafe_allow_html=True,
    )
    previo = _docente_por_correo(correo_g)
    if sol and sol.get("estado") == "Rechazada":
        motivo = str(sol.get("motivo_rechazo") or "").strip()
        st.markdown(f'<div class="ucn-strip-warn">Tu solicitud anterior fue rechazada{(": " + esc(motivo)) if motivo else "."} Puedes enviar una nueva.</div>', unsafe_allow_html=True)
    elif previo and not previo.get("activo", True):
        st.markdown('<div class="ucn-strip-info">Tu cuenta docente está inactiva (por ejemplo, por cierre de período). '
                    'Envía una nueva solicitud para reactivarla.</div>', unsafe_allow_html=True)

    nombre = st.text_input("Nombre y apellido", value=str(st.user.get("name") or ""), key="sol_nombre")
    st.text_input("Correo (de tu cuenta Google)", value=correo_g, disabled=True, key="sol_correo")
    periodo = periodo_vigente_actual()
    st.caption(f"Período académico: {periodo}")
    asigs = _asignaturas_para_solicitud()
    etiquetas = {
        int(a["id_asignatura"]): f"{a.get('nombre_asignatura','')} ({a.get('codigo_asignatura','')}) · {a.get('carrera','')} · Nivel {a.get('semestre','')}"
        for a in asigs
    }
    sel = st.multiselect("Asignatura(s) que dictas", options=list(etiquetas), format_func=lambda x: etiquetas[x],
                         key="sol_asigs", help="Se conectan con las justificaciones de tus estudiantes.")
    paralelos = {}
    for i in sel:
        paralelos[i] = st.text_input(f"Paralelo · {etiquetas[i].split(' (')[0]}", value="A", key=f"sol_par_{i}")
    enviar_sol = st.button("Enviar solicitud", type="primary", use_container_width=True, key="sol_enviar")
    _boton_logout_google("btn_logout_google_sol")

    if enviar_sol:
        errores = []
        if len(nombre.strip().split()) < 2:
            errores.append("Ingresa tu nombre y apellido.")
        if not sel:
            errores.append("Selecciona al menos una asignatura.")
        if any(not str(paralelos[i]).strip() for i in sel):
            errores.append("Indica el paralelo de cada asignatura.")
        if errores:
            for e in errores:
                st.markdown(f'<div class="ucn-strip-err">{esc(e)}</div>', unsafe_allow_html=True)
            return
        items = [{"periodo": periodo, "id_asignatura": int(i), "paralelo": str(paralelos[i]).strip().upper()} for i in sel]
        try:
            supabase.table(TABLA_SOLICITUDES).insert(
                {"email": correo_g, "nombre_docente": nombre.strip(), "asignaturas": items, "estado": "Pendiente"}
            ).execute()
        except Exception as exc:
            txt = str(exc).lower()
            if "duplicate" in txt or "23505" in txt:
                msg = "Ya tienes una solicitud pendiente."
            elif "does not exist" in txt or "42p01" in txt or "pgrst205" in txt:
                msg = "El sistema de solicitudes aún no está configurado (falta la tabla en Supabase). Avisa a Secretaría."
            else:
                msg = mensaje_error_bd(exc)
            st.markdown(f'<div class="ucn-strip-err">{esc(msg)}</div>', unsafe_allow_html=True)
            return
        contar_solicitudes_pendientes.clear()
        st.rerun()

def _login_google_autorizado(correo_g: str):
    """Google autenticó y el correo tiene acceso: entra directo al perfil que corresponde."""
    # ---- SESIÓN GOOGLE AUTORIZADA: ENTRA DIRECTO A SU PERFIL (SIN VOLVER A PREGUNTAR) ----
    permitidos = perfiles_permitidos(correo_g)
    perfil_cookie = perfil_desde_cookie()  # perfil tocado antes de ir a Google (si el navegador lo guardó)

    if st.button("Usar otra cuenta", type="secondary", use_container_width=True, key="btn_logout_google"):
        st.logout()

    if perfil_cookie and perfil_cookie not in permitidos:
        st.markdown(
            f'<div class="ucn-strip-err">El correo {esc(correo_g)} no tiene acceso al perfil «{esc(perfil_cookie)}».</div>',
            unsafe_allow_html=True,
        )
        return

    if perfil_cookie:
        perfil = perfil_cookie
    elif len(permitidos) == 1:
        perfil = permitidos[0]
    else:
        # Solo si el mismo correo está en varios perfiles y no se pudo recordar el elegido.
        st.markdown("<div style='font-size:22px;font-weight:700;color:#0F172A;margin:8px 0;'>Elige tu perfil</div>",
                    unsafe_allow_html=True)
        cols = st.columns(len(permitidos), gap="small")
        for i, p in enumerate(permitidos):
            if cols[i].button(p, type="secondary", use_container_width=True, key=f"btn_pick_{i}"):
                st.session_state.perfil_login = p
                st.session_state["perfil_confirmado"] = p
                st.rerun()
        perfil = st.session_state.get("perfil_confirmado")
        if perfil not in permitidos:
            return

    st.session_state.perfil_login = perfil
    st.markdown(
        f"""
        <div style="font-size:22px;font-weight:700;color:#0F172A;margin:8px 0 4px;">Verificando acceso…</div>
        <div style="font-size:14px;color:#475569;margin-bottom:8px;">{esc(correo_g)} · Perfil: <strong>{esc(perfil)}</strong></div>
        """,
        unsafe_allow_html=True,
    )
    ingresar = True

    # Revalida en el momento de entrar (defensa en profundidad)
    correo_g, estado_g = usuario_google_actual()
    if estado_g != "ok" or perfil not in perfiles_permitidos(correo_g):
        st.rerun()

    nombre_google = str(st.user.get("name") or correo_g)

    if perfil == "Docente":
        doc = docente_confirmado(correo_g)
        if not doc:
            st.markdown('<div class="ucn-strip-err">Tu correo aún no está confirmado como docente. '
                        'Pide a Secretaría que lo registre en «Gestionar docentes».</div>', unsafe_allow_html=True)
            return
        st.session_state.usuario = {
            "id_funcionario": doc["id_docente"],
            "nombre_funcionario": doc["nombre_docente"],
            "rol": "Docente",
            "email": correo_g,
        }
        st.session_state.doc_curso_activo = "TODOS"
        st.session_state.pagina = "Portal Docente"
        st.rerun()
    else:
        try:
            res = supabase.table(TABLA_FUNCIONARIOS).select("*").eq("email", correo_g).eq("rol", perfil).execute().data
        except Exception as exc:
            st.markdown(f'<div class="ucn-strip-err">No se pudo verificar el perfil: {esc(mensaje_error_bd(exc))}</div>', unsafe_allow_html=True)
            return
        if not res:
            st.markdown(f'<div class="ucn-strip-err">Tu correo no tiene el perfil «{esc(perfil)}» registrado en el sistema.</div>', unsafe_allow_html=True)
            return
        user = res[0]
        if user.get("activo") is False:
            st.markdown('<div class="ucn-strip-err">Tu cuenta se encuentra inactiva.</div>', unsafe_allow_html=True)
            return
        sesion = {
            "id_funcionario": user["id_funcionario"],
            "nombre_funcionario": user.get("nombre_funcionario") or nombre_google,
            "rol": user.get("rol", perfil),
            "email": correo_g,
        }
        if perfil == "Jefatura de Carrera":
            carrera = CARRERA_GOOGLE_PRUEBA.get(correo_g)
            if not carrera:
                st.markdown('<div class="ucn-strip-err">Tu cuenta de Jefatura no tiene una carrera asignada.</div>', unsafe_allow_html=True)
                return
            sesion["carrera"] = carrera
        st.session_state.usuario = sesion
        st.session_state.pagina = "Inicio"
        st.rerun()



# ==============================================================================
# PANTALLA 01: INICIAR SESIÓN (SECRETARÍA / JEFATURA / DOCENTE + REGISTRO)
# ==============================================================================
def render_login():
    fondo_css = (
        f"linear-gradient(90deg, rgba(0, 45, 114, 0.88) 0%, rgba(0, 58, 112, 0.78) 52%, rgba(0, 58, 112, 0.65) 100%), url('{FONDO_CAMPUS_B64}')"
        if FONDO_CAMPUS_B64
        else "linear-gradient(135deg, #002D72 0%, #003A70 55%, #004D99 100%)"
    )

    st.markdown(
        f"""
        <style>
        .stApp {{
            background: {fondo_css} !important;
            background-size: cover !important;
            background-position: center center !important;
            background-attachment: fixed !important;
        }}
        .block-container {{
            max-width: 1240px !important;
            padding-top: 96px !important;
            padding-bottom: 2rem !important;
            padding-left: 2rem !important;
            padding-right: 2rem !important;
        }}
        .ucn-login-fixedbar {{
            position: fixed;
            top: 0;
            left: 0;
            right: 0;
            width: 100%;
            height: 68px;
            z-index: 9999;
            background: #FFFFFF;
            border-bottom: 1px solid #E2E8F0;
            padding: 0 44px;
            display: flex;
            align-items: center;
            justify-content: space-between;
            box-shadow: 0 2px 10px rgba(0, 25, 65, 0.08);
            box-sizing: border-box;
        }}
        .ucn-login-left-col {{
            min-height: 450px;
            border-right: 4px solid #E6B800;
            padding-right: 36px;
            display: flex;
            flex-direction: column;
            justify-content: center;
        }}
        .ucn-hero-kicker {{
            color: #E6B800;
            font-size: 13px;
            font-weight: 700;
            letter-spacing: 1.4px;
            text-transform: uppercase;
            margin-bottom: 12px;
        }}
        .ucn-hero-h1 {{
            color: #FFFFFF;
            font-size: 40px;
            font-weight: 800;
            line-height: 1.12;
            margin: 0 0 16px 0;
        }}
        .ucn-hero-p {{
            color: #FFFFFF;
            font-size: 17px;
            font-weight: 500;
            line-height: 1.45;
            margin: 0 0 32px 0;
            max-width: 380px;
        }}
        .ucn-hero-caption {{
            color: #D2E1F0;
            font-size: 12px;
        }}
        </style>

        <div class="ucn-login-fixedbar">
            <div class="ucn-brand-group">
                {brand_logos_html()}
            </div>
            <div class="ucn-campus-tag">Gestión de Inasistencias · Campus Guayacán</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_left, col_right = st.columns([4.2, 5.8], gap="large", vertical_alignment="center")

    with col_left:
        st.markdown(
            """
            <div class="ucn-login-left-col">
                <div class="ucn-hero-kicker">GESTIÓN ACADÉMICA</div>
                <div class="ucn-hero-h1">Gestión de<br>inasistencias</div>
                <div class="ucn-hero-p">Recepción, revisión, seguimiento y consulta docente de justificaciones.</div>
                <div class="ucn-hero-caption">Escuela de Ciencias Empresariales · Coquimbo</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_right:
        with st.container(border=True):
            st.markdown('<span class="ucn-solid-card"></span>', unsafe_allow_html=True)

            correo_g, estado_g = usuario_google_actual()
            if estado_g == "ok":
                _login_google_autorizado(correo_g)
                return
            if estado_g in ("no_autorizado", "no_verificado"):
                _login_google_rechazado(correo_g, estado_g)
                return

            # ---- INICIO DE SESIÓN ----
            st.markdown(
                """
                <div style="font-size:26px;font-weight:700;color:#0F172A;margin-bottom:4px;">Iniciar sesión</div>
                <div style="font-size:14px;color:#475569;margin-bottom:16px;">Selecciona tu perfil para continuar.</div>
                """,
                unsafe_allow_html=True,
            )

            p1, p2, p3 = st.columns(3, gap="small")
            perfil = st.session_state.perfil_login
            with p1:
                if st.button("Secretaría", type="primary" if perfil == "Secretaría" else "secondary", use_container_width=True, key="btn_p_sec"):
                    st.session_state.perfil_login = "Secretaría"
                    st.rerun()
            with p2:
                if st.button("Jefatura", type="primary" if perfil == "Jefatura de Carrera" else "secondary", use_container_width=True, key="btn_p_jef"):
                    st.session_state.perfil_login = "Jefatura de Carrera"
                    st.rerun()
            with p3:
                if st.button("Docente", type="primary" if perfil == "Docente" else "secondary", use_container_width=True, key="btn_p_doc"):
                    st.session_state.perfil_login = "Docente"
                    st.rerun()

            st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

            if perfil == "Secretaría":
                placeholder_correo = "secretaria.iicg@ucn.cl"
            elif perfil == "Jefatura de Carrera":
                placeholder_correo = "jc.iicg.cqbo@ucn.cl"
            else:
                placeholder_correo = "carlos.silva@ucn.cl"

            with st.form("form_login_ucn", border=False):
                correo = st.text_input("Correo institucional", placeholder=placeholder_correo)
                contrasena = st.text_input("Contraseña", type="password", placeholder="Ingresa tu contraseña")
                st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
                ingresar = st.form_submit_button("Ingresar", type="primary", use_container_width=True)

            if perfil == "Docente":
                st.markdown(
                    '<div class="ucn-strip-info">¿Primera vez como docente? Usa «Sign in with Google» más abajo y envía tu '
                    'solicitud: Secretaría debe autorizar tu cuenta antes de que puedas entrar.</div>',
                    unsafe_allow_html=True,
                )

            ph_err = st.container()  # aquí salen los errores del login con contraseña

            # ---- OPCIÓN GOOGLE (debajo del login clásico) ----
            st.markdown(
                "<div style='display:flex;align-items:center;gap:10px;margin:16px 0 10px;color:#64748B;font-size:13px;'>"
                "<div style='flex:1;height:1px;background:#E2E8F0;'></div>o continúa con"
                "<div style='flex:1;height:1px;background:#E2E8F0;'></div></div>",
                unsafe_allow_html=True,
            )
            guardar_perfil_en_cookie(perfil)  # se recuerda el perfil elegido tras el viaje a Google
            st.markdown(css_boton_google("btn_login_google"), unsafe_allow_html=True)
            if st.button("Sign in with Google", use_container_width=True, key="btn_login_google"):
                st.login("google")
            st.markdown(
                f"<div style='font-size:12.5px;color:#64748B;margin-top:6px;text-align:center;'>"
                f"Con Google ingresarás como <strong>{esc(perfil)}</strong>.</div>",
                unsafe_allow_html=True,
            )

            if ingresar:
                mail_clean = correo.strip().lower()
                if not mail_clean or not validar_email(mail_clean):
                    ph_err.markdown('<div class="ucn-strip-err">Ingresa un correo válido.</div>', unsafe_allow_html=True)
                    return

                if perfil == "Docente":
                    # La contraseña se verifica dentro de Supabase (hash bcrypt), nunca se lee desde la app
                    try:
                        res = supabase.rpc("login_docente", {"p_email": mail_clean, "p_contrasena": contrasena}).execute()
                    except Exception:
                        ph_err.markdown('<div class="ucn-strip-err">No se pudo verificar el acceso. Intenta de nuevo.</div>', unsafe_allow_html=True)
                        return
                    if not res.data:
                        ph_err.markdown('<div class="ucn-strip-err">Correo o contraseña incorrectos.</div>', unsafe_allow_html=True)
                        return
                    if not res.data[0].get("activo", True):
                        ph_err.markdown('<div class="ucn-strip-err">Tu cuenta docente se encuentra inactiva.</div>', unsafe_allow_html=True)
                        return
                    doc = res.data[0]
                    st.session_state.usuario = {
                        "id_funcionario": doc["id_docente"],
                        "nombre_funcionario": doc["nombre_docente"],
                        "rol": "Docente",
                        "email": doc["email"],
                    }
                    st.session_state.doc_curso_activo = "TODOS"
                    st.session_state.pagina = "Portal Docente"
                    st.rerun()
                else:
                    try:
                        res = supabase.rpc(
                            "login_funcionario", {"p_email": mail_clean, "p_rol": perfil, "p_contrasena": contrasena}
                        ).execute()
                    except Exception:
                        ph_err.markdown('<div class="ucn-strip-err">No se pudo verificar el acceso. Intenta de nuevo.</div>', unsafe_allow_html=True)
                        return
                    if not res.data:
                        ph_err.markdown('<div class="ucn-strip-err">Usuario o contraseña incorrectos.</div>', unsafe_allow_html=True)
                        return
                    user = res.data[0]
                    if user["rol"] == "Jefatura de Carrera" and not carrera_del_usuario(user):
                        ph_err.markdown('<div class="ucn-strip-err">Tu cuenta de Jefatura no tiene una carrera asignada. '
                                    'Pide al administrador que la agregue.</div>', unsafe_allow_html=True)
                        return
                    st.session_state.usuario = {
                        "id_funcionario": user["id_funcionario"],
                        "nombre_funcionario": user["nombre_funcionario"],
                        "rol": user["rol"],
                        "email": user["email"],
                    }
                    st.session_state.pagina = "Inicio"
                    st.rerun()

# ==============================================================================
# PORTAL DOCENTE (CERO FILTROS COMPLEJOS: SOLO SUS CURSOS DEL PERÍODO EN PÍLDORAS)
# ==============================================================================
def render_portal_docente():
    user = st.session_state.usuario
    id_doc = user["id_funcionario"]

    render_topbar()
    render_banner(
        f"Mis Cursos · {user['nombre_funcionario']}",
        "Visualiza directamente las inasistencias aceptadas de tus asignaturas y paralelos asignados en cada período.",
        tag="Portal Docente · Solo lectura",
    )

    df_all = cargar_hechos_detallados()
    _, _, _, ofertas = cargar_catalogos()

    mis_ofertas = [o for o in ofertas if int(o["id_docente"]) == int(id_doc)]
    periodos_doc = obtener_periodos_dinamicos(df_all, mis_ofertas)

    col_p, col_b = st.columns([1.2, 2.8], gap="medium")
    with col_p:
        per_sel = st.selectbox("Período académico", periodos_doc, index=0, key="doc_per_sel")
    with col_b:
        busq_est = st.text_input("Buscar estudiante (opcional)", placeholder="Nombre o RUT del alumno...", key="doc_busq_est")

    ofertas_periodo = [o for o in mis_ofertas if str(o["periodo"]) == str(per_sel)]

    if not ofertas_periodo:
        st.markdown(
            f'<div class="ucn-strip-info">No tienes asignaturas asignadas registradas en el período <strong>{esc(per_sel)}</strong>. '
            f'Puedes cambiar el período arriba para revisar otros semestres.</div>',
            unsafe_allow_html=True,
        )
        return

    claves_mis_cursos = {(int(o["id_asignatura"]), str(o["paralelo"]).strip().upper()) for o in ofertas_periodo}
    if not df_all.empty:
        df_mis_acc = df_all[
            (df_all["estado"] == "Aceptado")
            & (df_all["periodo"] == per_sel)
            & (
                df_all.apply(
                    lambda r: (int(r["id_asignatura"]), str(r["paralelo"]).strip().upper()) in claves_mis_cursos,
                    axis=1,
                )
            )
        ].copy()
    else:
        df_mis_acc = pd.DataFrame()

    cursos_info = []
    for o in ofertas_periodo:
        asig_d = o.get("dim_asignatura") or {}
        id_a = int(o["id_asignatura"])
        par = str(o["paralelo"]).strip().upper()
        nom_a = asig_d.get("nombre_asignatura", f"Asignatura {id_a}")
        cnt = int(((df_mis_acc["id_asignatura"] == id_a) & (df_mis_acc["paralelo"] == par)).sum()) if not df_mis_acc.empty else 0
        cursos_info.append({"key": f"{id_a}|{par}", "label": f"{nom_a} · Par. {par} ({cnt})", "id_asignatura": id_a, "paralelo": par, "nombre": nom_a})

    cursos_info = sorted(cursos_info, key=lambda x: x["label"])
    claves_validas = {"TODOS"} | {c["key"] for c in cursos_info}
    if st.session_state.doc_curso_activo not in claves_validas:
        st.session_state.doc_curso_activo = "TODOS"

    st.markdown('<div class="ucn-section-title" style="margin-top:8px;">Tus cursos en este período</div>', unsafe_allow_html=True)

    etiquetas_cursos = {c["key"]: c["label"] for c in cursos_info}
    opciones_lista = [""] + [c["key"] for c in cursos_info]
    activo_actual = st.session_state.doc_curso_activo

    col_todos, col_lista = st.columns([1, 1], gap="small", vertical_alignment="center")
    with col_todos:
        if st.button(
            f"📚 Todos mis cursos ({len(df_mis_acc)})",
            type="primary" if activo_actual == "TODOS" else "secondary",
            use_container_width=True,
            key=f"doc_pill_{per_sel}_TODOS",
        ):
            st.session_state.doc_curso_activo = "TODOS"
            st.rerun()
    with col_lista:
        idx_lista = opciones_lista.index(activo_actual) if activo_actual in opciones_lista else 0
        sel_curso = st.selectbox(
            "Mis asignaturas",
            opciones_lista,
            index=idx_lista,
            format_func=lambda k: "Seleccionar asignatura…" if k == "" else etiquetas_cursos[k],
            label_visibility="collapsed",
        )
        if sel_curso != "" and sel_curso != activo_actual:
            st.session_state.doc_curso_activo = sel_curso
            st.rerun()
        elif sel_curso == "" and activo_actual != "TODOS":
            st.session_state.doc_curso_activo = "TODOS"
            st.rerun()

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

    df_fil = df_mis_acc.copy()
    if not df_fil.empty and st.session_state.doc_curso_activo != "TODOS":
        id_sel_str, par_sel_str = st.session_state.doc_curso_activo.split("|", 1)
        df_fil = df_fil[(df_fil["id_asignatura"] == int(id_sel_str)) & (df_fil["paralelo"] == par_sel_str)]

    if not df_fil.empty and busq_est.strip():
        df_fil = filtrar_por_texto(df_fil, busq_est)

    n_reg = len(df_fil)
    n_est = df_fil["rut_bd"].nunique() if not df_fil.empty else 0
    n_dias = int(df_fil["dias_ausencia"].sum()) if not df_fil.empty else 0

    k1, k2, k3 = st.columns(3, gap="medium")
    with k1:
        st.markdown(
            f'<div class="ucn-kpi-card green-accent"><div><div class="ucn-kpi-info-title">Justificaciones aceptadas</div>'
            f'<div class="ucn-kpi-info-sub">Período {esc(per_sel)}</div></div><div class="ucn-kpi-number">{n_reg}</div></div>',
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f'<div class="ucn-kpi-card"><div><div class="ucn-kpi-info-title">Estudiantes justificados</div>'
            f'<div class="ucn-kpi-info-sub">Alumnos únicos</div></div><div class="ucn-kpi-number">{n_est}</div></div>',
            unsafe_allow_html=True,
        )
    with k3:
        st.markdown(
            f'<div class="ucn-kpi-card gold-accent"><div><div class="ucn-kpi-info-title">Días justificados</div>'
            f'<div class="ucn-kpi-info-sub">Suma inclusiva</div></div><div class="ucn-kpi-number">{n_dias}</div></div>',
            unsafe_allow_html=True,
        )

    if df_fil.empty:
        st.markdown('<div class="ucn-strip-info">No hay inasistencias aceptadas para este curso en el período seleccionado.</div>', unsafe_allow_html=True)
        return

    df_fil = df_fil.sort_values(["nombre_asignatura", "paralelo", "fecha_inicio_ausencia"], ascending=[True, True, False])

    filas_html = []
    for _, r in df_fil.iterrows():
        filas_html.append(
            f"<tr>"
            f"<td><span class='ucn-sol-id'>#{esc(r['numero_solicitud'])}</span></td>"
            f"<td><strong>{esc(r['nombre_estudiante'])}</strong></td>"
            f"<td>{esc(r['rut_estudiante'])}</td>"
            f"<td>{esc(r['nombre_asignatura'])}</td>"
            f"<td><strong>{esc(r['paralelo'])}</strong></td>"
            f"<td>📅 {esc(r['fecha_inicio_ausencia'].strftime('%d/%m/%Y'))}</td>"
            f"<td>📅 {esc(r['fecha_termino_ausencia'].strftime('%d/%m/%Y'))}</td>"
            f"<td><strong>{esc(r['dias_ausencia'])}</strong></td>"
            f"</tr>"
        )

    st.markdown(
        f"""
        <div class="ucn-section-title">Nómina de inasistencias aceptadas</div>
        <div class="ucn-table-wrap">
            <table class="ucn-table">
                <thead>
                    <tr>
                        <th>Solicitud</th><th>Estudiante</th><th>RUT</th><th>Asignatura</th>
                        <th>Paralelo</th><th>Desde</th><th>Hasta</th><th>Días</th>
                    </tr>
                </thead>
                <tbody>{''.join(filas_html)}</tbody>
            </table>
        </div>
        """,
        unsafe_allow_html=True,
    )

    df_export = pd.DataFrame(
        {
            "Solicitud": df_fil["numero_solicitud"],
            "Estudiante": df_fil["nombre_estudiante"],
            "RUT": df_fil["rut_estudiante"],
            "Carrera": df_fil["carrera_asignatura"],
            "Asignatura": df_fil["nombre_asignatura"],
            "Paralelo": df_fil["paralelo"],
            "Desde": df_fil["fecha_inicio_ausencia"].apply(lambda d: d.strftime("%d/%m/%Y")),
            "Hasta": df_fil["fecha_termino_ausencia"].apply(lambda d: d.strftime("%d/%m/%Y")),
            "Días": df_fil["dias_ausencia"],
        }
    )
    xlsx_bytes = generar_excel_institucional(
        df_export,
        f"NÓMINA DE INASISTENCIAS JUSTIFICADAS · {user['nombre_funcionario'].upper()} ({per_sel})",
        f"Descargado el {date.today().strftime('%d/%m/%Y')} · Solo solicitudes aceptadas por Jefatura de Carrera",
    )

    d1, _ = st.columns([2.8, 7.2])
    d1.download_button(
        label="📥 Descargar mi nómina en Excel (.xlsx)",
        data=xlsx_bytes,
        file_name=f"nomina_docente_{per_sel}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )

# ==============================================================================
# PANTALLA 02: INICIO (DASHBOARD SECRETARÍA / JEFATURA)
# ==============================================================================
def render_inicio():
    user = st.session_state.usuario
    es_secretaria = user["rol"] == "Secretaría"

    df = filtrar_por_carrera_usuario(cargar_hechos_detallados(), user)
    periodo_actual = periodo_vigente_actual()

    total_solicitudes = df["numero_solicitud"].nunique() if not df.empty else 0
    en_proceso = (
        df[df["estado"] == "En proceso"]["numero_solicitud"].nunique()
        if not df.empty
        else 0
    )

    render_topbar("Inicio")
    render_banner(
        "Inicio",
        "Recibe solicitudes y organiza los antecedentes."
        if es_secretaria
        else "Consulta antecedentes y registra una decisión.",
    )
    render_eciem_nav_pills(total_solicitudes, en_proceso)

    k1, k2 = st.columns(2, gap="medium")
    with k1:
        st.markdown(
            f"""
            <div class="ucn-kpi-card">
                <div>
                    <div class="ucn-kpi-info-title">Solicitudes registradas</div>
                    <div class="ucn-kpi-info-sub">Todos los períodos (vigente: {esc(periodo_actual)})</div>
                </div>
                <div class="ucn-kpi-number">{total_solicitudes}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f"""
            <div class="ucn-kpi-card gold-accent">
                <div>
                    <div class="ucn-kpi-info-title">Solicitudes en proceso</div>
                    <div class="ucn-kpi-info-sub">Pendientes de revisión o antecedentes</div>
                </div>
                <div class="ucn-kpi-number">{en_proceso}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown('<div class="ucn-section-title">Solicitudes recientes</div>', unsafe_allow_html=True)

    if df.empty:
        st.markdown('<div class="ucn-strip-info">Aún no existen solicitudes registradas en el sistema.</div>', unsafe_allow_html=True)
        return

    resumen = (
        df.groupby("numero_solicitud", as_index=False)
        .agg(
            Estudiante=("nombre_estudiante", "first"),
            Carrera=("nombre_carrera", "first"),
            Período=("periodo", "first"),
            Entrega=("fecha_ingreso", "first"),
            Estado=("estado", "first"),
        )
        .sort_values("numero_solicitud", ascending=False)
    )

    respaldos_map = cargar_respaldos_por_solicitud(df)
    urls_resp = urls_respaldos(
        [x["ruta_archivo"] for n in resumen["numero_solicitud"] for x in respaldos_map.get(int(n), [])]
    )
    filas_html = []
    for _, r in resumen.iterrows():
        fecha_txt = r["Entrega"].strftime("%d/%m/%Y") if r["Entrega"] else ""
        celda_resp = celda_respaldos_html(respaldos_map.get(int(r["numero_solicitud"]), []), urls_resp)
        filas_html.append(
            f"<tr>"
            f"<td><span class='ucn-sol-id'>#{esc(r['numero_solicitud'])}</span></td>"
            f"<td><strong>{esc(r['Estudiante'])}</strong></td>"
            f"<td>{esc(r['Carrera'])}</td>"
            f"<td>{esc(r['Período'])}</td>"
            f"<td>📅 {esc(fecha_txt)}</td>"
            f"<td>{badge_estado_html(r['Estado'])}</td>"
            f"<td>{celda_resp}</td>"
            f"</tr>"
        )

    st.markdown(
        f"""
        <div class="ucn-table-wrap">
            <table class="ucn-table">
                <thead>
                    <tr>
                        <th>Solicitud</th><th>Estudiante</th><th>Carrera</th><th>Período</th>
                        <th>Entrega</th><th>Estado actual</th><th>Antecedentes</th>
                    </tr>
                </thead>
                <tbody>{''.join(filas_html)}</tbody>
            </table>
        </div>
        """,
        unsafe_allow_html=True,
    )

# ==============================================================================
# PANTALLA 03: REGISTRAR SOLICITUD (ANTI-DUPLICADOS + AUTO-VÍNCULO DOCENTE)
# ==============================================================================
def on_rut_change_callback(mapa_estudiantes_ref):
    raw_val = st.session_state.get("reg_rut_input", "")
    formateado = formatear_rut_visual(raw_val)
    st.session_state["reg_rut_input"] = formateado
    rut_bd = normalizar_rut(formateado)
    if validar_rut_chileno(formateado) and rut_bd != st.session_state.get("ultimo_rut_autodetectado", ""):
        est_existente = mapa_estudiantes_ref.get(rut_bd)
        if est_existente:
            st.session_state["reg_nombre_est"] = est_existente["nombre_estudiante"]
            st.session_state["reg_email_est"] = est_existente.get("email") or ""
            if est_existente["nombre_carrera"] in CARRERAS_OFICIALES:
                st.session_state["reg_carrera_sel"] = est_existente["nombre_carrera"]
        st.session_state["ultimo_rut_autodetectado"] = rut_bd

def render_registrar_solicitud():
    if st.session_state.usuario["rol"] != "Secretaría":
        st.session_state.pagina = "Inicio"
        st.rerun()

    if st.session_state.get("limpiar_form_registro"):
        st.session_state["reg_rut_input"] = ""
        st.session_state["reg_nombre_est"] = ""
        st.session_state["reg_email_est"] = ""
        st.session_state["ultimo_rut_autodetectado"] = ""
        st.session_state["limpiar_form_registro"] = False

    df_all = cargar_hechos_detallados()
    asignaturas, estudiantes, docentes, ofertas = cargar_catalogos()
    periodos_opc = obtener_periodos_dinamicos(df_all, ofertas)

    total_sol = df_all["numero_solicitud"].nunique() if not df_all.empty else 0
    en_proc = df_all[df_all["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df_all.empty else 0

    render_topbar("Inicio")

    if st.session_state.ultima_solicitud_guardada is not None:
        info = st.session_state.ultima_solicitud_guardada
        render_banner("Solicitud registrada", "Los antecedentes quedan disponibles para Jefatura.")
        render_eciem_nav_pills(total_sol, en_proc)
        st.markdown(
            f'<div class="ucn-strip-ok">Solicitud #{esc(info["numero_solicitud"])} registrada correctamente.</div>',
            unsafe_allow_html=True,
        )
        render_aviso_correo()
        if info.get("docentes_nuevos"):
            st.markdown(
                f'<div class="ucn-strip-info">🆕 Se creó la cuenta de {esc(", ".join(info["docentes_nuevos"]))} '
                f'sin datos de acceso. Complétalos en «Docentes».</div>',
                unsafe_allow_html=True,
            )
        for e_resp in info.get("errores_respaldo") or []:
            st.markdown(
                f'<div class="ucn-strip-warn">⚠️ Antecedente no guardado · {esc(e_resp)} '
                f'Puedes añadirlo desde «Consultar solicitudes».</div>',
                unsafe_allow_html=True,
            )

        filas_det = "".join(
            f"<tr><td>{esc(d['carrera'])}</td>"
            f"<td>Nivel {esc(d['nivel'])}</td>"
            f"<td>{esc(d['nombre_asignatura'])}</td>"
            f"<td><strong>{esc(d['paralelo'])}</strong></td>"
            f"<td>{esc(d.get('docente') or '—')}</td>"
            f"<td>{esc(d['fecha_inicio'].strftime('%d/%m/%Y'))}</td>"
            f"<td>{esc(d['fecha_termino'].strftime('%d/%m/%Y'))}</td></tr>"
            for d in info["detalles"]
        )

        with st.container(border=True):
            st.markdown(
                f"""
                <span class="ucn-solid-card"></span>
                <div style="margin-bottom:10px;">{badge_estado_html('En proceso')}</div>
                <div style="font-size:19px;font-weight:700;color:#1E293B;margin-bottom:4px;">
                    {esc(info['nombre_estudiante'])} · {esc(info['rut_visual'])}
                </div>
                <div style="font-size:13.5px;color:#475569;margin-bottom:14px;">
                    Período {esc(info['periodo'])} · Entrega: {esc(info['fecha_entrega'].strftime('%d/%m/%Y'))} ·
                    {esc(info.get('n_antecedentes', 0))} antecedente(s) · {len(info['detalles'])} detalle(s)
                </div>
                <div class="ucn-table-wrap" style="margin-bottom:0;">
                    <table class="ucn-table">
                        <thead><tr><th>Carrera</th><th>Nivel</th><th>Asignatura</th><th>Paralelo</th><th>Docente</th><th>Desde</th><th>Hasta</th></tr></thead>
                        <tbody>{filas_det}</tbody>
                    </table>
                </div>
                """,
                unsafe_allow_html=True,
            )

        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
        c1, c2, _ = st.columns([2.2, 2.0, 5.8])
        if c1.button("Consultar solicitudes", type="primary", use_container_width=True):
            st.session_state.ultima_solicitud_guardada = None
            st.session_state.pagina = "Consultar solicitudes"
            st.rerun()
        if c2.button("Nueva solicitud", type="secondary", use_container_width=True):
            st.session_state.ultima_solicitud_guardada = None
            st.rerun()
        return

    render_banner(
        "Registrar solicitud",
        "Completa los 3 pasos para ingresar la justificación al sistema.",
    )
    render_eciem_nav_pills(total_sol, en_proc)

    mapa_estudiantes = {normalizar_rut(e["rut"]): e for e in estudiantes}
    if not asignaturas:
        st.markdown('<div class="ucn-strip-err">Faltan asignaturas en la base de datos.</div>', unsafe_allow_html=True)
        return

    mapa_ofertas = {}
    for o in ofertas:
        doc_d = o.get("dim_docente") or {}
        mapa_ofertas[(str(o["periodo"]), int(o["id_asignatura"]), str(o["paralelo"]).strip().upper())] = doc_d.get("nombre_docente", "")

    # PASO 1: DATOS DEL ESTUDIANTE
    with st.container(border=True):
        st.markdown(
            """
            <span class="ucn-solid-card"></span>
            <div class="ucn-step-header">
                <span class="ucn-step-num">1</span>
                <span class="ucn-step-title">Datos del estudiante</span>
                <span class="ucn-step-sub">El RUT se formatea automáticamente al ingresarlo</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        c_rut, c_nom, c_car = st.columns([1.0, 1.4, 1.3], gap="medium")

        with c_rut:
            rut_raw_val = st.text_input(
                "RUT del estudiante *",
                key="reg_rut_input",
                placeholder="Ej.: 12.345.678-5",
                on_change=on_rut_change_callback,
                args=(mapa_estudiantes,),
            )
            rut_formateado = formatear_rut_visual(rut_raw_val)
            rut_valido = validar_rut_chileno(rut_formateado) if rut_raw_val.strip() else False
            if rut_raw_val.strip() and not rut_valido:
                st.markdown('<div class="ucn-strip-err">RUT inválido: revisa el número y el dígito verificador.</div>', unsafe_allow_html=True)

        with c_nom:
            nombre_est_input = st.text_input(
                "Nombre completo del estudiante *",
                key="reg_nombre_est",
                placeholder="Ej.: Camila Rojas Pérez",
            )

        with c_car:
            carrera_sel = st.selectbox("Carrera *", CARRERAS_OFICIALES, key="reg_carrera_sel")

        email_est_input = st.text_input(
            "Correo del estudiante *",
            key="reg_email_est",
            placeholder="Ej.: camila.rojas@alumnos.ucn.cl",
            help="Obligatorio. Se usa para avisarle cuando Jefatura resuelve o pide antecedentes.",
        )

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

    # PASO 2: ASIGNATURAS Y FECHAS DE INASISTENCIA
    with st.container(border=True):
        st.markdown(
            """
            <span class="ucn-solid-card"></span>
            <div class="ucn-step-header">
                <span class="ucn-step-num">2</span>
                <span class="ucn-step-title">Asignaturas y fechas de inasistencia</span>
                <span class="ucn-step-sub">Nivel (1° a 6°) → Asignatura · Paralelo y Docente del período</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        s0, s1, s2, s3 = st.columns([0.80, 1.0, 1.55, 0.65], gap="small")
        with s0:
            periodo_sel = st.selectbox("Período", periodos_opc, index=0, key="reg_periodo_sel")
        with s1:
            nivel_label = st.selectbox("Nivel", list(NIVELES_MAPA.keys()), key="reg_nivel_sel")
            nivel_num = NIVELES_MAPA[nivel_label]

        asig_filtradas = [
            a for a in asignaturas
            if a.get("carrera") == carrera_sel and int(a.get("semestre", 1)) == nivel_num
        ] or [a for a in asignaturas if a.get("carrera") == carrera_sel] or asignaturas

        mapa_asig = {a["nombre_asignatura"]: a for a in asig_filtradas}
        with s2:
            asig_label = st.selectbox("Asignatura del nivel", list(mapa_asig.keys()))

        with s3:
            paralelo_input = st.text_input("Paralelo", placeholder="Ej.: A, B, 1")

        asig_actual_obj = mapa_asig[asig_label]
        par_preview = paralelo_input.strip().upper()
        doc_detectado = mapa_ofertas.get((periodo_sel, int(asig_actual_obj["id_asignatura"]), par_preview), "")

        d1, d2, d3, d4 = st.columns([1.0, 1.0, 1.25, 1.05], gap="small", vertical_alignment="bottom")
        with d1:
            f_inicio = st.date_input("Fecha de inicio", value=date.today(), format="DD/MM/YYYY")
        with d2:
            f_termino = st.date_input("Fecha de término", value=date.today(), format="DD/MM/YYYY")
        with d3:
            docente_input = st.text_input(
                "Docente del paralelo",
                value=doc_detectado,
                placeholder="Ej.: Carlos Silva (opcional)",
                help="Si el paralelo ya fue cargado en este período se completa solo. Si el docente no existe, "
                     "se crea su cuenta automáticamente y luego completas sus datos en «Docentes».",
            )
            if docente_input.strip() and not existe_docente(docente_input, docentes):
                st.caption("🆕 Docente nuevo: se creará su cuenta pendiente de datos.")
        with d4:
            agregar_clic = st.button("+ Agregar asignatura", type="secondary", use_container_width=True)

        if f_termino < f_inicio:
            st.markdown(
                '<div class="ucn-strip-err">La fecha de término no puede ser anterior a la fecha de inicio.</div>',
                unsafe_allow_html=True,
            )

        if agregar_clic:
            par_limpio = paralelo_input.strip().upper()
            if f_termino < f_inicio:
                st.markdown('<div class="ucn-strip-err">Corrige las fechas antes de agregar el detalle.</div>', unsafe_allow_html=True)
            elif not par_limpio:
                st.markdown('<div class="ucn-strip-err">Escribe el paralelo antes de agregar (Ej.: A, B, 1).</div>', unsafe_allow_html=True)
            elif error_periodo(periodo_sel, f_inicio, f_termino):
                st.markdown(f'<div class="ucn-strip-err">{esc(error_periodo(periodo_sel, f_inicio, f_termino))}</div>', unsafe_allow_html=True)
            else:
                cruce_local = any(
                    d["id_asignatura"] == asig_actual_obj["id_asignatura"] and d["paralelo"] == par_limpio
                    for d in st.session_state.detalles_pendientes
                )
                msg_bd = (
                    verificar_duplicado_o_cruce(
                        df_all, normalizar_rut(rut_formateado), asig_actual_obj["id_asignatura"], par_limpio, f_inicio, f_termino
                    )
                    if rut_valido
                    else None
                )
                if cruce_local:
                    st.markdown(
                        '<div class="ucn-strip-warn">Esa asignatura y paralelo ya está en la lista. Una solicitud admite cada '
                        'asignatura/paralelo una sola vez: si son días distintos, amplía el rango de fechas o regístralo en otra solicitud.</div>',
                        unsafe_allow_html=True,
                    )
                elif msg_bd:
                    st.markdown(f'<div class="ucn-strip-err">Registro bloqueado: {esc(msg_bd)}</div>', unsafe_allow_html=True)
                else:
                    st.session_state.detalles_pendientes.append(
                        {
                            "id_asignatura": asig_actual_obj["id_asignatura"],
                            "carrera": carrera_sel,
                            "nivel": nivel_num,
                            "codigo_asignatura": asig_actual_obj["codigo_asignatura"],
                            "nombre_asignatura": asig_actual_obj["nombre_asignatura"],
                            "paralelo": par_limpio,
                            "docente": docente_input.strip(),
                            "fecha_inicio": f_inicio,
                            "fecha_termino": f_termino,
                        }
                    )
                    st.rerun()

        if st.session_state.detalles_pendientes:
            filas_p = "".join(
                f"<tr><td><strong>{i+1}</strong></td>"
                f"<td>{esc(d['carrera'])}</td>"
                f"<td>Nivel {esc(d['nivel'])}</td>"
                f"<td>{esc(d['nombre_asignatura'])}</td>"
                f"<td><strong>{esc(d['paralelo'])}</strong></td>"
                f"<td>{esc(d.get('docente') or '—')}</td>"
                f"<td>{esc(d['fecha_inicio'].strftime('%d/%m/%Y'))}</td>"
                f"<td>{esc(d['fecha_termino'].strftime('%d/%m/%Y'))}</td></tr>"
                for i, d in enumerate(st.session_state.detalles_pendientes)
            )
            st.markdown(
                f"""
                <div class="ucn-table-wrap" style="margin-top:12px;">
                    <table class="ucn-table">
                        <thead><tr><th>#</th><th>Carrera</th><th>Nivel</th><th>Asignatura</th><th>Paralelo</th><th>Docente</th><th>Desde</th><th>Hasta</th></tr></thead>
                        <tbody>{filas_p}</tbody>
                    </table>
                </div>
                """,
                unsafe_allow_html=True,
            )
            if st.button("Limpiar lista de asignaturas", type="secondary"):
                st.session_state.detalles_pendientes = []
                st.rerun()

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

    # PASO 3: RECEPCIÓN Y RESPALDO DOCUMENTAL
    with st.container(border=True):
        st.markdown(
            """
            <span class="ucn-solid-card"></span>
            <div class="ucn-step-header">
                <span class="ucn-step-num">3</span>
                <span class="ucn-step-title">Recepción y respaldo documental</span>
                <span class="ucn-step-sub">0, 1 o más antecedentes · se pueden añadir después</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        m1, m2, m3 = st.columns([1.0, 1.0, 1.5], gap="medium")
        with m1:
            fecha_entrega = st.date_input("Fecha de entrega", value=date.today(), format="DD/MM/YYYY")
        with m2:
            fecha_recepcion = st.date_input("Fecha de recepción", value=date.today(), format="DD/MM/YYYY")
        with m3:
            tipo_doc = st.text_input("Tipo de documento", placeholder="Ej.: Certificado médico")

        archivos_respaldo = st.file_uploader(
            f"Antecedentes recibidos (PDF o imagen, hasta {MAX_RESPALDO_MB} MB c/u · opcional)",
            type=["pdf", "png", "jpg", "jpeg"],
            accept_multiple_files=True,
            key=f"reg_archivos_{st.session_state.reg_uploader_n}",
        ) or []
        if archivos_respaldo:
            st.markdown(
                f'<div class="ucn-strip-ok">✓ {len(archivos_respaldo)} antecedente(s) adjuntado(s): '
                f'{esc(", ".join(a.name for a in archivos_respaldo))}.</div>',
                unsafe_allow_html=True,
            )
        else:
            st.caption("Puedes guardar la solicitud sin antecedentes y añadirlos luego desde «Consultar solicitudes».")

    st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
    bt1, bt2, _ = st.columns([2.2, 1.6, 6.2], gap="small")
    guardar_clic = bt1.button("Guardar solicitud", type="primary", use_container_width=True)
    cancelar_clic = bt2.button("Cancelar", type="secondary", use_container_width=True)

    if cancelar_clic:
        st.session_state.detalles_pendientes = []
        st.session_state.limpiar_form_registro = True
        st.session_state.pagina = "Inicio"
        st.rerun()

    if guardar_clic:
        detalles_a_guardar = list(st.session_state.detalles_pendientes)
        par_limpio = paralelo_input.strip().upper()
        if not detalles_a_guardar and f_termino >= f_inicio and par_limpio:
            detalles_a_guardar.append(
                {
                    "id_asignatura": asig_actual_obj["id_asignatura"],
                    "carrera": carrera_sel,
                    "nivel": nivel_num,
                    "codigo_asignatura": asig_actual_obj["codigo_asignatura"],
                    "nombre_asignatura": asig_actual_obj["nombre_asignatura"],
                    "paralelo": par_limpio,
                    "docente": docente_input.strip(),
                    "fecha_inicio": f_inicio,
                    "fecha_termino": f_termino,
                }
            )

        errores = []
        if st.session_state.detalles_pendientes and par_limpio:
            en_lista = any(
                d["id_asignatura"] == asig_actual_obj["id_asignatura"] and d["paralelo"] == par_limpio
                and d["fecha_inicio"] == f_inicio and d["fecha_termino"] == f_termino
                for d in st.session_state.detalles_pendientes
            )
            if not en_lista:
                errores.append("Hay una asignatura escrita en el formulario que no agregaste a la lista. "
                               "Pulsa «+ Agregar asignatura» o borra el paralelo antes de guardar.")
        if not rut_raw_val.strip() or not validar_rut_chileno(rut_formateado):
            errores.append("Ingresa un RUT válido (revisa el número y el dígito verificador).")
        if fecha_entrega > date.today():
            errores.append("La fecha de entrega no puede ser futura.")
        if any(fecha_entrega < d["fecha_inicio"] for d in detalles_a_guardar):
            errores.append("La fecha de entrega no puede ser anterior al inicio de la inasistencia.")
        if fecha_recepcion > date.today():
            errores.append("La fecha de recepción no puede ser futura.")
        if fecha_recepcion < fecha_entrega:
            errores.append("La fecha de recepción no puede ser anterior a la fecha de entrega.")
        if not nombre_est_input.strip():
            errores.append("Ingresa el nombre completo del estudiante.")
        if f_termino < f_inicio and not st.session_state.detalles_pendientes:
            errores.append("La fecha de término no puede ser anterior al inicio.")
        if not detalles_a_guardar:
            errores.append("Completa la asignatura e ingresa el paralelo (Ej.: A, B, 1).")
        email_est_limpio = email_est_input.strip().lower()
        if not email_est_limpio:
            errores.append("Ingresa el correo del estudiante (es obligatorio).")
        elif not validar_email(email_est_limpio):
            errores.append("El correo del estudiante no es válido.")
        if archivos_respaldo:
            if not tipo_doc.strip():
                errores.append("Indica el tipo de documento de los antecedentes adjuntos.")
            errores.extend(validar_archivos_respaldo(archivos_respaldo))
            if not tabla_respaldos_disponible():
                errores.append(AVISO_TABLA_RESPALDOS)

        for det in detalles_a_guardar:
            e_per = error_periodo(periodo_sel, det["fecha_inicio"], det["fecha_termino"])
            if e_per:
                errores.append(f"{det['nombre_asignatura']}: {e_per}")
        if not errores:
            rut_bd = normalizar_rut(rut_formateado)
            for det in detalles_a_guardar:
                msg_dup = verificar_duplicado_o_cruce(
                    df_all,
                    rut_bd,
                    det["id_asignatura"],
                    det["paralelo"],
                    det["fecha_inicio"],
                    det["fecha_termino"],
                )
                if msg_dup:
                    errores.append(msg_dup)

        if errores:
            for e_msg in errores:
                st.markdown(f'<div class="ucn-strip-err">{esc(e_msg)}</div>', unsafe_allow_html=True)
            return

        rut_bd = normalizar_rut(rut_formateado)
        est_previo = mapa_estudiantes.get(rut_bd)
        try:
            datos_est = {
                "rut": rut_bd,
                "nombre_estudiante": nombre_est_input.strip(),
                "nombre_carrera": carrera_sel,
                "anio_ingreso": est_previo["anio_ingreso"] if est_previo else date.today().year,
                "estado_matricula": est_previo["estado_matricula"] if est_previo else "Alumno Regular",
            }
            datos_est["email"] = email_est_limpio
            supabase.table("dim_estudiante").upsert(datos_est, on_conflict="rut").execute()
            id_fecha_ingreso = asegurar_fecha_en_dim_tiempo(fecha_entrega)
        except Exception as exc:
            st.markdown(f'<div class="ucn-strip-err">No se pudo guardar al estudiante: {esc(mensaje_error_bd(exc))}</div>',
                        unsafe_allow_html=True)
            return
        num_solicitud = obtener_siguiente_numero_solicitud()
        id_funcionario = st.session_state.usuario["id_funcionario"]
        nombres_archivos = ", ".join(a.name for a in archivos_respaldo)[:250]

        registros = []
        n_docentes_antes = len(docentes)
        for det in detalles_a_guardar:
            if det.get("docente"):
                asegurar_docente_y_oferta(
                    det["docente"], periodo_sel, det["id_asignatura"], det["paralelo"], docentes
                )
            registros.append(
                {
                    "numero_solicitud": num_solicitud,
                    "id_fecha_ingreso": id_fecha_ingreso,
                    "id_fecha_resolucion": None,
                    "fecha_inicio_ausencia": det["fecha_inicio"].isoformat(),
                    "fecha_termino_ausencia": det["fecha_termino"].isoformat(),
                    "rut_estudiante": rut_bd,
                    "id_asignatura": det["id_asignatura"],
                    "paralelo": det["paralelo"],
                    "estado": "En proceso",
                    "periodo": periodo_sel,
                    "id_funcionario": id_funcionario,
                    "dias_tramitacion": None,
                    "cantidad_documentos_adjuntos": len(archivos_respaldo),
                    "tipo_documento": tipo_doc.strip(),
                    "nombre_archivo": nombres_archivos,
                    "observacion_revision": f"Solicitud recibida ({fecha_recepcion.strftime('%d/%m/%Y')}).",
                }
            )

        with cargando():
            try:
                supabase.table("hechos_justificacion").insert(registros).execute()
            except Exception as exc:
                st.markdown(
                    f'<div class="ucn-strip-err">No se pudo guardar la solicitud: {esc(mensaje_error_bd(exc))}</div>',
                    unsafe_allow_html=True,
                )
                return

        guardados, errores_resp = guardar_respaldos(num_solicitud, archivos_respaldo, tipo_doc, id_funcionario)
        if len(guardados) != len(archivos_respaldo):
            actualizar_conteo_respaldos(num_solicitud, len(guardados))

        lineas_mail = [
            f"Se registró manualmente la solicitud #{num_solicitud}.",
            f"Estudiante: {nombre_est_input.strip()}",
            f"Carrera: {carrera_sel}",
            f"Período: {periodo_sel}",
            f"Fecha de entrega: {fecha_entrega.strftime('%d/%m/%Y')}",
            f"Tipo de documento: {tipo_doc.strip() or '—'}",
            f"Antecedentes adjuntos: {len(guardados)}",
        ] + [
            f"• {d['nombre_asignatura']} (Par. {d['paralelo']}) · {d['fecha_inicio'].strftime('%d/%m/%Y')} al {d['fecha_termino'].strftime('%d/%m/%Y')}"
            for d in detalles_a_guardar
        ] + [f"Registrada por: {st.session_state.usuario.get('nombre_funcionario', '')}"]
        ok_mail, msg_mail = enviar_aviso_correo(
            f"Nueva solicitud de inasistencia #{num_solicitud} · {carrera_sel}", lineas_mail, [carrera_sel]
        )
        st.session_state.aviso_correo = {"ok": ok_mail, "mensaje": msg_mail}

        st.session_state.detalles_pendientes = []
        st.session_state.limpiar_form_registro = True
        st.session_state.reg_uploader_n += 1
        st.session_state.ultima_solicitud_guardada = {
            "numero_solicitud": num_solicitud,
            "rut_visual": rut_formateado,
            "nombre_estudiante": nombre_est_input.strip(),
            "periodo": periodo_sel,
            "fecha_entrega": fecha_entrega,
            "n_antecedentes": len(guardados),
            "docentes_nuevos": [d["nombre_docente"] for d in docentes[n_docentes_antes:]],
            "errores_respaldo": errores_resp,
            "detalles": detalles_a_guardar,
        }
        st.rerun()

# ==============================================================================
# EDICIÓN DE SOLICITUD Y ANTECEDENTES (SECRETARÍA) · VENTANA FLOTANTE
# ==============================================================================
def _rerun_editor(en_dialogo: bool):
    """Dentro de la ventana flotante solo refresca la ventana (no la cierra)."""
    if en_dialogo:
        try:
            st.rerun(scope="fragment")
        except TypeError:  # Streamlit antiguo sin scope
            st.rerun()
    st.rerun()

def render_editor_solicitud(numero: int, df: pd.DataFrame, respaldos_map: dict, en_dialogo: bool = False):
    filas = df[df["numero_solicitud"] == numero].sort_values("id_hecho")
    if filas.empty:
        return
    primera = filas.iloc[0]
    lista_resp = respaldos_map.get(int(numero), [])
    usuario = st.session_state.usuario

    with st.container(border=True):
        st.markdown(
            f"""
            <span class="ucn-solid-card"></span>
            <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:6px;">
                <div style="font-size:19px;font-weight:700;color:#003A70;">Solicitud #{esc(numero)}</div>
                <div>{badge_estado_html(primera['estado'])}</div>
            </div>
            <div style="font-size:13px;color:#475569;margin-bottom:10px;">
                {esc(primera['rut_estudiante'])} · Período {esc(primera['periodo'])}
            </div>
            """,
            unsafe_allow_html=True,
        )

        msg = st.session_state.pop(f"msg_edit_{numero}", None)
        if msg:
            clase = "ucn-strip-ok" if msg.get("ok") else "ucn-strip-warn"
            st.markdown(f'<div class="{clase}">{esc(msg["texto"])}</div>', unsafe_allow_html=True)
        if primera["estado"] != "En proceso":
            st.markdown(
                '<div class="ucn-strip-info">Esta solicitud ya fue resuelta por Jefatura. '
                'Puedes corregir datos y antecedentes, pero su estado no cambia.</div>',
                unsafe_allow_html=True,
            )

        # ---- DATOS DE LA SOLICITUD ----
        with st.form(f"form_edit_sol_{numero}", border=False):
            st.markdown("**Datos del estudiante y la solicitud**")
            e1, e2, e3 = st.columns([1.4, 1.4, 1.2], gap="small")
            nombre = e1.text_input("Nombre del estudiante", value=primera["nombre_estudiante"], key=f"ed_nom_{numero}")
            correo = e2.text_input(
                "Correo del estudiante *",
                value=primera["email_estudiante"] or "",
                placeholder="Ej.: camila.rojas@alumnos.ucn.cl",
                key=f"ed_mail_{numero}",
            )
            carreras = list(CARRERAS_OFICIALES)
            if primera["nombre_carrera"] and primera["nombre_carrera"] not in carreras:
                carreras.append(primera["nombre_carrera"])
            carrera = e3.selectbox(
                "Carrera",
                carreras,
                index=carreras.index(primera["nombre_carrera"]) if primera["nombre_carrera"] in carreras else 0,
                key=f"ed_car_{numero}",
            )
            t1, t2 = st.columns(2, gap="small")
            tipo = t1.text_input("Tipo de documento", value=primera["tipo_documento"], key=f"ed_tipo_{numero}")
            f_ent = t2.date_input(
                "Fecha de entrega",
                value=primera["fecha_ingreso"] or date.today(),
                format="DD/MM/YYYY",
                key=f"ed_fent_{numero}",
            )

            st.markdown("**Asignaturas y fechas de inasistencia**")
            cambios = []
            for _, r in filas.iterrows():
                id_h = int(r["id_hecho"])
                c1, c2, c3, c4 = st.columns([2.2, 0.7, 1.0, 1.0], gap="small", vertical_alignment="bottom")
                c1.markdown(f"Nivel {esc(r['semestre'])} · {esc(r['nombre_asignatura'])}")
                par = c2.text_input("Paralelo", value=r["paralelo"], key=f"ed_par_{id_h}")
                fi = c3.date_input("Desde", value=r["fecha_inicio_ausencia"], format="DD/MM/YYYY", key=f"ed_fi_{id_h}")
                ft = c4.date_input("Hasta", value=r["fecha_termino_ausencia"], format="DD/MM/YYYY", key=f"ed_ft_{id_h}")
                cambios.append((r, par, fi, ft))

            guardar = st.form_submit_button("Guardar cambios", type="primary")

        if guardar:
            errores = []
            correo_l = correo.strip().lower()
            if not nombre.strip():
                errores.append("Ingresa el nombre del estudiante.")
            if not correo_l:
                errores.append("Ingresa el correo del estudiante (es obligatorio).")
            elif not validar_email(correo_l):
                errores.append("El correo del estudiante no es válido.")
            if f_ent > date.today():
                errores.append("La fecha de entrega no puede ser futura.")
            if any(f_ent < fi for _, _, fi, _ in cambios):
                errores.append("La fecha de entrega no puede ser anterior al inicio de la inasistencia.")
            df_otros = df[df["numero_solicitud"] != numero]
            vistos = {}
            for r, par, fi, ft in cambios:
                clave_cp = (int(r["id_asignatura"]), par.strip().upper())
                if par.strip() and clave_cp in vistos:
                    errores.append(f"{r['nombre_asignatura']} quedaría repetida con el paralelo {clave_cp[1]} en esta solicitud. "
                                   "Usa paralelos distintos o une los rangos de fechas.")
                vistos[clave_cp] = True
            for r, par, fi, ft in cambios:
                p = par.strip().upper()
                if not p:
                    errores.append(f"Falta el paralelo en {r['nombre_asignatura']}.")
                elif ft < fi:
                    errores.append(f"{r['nombre_asignatura']}: la fecha de término es anterior al inicio.")
                elif error_periodo(primera["periodo"], fi, ft):
                    errores.append(f"{r['nombre_asignatura']}: {error_periodo(primera['periodo'], fi, ft)}")
                else:
                    m = verificar_duplicado_o_cruce(df_otros, primera["rut_bd"], r["id_asignatura"], p, fi, ft)
                    if m:
                        errores.append(m)
            if errores:
                for e_msg in errores:
                    st.markdown(f'<div class="ucn-strip-err">{esc(e_msg)}</div>', unsafe_allow_html=True)
            else:
                ok = True
                try:
                    supabase.table("dim_estudiante").update(
                        {"nombre_estudiante": nombre.strip(), "nombre_carrera": carrera, "email": correo_l}
                    ).eq("rut", primera["rut_bd"]).execute()
                    id_f = asegurar_fecha_en_dim_tiempo(f_ent)
                    for r, par, fi, ft in cambios:
                        supabase.table("hechos_justificacion").update(
                            {
                                "paralelo": par.strip().upper(),
                                "fecha_inicio_ausencia": fi.isoformat(),
                                "fecha_termino_ausencia": ft.isoformat(),
                                "tipo_documento": tipo.strip(),
                                "id_fecha_ingreso": id_f,
                            }
                        ).eq("id_hecho", int(r["id_hecho"])).execute()
                except Exception as exc:
                    ok = False
                    st.markdown(
                        f'<div class="ucn-strip-err">No se pudieron guardar los cambios: {esc(mensaje_error_bd(exc))}</div>',
                        unsafe_allow_html=True,
                    )
                if ok:
                    st.session_state[f"msg_edit_{numero}"] = {"ok": True, "texto": f"✓ Solicitud #{numero} actualizada."}
                    _rerun_editor(en_dialogo)

        # ---- ANTECEDENTES ----
        st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
        st.markdown(f"**Antecedentes ({len(lista_resp)})**")
        if not st.session_state.get("tabla_respaldos_ok", True):
            st.warning(AVISO_TABLA_RESPALDOS)
        if not lista_resp:
            st.caption("Esta solicitud no tiene antecedentes adjuntos.")

        clave_pend = f"quitar_pend_{numero}"
        for i, r in enumerate(lista_resp):
            detalle = " · ".join(
                x for x in [r.get("nombre_archivo") or "archivo", r.get("tipo_documento") or "", fecha_subida_txt(r.get("fecha_subida"))] if x
            )
            c1, c2 = st.columns([5.0, 1.4], gap="small", vertical_alignment="top")
            with c1:
                render_respaldo(r["ruta_archivo"], detalle)
            with c2:
                if st.session_state.get(clave_pend) == r["ruta_archivo"]:
                    if st.button("Confirmar", type="primary", use_container_width=True, key=f"q_conf_{numero}_{i}"):
                        err = eliminar_respaldo(numero, r)
                        st.session_state.pop(clave_pend, None)
                        if err:
                            st.session_state[f"msg_edit_{numero}"] = {"ok": False, "texto": err}
                        else:
                            actualizar_conteo_respaldos(numero, len(lista_resp) - 1)
                            st.session_state[f"msg_edit_{numero}"] = {
                                "ok": True, "texto": f"✓ Se quitó «{r.get('nombre_archivo')}» de la solicitud #{numero}."
                            }
                        _rerun_editor(en_dialogo)
                    if st.button("No quitar", type="secondary", use_container_width=True, key=f"q_no_{numero}_{i}"):
                        st.session_state.pop(clave_pend, None)
                        _rerun_editor(en_dialogo)
                elif st.button("Quitar", type="secondary", use_container_width=True, key=f"q_{numero}_{i}"):
                    st.session_state[clave_pend] = r["ruta_archivo"]
                    _rerun_editor(en_dialogo)

        st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
        st.markdown("**Adjuntar documentos extra**")
        st.caption("Al subirlos se avisa por correo a la Jefatura de Carrera del estudiante.")
        n_up = st.session_state.get(f"up_n_{numero}", 0)
        nuevos = st.file_uploader(
            f"Archivos (PDF o imagen, hasta {MAX_RESPALDO_MB} MB c/u)",
            type=["pdf", "png", "jpg", "jpeg"],
            accept_multiple_files=True,
            key=f"up_{numero}_{n_up}",
        ) or []
        tipo_nuevo = st.text_input(
            "Tipo de documento de los nuevos archivos",
            placeholder="Ej.: Certificado médico complementario",
            key=f"up_tipo_{numero}",
        )
        if st.button("Adjuntar y avisar a Jefatura", type="primary", key=f"up_btn_{numero}", disabled=not nuevos):
            errores = validar_archivos_respaldo(nuevos)
            if not tipo_nuevo.strip():
                errores.append("Indica el tipo de documento de los nuevos archivos.")
            if not tabla_respaldos_disponible():
                errores.append(AVISO_TABLA_RESPALDOS)
            if errores:
                for e_msg in errores:
                    st.markdown(f'<div class="ucn-strip-err">{esc(e_msg)}</div>', unsafe_allow_html=True)
            else:
                guardados, errores_sub = guardar_respaldos(numero, nuevos, tipo_nuevo, usuario["id_funcionario"])
                actualizar_conteo_respaldos(numero, len(lista_resp) + len(guardados))
                texto = f"✓ Se añadieron {len(guardados)} antecedente(s) a la solicitud #{numero}."
                if errores_sub:
                    texto += " No se pudieron guardar: " + " ".join(errores_sub)
                if guardados:
                    lineas_mail = [
                        f"Secretaría adjuntó {len(guardados)} documento(s) extra a la solicitud #{numero}.",
                        f"Estudiante: {primera['nombre_estudiante']}",
                        f"Carrera: {primera['nombre_carrera']}",
                        f"Período: {primera['periodo']}",
                        f"Estado actual: {primera['estado']}",
                    ] + [f"• {g['nombre_archivo']} ({g['tipo_documento']})" for g in guardados] + [
                        f"Añadidos por: {usuario.get('nombre_funcionario', '')}"
                    ]
                    _, msg_mail = enviar_aviso_correo(
                        f"Documentos extra · Solicitud #{numero} · {primera['nombre_carrera']}",
                        lineas_mail,
                        [primera["nombre_carrera"]],
                    )
                    texto += f" {msg_mail}"
                st.session_state[f"msg_edit_{numero}"] = {"ok": not errores_sub, "texto": texto}
                st.session_state[f"up_n_{numero}"] = n_up + 1  # limpia el selector de archivos
                _rerun_editor(en_dialogo)

def _contenido_dialogo_editar(numero: int):
    df_d = cargar_hechos_detallados()          # datos frescos en cada refresco de la ventana
    mapa_d = cargar_respaldos_por_solicitud(df_d)
    render_editor_solicitud(int(numero), df_d, mapa_d, en_dialogo=True)
    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    if st.button("Cerrar y actualizar la tabla", type="secondary", use_container_width=True, key=f"dlg_cerrar_{numero}"):
        st.rerun()  # rerun completo: cierra la ventana y refresca la tabla


_decorador_dialogo = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)
if _decorador_dialogo:
    try:
        dialogo_editar_solicitud = _decorador_dialogo("Editar solicitud", width="large")(_contenido_dialogo_editar)
    except TypeError:
        dialogo_editar_solicitud = _decorador_dialogo("Editar solicitud")(_contenido_dialogo_editar)
else:
    dialogo_editar_solicitud = None  # Streamlit muy antiguo: el editor se muestra bajo la tabla


def _celda_grid(col, etiqueta: str, contenido_html: str, marcador: str = ""):
    col.markdown(
        f'<div class="ucn-grid-cell">{marcador}<span class="ucn-grid-lbl">{esc(etiqueta)}</span>{contenido_html}</div>',
        unsafe_allow_html=True,
    )

# ==============================================================================
# PANTALLA 04: CONSULTAR SOLICITUDES / CONSULTAR Y REVISAR
# ==============================================================================
def render_consultar_revisar():
    es_jefatura = st.session_state.usuario["rol"] == "Jefatura de Carrera"

    df = filtrar_por_carrera_usuario(cargar_hechos_detallados(), st.session_state.usuario)
    respaldos_map = cargar_respaldos_por_solicitud(df)
    total_sol = df["numero_solicitud"].nunique() if not df.empty else 0
    en_proc = df[df["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df.empty else 0

    render_topbar("Inicio")
    render_banner(
        "Consultar y revisar" if es_jefatura else "Consultar solicitudes",
        "Revisa los antecedentes y registra una resolución."
        if es_jefatura
        else "Filtra por estudiante o estado de la solicitud.",
    )
    render_eciem_nav_pills(total_sol, en_proc)

    lista_estados = ["Todos"] + ESTADOS_OFICIALES

    if not es_jefatura:
        f1, f2, f3 = st.columns([2.4, 2.0, 1.1], vertical_alignment="bottom")
        with f1:
            rut_q = st.text_input(
                "RUT o nombre del estudiante",
                value=st.session_state.filtro_consulta_rut,
                placeholder="Ej.: 12.345.678-5",
            )
        with f2:
            idx_e = lista_estados.index(st.session_state.filtro_consulta_estado) if st.session_state.filtro_consulta_estado in lista_estados else 0
            est_q = st.selectbox("Estado actual", lista_estados, index=idx_e)
        with f3:
            if st.button("Buscar", type="primary", use_container_width=True):
                st.session_state.filtro_consulta_rut = rut_q
                st.session_state.filtro_consulta_estado = est_q
                st.rerun()

        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

        df_fil = df.copy()
        if not df_fil.empty:
            if rut_q.strip():
                df_fil = filtrar_por_texto(df_fil, rut_q)
            if est_q != "Todos":
                df_fil = df_fil[df_fil["estado"] == est_q]

        if df_fil.empty:
            with st.container(border=True):
                st.markdown(
                    """
                    <span class="ucn-solid-card"></span>
                    <div style="font-size:17px;font-weight:700;color:#1E293B;margin-bottom:4px;">Sin resultados</div>
                    <div style="font-size:13.5px;color:#475569;margin-bottom:12px;">
                        No se encontraron solicitudes con los filtros aplicados.
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                if st.button("Limpiar filtros", type="secondary"):
                    st.session_state.filtro_consulta_rut = ""
                    st.session_state.filtro_consulta_estado = "Todos"
                    st.rerun()
            return

        urls_tabla = urls_respaldos(
            [x["ruta_archivo"] for n in df_fil["numero_solicitud"].unique() for x in respaldos_map.get(int(n), [])]
        )
        anchos = [0.7, 1.55, 0.6, 0.8, 1.7, 1.05, 0.95, 1.75, 1.05]
        titulos = ["Solicitud", "Estudiante", "Período", "Entrega", "Asignatura", "Inasistencia",
                   "Estado", "Antecedentes", "Acción"]
        abrir = None
        with st.container(border=True):
            cab = st.columns(anchos, gap="small", vertical_alignment="center")
            for j, (c, t) in enumerate(zip(cab, titulos)):
                marca = '<span class="ucn-grid-head"></span>' if j == 0 else ""
                c.markdown(f'{marca}<span class="ucn-grid-head-txt">{esc(t)}</span>', unsafe_allow_html=True)

            for _, r in df_fil.iterrows():
                num = int(r["numero_solicitud"])
                f_ent = r["fecha_ingreso"].strftime("%d/%m/%Y") if r["fecha_ingreso"] else ""
                rango = formatear_rango_inasistencia(r["fecha_inicio_ausencia"], r["fecha_termino_ausencia"])
                cols = st.columns(anchos, gap="small", vertical_alignment="center")
                _celda_grid(cols[0], "Solicitud", f"<span class='ucn-sol-id'>#{esc(num)}</span>",
                            marcador='<span class="ucn-grid-row"></span>')
                _celda_grid(cols[1], "Estudiante",
                            f"<strong>{esc(r['nombre_estudiante'])}</strong><br>"
                            f"<span style='font-size:12px;color:#64748B;'>{esc(r['rut_estudiante'])}</span>")
                _celda_grid(cols[2], "Período", esc(r["periodo"]))
                _celda_grid(cols[3], "Entrega", esc(f_ent))
                _celda_grid(cols[4], "Asignatura",
                            f"Nivel {esc(r['semestre'])} · {esc(r['nombre_asignatura'])} · "
                            f"<strong>Par. {esc(r['paralelo'])}</strong>")
                _celda_grid(cols[5], "Inasistencia", esc(rango))
                _celda_grid(cols[6], "Estado", badge_estado_html(r["estado"]))
                _celda_grid(cols[7], "Antecedentes",
                            celda_respaldos_html(respaldos_map.get(num, []), urls_tabla, max_items=None))
                if cols[8].button("✏️ Editar", key=f"editar_fila_{int(r['id_hecho'])}",
                                  type="secondary", use_container_width=True):
                    abrir = num

        if abrir is not None:
            if dialogo_editar_solicitud:
                dialogo_editar_solicitud(abrir)
            else:
                st.session_state["sol_editar_inline"] = abrir

        if not dialogo_editar_solicitud and st.session_state.get("sol_editar_inline"):
            st.markdown('<div class="ucn-section-title">Editar solicitud y antecedentes</div>', unsafe_allow_html=True)
            render_editor_solicitud(int(st.session_state["sol_editar_inline"]), df, respaldos_map)
            if st.button("Cerrar edición", type="secondary", key="cerrar_editor_inline"):
                st.session_state["sol_editar_inline"] = None
                st.rerun()
        return

    # ---- VERSIÓN JEFATURA ----
    render_aviso_correo_estudiante()
    col_izq, col_der = st.columns([5.3, 4.7], gap="large")

    with col_izq:
        f1, f2 = st.columns(2, gap="small")
        with f1:
            rut_q = st.text_input(
                "RUT o estudiante",
                value=st.session_state.filtro_consulta_rut,
                placeholder="Ej.: 12.345.678-5",
            )
        with f2:
            idx_e = lista_estados.index(st.session_state.filtro_revision_estado) if st.session_state.filtro_revision_estado in lista_estados else 0
            est_q = st.selectbox("Estado actual", lista_estados, index=idx_e)

        if st.button("Buscar", type="primary", use_container_width=True):
            st.session_state.filtro_consulta_rut = rut_q
            st.session_state.filtro_revision_estado = est_q
            st.rerun()

        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

        df_fil = df.copy()
        if not df_fil.empty:
            if rut_q.strip():
                df_fil = filtrar_por_texto(df_fil, rut_q)
            if est_q != "Todos":
                df_fil = df_fil[df_fil["estado"] == est_q]

        if df_fil.empty:
            with st.container(border=True):
                st.markdown(
                    '<span class="ucn-solid-card"></span>'
                    '<div style="font-size:16px;font-weight:700;color:#1E293B;">Sin resultados</div>'
                    '<div style="font-size:13px;color:#475569;margin:4px 0 10px 0;">No se encontraron coincidencias.</div>',
                    unsafe_allow_html=True,
                )
                if st.button("Limpiar filtros", type="secondary"):
                    st.session_state.filtro_consulta_rut = ""
                    st.session_state.filtro_revision_estado = "Todos"
                    st.rerun()
            return

        resumen_sol = (
            df_fil.groupby("numero_solicitud", as_index=False)
            .agg(
                Estudiante=("nombre_estudiante", "first"),
                Entrega=("fecha_ingreso", "first"),
                Estado=("estado", "first"),
            )
            .sort_values("numero_solicitud", ascending=False)
        )

        opciones_sol = resumen_sol["numero_solicitud"].tolist()
        sol_sel = st.selectbox(
            "Solicitud a revisar",
            opciones_sol,
            format_func=lambda s: f"Solicitud #{s} — {resumen_sol[resumen_sol['numero_solicitud'] == s]['Estudiante'].iloc[0]}",
        )

        filas_html = []
        for _, r in resumen_sol.iterrows():
            f_ent = r["Entrega"].strftime("%d/%m/%Y") if r["Entrega"] else ""
            row_cls = ' class="ucn-row-selected"' if r["numero_solicitud"] == sol_sel else ""
            n_ant = len(respaldos_map.get(int(r["numero_solicitud"]), []))
            filas_html.append(
                f"<tr{row_cls}>"
                f"<td><span class='ucn-sol-id'>#{esc(r['numero_solicitud'])}</span></td>"
                f"<td><strong>{esc(r['Estudiante'])}</strong></td>"
                f"<td>📅 {esc(f_ent)}</td>"
                f"<td>📎 {n_ant}</td>"
                f"<td>{badge_estado_html(r['Estado'])}</td>"
                f"</tr>"
            )

        st.markdown(
            f"""
            <div class="ucn-table-wrap">
                <table class="ucn-table">
                    <thead>
                        <tr><th>Solicitud</th><th>Estudiante</th><th>Entrega</th><th>Antecedentes</th><th>Estado</th></tr>
                    </thead>
                    <tbody>{''.join(filas_html)}</tbody>
                </table>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_der:
        filas_sol = df[df["numero_solicitud"] == sol_sel]
        primera = filas_sol.iloc[0]

        detalles_txt = "<br>".join(
            f"<strong>Nivel {esc(r['semestre'])} · {esc(r['nombre_asignatura'])} (Par. {esc(r['paralelo'])})</strong> · "
            f"{esc(formatear_rango_inasistencia(r['fecha_inicio_ausencia'], r['fecha_termino_ausencia']))}"
            for _, r in filas_sol.iterrows()
        )
        f_ing_txt = primera["fecha_ingreso"].strftime("%d/%m/%Y") if primera["fecha_ingreso"] else "—"
        f_res_txt = primera["fecha_resolucion"].strftime("%d/%m/%Y") if primera["fecha_resolucion"] else f_ing_txt
        lista_resp = respaldos_map.get(int(sol_sel), [])

        with st.container(border=True):
            st.markdown(
                f"""
                <span class="ucn-solid-card"></span>
                <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:8px;">
                    <div style="font-size:20px;font-weight:700;color:#003A70;">Solicitud #{esc(sol_sel)}</div>
                    <div>{badge_estado_html(primera['estado'])}</div>
                </div>
                <div style="font-size:14px;color:#1E293B;margin-bottom:8px;">
                    <strong>{esc(primera['nombre_estudiante'])}</strong> · {esc(primera['rut_estudiante'])}<br>
                    <span style="font-size:12.5px;color:#475569;">{esc(primera['nombre_carrera'])} · Período {esc(primera['periodo'])}</span>
                </div>
                <div style="font-size:13px;color:#334155;margin-bottom:12px;">
                    {detalles_txt}
                </div>
                <div class="ucn-soft-box" style="margin-bottom:12px;">
                    <div class="ucn-soft-box-title" style="font-size:14px;">
                        📎 {len(lista_resp)} antecedente(s) · {esc(primera['tipo_documento'] or 'Sin tipo de documento')}
                    </div>
                    <div class="ucn-soft-box-sub">
                        Solicitud recibida el {esc(f_ing_txt)}
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            if not st.session_state.get("tabla_respaldos_ok", True):
                st.warning(AVISO_TABLA_RESPALDOS)
            if not lista_resp:
                st.caption("Esta solicitud no tiene antecedentes adjuntos.")
            for r_resp in lista_resp:
                detalle = " · ".join(
                    x for x in [
                        r_resp.get("nombre_archivo") or "archivo",
                        r_resp.get("tipo_documento") or "",
                        fecha_subida_txt(r_resp.get("fecha_subida")),
                    ] if x
                )
                render_respaldo(r_resp["ruta_archivo"], detalle)

            observacion = st.text_area(
                "Observación de la revisión",
                value=primera["observacion_revision"],
                placeholder="Obligatoria al rechazar o solicitar nuevos antecedentes.",
                height=85,
                key=f"obs_rev_{sol_sel}",
            )

            b1, b2, b3 = st.columns([1.0, 1.0, 1.55], gap="small")
            accion = None
            if b1.button("Aceptar", type="primary", use_container_width=True, key=f"ac_{sol_sel}"):
                accion = "Aceptado"
            if b2.button("Rechazar", type="secondary", use_container_width=True, key=f"re_{sol_sel}"):
                accion = "Rechazado"
            if b3.button("Solicitar antecedentes", type="secondary", use_container_width=True, key=f"an_{sol_sel}"):
                accion = "En proceso"

            if accion:
                if accion in ("Rechazado", "En proceso") and not observacion.strip():
                    st.markdown('<div class="ucn-strip-err">Describe el motivo de la decisión.</div>', unsafe_allow_html=True)
                elif accion == "Aceptado" and (choques := [
                    int(o["numero_solicitud"])
                    for _, m in df[df["numero_solicitud"] == sol_sel].iterrows()
                    for _, o in df[(df["numero_solicitud"] != sol_sel) & (df["estado"] == "Aceptado")
                                   & (df["rut_bd"] == m["rut_bd"]) & (df["id_asignatura"] == m["id_asignatura"])].iterrows()
                    if m["fecha_inicio_ausencia"] <= o["fecha_termino_ausencia"]
                    and m["fecha_termino_ausencia"] >= o["fecha_inicio_ausencia"]
                ]):
                    st.markdown(f'<div class="ucn-strip-err">No se puede aceptar: esta inasistencia ya está aceptada '
                                f'en la Solicitud #{choques[0]}.</div>', unsafe_allow_html=True)
                else:
                    hoy = date.today()
                    id_fecha_res = None
                    dias_tram = None

                    if accion in ("Aceptado", "Rechazado"):
                        id_fecha_res = asegurar_fecha_en_dim_tiempo(hoy)
                        f_ing = primera["fecha_ingreso"]
                        dias_tram = max(0, (hoy - f_ing).days) if f_ing else 0

                    obs_final = observacion.strip() or "Antecedentes revisados: justifican el período solicitado."

                    supabase.table("hechos_justificacion").update(
                        {
                            "estado": accion,
                            "id_funcionario": st.session_state.usuario["id_funcionario"],
                            "id_fecha_resolucion": id_fecha_res,
                            "dias_tramitacion": dias_tram,
                            "observacion_revision": obs_final,
                        }
                    ).eq("numero_solicitud", int(sol_sel)).execute()

                    # Notificación al estudiante: al aceptar, rechazar o pedir antecedentes
                    email_est = primera.get("email_estudiante", "") or ""
                    asignaturas_txt = [
                        f"• Nivel {r['semestre']} · {r['nombre_asignatura']} (Par. {r['paralelo']}) · "
                        f"{formatear_rango_inasistencia(r['fecha_inicio_ausencia'], r['fecha_termino_ausencia'])}"
                        for _, r in filas_sol.iterrows()
                    ]
                    if accion == "En proceso":
                        asunto_est = f"Solicitud #{sol_sel} · Se requieren antecedentes adicionales"
                        lineas_est = [
                            f"Hola {primera['nombre_estudiante']}:",
                            f"La Jefatura de Carrera revisó tu solicitud de justificación #{sol_sel} "
                            "y necesita antecedentes adicionales para poder resolverla.",
                            "",
                            "Detalle de lo solicitado por Jefatura:",
                            observacion.strip(),
                            "",
                            "Asignaturas incluidas en la solicitud:",
                            *asignaturas_txt,
                            "",
                            f"Entrega los antecedentes en la Secretaría de la Escuela indicando el número de solicitud #{sol_sel}. "
                            "La solicitud seguirá «En proceso» hasta que se revisen.",
                        ]
                    elif accion == "Aceptado":
                        asunto_est = f"Solicitud #{sol_sel} · Aceptada · {primera.get('nombre_carrera', '')}"
                        lineas_est = [
                            f"Estudiante: {primera['nombre_estudiante']}",
                            f"Solicitud #{sol_sel}",
                            f"Estado: Aceptada ✓",
                            f"Carrera: {primera.get('nombre_carrera', '')}",
                            f"Período: {primera.get('periodo', '')}",
                            f"Motivo: {obs_final}",
                        ]
                    else:  # Rechazado
                        asunto_est = f"Solicitud #{sol_sel} · Rechazada · {primera.get('nombre_carrera', '')}"
                        lineas_est = [
                            f"Estudiante: {primera['nombre_estudiante']}",
                            f"Solicitud #{sol_sel}",
                            f"Estado: Rechazada ✗",
                            f"Carrera: {primera.get('nombre_carrera', '')}",
                            f"Período: {primera.get('periodo', '')}",
                            f"Motivo: {observacion.strip()}",
                        ]
                    ok_est, msg_est = enviar_notificacion_estudiante(email_est, asunto_est, lineas_est)
                    estado_msg = (
                        f"Solicitud #{sol_sel}: se pidieron antecedentes al estudiante."
                        if accion == "En proceso"
                        else f"Solicitud #{sol_sel} marcada como {accion}."
                    )
                    st.session_state["aviso_correo_estudiante"] = {
                        "ok": ok_est, "mensaje": msg_est, "numero": int(sol_sel), "estado_msg": estado_msg,
                    }

                    st.rerun()


            historial = []
            try:
                historial = (
                    supabase.table("historial_decision")
                    .select("estado, observacion, id_funcionario, fecha, dim_funcionario(nombre_funcionario, rol)")
                    .eq("numero_solicitud", int(sol_sel))
                    .order("fecha", desc=True)
                    .execute()
                    .data
                ) or []
            except Exception:
                try:  # sin la relación declarada: sin nombre del funcionario
                    historial = (
                        supabase.table("historial_decision").select("estado, observacion, id_funcionario, fecha")
                        .eq("numero_solicitud", int(sol_sel)).order("fecha", desc=True).execute().data
                    ) or []
                except Exception:
                    historial = []
            if historial:
                items = "".join(
                    f"<div style='margin-bottom:6px;'><strong>{esc(fecha_subida_txt(h.get('fecha')))}</strong> · "
                    f"{esc((h.get('dim_funcionario') or {}).get('nombre_funcionario') or 'Funcionario #' + str(h.get('id_funcionario') or '—'))} · "
                    f"<strong>{esc(h.get('estado'))}</strong><br>{esc(h.get('observacion') or 'Sin observación.')}</div>"
                    for h in historial
                )
            else:
                items = (f"<strong>{esc(f_res_txt)}</strong> · {esc(primera['nombre_funcionario'])} ({esc(primera['rol_funcionario'])}) · "
                         f"<strong>{esc(primera['estado'])}</strong><br>{esc(primera['observacion_revision'] or 'Solicitud recibida.')}")
            st.markdown(
                f"""
                <div style="margin-top:12px;padding-top:10px;border-top:1px solid #F1F5F9;">
                    <div style="font-size:12.5px;font-weight:700;color:#003A70;margin-bottom:6px;">
                        Historial de la solicitud #{esc(sol_sel)} ({len(historial) or 1} registro(s))
                    </div>
                    <div style="font-size:12px;color:#475569;line-height:1.45;">{items}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

# ==============================================================================
# LECTURA TOLERANTE DE PLANILLAS (.xlsx / .xlsm / .csv)
# ==============================================================================
# Lectura tolerante de planillas de inasistencias (.xlsx / .xlsm / .csv).
#
# Estas funciones no dependen de Streamlit ni de Supabase. La app las usa en "Cargar planilla".
#
# Qué resuelve frente a una lectura directa con pandas:
#   * Encabezado que no está en la fila 1 (títulos, filas en blanco, celdas combinadas).
#   * Nombres de columna con otra escritura: tildes, mayúsculas, espacios dobles,
#     sinónimos ("RUT alumno", "Desde", "Hasta", "Estado", "Profesor", ...).
#   * Varias hojas en el mismo libro (se usan todas las que tengan el formato) y
#     hojas ocultas (se ignoran con aviso).
#   * RUT leído como número (191234561 o 191234561.0) o con el DV en otra columna.
#   * Fechas como fecha de Excel, número de serie, texto dd/mm/aaaa, dd-mm-aa,
#     aaaa-mm-dd o "13 de octubre de 2026".
#   * Filas vacías, filas de "Total" y errores de fórmula (#N/A, #REF!, ...).
#   * CSV con separador ; , o tabulación y codificación UTF-8 o ANSI (Windows).
#   * Reportes de salida generados por el propio sistema, que se reconocen y se
#     rechazan con un mensaje claro en vez de un error de columnas.

COLUMNAS = {
    "Rut": ["rut", "rut estudiante", "rut alumno", "rut del estudiante", "run"],
    "DV": ["dv", "digito verificador", "dig verificador"],
    "Mail": ["mail", "email", "e mail", "correo", "correo electronico", "correo estudiante",
             "mail estudiante", "correo del estudiante", "correo institucional"],
    "Apellidos": ["apellidos", "apellido", "apellidos estudiante"],
    "Nombre": ["nombre", "nombre estudiante", "nombre del estudiante", "nombre alumno",
               "nombre completo", "estudiante", "alumno"],
    "Asignatura": ["asignatura", "ramo", "curso", "nombre asignatura", "asignatura paralelo"],
    "Paralelo": ["paralelo", "seccion", "par"],
    "Docente": ["docente", "profesor", "profesora", "docente responsable", "nombre docente"],
    "Fecha Entrega": ["fecha entrega", "fecha de entrega", "entrega", "fecha recepcion",
                      "fecha de recepcion", "fecha ingreso", "fecha de ingreso", "marca temporal"],
    "Fecha inicio": ["fecha inicio", "fecha de inicio", "fecha inicio ausencia", "inicio", "desde"],
    "Fecha Termino": ["fecha termino", "fecha de termino", "fecha termino ausencia", "termino",
                      "fecha fin", "fecha final", "hasta"],
    "Validación JC": ["validacion jc", "validacion", "validacion jefatura", "estado jc",
                      "resolucion", "resolucion jc", "estado"],
    "Fecha Validación": ["fecha validacion", "fecha de validacion", "fecha resolucion",
                         "fecha de resolucion"],
}
OBLIGATORIAS = ["Rut", "Nombre", "Mail", "Asignatura", "Fecha Entrega", "Fecha inicio", "Fecha Termino"]
OPCIONALES_AVISO = {
    "Docente": "no se actualizará la oferta docente",
    "Validación JC": "todas las filas quedarán «En proceso»",
    "Fecha Validación": "las filas quedarán sin fecha de resolución",
}
ERRORES_FORMULA = {"#n/a", "#ref!", "#value!", "#div/0!", "#name?", "#null!", "#num!", "#error!"}
MESES = {
    "enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6, "julio": 7,
    "agosto": 8, "septiembre": 9, "setiembre": 9, "octubre": 10, "noviembre": 11, "diciembre": 12,
    "ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6, "jul": 7, "ago": 8,
    "sep": 9, "sept": 9, "oct": 10, "nov": 11, "dic": 12,
}


def normalizar_encabezado(texto) -> str:
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode("ascii")
    t = re.sub(r"[^a-z0-9]+", " ", t.lower())
    return re.sub(r"\s+", " ", t).strip()


_ALIAS = {}
for _canon, _col_vals in COLUMNAS.items():
    for _prio, _alias in enumerate(_col_vals):
        _ALIAS.setdefault(_alias, (_canon, _prio))


def limpiar_celda(valor):
    """Devuelve None para celdas vacías o con error de fórmula; recorta texto."""
    if valor is None or valor is pd.NaT:
        return None
    if isinstance(valor, numbers.Real) and not isinstance(valor, bool) and pd.isna(valor):
        return None
    if isinstance(valor, str):
        t = valor.replace("\xa0", " ").replace("​", "")
        t = re.sub(r"\s+", " ", t).strip()
        if t == "" or t.lower() in ERRORES_FORMULA:
            return None
        return t
    return valor


def texto_celda(valor) -> str:
    """Texto limpio de una celda; los números enteros pierden el '.0'."""
    v = limpiar_celda(valor)
    if v is None:
        return ""
    if isinstance(v, bool):
        return "Sí" if v else "No"
    if isinstance(v, numbers.Real) and not isinstance(v, bool) and float(v).is_integer():
        return str(int(v))
    if isinstance(v, (datetime, date)):
        return v.strftime("%d/%m/%Y")
    return str(v).strip()


def rut_desde_celdas(rut_valor, dv_valor=None) -> str:
    """Arma el RUT en texto aunque venga como número o con el DV separado."""
    rut = texto_celda(rut_valor)
    dv = texto_celda(dv_valor).upper()
    if rut and dv and "-" not in rut:
        rut = f"{rut}-{dv}"
    return rut


def parsear_fecha(valor):
    """Convierte cualquier representación habitual de fecha a date (o None)."""
    v = limpiar_celda(valor)
    if v is None:
        return None
    if isinstance(v, pd.Timestamp):
        return None if pd.isna(v) else v.date()
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, numbers.Real) and not isinstance(v, bool):
        # Número de serie de Excel (1 = 01/01/1900). Rango razonable: 1954–2119.
        if 20000 <= float(v) <= 80000:
            return (datetime(1899, 12, 30) + timedelta(days=int(v))).date()
        v = texto_celda(v)
    t = str(v).strip().lower()
    t = re.split(r"[ t](?=\d{1,2}:\d{2})", t)[0].strip()  # quita la hora
    m = re.fullmatch(r"(\d{4})[/.\-](\d{1,2})[/.\-](\d{1,2})", t)
    if m:
        a, me, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    else:
        m = re.fullmatch(r"(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2}|\d{4})", t)
        if m:
            d, me, a = int(m.group(1)), int(m.group(2)), int(m.group(3))
        else:
            m = re.fullmatch(r"(\d{1,2})(?:\s+de)?\s+([a-z]+)\.?(?:\s+de)?\s+(\d{4})",
                             normalizar_encabezado(t))
            if not m or m.group(2) not in MESES:
                return None
            d, me, a = int(m.group(1)), MESES[m.group(2)], int(m.group(3))
    if a < 100:
        a += 2000
    try:
        f = date(a, me, d)
    except ValueError:
        return None
    return f if 2000 <= f.year <= 2100 else None


def mapear_estado(valor):
    """'Aprobado', 'aceptada', 'SÍ' -> Aceptado; 'rechazada', 'No' -> Rechazado; vacío -> En proceso."""
    t = normalizar_encabezado(texto_celda(valor))
    if t == "":
        return "En proceso"
    if t in ("no", "x") or t.startswith(("rechaz", "deneg", "no valid", "no aprob", "no acept",
                                          "no justific", "invalid", "anulad")):
        return "Rechazado"
    if t in ("si", "ok", "1", "true", "verdadero") or t.startswith(("aprob", "acept", "valid", "justific")):
        return "Aceptado"
    if t.startswith(("en proceso", "proceso", "pendiente", "en revision", "revision", "en espera",
                     "espera", "falta", "en tramite", "tramite")):
        return "En proceso"
    return None


# ------------------------------------------------------------------------------
# Detección de encabezado
# ------------------------------------------------------------------------------
def _mapear_encabezados(fila):
    """Devuelve {canónico: índice de columna} usando el sinónimo de mayor prioridad."""
    elegido = {}
    for i, celda in enumerate(fila):
        clave = normalizar_encabezado(celda)
        if clave in _ALIAS:
            canon, prio = _ALIAS[clave]
            if canon not in elegido or prio < elegido[canon][1]:
                elegido[canon] = (i, prio)
    return {c: i for c, (i, _) in elegido.items()}


def _es_reporte_del_sistema(filas_previas, mapa) -> bool:
    """Reconoce el Excel de salida que genera la propia app (título + columnas Solicitud/Días)."""
    titulo = " ".join(normalizar_encabezado(c) for f in filas_previas[:-1] for c in f if c is not None)
    if "reporte de inasistencias" in titulo:
        return True
    encabezado = {normalizar_encabezado(c) for c in filas_previas[-1] if c is not None}
    return "Fecha Entrega" not in mapa and bool(encabezado & {"solicitud", "dias"})


def _procesar_tabla(nombre_hoja, filas, max_busqueda=30):
    """Ubica el encabezado en una matriz de celdas y devuelve (registros, info)."""
    mejor = None
    for i, fila in enumerate(filas[:max_busqueda]):
        mapa = _mapear_encabezados(fila)
        puntaje = sum(1 for c in OBLIGATORIAS if c in mapa)
        if puntaje >= 3 and (mejor is None or puntaje > mejor[1]):
            mejor = (i, puntaje, mapa)
    if mejor is None:
        return None, {"hoja": nombre_hoja, "faltantes": OBLIGATORIAS, "reporte": False}

    i_enc, _, mapa = mejor
    if _es_reporte_del_sistema(filas[: i_enc + 1], mapa):
        return None, {"hoja": nombre_hoja, "faltantes": [], "reporte": True}
    faltantes = [c for c in OBLIGATORIAS if c not in mapa]
    if faltantes:
        return None, {"hoja": nombre_hoja, "faltantes": faltantes, "reporte": False, "fila_encabezado": i_enc + 1}

    registros, descartadas = [], 0
    claves_minimas = ["Rut", "Nombre", "Asignatura", "Fecha inicio", "Fecha Termino"]
    for j, fila in enumerate(filas[i_enc + 1:], start=i_enc + 2):
        def val(canon):
            idx = mapa.get(canon)
            return limpiar_celda(fila[idx]) if idx is not None and idx < len(fila) else None

        if all(val(c) is None for c in claves_minimas):
            if any(limpiar_celda(c) is not None for c in fila):
                descartadas += 1
            continue
        es_total = any(normalizar_encabezado(c) in ("total", "totales", "total general") for c in fila if c)
        if es_total and (val("Asignatura") is None or val("Fecha inicio") is None):
            descartadas += 1
            continue
        reg = {c: val(c) for c in COLUMNAS}
        reg["Rut"] = rut_desde_celdas(reg["Rut"], reg.pop("DV"))
        reg["_hoja"], reg["_fila"] = nombre_hoja, j
        registros.append(reg)
    return registros, {"hoja": nombre_hoja, "faltantes": [], "reporte": False, "fila_encabezado": i_enc + 1,
                       "columnas": sorted(mapa), "descartadas": descartadas}


# ------------------------------------------------------------------------------
# Lectores de archivo
# ------------------------------------------------------------------------------
def _hojas_excel(contenido: bytes):
    wb = load_workbook(io.BytesIO(contenido), data_only=True, read_only=False)
    for ws in wb.worksheets:
        filas = [list(r) for r in ws.iter_rows(values_only=True)]
        yield ws.title, ws.sheet_state != "visible", filas


def _filas_csv(contenido: bytes):
    texto = None
    for cod in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            texto = contenido.decode(cod)
            break
        except UnicodeDecodeError:
            continue
    lineas = [l for l in texto.splitlines() if l.strip()][:5] or [""]
    muestra = "\n".join(lineas)
    sep = max([";", ",", "\t"], key=lambda s: muestra.count(s))
    return [list(r) for r in csv.reader(io.StringIO(texto), delimiter=sep)]


def leer_planilla(contenido: bytes, nombre_archivo: str) -> dict:
    """
    Lee la planilla y devuelve:
      df      : DataFrame con las columnas canónicas + _hoja y _fila (fila real en Excel)
      error   : texto si no se pudo usar el archivo (df vacío)
      avisos  : observaciones no bloqueantes para mostrar al usuario
      hojas   : hojas efectivamente usadas
    """
    nombre = (nombre_archivo or "").lower()
    avisos, tablas, diagnosticos = [], [], []
    try:
        if nombre.endswith(".csv"):
            fuentes = [("CSV", False, _filas_csv(contenido))]
        else:
            fuentes = list(_hojas_excel(contenido))
    except Exception as exc:
        return {"df": pd.DataFrame(), "error": f"No se pudo abrir el archivo ({type(exc).__name__}). "
                "Verifica que sea un .xlsx o .csv válido y que no esté protegido con contraseña.",
                "avisos": [], "hojas": []}

    for hoja, oculta, filas in fuentes:
        if oculta:
            avisos.append(f"Se ignoró la hoja oculta «{hoja}».")
            continue
        registros, info = _procesar_tabla(hoja, filas)
        diagnosticos.append(info)
        if registros is not None:
            tablas.append((hoja, registros, info))

    if not tablas:
        if any(d["reporte"] for d in diagnosticos):
            return {"df": pd.DataFrame(), "avisos": avisos, "hojas": [], "error":
                    "Este archivo es un reporte de salida generado por el sistema (no trae Fecha de entrega "
                    "ni Validación JC por fila). Para incorporar solicitudes usa la plantilla de carga."}
        parciales = [d for d in diagnosticos if 0 < len(d["faltantes"]) < len(OBLIGATORIAS)]
        if parciales:
            d = min(parciales, key=lambda x: len(x["faltantes"]))
            return {"df": pd.DataFrame(), "avisos": avisos, "hojas": [], "error":
                    f"Faltan columnas obligatorias en la hoja «{d['hoja']}» (encabezado en la fila "
                    f"{d.get('fila_encabezado', '?')}): {', '.join(d['faltantes'])}."}
        return {"df": pd.DataFrame(), "avisos": avisos, "hojas": [], "error":
                "No se encontró una tabla con las columnas obligatorias "
                f"({', '.join(OBLIGATORIAS)}) en las primeras 30 filas de ninguna hoja."}

    for d in diagnosticos:
        if d["reporte"]:
            avisos.append(f"Se ignoró la hoja «{d['hoja']}» porque es un reporte de salida del sistema.")
    registros = []
    for hoja, regs, info in tablas:
        registros.extend(regs)
        if info.get("fila_encabezado", 1) > 1:
            avisos.append(f"Hoja «{hoja}»: el encabezado se detectó en la fila {info['fila_encabezado']}.")
        if info.get("descartadas"):
            avisos.append(f"Hoja «{hoja}»: se omitieron {info['descartadas']} fila(s) de totales o notas.")
    columnas_usadas = set().union(*[set(i["columnas"]) for _, _, i in tablas])
    for col, efecto in OPCIONALES_AVISO.items():
        if col not in columnas_usadas:
            avisos.append(f"No hay columna «{col}»: {efecto}.")
    if len(tablas) > 1:
        avisos.append("Se combinaron las hojas: " + ", ".join(f"«{h}»" for h, _, _ in tablas) + ".")

    df = pd.DataFrame(registros, columns=[c for c in COLUMNAS if c != "DV"] + ["_hoja", "_fila"], dtype=object)
    return {"df": df, "error": None, "avisos": avisos, "hojas": [h for h, _, _ in tablas]}


# ------------------------------------------------------------------------------
# Plantilla de carga descargable
# ------------------------------------------------------------------------------
ENCABEZADO_PLANTILLA = ["Rut", "Nombre", "Mail", "Asignatura", "Paralelo", "Docente", "Fecha Entrega",
                        "Diagnostico", "Fecha inicio", "Fecha Termino", "Validación JC", "Fecha Validación"]


def generar_plantilla_carga() -> bytes:
    """Plantilla .xlsx con el formato de entrada, validaciones y una hoja de instrucciones."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Carga"
    ws.append(ENCABEZADO_PLANTILLA)
    ws.append(["19.123.456-1", "Estudiante de ejemplo", "estudiante@alumnos.ucn.cl", "Base de Datos", "A", "Nombre Docente",
               date(2026, 10, 13), "", date(2026, 10, 13), date(2026, 10, 15), "En proceso", None])
    azul, blanco = PatternFill("solid", fgColor="003A70"), Font(bold=True, color="FFFFFF")
    for c in ws[1]:
        c.fill, c.font = azul, blanco
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    anchos = [15, 30, 26, 32, 10, 26, 15, 18, 14, 14, 16, 16]
    for i, a in enumerate(anchos, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = a
    for col in ("G", "I", "J", "L"):
        for r in range(2, 502):
            ws[f"{col}{r}"].number_format = "DD/MM/YYYY"
    dv = DataValidation(type="list", formula1='"En proceso,Aceptado,Rechazado"', allow_blank=True)
    dv.error, dv.errorTitle = "Usa En proceso, Aceptado o Rechazado.", "Estado no válido"
    ws.add_data_validation(dv)
    dv.add("K2:K501")
    ws.freeze_panes = "A2"

    ins = wb.create_sheet("Instrucciones")
    texto = [
        "PLANTILLA DE CARGA · GESTIÓN DE INASISTENCIAS ECIEM UCN",
        "",
        "Una fila por asignatura justificada. Si un certificado cubre varias asignaturas, repite la fila.",
        "Obligatorias: Rut, Nombre, Mail (correo del estudiante), Asignatura, Fecha Entrega, Fecha inicio, Fecha Termino.",
        "Opcionales: Paralelo (A por defecto), Docente, Validación JC (En proceso por defecto), Fecha Validación.",
        "Mail se usa para avisar al estudiante cuando Jefatura resuelve o pide antecedentes.",
        "Diagnostico no se carga al sistema (resguardo de datos sensibles); puede quedar vacía.",
        "Docente: si no existe en el sistema, se crea su cuenta automáticamente; luego Secretaría completa sus datos.",
        "Fechas: formato fecha de Excel o texto dd/mm/aaaa.",
        "Validación JC es solo referencial: toda solicitud importada queda En proceso hasta que la Jefatura resuelva.",
        "El encabezado puede estar más abajo y el libro puede tener varias hojas con este formato.",
        "Borra la fila de ejemplo antes de cargar.",
    ]
    for t in texto:
        ins.append([t])
    ins["A1"].font = Font(bold=True, size=13, color="003A70")
    ins.column_dimensions["A"].width = 110
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

# ------------------------------------------------------------------------------
# Carga desde un enlace de Google Sheets (única, recordada o automática)
# ------------------------------------------------------------------------------
GS_MODO_UNICA, GS_MODO_RECORDAR, GS_MODO_AUTO = "unica", "recordar", "auto"
GS_FREC_HORA, GS_FREC_DIA = "hora", "dia"
GS_OPCIONES_MODO = {
    GS_MODO_UNICA: "Cargar una única vez y olvidar el enlace",
    GS_MODO_RECORDAR: "Cargar y recordar el enlace",
    GS_MODO_AUTO: "Cargar, recordar el enlace y cargar automáticamente",
}
GS_OPCIONES_FREC = {
    GS_FREC_HORA: "Cada vez que ingrese a la página (máximo una vez por hora)",
    GS_FREC_DIA: "Una vez al día",
}
GS_TABLA = "config_planilla_link"
GS_MAX_BYTES = 25 * 1024 * 1024
_GS_RE = re.compile(r"docs\.google\.com/spreadsheets/(?:u/\d+/)?d/([A-Za-z0-9_-]{10,})")


class _FuenteArchivo:
    """Imita al archivo subido (name / getvalue) para una planilla descargada de Google Sheets."""
    def __init__(self, nombre: str, contenido: bytes):
        self.name = nombre
        self._contenido = contenido

    def getvalue(self) -> bytes:
        return self._contenido


class _RedirigirSoloGoogle(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        host = (urllib.parse.urlparse(newurl).hostname or "").lower()
        if not (host == "google.com" or host.endswith(".google.com") or host.endswith(".googleusercontent.com")):
            raise urllib.error.URLError("Redirección a un sitio no permitido.")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def id_google_sheet(url: str):
    m = _GS_RE.search((url or "").strip())
    return m.group(1) if m else None


@cargando()
def descargar_google_sheet(url: str):
    """Devuelve (contenido, nombre_archivo, None) o (None, None, mensaje_de_error)."""
    sid = id_google_sheet(url)
    if not sid:
        return None, None, ("El enlace no parece ser de Google Sheets. Debe verse como "
                            "https://docs.google.com/spreadsheets/d/…")
    export = f"https://docs.google.com/spreadsheets/d/{sid}/export?format=xlsx"
    opener = urllib.request.build_opener(_RedirigirSoloGoogle)
    req = urllib.request.Request(export, headers={"User-Agent": "Mozilla/5.0 (GestionInasistencias)"})
    try:
        with opener.open(req, timeout=25) as resp:
            datos = resp.read(GS_MAX_BYTES + 1)
    except urllib.error.HTTPError as exc:
        if exc.code in (401, 403):
            msg = ("Google negó el acceso. Comparte la planilla como «Cualquier persona con el enlace» "
                   "(permiso de Lector) y vuelve a intentar.")
        elif exc.code == 404:
            msg = "No se encontró la planilla. Revisa que el enlace esté completo y que no haya sido eliminada."
        elif exc.code == 400:
            msg = ("Google no pudo exportar el archivo. Si es un Excel subido a Drive, ábrelo con Google Sheets "
                   "y guárdalo como hoja de cálculo de Google.")
        else:
            msg = f"Google respondió con un error (HTTP {exc.code})."
        return None, None, msg
    except Exception as exc:
        return None, None, f"No se pudo conectar con Google Sheets ({type(exc).__name__}). Intenta nuevamente."
    if len(datos) > GS_MAX_BYTES:
        return None, None, "La planilla supera el máximo de 25 MB."
    if not datos.startswith(b"PK"):
        return None, None, ("Google devolvió una página en vez de la planilla: lo más probable es que sea privada. "
                            "Compártela como «Cualquier persona con el enlace» (Lector).")
    return datos, f"GoogleSheets_{sid[:8]}.xlsx", None


def _ahora_utc() -> datetime:
    return datetime.now(timezone.utc)


def _parse_ts(valor):
    if not valor:
        return None
    try:
        dt = datetime.fromisoformat(str(valor).replace("Z", "+00:00"))
    except ValueError:
        return None
    return dt if dt.tzinfo else dt.replace(tzinfo=timezone.utc)


def _zona_local():
    try:
        return ZoneInfo("America/Santiago")
    except Exception:
        return timezone(timedelta(hours=-3))


def gs_auto_vencida(cfg, ahora: datetime = None) -> bool:
    """True si la carga automática corresponde: ≥1 hora desde el último intento, o un día calendario nuevo."""
    if not cfg or cfg.get("modo") != GS_MODO_AUTO or not cfg.get("url"):
        return False
    ahora = ahora or _ahora_utc()
    ultimo = _parse_ts(cfg.get("ultimo_intento"))
    if ultimo is None:
        return True
    if cfg.get("frecuencia") == GS_FREC_DIA:
        zona = _zona_local()
        return ultimo.astimezone(zona).date() < ahora.astimezone(zona).date()
    return ahora - ultimo >= timedelta(hours=1)


def gs_cargar_config(id_func):
    """(config | None, tabla_disponible)."""
    try:
        r = supabase.table(GS_TABLA).select("*").eq("id_funcionario", str(id_func)).limit(1).execute()
        return (r.data[0] if r.data else None), True
    except Exception:
        return None, False


def gs_guardar_config(id_func, url, modo, frecuencia, periodo, ultimo_intento=None) -> bool:
    fila = {
        "id_funcionario": str(id_func),
        "url": url.strip(),
        "modo": modo,
        "frecuencia": frecuencia if modo == GS_MODO_AUTO else None,
        "periodo": periodo,
        "updated_at": _ahora_utc().isoformat(),
    }
    if ultimo_intento:
        fila["ultimo_intento"] = ultimo_intento
    try:
        supabase.table(GS_TABLA).upsert(fila, on_conflict="id_funcionario").execute()
        return True
    except Exception:
        return False


def gs_marcar(id_func, **campos) -> None:
    try:
        supabase.table(GS_TABLA).update(campos).eq("id_funcionario", str(id_func)).execute()
    except Exception:
        pass


def gs_olvidar_config(id_func) -> None:
    try:
        supabase.table(GS_TABLA).delete().eq("id_funcionario", str(id_func)).execute()
    except Exception:
        pass


def _gs_olvidar_callback(id_func) -> None:
    gs_olvidar_config(id_func)
    st.session_state["gs_url"] = ""
    st.session_state["gs_modo"] = GS_MODO_UNICA
    st.session_state["gs_frec"] = GS_FREC_HORA
    st.session_state["gs_fuente"] = None
    st.session_state["gs_aviso"] = ("ok", "Se olvidó el enlace guardado.")


def _gs_fmt_ts(valor) -> str:
    dt = _parse_ts(valor)
    return dt.astimezone(_zona_local()).strftime("%d/%m/%Y %H:%M") if dt else "—"


# ==============================================================================
# PANTALLA 05: CARGAR PLANILLA (AUTO-CARGA DOCENTES Y OFERTA SEMESTRAL + ANTI-DUP)
# ==============================================================================
def render_cargar_planilla():
    if st.session_state.usuario["rol"] != "Secretaría":
        st.session_state.pagina = "Inicio"
        st.rerun()

    df_all = cargar_hechos_detallados()
    asignaturas, estudiantes, docentes, ofertas = cargar_catalogos()
    periodos_opc = obtener_periodos_dinamicos(df_all, ofertas)

    total_sol = df_all["numero_solicitud"].nunique() if not df_all.empty else 0
    en_proc = df_all[df_all["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df_all.empty else 0

    render_topbar("Inicio")

    if st.session_state.ultima_carga_confirmada is not None:
        res = st.session_state.ultima_carga_confirmada
        render_banner("Carga confirmada", "Carga automática desde Google Sheets." if res.get("auto") else "Resultado de la incorporación desde planilla.")
        render_eciem_nav_pills(total_sol, en_proc)
        st.markdown(
            f'<div class="ucn-strip-ok">{res["validas"]} registro(s) cargado(s) en período {esc(res["periodo"])}. '
            f'{res["errores"]} fila(s) omitida(s) por error o duplicado.</div>',
            unsafe_allow_html=True,
        )
        render_aviso_correo()
        if res.get("docentes_nuevos"):
            st.markdown(
                f'<div class="ucn-strip-info">🆕 Se crearon {len(res["docentes_nuevos"])} cuenta(s) docente sin datos de acceso: '
                f'{esc(", ".join(res["docentes_nuevos"]))}. Complétalas en «Docentes».</div>',
                unsafe_allow_html=True,
            )
        with st.container(border=True):
            st.markdown(
                f"""
                <span class="ucn-solid-card"></span>
                <div style="font-size:18px;font-weight:700;color:#003A70;margin-bottom:6px;">📄 {esc(res['archivo'])}</div>
                <div style="font-size:14px;color:#334155;line-height:1.6;">
                    Las filas válidas y las asignaciones <strong>Docente → Asignatura / Paralelo</strong> del período
                    <strong>{esc(res['periodo'])}</strong> quedaron incorporadas en el sistema.<br>
                    {f"Corrige las {res['errores']} fila(s) con observaciones antes de volver a cargarlas." if res["errores"] > 0 else "No se detectaron errores en la planilla."}
                </div>
                """,
                unsafe_allow_html=True,
            )
        st.markdown("<div style='height:12px;'></div>", unsafe_allow_html=True)
        b1, b2, _ = st.columns([2.0, 2.0, 6.0])
        if b1.button("Nueva carga", type="primary", use_container_width=True):
            st.session_state.ultima_carga_confirmada = None
            st.rerun()
        if b2.button("Volver al inicio", type="secondary", use_container_width=True):
            st.session_state.ultima_carga_confirmada = None
            st.session_state.pagina = "Inicio"
            st.rerun()
        return

    render_banner("Cargar planilla", "Incorpora solicitudes y actualiza automáticamente la oferta docente del período.")
    render_eciem_nav_pills(total_sol, en_proc)

    id_func = st.session_state.usuario["id_funcionario"]
    cfg_gs, tabla_gs_ok = gs_cargar_config(id_func)
    auto_ejecutar = False

    if "gs_url" not in st.session_state:
        st.session_state["gs_url"] = (cfg_gs or {}).get("url") or ""
        st.session_state["gs_modo"] = (cfg_gs or {}).get("modo") or GS_MODO_UNICA
        st.session_state["gs_frec"] = (cfg_gs or {}).get("frecuencia") or GS_FREC_HORA

    # Carga automática: se evalúa al entrar a la página; el intento se registra antes de descargar
    # para respetar el límite (1 vez por hora / 1 vez al día) aunque la descarga falle.
    if st.session_state.get("gs_fuente") is None and tabla_gs_ok and gs_auto_vencida(cfg_gs):
        gs_marcar(id_func, ultimo_intento=_ahora_utc().isoformat())
        contenido_gs, nombre_gs, err_gs = descargar_google_sheet(cfg_gs["url"])
        if err_gs:
            st.session_state["gs_aviso"] = ("err", f"Carga automática desde Google Sheets: {err_gs}")
        else:
            st.session_state["gs_fuente"] = {"contenido": contenido_gs, "nombre": nombre_gs, "auto": True, "guardado": True}
            if cfg_gs.get("periodo") in periodos_opc:
                st.session_state["cp_periodo_sel"] = cfg_gs["periodo"]
            auto_ejecutar = True

    aviso_gs = st.session_state.get("gs_aviso")
    if aviso_gs:
        st.session_state["gs_aviso"] = None
        clase = {"ok": "ucn-strip-ok", "err": "ucn-strip-err"}.get(aviso_gs[0], "ucn-strip-warn")
        st.markdown(f'<div class="{clase}">{esc(aviso_gs[1])}</div>', unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown('<span class="ucn-solid-card"></span>', unsafe_allow_html=True)
        c1, c2 = st.columns([2.2, 1.0], gap="large")
        with c1:
            archivo_subido = st.file_uploader("Archivo de entrada (.xlsx, .xlsm o .csv)", type=["xlsx", "xlsm", "csv"])
        with c2:
            periodo_sel = st.selectbox("Período académico", periodos_opc, key="cp_periodo_sel")
            st.download_button(
                "⬇️ Plantilla de carga",
                data=generar_plantilla_carga(),
                file_name="plantilla_carga_inasistencias.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="secondary",
                use_container_width=True,
                key="dl_plantilla_carga",
            )

    with st.container(border=True):
        st.markdown('<span class="ucn-solid-card"></span>', unsafe_allow_html=True)
        st.markdown('<div class="ucn-section-title">Cargar desde Google Sheets</div>', unsafe_allow_html=True)
        g1, g2 = st.columns([2.2, 1.0], gap="large")
        with g1:
            url_gs = st.text_input(
                "Enlace de la planilla de Google Sheets",
                key="gs_url",
                placeholder="https://docs.google.com/spreadsheets/d/…/edit",
            )
            modo_gs = st.radio(
                "¿Qué hacer con el enlace?", list(GS_OPCIONES_MODO),
                format_func=GS_OPCIONES_MODO.get, key="gs_modo",
            )
            frec_gs = GS_FREC_HORA
            if modo_gs == GS_MODO_AUTO:
                frec_gs = st.radio(
                    "Frecuencia de la carga automática", list(GS_OPCIONES_FREC),
                    format_func=GS_OPCIONES_FREC.get, key="gs_frec",
                )
            st.caption(
                "La planilla debe estar compartida como «Cualquier persona con el enlace» (Lector) y tener las "
                "mismas columnas que la plantilla de carga. Las filas ya cargadas se detectan como duplicadas y se omiten."
            )
        with g2:
            st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
            cargar_gs = st.button("Cargar desde Google Sheets", type="primary", use_container_width=True, key="btn_cargar_gs")
            if cfg_gs:
                st.button(
                    "Olvidar enlace guardado", type="secondary", use_container_width=True,
                    key="btn_olvidar_gs", on_click=_gs_olvidar_callback, args=(id_func,),
                )

        if cfg_gs:
            detalle = "carga automática " + ("una vez al día" if cfg_gs.get("frecuencia") == GS_FREC_DIA
                                              else "(máx. una vez por hora)") if cfg_gs.get("modo") == GS_MODO_AUTO \
                else "enlace recordado, carga manual"
            st.markdown(
                f'<div class="ucn-strip-info">🔗 Enlace guardado · {esc(detalle)} · período {esc(cfg_gs.get("periodo") or "—")} · '
                f'último intento: {esc(_gs_fmt_ts(cfg_gs.get("ultimo_intento")))} · '
                f'última carga: {esc(_gs_fmt_ts(cfg_gs.get("ultima_carga")))}</div>',
                unsafe_allow_html=True,
            )
        if not tabla_gs_ok and modo_gs != GS_MODO_UNICA:
            st.markdown(
                '<div class="ucn-strip-warn">Para recordar el enlace falta crear la tabla <code>config_planilla_link</code> '
                'en Supabase (ver migracion_planilla_google.sql). Mientras tanto solo funciona «única vez».</div>',
                unsafe_allow_html=True,
            )

    if cargar_gs:
        contenido_gs, nombre_gs, err_gs = descargar_google_sheet(url_gs)
        if err_gs:
            st.markdown(f'<div class="ucn-strip-err">{esc(err_gs)}</div>', unsafe_allow_html=True)
        else:
            guardado = False
            if modo_gs == GS_MODO_UNICA:
                if cfg_gs and tabla_gs_ok:
                    gs_olvidar_config(id_func)
            elif tabla_gs_ok:
                ahora_iso = _ahora_utc().isoformat()
                guardado = gs_guardar_config(
                    id_func, url_gs, modo_gs, frec_gs, periodo_sel,
                    ultimo_intento=ahora_iso if modo_gs == GS_MODO_AUTO else None,
                )
                if not guardado:
                    st.session_state["gs_aviso"] = ("warn", "La planilla se descargó, pero no se pudo guardar el enlace.")
            st.session_state["gs_fuente"] = {"contenido": contenido_gs, "nombre": nombre_gs, "auto": False, "guardado": guardado}
            st.rerun()

    fuente_gs = st.session_state.get("gs_fuente")
    if archivo_subido is not None:
        archivo = archivo_subido
    elif fuente_gs:
        archivo = _FuenteArchivo(fuente_gs["nombre"], fuente_gs["contenido"])
        origen_txt = "carga automática" if fuente_gs.get("auto") else "enlace"
        st.markdown(f'<div class="ucn-strip-info">🔗 Usando la planilla de Google Sheets ({origen_txt}). '
                    'Revisa la vista previa y confirma la carga.</div>', unsafe_allow_html=True)
    else:
        archivo = None
    if not archivo:
        return
    es_auto = bool(auto_ejecutar and archivo_subido is None and fuente_gs and fuente_gs.get("auto"))

    lectura = leer_planilla(archivo.getvalue(), archivo.name)
    if lectura["error"]:
        st.markdown(f'<div class="ucn-strip-err">{esc(lectura["error"])}</div>', unsafe_allow_html=True)
        return
    df_raw = lectura["df"]
    for aviso in lectura["avisos"]:
        st.markdown(f'<div class="ucn-strip-info">ℹ️ {esc(aviso)}</div>', unsafe_allow_html=True)

    if df_raw.empty:
        st.markdown('<div class="ucn-strip-warn">La planilla seleccionada solo contiene encabezados (0 filas de datos).</div>', unsafe_allow_html=True)
        return
    varias_hojas = len(lectura["hojas"]) > 1

    mapa_est = {normalizar_rut(e["rut"]): e for e in estudiantes}

    def buscar_asignatura_y_paralelo(asig_txt: str, carrera_est: str, par_col: str = ""):
        raw = str(asig_txt).strip()
        par_res = par_col.strip().upper() if par_col else ""
        if not par_res and "-" in raw and not raw.upper().startswith(("ICO-", "IICG-")):
            partes = raw.rsplit("-", 1)
            if len(partes[1].strip()) <= 4:
                raw = partes[0].strip()
                par_res = partes[1].strip().upper()
        if not par_res:
            par_res = "A"

        a_low = raw.lower()
        a_norm = norm_asig(raw)
        candidatos = [a for a in asignaturas if a.get("carrera") == carrera_est] + asignaturas
        for a in candidatos:
            if str(a.get("codigo_asignatura") or "").strip().lower() == a_low or str(a.get("nombre_asignatura") or "").strip().lower() == a_low:
                return a, par_res
        for a in candidatos:
            if norm_asig(a.get("nombre_asignatura")) == a_norm or norm_asig(a.get("codigo_asignatura")) == a_norm:
                return a, par_res
        return None, par_res

    def norm_asig(txt: str) -> str:
        t = unicodedata.normalize("NFKD", str(txt or "")).encode("ascii", "ignore").decode("ascii")
        return re.sub(r"\s+", " ", t).strip().lower()

    def sugerir_asignatura(txt: str) -> str:
        nombres = {norm_asig(a["nombre_asignatura"]): a["nombre_asignatura"] for a in asignaturas}
        cercanos = difflib.get_close_matches(norm_asig(txt), list(nombres.keys()), n=1, cutoff=0.6)
        return f" (¿quisiste decir '{nombres[cercanos[0]]}'?)" if cercanos else " (no existe en dim_asignatura)"

    vista_previa = []
    filas_validas = []
    claves_vistas = set()

    for _, row in df_raw.iterrows():
        fila_excel = f"{row['_hoja']} · {row['_fila']}" if varias_hojas else row["_fila"]
        errores_fila = []

        rut_raw = texto_celda(row["Rut"])
        rut_norm = normalizar_rut(rut_raw)
        rut_vis = formatear_rut_visual(rut_raw) if rut_raw else ""
        nom_raw = " ".join(x for x in (texto_celda(row["Nombre"]), texto_celda(row["Apellidos"])) if x)
        doc_raw = texto_celda(row["Docente"])
        mail_raw = texto_celda(row["Mail"]).lower()
        est_obj = mapa_est.get(rut_norm)

        if not rut_raw or not validar_rut_chileno(rut_raw):
            errores_fila.append("RUT inválido")
        if not nom_raw:
            errores_fila.append("Falta nombre del estudiante")
        if not mail_raw:
            errores_fila.append("Falta correo del estudiante")
        elif not validar_email(mail_raw):
            errores_fila.append(f"Correo '{mail_raw}' inválido")

        asig_raw = texto_celda(row["Asignatura"])
        par_raw = texto_celda(row["Paralelo"])
        carrera_est = est_obj["nombre_carrera"] if est_obj else ""
        asig_obj, par_final = buscar_asignatura_y_paralelo(asig_raw, carrera_est, par_raw)
        if asig_obj is None:
            errores_fila.append(f"Asignatura '{asig_raw}' inexistente" + sugerir_asignatura(asig_raw))

        f_entrega = parsear_fecha_flexible(row["Fecha Entrega"])
        f_ini = parsear_fecha_flexible(row["Fecha inicio"])
        f_ter = parsear_fecha_flexible(row["Fecha Termino"])
        f_val = parsear_fecha_flexible(row["Fecha Validación"])

        if f_entrega is None:
            errores_fila.append("Fecha Entrega inválida")
        elif f_entrega > date.today():
            errores_fila.append("Fecha Entrega futura")
        if f_entrega is not None and f_ini is not None and f_entrega < f_ini:
            errores_fila.append("Fecha Entrega anterior a la inasistencia")
        if f_ini is None or f_ter is None:
            errores_fila.append("Fechas de inasistencia inválidas")
        elif f_ter < f_ini:
            errores_fila.append("Término anterior a inicio")
        elif error_periodo(periodo_sel, f_ini, f_ter):
            errores_fila.append(error_periodo(periodo_sel, f_ini, f_ter))

        estado_txt = mapear_estado(row["Validación JC"])
        if estado_txt is None:
            errores_fila.append(f"Estado '{texto_celda(row['Validación JC'])}' no reconocido (usa En proceso, Aceptado o Rechazado)")
        if f_val is not None and f_entrega is not None and f_val < f_entrega:
            errores_fila.append("Fecha Validación anterior a Entrega")

        if not errores_fila:
            clave_u = (rut_norm, asig_obj["id_asignatura"], par_final, f_entrega.isoformat())
            if clave_u in claves_vistas:
                errores_fila.append(
                    "Asignatura y paralelo repetidos para el mismo estudiante y fecha de entrega "
                    "(irían en la misma solicitud: une los rangos de fechas en una sola fila)"
                )
            else:
                msg_bd = verificar_duplicado_o_cruce(
                    df_all, rut_norm, asig_obj["id_asignatura"], par_final, f_ini, f_ter
                )
                if msg_bd:
                    errores_fila.append(msg_bd)
                elif any(
                    v["rut_estudiante"] == rut_norm and v["id_asignatura"] == asig_obj["id_asignatura"]
                    and f_ini <= v["fecha_termino"] and f_ter >= v["fecha_inicio"]
                    for v in filas_validas
                ):
                    errores_fila.append("Inasistencia duplicada o con fechas cruzadas dentro de la planilla")
                else:
                    claves_vistas.add(clave_u)

        val_txt = "Válida" if not errores_fila else "Error: " + "; ".join(errores_fila)
        vista_previa.append(
            (fila_excel, rut_vis or rut_raw, nom_raw, mail_raw or "—", asig_raw, par_final,
             (f"{doc_raw} 🆕" if doc_raw and not existe_docente(doc_raw, docentes) else doc_raw) or "—", f_ini.strftime("%d/%m/%Y") if f_ini else texto_celda(row["Fecha inicio"]), f_ter.strftime("%d/%m/%Y") if f_ter else texto_celda(row["Fecha Termino"]), val_txt)
        )
        if not errores_fila:
            filas_validas.append(
                {
                    "rut_estudiante": rut_norm,
                    "nombre_estudiante": nom_raw,
                    "email": mail_raw,
                    "carrera": asig_obj["carrera"],
                    "id_asignatura": asig_obj["id_asignatura"],
                    "paralelo": par_final,
                    "docente": doc_raw,
                    "fecha_entrega": f_entrega,
                    "fecha_inicio": f_ini,
                    "fecha_termino": f_ter,
                    "estado": estado_txt,
                    "fecha_validacion": f_val,
                }
            )

    filas_html = "".join(
        f"<tr><td>{esc(f[0])}</td><td>{esc(f[1])}</td><td><strong>{esc(f[2])}</strong></td>"
        f"<td>{esc(f[3])}</td><td>{esc(f[4])}</td><td><strong>{esc(f[5])}</strong></td><td>{esc(f[6])}</td>"
        f"<td>{esc(f[7])}</td><td>{esc(f[8])}</td><td>{badge_validacion_html(f[9])}</td></tr>"
        for f in vista_previa
    )

    st.markdown(
        f"""
        <div class="ucn-section-title">Vista previa: {esc(archivo.name)}</div>
        <div class="ucn-table-wrap">
            <table class="ucn-table">
                <thead>
                    <tr>
                        <th>Fila</th><th>RUT</th><th>Nombre</th><th>Correo</th><th>Asignatura</th>
                        <th>Paralelo</th><th>Docente</th><th>Inicio</th><th>Término</th><th>Validación</th>
                    </tr>
                </thead>
                <tbody>{filas_html}</tbody>
            </table>
        </div>
        """,
        unsafe_allow_html=True,
    )

    n_val = len(filas_validas)
    n_err = len(vista_previa) - n_val
    b1, b2, _ = st.columns([2.6, 1.5, 5.9], gap="small")

    if es_auto and n_val == 0:
        st.markdown(
            f'<div class="ucn-strip-info">Carga automática: la planilla no tiene filas nuevas válidas '
            f'({n_err} fila(s) omitida(s) por error o porque ya estaban cargadas).</div>',
            unsafe_allow_html=True,
        )
        st.session_state["gs_fuente"] = None  # nada que confirmar: no bloquear la próxima carga automática
    boton_cargar = n_val > 0 and b1.button(f"Cargar {n_val} fila(s) válida(s)", type="primary", use_container_width=True)
    if boton_cargar or (es_auto and n_val > 0):
        mapa_sol = {}
        registros_insert = []
        id_func = st.session_state.usuario["id_funcionario"]
        n_docentes_antes = len(docentes)
        correos_actualizados = set()

        with cargando():
            for item in filas_validas:
                if item["rut_estudiante"] not in mapa_est:
                    supabase.table("dim_estudiante").upsert(
                        {
                            "rut": item["rut_estudiante"],
                            "nombre_estudiante": item["nombre_estudiante"],
                            "nombre_carrera": item["carrera"],
                            "anio_ingreso": date.today().year,
                            "estado_matricula": "Alumno Regular",
                            "email": item["email"],
                        },
                        on_conflict="rut",
                    ).execute()
                    mapa_est[item["rut_estudiante"]] = {"rut": item["rut_estudiante"], "email": item["email"]}
                    correos_actualizados.add(item["rut_estudiante"])
                elif item["rut_estudiante"] not in correos_actualizados:
                    if (mapa_est[item["rut_estudiante"]].get("email") or "").lower() != item["email"]:
                        supabase.table("dim_estudiante").update({"email": item["email"]}).eq(
                            "rut", item["rut_estudiante"]
                        ).execute()
                    correos_actualizados.add(item["rut_estudiante"])

                if item["docente"]:
                    asegurar_docente_y_oferta(
                        item["docente"], periodo_sel, item["id_asignatura"], item["paralelo"], docentes
                    )

                clave_g = (item["rut_estudiante"], item["fecha_entrega"].isoformat())
                if clave_g not in mapa_sol:
                    mapa_sol[clave_g] = obtener_siguiente_numero_solicitud()
                num_sol = mapa_sol[clave_g]

                id_f_ing = asegurar_fecha_en_dim_tiempo(item["fecha_entrega"])

                registros_insert.append(
                    {
                        "numero_solicitud": num_sol,
                        "id_fecha_ingreso": id_f_ing,
                        "id_fecha_resolucion": None,
                        "fecha_inicio_ausencia": item["fecha_inicio"].isoformat(),
                        "fecha_termino_ausencia": item["fecha_termino"].isoformat(),
                        "rut_estudiante": item["rut_estudiante"],
                        "id_asignatura": item["id_asignatura"],
                        "paralelo": item["paralelo"],
                        "estado": "En proceso",  # solo la Jefatura resuelve
                        "periodo": periodo_sel,
                        "id_funcionario": id_func,
                        "dias_tramitacion": None,
                        "cantidad_documentos_adjuntos": 0,  # los antecedentes se añaden después
                        "tipo_documento": "Carga masiva",
                        "nombre_archivo": archivo.name,
                        "observacion_revision": (
                            "Importado desde planilla. Pendiente de resolución de la Jefatura."
                            + (f" La planilla indicaba: {item['estado']}." if item["estado"] != "En proceso" else "")
                        ),
                    }
                )

            try:
                supabase.table("hechos_justificacion").insert(registros_insert).execute()
            except Exception as exc:
                st.markdown(f'<div class="ucn-strip-err">No se cargó la planilla: {esc(mensaje_error_bd(exc))}</div>',
                            unsafe_allow_html=True)
                return

        conteo_carreras = {}
        for item in filas_validas:
            conteo_carreras[item["carrera"]] = conteo_carreras.get(item["carrera"], 0) + 1
        lineas_mail = [
            f"Se cargó la planilla «{archivo.name}» con información nueva" + (" (carga automática desde Google Sheets)." if es_auto else "."),
            f"Período: {periodo_sel}",
            f"Registros cargados: {n_val} · Solicitudes generadas: {len(mapa_sol)}",
        ] + [f"• {car}: {n} registro(s)" for car, n in conteo_carreras.items()] + [
            f"Cargada por: {st.session_state.usuario.get('nombre_funcionario', '')}"
        ]
        ok_mail, msg_mail = enviar_aviso_correo(
            f"Nueva carga de planilla · {n_val} registro(s) · período {periodo_sel}", lineas_mail, list(conteo_carreras.keys())
        )
        st.session_state.aviso_correo = {"ok": ok_mail, "mensaje": msg_mail}

        if fuente_gs and archivo_subido is None:
            if fuente_gs.get("guardado"):
                gs_marcar(id_func, ultima_carga=_ahora_utc().isoformat())
            st.session_state["gs_fuente"] = None
        st.session_state.ultima_carga_confirmada = {
            "auto": es_auto,
            "archivo": archivo.name,
            "periodo": periodo_sel,
            "validas": n_val,
            "errores": n_err,
            "docentes_nuevos": [d["nombre_docente"] for d in docentes[n_docentes_antes:]],
        }
        st.rerun()

    if b2.button("Cancelar", type="secondary", use_container_width=True):
        st.session_state["gs_fuente"] = None
        st.session_state.pagina = "Inicio"
        st.rerun()

# ==============================================================================
# PANTALLA 06: GENERAR REPORTE (EXCEL FORMATEADO .XLSX + .CSV)
# ==============================================================================
def render_generar_reporte():
    df = filtrar_por_carrera_usuario(cargar_hechos_detallados(), st.session_state.usuario)
    _, _, _, ofertas = cargar_catalogos()
    periodos_opc = obtener_periodos_dinamicos(df, ofertas)

    total_sol = df["numero_solicitud"].nunique() if not df.empty else 0
    en_proc = df[df["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df.empty else 0

    render_topbar("Volver")

    carrera_usuario = carrera_del_usuario(st.session_state.usuario)
    subtitulo_rep = (
        f"Inasistencias justificadas · {carrera_usuario}"
        if carrera_usuario
        else "Inasistencias justificadas del período seleccionado."
    )
    filtros_guardados = st.session_state.rep_filtros
    idx_per = periodos_opc.index(filtros_guardados["periodo"]) if filtros_guardados["periodo"] in periodos_opc else 0
    idx_est = ESTADOS_OFICIALES.index(filtros_guardados["estado"]) if filtros_guardados["estado"] in ESTADOS_OFICIALES else 1

    if not st.session_state.reporte_listo:
        render_banner("Generar reporte", subtitulo_rep)
        render_eciem_nav_pills(total_sol, en_proc)
        c1, c2, _ = st.columns(3, gap="medium")
        with c1:
            periodo_sel = st.selectbox("Período académico", periodos_opc, index=idx_per)
        with c2:
            estado_sel = st.selectbox("Estado actual", ESTADOS_OFICIALES, index=idx_est)
        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
    else:
        periodo_sel = filtros_guardados["periodo"]
        estado_sel = filtros_guardados["estado"]
        render_banner("Reporte listo", subtitulo_rep)
        render_eciem_nav_pills(total_sol, en_proc)
        st.markdown(
            f'<div class="ucn-strip-ok">📊 inasistencias_{esc(periodo_sel)}.xlsx · Listo para descargar</div>',
            unsafe_allow_html=True,
        )

    if df.empty:
        st.markdown('<div class="ucn-strip-info">No hay registros disponibles para generar reportes.</div>', unsafe_allow_html=True)
        return

    df_rep = df[(df["periodo"] == periodo_sel) & (df["estado"] == estado_sel)].copy()
    if carrera_usuario:
        df_rep = df_rep[df_rep["nombre_carrera"].str.strip().str.lower() == carrera_usuario.strip().lower()]

    if df_rep.empty:
        st.markdown('<div class="ucn-strip-warn">No existen registros para los filtros seleccionados.</div>', unsafe_allow_html=True)
        if st.session_state.reporte_listo and st.button("Cambiar filtros", type="secondary"):
            st.session_state.reporte_listo = False
            st.rerun()
        return

    df_rep = df_rep.sort_values(["numero_solicitud", "nombre_asignatura", "paralelo"])

    filas_html = []
    for _, r in df_rep.iterrows():
        filas_html.append(
            f"<tr>"
            f"<td><span class='ucn-sol-id'>#{esc(r['numero_solicitud'])}</span></td>"
            f"<td><strong>{esc(r['nombre_estudiante'])}</strong></td>"
            f"<td>{esc(r['rut_estudiante'])}</td>"
            f"<td>{esc(r['nombre_asignatura'])}</td>"
            f"<td><strong>{esc(r['paralelo'])}</strong></td>"
            f"<td>{esc(r['fecha_inicio_ausencia'].strftime('%d/%m/%Y'))}</td>"
            f"<td>{esc(r['fecha_termino_ausencia'].strftime('%d/%m/%Y'))}</td>"
            f"<td>{esc(r['dias_ausencia'])}</td>"
            f"<td>{badge_estado_html(r['estado'])}</td>"
            f"</tr>"
        )

    st.markdown(
        f"""
        <div class="ucn-table-wrap">
            <table class="ucn-table">
                <thead>
                    <tr>
                        <th>Solicitud</th><th>Estudiante</th><th>RUT</th><th>Asignatura</th><th>Paralelo</th>
                        <th>Desde</th><th>Hasta</th><th>Días</th><th>Estado</th>
                    </tr>
                </thead>
                <tbody>{''.join(filas_html)}</tbody>
            </table>
        </div>
        <div class="ucn-summary-bar">
            <span>{len(df_rep)} detalles</span>
            <span>{df_rep['numero_solicitud'].nunique()} solicitudes</span>
            <span>{df_rep['rut_bd'].nunique()} estudiantes</span>
            <span>{int(df_rep['dias_ausencia'].sum())} días totales</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Docente de cada curso (período + asignatura + paralelo) según la oferta docente
    docente_por_curso = {
        (str(o["periodo"]), int(o["id_asignatura"]), str(o["paralelo"]).strip().upper()):
            (o.get("dim_docente") or {}).get("nombre_docente") or "Sin docente asignado"
        for o in ofertas
    }

    df_export = pd.DataFrame(
        {
            "Solicitud": df_rep["numero_solicitud"],
            "Estudiante": df_rep["nombre_estudiante"],
            "RUT": df_rep["rut_estudiante"],
            "Carrera": df_rep["nombre_carrera"],
            "Asignatura": df_rep["nombre_asignatura"],
            "Docente": df_rep.apply(
                lambda r: docente_por_curso.get(
                    (str(r["periodo"]), int(r["id_asignatura"]), str(r["paralelo"]).strip().upper()), "Sin docente asignado"
                ),
                axis=1,
            ),
            "Desde": df_rep["fecha_inicio_ausencia"].apply(lambda d: d.strftime("%d/%m/%Y")),
            "Hasta": df_rep["fecha_termino_ausencia"].apply(lambda d: d.strftime("%d/%m/%Y")),
            "Días": df_rep["dias_ausencia"],
            "Estado": df_rep["estado"],
        }
    )

    xlsx_bytes = generar_excel_institucional(
        df_export,
        f"REPORTE DE INASISTENCIAS · ECIEM UCN (PERÍODO {periodo_sel})",
        f"Carrera: {carrera_usuario or 'Todas'}   |   Estado: {estado_sel}   |   Generado el {date.today().strftime('%d/%m/%Y')}",
    )
    csv_bytes = df_export.to_csv(index=False, sep=";").encode("utf-8-sig")

    if not st.session_state.reporte_listo:
        b1, _ = st.columns([2.2, 7.8])
        if b1.button("Preparar reporte", type="primary", use_container_width=True):
            st.session_state.rep_filtros = {
                "periodo": periodo_sel,
                "estado": estado_sel,
            }
            st.session_state.reporte_listo = True
            st.rerun()
    else:
        b1, b2, b3, _ = st.columns([2.5, 1.9, 1.9, 3.7], gap="small")
        b1.download_button(
            label="📥 Descargar Excel (.xlsx)",
            data=xlsx_bytes,
            file_name=f"inasistencias_{periodo_sel}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )
        b2.download_button(
            label="Descargar .csv",
            data=csv_bytes,
            file_name=f"inasistencias_{periodo_sel}.csv",
            mime="text/csv",
            type="secondary",
            use_container_width=True,
        )
        if b3.button("Cambiar filtros", type="secondary", use_container_width=True):
            st.session_state.reporte_listo = False
            st.rerun()

# ==============================================================================
# PANTALLA 07: GESTIÓN DE DOCENTES (SECRETARÍA)
# ==============================================================================
def render_gestion_docentes():
    if st.session_state.usuario["rol"] != "Secretaría":
        st.session_state.pagina = "Inicio"
        st.rerun()

    df_all = cargar_hechos_detallados()
    asignaturas, estudiantes, docentes, ofertas = cargar_catalogos()
    periodos_opc = obtener_periodos_dinamicos(df_all, ofertas)

    total_sol = df_all["numero_solicitud"].nunique() if not df_all.empty else 0
    en_proc = df_all[df_all["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df_all.empty else 0

    # Curso (período, asignatura, paralelo) -> docente que lo dicta, para evitar choques
    curso_ocupado = {
        (str(o["periodo"]), int(o["id_asignatura"]), str(o["paralelo"]).strip().upper()): int(o["id_docente"])
        for o in ofertas
    }
    nombre_docente_id = {int(d["id_docente"]): d["nombre_docente"] for d in docentes}
    nombre_asig_id = {int(a["id_asignatura"]): a["nombre_asignatura"] for a in asignaturas}

    render_topbar("Inicio")
    render_banner("Docentes", "Administra las cuentas docentes y sus asignaturas. Las cuentas nuevas se crean al autorizar una solicitud.")
    render_eciem_nav_pills(total_sol, en_proc)

    # ---- LISTADO DE DOCENTES (TABLA) ----
    st.markdown('<div class="ucn-section-title">Docentes registrados</div>', unsafe_allow_html=True)
    if docentes:
        pendientes_datos = [d for d in docentes if docente_pendiente(d)]
        completos = [d for d in docentes if not docente_pendiente(d)]
        n_act = sum(1 for d in docentes if d.get("activo"))
        ids_activables = [int(d["id_docente"]) for d in completos if not d.get("activo")]
        n_inact = len(ids_activables)
        if pendientes_datos:
            st.markdown(
                f'<div class="ucn-strip-warn">⏳ {len(pendientes_datos)} docente(s) se crearon automáticamente desde '
                f'solicitudes o planillas y esperan sus datos: {esc(", ".join(d["nombre_docente"] for d in pendientes_datos))}. '
                f'Selecciónalos abajo, pulsa «Editar cuenta» y completa su correo para activarlos (o autoriza su solicitud de acceso).</div>',
                unsafe_allow_html=True,
            )
        msg_masivo = st.session_state.pop("msg_docentes_masivo", None)
        if msg_masivo:
            clase = "ucn-strip-ok" if msg_masivo["ok"] else "ucn-strip-err"
            st.markdown(f'<div class="{clase}">{esc(msg_masivo["texto"])}</div>', unsafe_allow_html=True)

        pendiente = st.session_state.get("docentes_masivo_pend")  # True = activar, False = desactivar
        if pendiente is None:
            ma1, ma2, ma3 = st.columns([1.6, 1.6, 4.0], gap="small", vertical_alignment="center")
            if ma1.button(f"✓ Activar todos ({n_inact})", type="secondary", use_container_width=True,
                          key="doc_activar_todos", disabled=n_inact == 0):
                st.session_state["docentes_masivo_pend"] = True
                st.rerun()
            if ma2.button(f"✗ Desactivar todos ({n_act})", type="secondary", use_container_width=True,
                          key="doc_desactivar_todos", disabled=n_act == 0):
                st.session_state["docentes_masivo_pend"] = False
                st.rerun()
            ma3.caption(
                f"{n_act} activo(s) · {len(completos) - n_act + sum(1 for d in pendientes_datos if d.get('activo'))} inactivo(s)"
                + (f" · {len(pendientes_datos)} pendiente(s) de datos (no se activan en masa)" if pendientes_datos else "")
            )
        else:
            accion_txt = "activar" if pendiente else "desactivar"
            aviso_extra = "" if pendiente else " Ningún docente podrá iniciar sesión hasta que se reactive su cuenta."
            st.markdown(
                f'<div class="ucn-strip-warn">¿Confirmas {accion_txt} a '
                f'{n_inact if pendiente else n_act} docente(s)?{aviso_extra}</div>',
                unsafe_allow_html=True,
            )
            cf1, cf2, _ = st.columns([1.6, 1.2, 4.4], gap="small")
            if cf1.button(f"Sí, {accion_txt} todos", type="primary", use_container_width=True, key="doc_masivo_si"):
                try:
                    if pendiente:
                        # Solo cuentas con datos completos: las pendientes no tienen correo ni contraseña reales
                        supabase.table("dim_docente").update({"activo": True}).in_("id_docente", ids_activables).execute()
                        texto_ok = f"✓ Se activaron {len(ids_activables)} docente(s)."
                    else:
                        supabase.table("dim_docente").update({"activo": False}).gt("id_docente", 0).execute()
                        texto_ok = "✓ Todos los docentes quedaron inactivos."
                    st.session_state["msg_docentes_masivo"] = {"ok": True, "texto": texto_ok}
                except Exception as exc:
                    st.session_state["msg_docentes_masivo"] = {
                        "ok": False, "texto": f"No se pudo actualizar a los docentes ({type(exc).__name__}).",
                    }
                st.session_state.pop("docentes_masivo_pend", None)
                st.rerun()
            if cf2.button("Cancelar", type="secondary", use_container_width=True, key="doc_masivo_no"):
                st.session_state.pop("docentes_masivo_pend", None)
                st.rerun()

        filas_doc = []
        for d in sorted(docentes, key=lambda x: x["nombre_docente"]):
            mis_ofertas = [o for o in ofertas if int(o["id_docente"]) == int(d["id_docente"])]
            nombres_asig = []
            for o in mis_ofertas:
                a = next((a for a in asignaturas if a["id_asignatura"] == o["id_asignatura"]), None)
                if a:
                    nombres_asig.append(a.get("nombre_asignatura", "?"))
            asig_txt = ", ".join(nombres_asig[:3])
            if len(nombres_asig) > 3:
                asig_txt += f" (+{len(nombres_asig) - 3})"
            if not asig_txt:
                asig_txt = "—"
            filas_doc.append(
                f"<tr>"
                f"<td><strong>{esc(d['nombre_docente'])}</strong></td>"
                f"<td>{esc(d['email'])}</td>"
                f"<td>{esc(asig_txt)}</td>"
                f"<td>{'⏳ Pendiente de datos' if docente_pendiente(d) else ('✓ Activo' if d.get('activo') else '✗ Inactivo')}</td>"
                f"</tr>"
            )
        st.markdown(
            f"""
            <div class="ucn-table-wrap">
                <table class="ucn-table">
                    <thead>
                        <tr><th>Nombre</th><th>Correo</th><th>Asignaturas</th><th>Estado</th></tr>
                    </thead>
                    <tbody>{''.join(filas_doc)}</tbody>
                </table>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

        # ---- SELECTOR DE DOCENTE PARA MODIFICAR ----
        st.markdown('<div class="ucn-section-title">Seleccionar docente para editar</div>', unsafe_allow_html=True)
        opciones_doc = {int(d["id_docente"]): f"{d['nombre_docente']} · {d['email']}" for d in docentes}
        doc_sel_id = st.selectbox(
            "Seleccionar docente",
            options=list(opciones_doc.keys()),
            format_func=lambda x: opciones_doc[x],
            key="gd_doc_sel",
        )
        doc_sel = next((d for d in docentes if int(d["id_docente"]) == int(doc_sel_id)), None)
        mis_ofertas = [o for o in ofertas if int(o["id_docente"]) == int(doc_sel_id)] if doc_sel else []
        n_asig = len(mis_ofertas)
        st.markdown(
            f"**{esc(doc_sel['nombre_docente'])}** · {esc(doc_sel['email'])} · "
            f"{n_asig} asignatura(s) · "
            f"{'⏳ Pendiente de datos' if docente_pendiente(doc_sel) else ('✓ Activo' if doc_sel.get('activo') else '✗ Inactivo')}"
        )
        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

        # ---- ACCIONES SOBRE EL DOCENTE SELECCIONADO ----
        st.markdown('<div class="ucn-section-title">Acciones sobre el docente</div>', unsafe_allow_html=True)
        if st.button("Editar cuenta", key=f"edit_doc_{doc_sel_id}", type="secondary"):
            st.session_state["edit_doc_id"] = int(doc_sel["id_docente"])
            st.session_state["edit_doc_nombre"] = doc_sel["nombre_docente"]
            st.session_state["edit_doc_email"] = "" if docente_pendiente(doc_sel) else doc_sel["email"]
            st.session_state["edit_doc_pendiente"] = docente_pendiente(doc_sel)
            # Al completar una cuenta pendiente, por defecto queda activa
            st.session_state["edit_doc_activo"] = bool(doc_sel.get("activo", True)) or docente_pendiente(doc_sel)
            st.rerun()

    else:
        st.info("No hay docentes registrados.")

    # ---- MENSAJES DE RESULTADO ----
    if st.session_state.get("msg_ok"):
        st.markdown(f'<div class="ucn-strip-ok">✓ {esc(st.session_state["msg_ok"])}</div>', unsafe_allow_html=True)
        del st.session_state["msg_ok"]
    if st.session_state.get("msg_err"):
        st.markdown(f'<div class="ucn-strip-err">✗ {esc(st.session_state["msg_err"])}</div>', unsafe_allow_html=True)
        del st.session_state["msg_err"]

    # ---- FORMULARIO DE EDICIÓN DE CUENTA ----
    if st.session_state.get("edit_doc_id"):
        ed_id = st.session_state["edit_doc_id"]
        with st.container(border=True):
            st.markdown(
                f"""
                <div style="font-size:20px;font-weight:700;color:#003A70;margin-bottom:4px;">Editar cuenta: {esc(st.session_state['edit_doc_nombre'])}</div>
                """,
                unsafe_allow_html=True,
            )
            ec1, ec2 = st.columns(2, gap="medium")
            with ec1:
                nuevo_nombre = st.text_input("Nombre completo", value=st.session_state["edit_doc_nombre"], key="edit_nombre")
                nuevo_email = st.text_input("Correo institucional", value=st.session_state["edit_doc_email"], key="edit_email",
                                            placeholder="nombre.apellido@ucn.cl")
            with ec2:
                es_pend = st.session_state.get("edit_doc_pendiente", False)
                nuevo_pass = st.text_input(
                    "Contraseña (obligatoria, mínimo 6 caracteres)" if es_pend else "Nueva contraseña (dejar vacío para no cambiar)",
                    type="password", key="edit_pass", placeholder="••••••",
                )
                nuevo_activo = st.checkbox("Cuenta activa", value=st.session_state["edit_doc_activo"], key="edit_activo")
            if es_pend:
                st.markdown(
                    '<div class="ucn-strip-info">⏳ Esta cuenta se creó automáticamente. Ingresa su correo institucional '
                    'y una contraseña para que el docente pueda iniciar sesión.</div>',
                    unsafe_allow_html=True,
                )

            # Inicializar estado de cambios pendientes
            if f"edit_del_asigs_{ed_id}" not in st.session_state:
                st.session_state[f"edit_del_asigs_{ed_id}"] = []

            # ---- GESTIÓN DE ASIGNATURAS DENTRO DE LA EDICIÓN ----
            mis_ofertas_edit = [o for o in ofertas if int(o["id_docente"]) == int(ed_id)]
            asig_ids_asociadas = {int(o["id_asignatura"]) for o in mis_ofertas_edit}
            asig_disponibles = [a for a in asignaturas if a["id_asignatura"] not in asig_ids_asociadas]

            st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
            st.markdown("**Asignaturas asociadas**")
            if mis_ofertas_edit:
                for o in mis_ofertas_edit:
                    a_nombre = next((a.get("nombre_asignatura", "?") for a in asignaturas if a["id_asignatura"] == o["id_asignatura"]), "?")
                    a_codigo = next((a.get("codigo_asignatura", "") for a in asignaturas if a["id_asignatura"] == o["id_asignatura"]), "")
                    ca1, ca2 = st.columns([4, 1], gap="small")
                    ca1.markdown(f"• {a_nombre} ({a_codigo}) · Par. {o.get('paralelo', 'A')}")
                    del_ids = st.session_state[f"edit_del_asigs_{ed_id}"]
                    if int(o["id_oferta"]) in del_ids:
                        ca1.markdown(f"~~• {a_nombre} ({a_codigo}) · Par. {o.get('paralelo', 'A')}~~ · *se quitará al guardar*")
                        if ca2.button("Deshacer", key=f"edit_undo_asig_{o['id_oferta']}", type="secondary"):
                            del_ids.remove(int(o["id_oferta"]))
                            st.rerun()
                    elif ca2.button("Eliminar", key=f"edit_del_asig_{o['id_oferta']}", type="secondary"):
                        del_ids.append(int(o["id_oferta"]))
                        st.rerun()
            else:
                st.caption("Sin asignaturas asociadas.")

            st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
            st.markdown("**Agregar asignaturas**")
            if asig_disponibles:
                asig_agregar = st.multiselect(
                    "Selecciona asignaturas para agregar",
                    options=[a["id_asignatura"] for a in asig_disponibles],
                    format_func=lambda x: next(f"{a.get('nombre_asignatura','')} ({a.get('codigo_asignatura','')}) - {a.get('carrera','')}" for a in asig_disponibles if a["id_asignatura"] == x),
                    key=f"edit_asig_add_{ed_id}",
                )
            else:
                asig_agregar = []
                st.caption("Todas las asignaturas ya están asociadas.")

            ecb1, ecb2, ecb3, _ = st.columns([1.5, 1.5, 1.5, 7], gap="small")
            if ecb1.button("Guardar cambios", type="primary", key="edit_guardar"):
                errores = []
                if not nuevo_nombre.strip():
                    errores.append("Ingresa el nombre completo.")
                if not validar_email(nuevo_email.strip().lower()):
                    errores.append("Ingresa un correo electrónico válido.")
                if any(d["email"].lower() == nuevo_email.strip().lower() and int(d["id_docente"]) != ed_id for d in docentes):
                    errores.append("Ya existe otro docente con ese correo.")
                if nuevo_email.strip().lower().endswith("@" + DOMINIO_DOCENTE_PENDIENTE):
                    errores.append("Ingresa el correo institucional real del docente.")
                if st.session_state.get("edit_doc_pendiente") and len(nuevo_pass) < 6:
                    errores.append("Define una contraseña de al menos 6 caracteres para el docente.")
                elif nuevo_pass.strip() and len(nuevo_pass) < 6:
                    errores.append("La contraseña debe tener al menos 6 caracteres.")
                per_add = periodos_opc[0] if periodos_opc else ""
                for a in st.session_state.get(f"edit_asig_add_{ed_id}", []):
                    otro = curso_ocupado.get((per_add, int(a), "A"))
                    if otro is not None and otro != int(ed_id):
                        errores.append(f"{nombre_asig_id.get(int(a), a)} (Par. A, {per_add}) ya lo dicta "
                                       f"{nombre_docente_id.get(otro, 'otro docente')}.")
                if errores:
                    for e in errores:
                        st.markdown(f'<div class="ucn-strip-err">{esc(e)}</div>', unsafe_allow_html=True)
                else:
                    try:
                        # 1. Eliminar asignaturas marcadas
                        del_ids = st.session_state.get(f"edit_del_asigs_{ed_id}", [])
                        for id_oferta in del_ids:
                            try:
                                supabase.table("oferta_docente").delete().eq("id_oferta", int(id_oferta)).execute()
                            except Exception as exc:
                                st.session_state["msg_err"] = f"Error eliminando asignatura ({type(exc).__name__})."
                                st.rerun()
                        # Limpiar estado de eliminaciones pendientes
                        st.session_state[f"edit_del_asigs_{ed_id}"] = []

                        # 2. Actualizar datos del docente
                        upd = {"nombre_docente": nuevo_nombre.strip(), "email": nuevo_email.strip().lower(), "activo": bool(nuevo_activo)}
                        if nuevo_pass.strip():
                            upd["contrasena"] = nuevo_pass
                        supabase.table("dim_docente").update(upd).eq("id_docente", ed_id).execute()
                        st.session_state["msg_ok"] = f"Cuenta de {nuevo_nombre} actualizada."

                        # 3. Agregar asignaturas seleccionadas
                        asig_a_agregar = st.session_state.get(f"edit_asig_add_{ed_id}", [])
                        for id_asig in asig_a_agregar:
                            try:
                                supabase.table("oferta_docente").insert({
                                    "periodo": periodos_opc[0] if periodos_opc else "",
                                    "id_asignatura": int(id_asig),
                                    "paralelo": "A",
                                    "id_docente": int(ed_id),
                                }).execute()
                            except Exception as exc:
                                st.session_state["msg_err"] = f"Error agregando asignatura ({type(exc).__name__})."
                                st.rerun()

                        st.session_state["edit_doc_id"] = None
                        st.rerun()
                    except Exception as exc:
                        st.session_state["msg_err"] = f"No se pudo actualizar ({type(exc).__name__})."
                        st.rerun()
            if ecb2.button("Eliminar profesor", type="secondary", key="edit_eliminar"):
                st.session_state["confirmar_eliminar_docente"] = int(ed_id)
                st.rerun()
            if st.session_state.get("confirmar_eliminar_docente") == int(ed_id):
                st.markdown(
                    f'<div class="ucn-strip-warn">¿Eliminar definitivamente a {esc(st.session_state["edit_doc_nombre"])} '
                    f'y sus {len(mis_ofertas_edit)} asignatura(s)? Esta acción no se puede deshacer.</div>',
                    unsafe_allow_html=True,
                )
                cz1, cz2, _ = st.columns([1.6, 1.2, 4.4], gap="small")
                confirmar_elim = cz1.button("Sí, eliminar", type="primary", key="edit_eliminar_si", use_container_width=True)
                if cz2.button("No eliminar", type="secondary", key="edit_eliminar_no", use_container_width=True):
                    st.session_state.pop("confirmar_eliminar_docente", None)
                    st.rerun()
            else:
                confirmar_elim = False
            if confirmar_elim:
                st.session_state.pop("confirmar_eliminar_docente", None)
                try:
                    # Eliminar todas las asignaturas asociadas
                    for o in mis_ofertas_edit:
                        supabase.table("oferta_docente").delete().eq("id_oferta", int(o["id_oferta"])).execute()
                    supabase.table("dim_docente").delete().eq("id_docente", int(ed_id)).execute()
                    st.session_state["msg_ok"] = f"Profesor {st.session_state['edit_doc_nombre']} eliminado."
                    st.session_state["edit_doc_id"] = None
                    st.rerun()
                except Exception as exc:
                    st.session_state["msg_err"] = f"No se pudo eliminar el profesor ({type(exc).__name__})."
                    st.rerun()
            if ecb3.button("Cancelar", type="secondary", key="edit_cancelar"):
                st.session_state.pop(f"edit_del_asigs_{ed_id}", None)
                st.session_state.pop(f"edit_asig_add_{ed_id}", None)
                st.session_state.pop("confirmar_eliminar_docente", None)
                st.session_state["edit_doc_id"] = None
                st.rerun()


# ==============================================================================
# SOLICITUDES DE ACCESO DOCENTE · VISTA DE SECRETARÍA
# ==============================================================================
def aprobar_solicitud_acceso(sol: dict, vinculo_id, items_aut: list, docentes: list, ofertas: list, id_func):
    """Crea o activa la cuenta del docente, le asigna los cursos autorizados y cierra la solicitud.
    Devuelve (ok, texto, omitidas)."""
    correo = str(sol["email"]).strip().lower()
    for d in docentes:
        if str(d["email"]).strip().lower() == correo and int(d["id_docente"]) != int(vinculo_id or -1):
            return False, "Ya existe otra cuenta docente con ese correo. Vincula la solicitud a esa cuenta.", []
    try:
        if vinculo_id:
            supabase.table("dim_docente").update({"email": correo, "activo": True}).eq("id_docente", int(vinculo_id)).execute()
            id_doc = int(vinculo_id)
        else:
            ins = supabase.table("dim_docente").insert({
                "nombre_docente": str(sol["nombre_docente"]).strip(),
                "email": correo,
                "contrasena": uuid.uuid4().hex,  # no se usa: el acceso es con Google
                "activo": True,
            }).execute()
            id_doc = int(ins.data[0]["id_docente"])
    except Exception as exc:
        return False, mensaje_error_bd(exc), []

    ocupado = {(str(o["periodo"]), int(o["id_asignatura"]), str(o["paralelo"]).strip().upper()): int(o["id_docente"]) for o in ofertas}
    omitidas = []
    for it in items_aut:
        clave = (str(it["periodo"]), int(it["id_asignatura"]), str(it["paralelo"]).strip().upper())
        dueno = ocupado.get(clave)
        if dueno == id_doc:
            continue
        if dueno is not None:
            omitidas.append(clave)
            continue
        try:
            supabase.table("oferta_docente").insert({
                "periodo": clave[0], "id_asignatura": clave[1], "paralelo": clave[2], "id_docente": id_doc,
            }).execute()
        except Exception:
            omitidas.append(clave)
    try:
        supabase.table(TABLA_SOLICITUDES).update({
            "estado": "Aprobada",
            "resuelta_en": datetime.now(ZoneInfo("America/Santiago")).isoformat(),
            "resuelta_por": int(id_func),
        }).eq("id_solicitud", sol["id_solicitud"]).execute()
    except Exception as exc:
        return False, f"La cuenta quedó lista, pero no se pudo cerrar la solicitud: {mensaje_error_bd(exc)}", omitidas
    _docente_por_correo.clear()
    contar_solicitudes_pendientes.clear()
    return True, "Solicitud aprobada.", omitidas

def render_solicitudes_acceso():
    if st.session_state.usuario["rol"] != "Secretaría":
        st.session_state.pagina = "Inicio"
        st.rerun()

    df_all = cargar_hechos_detallados()
    asignaturas, _est, docentes, ofertas = cargar_catalogos()
    total_sol = df_all["numero_solicitud"].nunique() if not df_all.empty else 0
    en_proc = df_all[df_all["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df_all.empty else 0
    nombre_asig = {int(a["id_asignatura"]): a["nombre_asignatura"] for a in asignaturas}
    curso_ocupado = {(str(o["periodo"]), int(o["id_asignatura"]), str(o["paralelo"]).strip().upper()): int(o["id_docente"]) for o in ofertas}
    nombre_doc = {int(d["id_docente"]): d["nombre_docente"] for d in docentes}

    render_topbar("Inicio")
    render_banner("Solicitudes de acceso docente",
                  "Autoriza o rechaza a los docentes que entraron con Google y aún no tienen cuenta.", tag="Docentes")
    render_eciem_nav_pills(total_sol, en_proc)

    aviso = st.session_state.pop("msg_solicitud_acceso", None)
    if aviso:
        clase = "ucn-strip-ok" if aviso["ok"] else "ucn-strip-err"
        st.markdown(f'<div class="{clase}">{esc(aviso["texto"])}</div>', unsafe_allow_html=True)
        if aviso.get("correo"):
            ok_c, msg_c = aviso["correo"]
            st.markdown(f'<div class="{"ucn-strip-ok" if ok_c else "ucn-strip-warn"}">{"✉️" if ok_c else "⚠️"} {esc(msg_c)}</div>',
                        unsafe_allow_html=True)

    try:
        pend = supabase.table(TABLA_SOLICITUDES).select("*").eq("estado", "Pendiente").order("id_solicitud").execute().data or []
        hist = (supabase.table(TABLA_SOLICITUDES).select("*").neq("estado", "Pendiente")
                .order("id_solicitud", desc=True).limit(15).execute().data or [])
    except Exception as exc:
        st.markdown(f'<div class="ucn-strip-err">No se pudo leer la tabla de solicitudes ({esc(type(exc).__name__)}). '
                    f'¿Ya ejecutaste el SQL «{esc(TABLA_SOLICITUDES)}» en Supabase?</div>', unsafe_allow_html=True)
        return

    st.markdown(f'<div class="ucn-section-title">Pendientes ({len(pend)})</div>', unsafe_allow_html=True)
    if not pend:
        st.markdown('<div class="ucn-strip-info">No hay solicitudes pendientes.</div>', unsafe_allow_html=True)

    for sol in pend:
        sid = int(sol["id_solicitud"])
        correo = str(sol["email"]).strip().lower()
        items = list(sol.get("asignaturas") or [])
        with st.container(border=True):
            st.markdown('<span class="ucn-solid-card"></span>', unsafe_allow_html=True)
            st.markdown(
                f'<div style="font-size:18px;font-weight:700;color:#003A70;">{esc(sol["nombre_docente"])}</div>'
                f'<div style="font-size:13.5px;color:#475569;margin-bottom:8px;">{esc(correo)} · enviada el {esc(_fecha_corta(sol.get("creada_en")))}</div>',
                unsafe_allow_html=True,
            )
            # cuenta existente a la que se puede vincular (evita duplicar docentes creados desde planillas)
            clave_nom = normalizar_texto_clave(sol["nombre_docente"])
            cands, vistos = [], set()
            def _add(d):
                if int(d["id_docente"]) not in vistos:
                    vistos.add(int(d["id_docente"]))
                    cands.append(d)
            for d in docentes:
                if str(d["email"]).strip().lower() == correo:
                    _add(d)
            for d in docentes:
                if normalizar_texto_clave(d["nombre_docente"]) == clave_nom:
                    _add(d)
            for d in docentes:
                if docente_pendiente(d):
                    _add(d)
            def _etq_corta(it):
                return f"{nombre_asig.get(int(it['id_asignatura']), it['id_asignatura'])} · Par. {str(it['paralelo']).strip().upper()} · {it['periodo']}"
            st.markdown(
                '<div style="font-size:13.5px;color:#475569;margin-bottom:6px;"><strong>Solicita:</strong> '
                + esc("; ".join(_etq_corta(it) for it in items)) + '</div>',
                unsafe_allow_html=True,
            )
            decision = st.radio("Resolución", ["Autorizar", "Rechazar"], index=None, horizontal=True, key=f"sol_dec_{sid}")

            vinculo = 0  # 0 = crear docente nuevo
            if decision == "Autorizar":
                # El selector de cuenta solo aparece si hay una cuenta existente a la que vincular
                if cands:
                    opc = [0] + [int(d["id_docente"]) for d in cands]
                    def _fmt(x, cands=cands):
                        if x == 0:
                            return "Crear docente nuevo"
                        d = next(d for d in cands if int(d["id_docente"]) == x)
                        extra = " (pendiente de datos)" if docente_pendiente(d) else ("" if d.get("activo", True) else " (inactivo)")
                        return f"Vincular a: {d['nombre_docente']} · {d['email']}{extra}"
                    defecto = int(cands[0]["id_docente"]) if (
                        str(cands[0]["email"]).strip().lower() == correo or normalizar_texto_clave(cands[0]["nombre_docente"]) == clave_nom) else 0
                    vinculo = st.selectbox("Cuenta docente", opc, index=opc.index(defecto), format_func=_fmt, key=f"sol_vin_{sid}")

                def _etq(i, items=items, vinculo=vinculo):
                    it = items[i]
                    clave = (str(it["periodo"]), int(it["id_asignatura"]), str(it["paralelo"]).strip().upper())
                    txt = _etq_corta(it)
                    dueno = curso_ocupado.get(clave)
                    if dueno is not None and dueno != int(vinculo or -1):
                        txt += f"  ⚠ ya lo dicta {nombre_doc.get(dueno, 'otro docente')}"
                    return txt
                aut = st.multiselect("Asignaturas a autorizar", options=list(range(len(items))), default=list(range(len(items))),
                                     format_func=_etq, key=f"sol_aut_{sid}")
            elif decision == "Rechazar":
                motivo = st.text_input("Motivo del rechazo (opcional)", key=f"sol_mot_{sid}")

            confirmar = st.button("Confirmar", type="primary", disabled=decision is None, key=f"sol_conf_{sid}")

        if confirmar and decision == "Autorizar":
            id_func = st.session_state.usuario["id_funcionario"]
            ok, texto, omitidas = aprobar_solicitud_acceso(sol, vinculo or None, [items[i] for i in aut], docentes, ofertas, id_func)
            res = {"ok": ok, "texto": texto}
            if ok:
                if omitidas:
                    res["texto"] = ("Solicitud aprobada. No se asignaron " + str(len(omitidas)) +
                                    " curso(s) porque ya los dicta otro docente; ajústalos en «Docentes».")
                lineas = [
                    f"Hola {sol['nombre_docente']},",
                    "Secretaría autorizó tu acceso al sistema de Gestión de Inasistencias.",
                    f"Ya puedes ingresar con tu cuenta Google institucional ({correo}) en la opción «Docente».",
                    "Asignaturas habilitadas: " + (", ".join(
                        f"{nombre_asig.get(int(items[i]['id_asignatura']), items[i]['id_asignatura'])} (Par. {items[i]['paralelo']})"
                        for i in aut) or "— (Secretaría las asignará)"),
                ]
                res["correo"] = enviar_notificacion_docente(correo, "Tu acceso docente fue autorizado", lineas)
            st.session_state["msg_solicitud_acceso"] = res
            st.rerun()
        if confirmar and decision == "Rechazar":
            try:
                supabase.table(TABLA_SOLICITUDES).update({
                    "estado": "Rechazada",
                    "motivo_rechazo": motivo.strip() or None,
                    "resuelta_en": datetime.now(ZoneInfo("America/Santiago")).isoformat(),
                    "resuelta_por": int(st.session_state.usuario["id_funcionario"]),
                }).eq("id_solicitud", sid).execute()
                contar_solicitudes_pendientes.clear()
                lineas = [f"Hola {sol['nombre_docente']},",
                          "Secretaría no pudo autorizar tu solicitud de acceso docente."]
                if motivo.strip():
                    lineas.append(f"Motivo: {motivo.strip()}")
                lineas.append("Si crees que es un error, contacta a Secretaría o envía una nueva solicitud.")
                st.session_state["msg_solicitud_acceso"] = {
                    "ok": True, "texto": f"Solicitud de {sol['nombre_docente']} rechazada.",
                    "correo": enviar_notificacion_docente(correo, "Tu solicitud de acceso docente fue rechazada", lineas),
                }
            except Exception as exc:
                st.session_state["msg_solicitud_acceso"] = {"ok": False, "texto": f"No se pudo rechazar: {mensaje_error_bd(exc)}"}
            st.rerun()

    if hist:
        st.markdown('<div class="ucn-section-title">Resueltas recientemente</div>', unsafe_allow_html=True)
        filas = "".join(
            f"<tr><td>{esc(h['nombre_docente'])}</td><td>{esc(h['email'])}</td>"
            f"<td>{'✓ Aprobada' if h['estado'] == 'Aprobada' else '✗ Rechazada'}</td>"
            f"<td>{esc(_fecha_corta(h.get('resuelta_en')))}</td></tr>" for h in hist
        )
        st.markdown(
            f'<div class="ucn-table-wrap"><table class="ucn-table"><thead><tr><th>Docente</th><th>Correo</th><th>Resultado</th><th>Fecha</th></tr></thead>'
            f'<tbody>{filas}</tbody></table></div>', unsafe_allow_html=True)
    st.caption("Para quitar el acceso al terminar el período, desactiva las cuentas en «Docentes». "
               "Quien vuelva a necesitar acceso envía una nueva solicitud.")

# ==============================================================================
# ENRUTADOR PRINCIPAL
# ==============================================================================
if st.session_state.usuario is None:
    render_login()
elif st.session_state.usuario["rol"] == "Docente":
    render_portal_docente()
else:
    pagina = st.session_state.pagina
    if pagina == "Inicio":
        render_inicio()
    elif pagina == "Registrar solicitud":
        render_registrar_solicitud()
    elif pagina in ("Consultar solicitudes", "Consultar y revisar"):
        render_consultar_revisar()
    elif pagina == "Cargar planilla":
        render_cargar_planilla()
    elif pagina == "Generar reporte":
        render_generar_reporte()
    elif pagina == "Gestionar docentes":
        render_gestion_docentes()
    elif pagina == "Solicitudes de acceso":
        render_solicitudes_acceso()
