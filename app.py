from __future__ import annotations

import base64
import csv
import difflib
import hashlib
import time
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
import json
from types import SimpleNamespace
from datetime import date, datetime, timedelta, timezone
from email import policy as _policy
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
try:
    import streamlit.components.v1 as components  # deprecado: solo se usa si st.iframe no existe
except Exception:  # pragma: no cover
    components = None
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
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
CARRERA_POR_CORREO = {  # respaldo; manda la carrera guardada en dim_funcionario
    # Cuentas de prueba de la página (entran con contraseña)
    "jc.iicg.cqbo@ucn.cl": "Ingeniería en Información y Control de Gestión",
    "jc.ico.cqbo@ucn.cl": "Ingeniería Comercial",
    # Jefaturas reales (entran con Google). Van al final para que los avisos les lleguen a ellas.
    "natalia.araya@ucn.cl": "Ingeniería en Información y Control de Gestión",
    "aarojas@ucn.cl": "Ingeniería Comercial",
}
CORREOS_JEFATURA_PRUEBA = {"jc.iicg.cqbo@ucn.cl", "jc.ico.cqbo@ucn.cl"}  # nunca reciben avisos

def fila_funcionario(id_funcionario) -> dict:
    """Fila de dim_funcionario (Secretaría / Jefatura); {} si no se puede leer."""
    try:
        filas = supabase.table("dim_funcionario").select("*").eq("id_funcionario", id_funcionario).execute().data
    except Exception:
        return {}
    return dict(filas[0]) if filas else {}

ROLES_CON_CARRERA = ("Secretaría", "Jefatura de Carrera")

# Carrera de cada Secretaría. Para estas cuentas el correo manda sobre lo guardado en dim_funcionario.
CARRERA_SECRETARIA_POR_CORREO = {
    "secretaria.iicg@ucn.cl": "Ingeniería en Información y Control de Gestión",
    "secretaria.ingeco@ucn.cl": "Ingeniería Comercial",
}
CARRERA_SECRETARIA_POR_DEFECTO = "Ingeniería en Información y Control de Gestión"

def carrera_asignada(user: dict):
    """Carrera propia del usuario: la de dim_funcionario o, si no, la de CARRERA_POR_CORREO."""
    user = user or {}
    correo = str(user.get("email", "")).strip().lower()
    if user.get("rol") == "Secretaría":
        return (CARRERA_SECRETARIA_POR_CORREO.get(correo) or user.get("carrera")
                or CARRERA_SECRETARIA_POR_DEFECTO)
    return user.get("carrera") or CARRERA_POR_CORREO.get(correo)

def solo_mi_carrera() -> bool:
    """Estado del interruptor «Solo mi carrera» (encendido al iniciar cada sesión)."""
    return st.session_state.get("solo_mi_carrera", True)

def carrera_del_usuario(user: dict):
    """Carrera por la que se está filtrando ahora (None = se ven las dos)."""
    if (user or {}).get("rol") in ROLES_CON_CARRERA and not solo_mi_carrera():
        return None
    return carrera_asignada(user)

def _cambiar_solo_carrera():
    st.session_state["solo_mi_carrera"] = st.session_state["w_solo_carrera"]

def render_interruptor_carrera(user: dict):
    if user.get("rol") not in ROLES_CON_CARRERA:
        return
    mia = carrera_asignada(user)
    if not mia:
        return
    st.toggle(f"Solo mi carrera: {mia}", value=solo_mi_carrera(), key="w_solo_carrera", on_change=_cambiar_solo_carrera,
              help="Apágalo para atender también la otra carrera, por ejemplo si falta su Jefatura o Secretaría.")
    if not solo_mi_carrera():
        st.caption("Estás viendo y atendiendo las dos carreras.")

# ==============================================================================
# ACCESO CON GOOGLE (OIDC) · MODO PRUEBA: LISTA CERRADA DE CORREOS
# ==============================================================================
# Secretaría y Jefatura entran si su correo está activo en dim_funcionario (ya no hay lista fija).
@st.cache_data(ttl=20, show_spinner=False)
def _perfiles_funcionario(correo: str) -> list:
    try:
        filas = supabase.table("dim_funcionario").select("*").eq("email", correo).execute().data or []
    except Exception:
        return []
    return [f["rol"] for f in filas if f.get("activo") is not False and f.get("rol") in ("Secretaría", "Jefatura de Carrera")]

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
    perfiles = _perfiles_funcionario(correo) if correo else []
    if "Docente" not in perfiles and docente_confirmado(correo):
        perfiles.append("Docente")
    return perfiles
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

def ejecutar_js(html_js: str):
    """Ejecuta HTML/JavaScript invisible en la página (guía Ucnin, clic en filas y tarjetas, cookie del perfil).
    `st.components.v1.html` está deprecado y Streamlit lo retirará: se usa `st.iframe` cuando existe
    (misma función: JavaScript con acceso a la página) y `components.html` solo en versiones antiguas.
    Nunca debe romper la pantalla: si falla, la función se omite."""
    try:
        if hasattr(st, "iframe"):
            st.iframe(html_js, height=1)      # st.iframe no acepta altura 0
        elif components is not None:
            components.html(html_js, height=0)
    except Exception:
        pass

def incrustar_url(url: str, alto: int = 600):
    """Muestra una página (por ejemplo, la vista previa de un PDF) dentro de la app."""
    try:
        if hasattr(st, "iframe"):
            st.iframe(url, height=alto)
        elif components is not None:
            components.iframe(url, height=alto, scrolling=True)
    except Exception:
        pass

def guardar_perfil_en_cookie(perfil: str):
    """Guarda el perfil elegido en una cookie del navegador: al volver de Google la sesión de
    Streamlit se reinicia. Es solo una ayuda: si falla, el acceso se decide por el correo."""
    ejecutar_js(f"<script>try{{window.parent.document.cookie='perfil_login='+encodeURIComponent({perfil!r})+"
                f"'; path=/; max-age=900; SameSite=Lax';}}catch(e){{}}</script>")

def perfil_desde_cookie():
    try:
        p = st.context.cookies.get("perfil_login")
    except Exception:
        return None
    if p:
        from urllib.parse import unquote
        p = unquote(p)
    return p if p in PERFILES_LOGIN else None

def guardar_foto_google(correo: str):
    """Guarda en dim_docente la foto de Google del docente que inicia sesión (columna foto_url)."""
    try:
        foto = str(st.user.get("picture") or "")
        if not foto.startswith("https://") or st.session_state.get("foto_guardada") == correo:
            return
        d = docente_confirmado(correo)
        if d:
            supabase.table("dim_docente").update({"foto_url": foto}).eq("id_docente", d["id_docente"]).execute()
            st.session_state["foto_guardada"] = correo
    except Exception:
        pass  # La foto es opcional: nunca debe impedir el inicio de sesión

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
    if not perfiles_permitidos(correo):
        return correo, "no_autorizado"
    guardar_foto_google(correo)
    return correo, "ok"

ESTADOS_OFICIALES = ["En proceso", "Aceptado", "Rechazado"]

NIVELES_MAPA = {f"Nivel {n} ({n}° Semestre)": n for n in range(1, 11)}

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

def hoy_chile() -> date:
    """Fecha de hoy en Chile (el servidor suele estar en UTC)."""
    try:
        return datetime.now(ZoneInfo("America/Santiago")).date()
    except Exception:
        return date.today()

def periodo_vigente_actual() -> str:
    hoy = hoy_chile()
    sem = 1 if hoy.month <= 7 else 2
    return f"{hoy.year}-{sem}"

def fin_periodo(periodo):
    """Último día del período «AAAA-1» (31 de julio) o «AAAA-2» (31 de diciembre)."""
    m = re.match(r"^(\d{4})-([12])$", str(periodo or "").strip())
    if not m:
        return None
    return date(int(m.group(1)), 7, 31) if m.group(2) == "1" else date(int(m.group(1)), 12, 31)

def periodo_terminado(periodo) -> bool:
    fin = fin_periodo(periodo)
    return fin is not None and hoy_chile() > fin

def aviso_periodo_terminado(periodo) -> str:
    return (f"El período {periodo} terminó el {fin_periodo(periodo).strftime('%d/%m/%Y')}: "
            "ya no admite solicitudes nuevas.")

def obtener_periodos_dinamicos(df_hechos: pd.DataFrame = None, ofertas: list = None) -> list:
    hoy = hoy_chile()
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
/* El texto nunca se recorta: si no cabe en una línea, el botón crece en alto */
html body div.stButton button *,
html body div.stDownloadButton button *,
html body div.stFormSubmitButton button * {
    white-space: normal !important;
    overflow: visible !important;
    text-overflow: clip !important;
    line-height: 1.2 !important;
    word-break: normal !important;
    overflow-wrap: normal !important;
}
html body div.stButton button,
html body div.stDownloadButton button,
html body div.stFormSubmitButton button { height: auto !important; min-height: 42px !important; }
/* Ventanas intermedias: los botones pasan a otra fila antes que partir una palabra */
@media (min-width: 769px) and (max-width: 1200px) {
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker),
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-header-bar),
    html body .stApp div[data-testid="stHorizontalBlock"]:has([class*="st-key-ac_"]):not(:has([data-testid="stHorizontalBlock"])) {
        flex-wrap: wrap !important; row-gap: 10px !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has([class*="st-key-ac_"]):not(:has([data-testid="stHorizontalBlock"])) > div {
        flex: 1 1 auto !important; width: auto !important; min-width: max-content !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) > div {
        flex: 0 0 auto !important; width: auto !important; min-width: max-content !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-header-bar) > div {
        flex: 1 1 0 !important; width: auto !important; min-width: max-content !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-header-bar) > div:first-child {
        flex: 1 0 100% !important; min-width: 100% !important; margin-bottom: 12px !important;
    }
}
html body div.stButton button,
html body div.stDownloadButton button,
html body div.stFormSubmitButton button {
    border-radius: 999px !important;
    min-height: 42px !important;
    height: auto !important;
    font-weight: 600 !important;
    font-size: 13.5px !important;
    padding: 6px 16px !important;
    transition: all 0.16s ease !important;
    box-shadow: none !important;
    margin: 0 !important;
}

html body div.stButton button[kind="primary"],
html body div.stButton button[data-testid="stBaseButton-primary"],
html body div.stDownloadButton button[kind="primary"],
html body div.stDownloadButton button[data-testid="stBaseButton-primary"],
html body div.stFormSubmitButton button,
html body div.stFormSubmitButton button[kind="primary"],
html body div.stFormSubmitButton button[data-testid="stBaseButton-primaryFormSubmit"] {
    background-color: #003A70 !important;
    border: 1px solid #003A70 !important;
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
}
html body div.stButton button[kind="primary"]:hover,
html body div.stButton button[data-testid="stBaseButton-primary"]:hover,
html body div.stDownloadButton button[kind="primary"]:hover,
html body div.stFormSubmitButton button:hover,
html body div.stFormSubmitButton button[data-testid="stBaseButton-primaryFormSubmit"]:hover {
    background-color: #002D72 !important;
    border-color: #002D72 !important;
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
}

html body div.stButton button[kind="secondary"],
html body div.stButton button[data-testid="stBaseButton-secondary"],
html body div.stDownloadButton button[kind="secondary"],
html body div.stFormSubmitButton button[kind="secondary"] {
    background-color: #EEF3F8 !important;
    border: 1px solid #CBD5E1 !important;
    color: #0F172A !important;
    -webkit-text-fill-color: #0F172A !important;
}
html body div.stButton button[kind="secondary"]:hover,
html body div.stButton button[data-testid="stBaseButton-secondary"]:hover {
    background-color: #E1EAF4 !important;
    border-color: #003A70 !important;
    color: #003A70 !important;
    -webkit-text-fill-color: #003A70 !important;
}

/* VENTANAS EMERGENTES (Mi cuenta): claras también con el tema oscuro */
html body div[data-testid="stDialog"] > div:has([role="dialog"]),
html body div[data-testid="stDialog"] [role="dialog"] { background: #FFFFFF !important; color: #1E293B !important;
    border-radius: 20px !important; border-top: 7px solid #003A70; box-shadow: 0 24px 60px rgba(0,20,60,.35) !important; }
html body [role="dialog"] h1, html body [role="dialog"] h2, html body [role="dialog"] [data-testid="stHeading"] *,
html body [role="dialog"] > div:first-child { color: #002D72 !important; }
html body [role="dialog"] button[aria-label="Close"] { color: #5B6676 !important; }
html body [role="dialog"] [data-testid="stWidgetLabel"], html body [role="dialog"] [data-testid="stWidgetLabel"] * {
    background: transparent !important; color: #334155 !important; }
html body [role="dialog"] [data-baseweb="input"] { border: 1px solid #C9D4E5 !important; border-radius: 12px !important;
    overflow: hidden; background: #F8FAFD !important; }
html body [role="dialog"] [data-baseweb="input"] * { background-color: transparent !important; color: #1E293B !important; }
html body [role="dialog"] [data-baseweb="input"]:focus-within { border-color: #E87722 !important;
    box-shadow: 0 0 0 3px rgba(232,119,34,.18); }
html body div[data-testid="stDialog"] section[role="dialog"] { border: 0 !important; box-shadow: none !important; }
html body [role="dialog"] [data-testid="stTextInputRootElement"] { border: 1px solid #C9D4E5 !important; border-radius: 12px !important; }
html body [role="dialog"] [data-testid="stTextInputRootElement"]:focus-within { border-color: #E87722 !important; }
html body [role="dialog"] [data-testid="stTextInputRootElement"] button svg { color: #5B6676 !important; fill: #5B6676 !important; }
.cta-card { display: flex; align-items: center; gap: 14px; padding: 16px; border-radius: 16px; margin-bottom: 12px;
    background: linear-gradient(120deg, #002D72, #003A70 65%, #E87722); }
.cta-card .cta-av { flex: none; width: 52px; height: 52px; line-height: 52px; border-radius: 50%; text-align: center;
    background: #FFFFFF; color: #002D72; font-weight: 700; font-size: 18px; }
.cta-card b { display: block; color: #FFFFFF; font-size: 17px; }
.cta-card small { color: #DCE6F5; font-size: 13px; }
html body [role="dialog"] [data-testid="InputInstructions"] { display: none !important; }
/* Botón de formulario secundario (Cancelar en «Mi cuenta») */
html body div.stFormSubmitButton button[kind="secondaryFormSubmit"],
html body div.stFormSubmitButton button[data-testid="stBaseButton-secondaryFormSubmit"] {
    background-color: #EEF3F8 !important;
    border: 1px solid #CBD5E1 !important;
    color: #0F172A !important;
    -webkit-text-fill-color: #0F172A !important;
}
html body div.stFormSubmitButton button[kind="secondaryFormSubmit"] *,
html body div.stFormSubmitButton button[data-testid="stBaseButton-secondaryFormSubmit"] * {
    color: #0F172A !important;
    -webkit-text-fill-color: #0F172A !important;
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
/* Mismo diseño para todas las tablas (igual que la tabla con botones) */
@media (min-width: 769px) {
html body .ucn-table-wrap { background: #FFFFFF; border: 1px solid #DCE3EE !important; border-radius: 18px;
    padding: 16px; box-shadow: 0 8px 24px rgba(0,45,114,.08); }
html body table.ucn-table { border: none !important; margin: 0 !important; font-size: 13px; }
html body table.ucn-table tr { border: none !important; background: transparent; }
html body table.ucn-table th { background: #F8FAFC; font-size: 11.5px; padding: 14px 12px;
    border-bottom: 1px solid #DCE3EE !important; }
html body table.ucn-table th:first-child { border-radius: 10px 0 0 0; }
html body table.ucn-table th:last-child { border-radius: 0 10px 0 0; }
html body table.ucn-table td { padding: 16px 12px; border-top: none !important; border-bottom: 1px solid #DCE3EE !important; }
html body table.ucn-table tbody tr:last-child td { border-bottom: none !important; }
html body table.ucn-table tbody tr:hover { background: #EEF4FC; }
}
/* Ajustes de la tabla: alineación, separadores y borde suave */
html body div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) {
    border-bottom: 1px solid #DCE3EE; padding: 12px 8px; align-items: center !important;
}
html body div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row):hover { background: #EEF4FC; }
html body div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) [data-testid="stMarkdownContainer"],
html body div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) [data-testid="stMarkdownContainer"] p { margin-bottom: 0 !important; }
html body div[data-testid="stVerticalBlock"]:has(> [data-testid="stHorizontalBlock"] .ucn-grid-head),
html body div[data-testid="stVerticalBlock"]:has(> div > [data-testid="stHorizontalBlock"] .ucn-grid-head) {
    background: #FFFFFF; border-color: #DCE3EE !important; border-radius: 18px !important;
    box-shadow: 0 8px 24px rgba(0,45,114,.08); gap: 0 !important;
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
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) div.stButton button {
    min-height: 34px !important;
    height: auto !important;
    font-size: 12.5px !important;
    padding: 4px 8px !important;
    white-space: nowrap !important;
    min-width: 88px !important;
}
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) div.stButton button p {
    white-space: nowrap !important;
    overflow: visible !important;
    text-overflow: clip !important;
}
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) .ucn-file-link {
    display: inline-block;
    margin: 1px 0;
    word-break: break-all;
}
/* Sin el ícono de enlace que Streamlit agrega a los títulos */
[data-testid="stHeaderActionElements"] { display:none !important; }
/* Logo según el modo */
img.ucn-logo-noche { display:none !important; }
html.ucn-noche img.ucn-logo-noche { display:inline-block !important; }
html.ucn-noche img.ucn-logo-dia { display:none !important; }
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
    div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) [data-testid="stMarkdownContainer"] {
        margin-bottom: 0 !important;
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
    html body div.stButton button,
    html body div.stDownloadButton button,
    html body div.stFormSubmitButton button {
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
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) div.stButton button {
        height: 54px !important;
        min-height: 54px !important;
        padding: 2px 0 !important;
        border-radius: 12px !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) div.stButton button p {
        font-size: 9.5px !important;
        letter-spacing: -0.2px !important;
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
    if "sin_inasistencias_cruzadas" in txt:
        return "Ya existe una solicitud activa de ese estudiante para la misma asignatura en esas fechas."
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
    """Jefatura y Secretaría ven solo su carrera mientras «Solo mi carrera» esté encendido."""
    rol = (user or {}).get("rol")
    if rol not in ROLES_CON_CARRERA or df.empty:
        return df
    if carrera_asignada(user) and not solo_mi_carrera():
        return df
    carrera = carrera_asignada(user)
    if not carrera:  # Secretaría sin carrera asignada ve todo; Jefatura sin carrera, nada
        return df if rol == "Secretaría" else df.iloc[0:0]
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
    f_entrega: date = None,
):
    """Mensaje si la inasistencia ya está registrada (mismo estudiante y asignatura) o None.

    Cruce de fechas con una solicitud «En proceso» o «Aceptado»: siempre es duplicado.
    Una «Rechazado» solo cuenta si coinciden las fechas y el día de entrega (la misma fila
    vuelta a cargar); presentarla de nuevo otro día sí está permitido."""
    if df_existente.empty:
        return None

    misma = df_existente[
        (df_existente["rut_bd"].map(normalizar_rut) == normalizar_rut(rut_bd))
        & (df_existente["id_asignatura"] == int(id_asignatura))
    ]
    for _, ex in misma.iterrows():
        ex_ini = ex["fecha_inicio_ausencia"]
        ex_ter = ex["fecha_termino_ausencia"]
        if ex["estado"] == "Rechazado":
            if f_entrega is not None and (f_ini, f_ter, f_entrega) == (ex_ini, ex_ter, ex.get("fecha_ingreso")):
                return (f"Esta misma inasistencia, entregada el {f_entrega.strftime('%d/%m/%Y')}, ya se ingresó "
                        f"y fue rechazada (Solicitud #{ex['numero_solicitud']}).")
        elif f_ini <= ex_ter and f_ter >= ex_ini:
            tipo = "duplicado exacto" if (f_ini == ex_ini and f_ter == ex_ter) else "cruce de fechas"
            return (
                f"Se detectó un {tipo} con la Solicitud #{ex['numero_solicitud']} "
                f"({ex['estado']}) en {ex['nombre_asignatura']} (Par. {str(ex['paralelo']).upper()}, "
                f"{formatear_rango_inasistencia(ex_ini, ex_ter)})."
            )
    return None

MOTIVO_CIERRE = "Rechazada automáticamente: el período {periodo} terminó sin que la solicitud fuera resuelta."
AVISAR_CIERRE_POR_CORREO = False  # True: además avisa a cada estudiante rechazado por cierre de período
# La carga de planilla deja todo «En proceso»; lo que la Jefatura ya aceptó allí no cuenta como «sin revisar».
NOTA_ACEPTADA_EN_PLANILLA = "La planilla indicaba: Aceptado."

def rechazar_pendientes_vencidas() -> int:
    """Rechaza las solicitudes «En proceso» de períodos ya terminados. Devuelve cuántas fueron."""
    filas = _todas(lambda: (
        supabase.table("hechos_justificacion")
        .select("id_hecho, numero_solicitud, periodo, id_fecha_ingreso, observacion_revision, "
                "dim_estudiante(nombre_estudiante, nombre_carrera, email)")
        .eq("estado", "En proceso")
        .order("id_hecho")
    ))
    vencidas = [f for f in filas if periodo_terminado(f.get("periodo"))
                and NOTA_ACEPTADA_EN_PLANILLA not in str(f.get("observacion_revision") or "")]
    if not vencidas:
        return 0

    hoy = hoy_chile()
    id_fecha_res = asegurar_fecha_en_dim_tiempo(hoy)
    grupos = {}  # mismo período y día de ingreso: comparten motivo y días de tramitación
    for f in vencidas:
        grupos.setdefault((f["periodo"], f.get("id_fecha_ingreso")), []).append(f["id_hecho"])

    for (periodo, id_ingreso), ids in grupos.items():
        try:
            dias = max(0, (hoy - datetime.strptime(str(id_ingreso), "%Y%m%d").date()).days)
        except ValueError:
            dias = 0
        for i in range(0, len(ids), 100):
            (supabase.table("hechos_justificacion")
             .update({"estado": "Rechazado", "id_fecha_resolucion": id_fecha_res, "dias_tramitacion": dias,
                      "observacion_revision": MOTIVO_CIERRE.format(periodo=periodo)})
             .in_("id_hecho", ids[i:i + 100])
             .eq("estado", "En proceso")  # no pisa una decisión tomada en este mismo instante
             .execute())

    solicitudes = {f["numero_solicitud"]: f for f in vencidas}
    if AVISAR_CIERRE_POR_CORREO:
        for numero, f in solicitudes.items():
            est = f.get("dim_estudiante") or {}
            enviar_notificacion_estudiante(
                est.get("email", ""),
                f"Solicitud #{numero} · Rechazada · {est.get('nombre_carrera', '')}",
                [f"Estudiante: {est.get('nombre_estudiante', '')}", f"Solicitud #{numero}", "Estado: Rechazada ✗",
                 f"Período: {f['periodo']}", f"Motivo: {MOTIVO_CIERRE.format(periodo=f['periodo'])}"],
            )
    return len(solicitudes)

@st.cache_resource
def _control_cierre() -> dict:
    return {}

def cerrar_periodos_vencidos():
    """Aplica el cierre de período cuando alguien usa la app (como máximo una vez por hora)."""
    control, ahora = _control_cierre(), time.time()
    if ahora - control.get("ultimo", 0) < 3600:
        return
    control["ultimo"] = ahora
    try:
        cantidad = rechazar_pendientes_vencidas()
    except Exception as exc:
        control["ultimo"] = ahora - 3300  # reintenta en 5 minutos
        if st.session_state.usuario["rol"] != "Docente":
            st.toast(f"No se pudo cerrar el período anterior. {mensaje_error_bd(exc)}")
        return
    if cantidad and st.session_state.usuario["rol"] != "Docente":
        st.toast(f"Se rechazaron automáticamente {cantidad} solicitud(es) sin resolver de períodos terminados.")

def parsear_fecha_flexible(valor):
    """Fecha de Excel, número de serie o texto (dd/mm/aaaa, aaaa-mm-dd, ...) -> date. Ver py."""
    return parsear_fecha(valor)

def _texto_excel(valor):
    """Quita caracteres de control que Excel no admite (harían fallar la exportación)."""
    return ILLEGAL_CHARACTERS_RE.sub("", valor) if isinstance(valor, str) else valor


def _celda_csv(valor):
    """Evita que Excel ejecute como fórmula un texto del CSV que empiece con =, +, - o @."""
    if isinstance(valor, str) and valor.startswith(("=", "+", "-", "@", "\t", "\r")):
        return "'" + valor
    return valor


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
    ws["A1"] = _texto_excel(titulo_hoja)
    ws["A1"].font = font_banner
    ws["A1"].fill = fill_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30
    for c in range(1, num_cols + 1):
        ws.cell(row=1, column=c).fill = fill_banner
        ws.cell(row=1, column=c).border = border_banner

    ws.merge_cells(f"A2:{last_col_letter}2")
    ws["A2"] = _texto_excel(subtitulo)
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
            valor = _texto_excel(row[col_name])
            cell = ws.cell(row=r_idx, column=col_idx, value=valor)
            if isinstance(valor, str):
                cell.data_type = "s"  # texto, nunca fórmula (p. ej. un nombre que empiece con «=»)
            if isinstance(valor, str):
                cell.data_type = "s"  # texto, aunque empiece con «=»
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
    try:  # el correo actualizado desde «Mi cuenta» reemplaza al de la lista fija
        for f in supabase.table("dim_funcionario").select("*").eq("rol", "Jefatura de Carrera").execute().data or []:
            if (f.get("carrera") and f.get("email") and f.get("activo") is not False
                    and str(f["email"]).strip().lower() not in CORREOS_JEFATURA_PRUEBA):
                inverso[normalizar_texto_clave(f["carrera"])] = f["email"]
    except Exception:
        pass
    return sorted({inverso[normalizar_texto_clave(c)] for c in carreras if normalizar_texto_clave(c) in inverso})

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
    icono = "" if aviso["ok"] else ""
    st.markdown(f'<div class="{clase}">{icono} {esc(aviso["mensaje"])}</div>', unsafe_allow_html=True)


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
    icono = "" if aviso["ok"] else ""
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

def _huella(datos: bytes) -> str:
    return "sha" + hashlib.sha256(datos).hexdigest()[:24]

def solicitud_con_archivo(datos: bytes):
    """Número de la solicitud que ya tiene este mismo contenido, o None."""
    try:
        filas = (supabase.table("respaldo_solicitud").select("numero_solicitud")
                 .like("ruta_archivo", f"%/{_huella(datos)}_%").limit(1).execute().data or [])
    except Exception:
        return None  # si no se puede consultar, no se bloquea la subida
    return int(filas[0]["numero_solicitud"]) if filas else None

def subir_respaldo(archivo, numero_solicitud) -> tuple:
    """Sube el respaldo a Storage. Devuelve (ruta, None) o (None, motivo legible)."""
    nombre = str(archivo.name)
    ext = nombre.rsplit(".", 1)[-1].lower() if "." in nombre else ""
    if ext not in TIPOS_RESPALDO:
        return None, "El respaldo debe ser PDF, PNG o JPG."
    datos = archivo.getvalue()
    if len(datos) > MAX_RESPALDO_MB * 1024 * 1024:
        return None, f"El respaldo pesa {len(datos) / 1024 / 1024:.1f} MB y el máximo es {MAX_RESPALDO_MB} MB."
    ruta = f"solicitudes/{numero_solicitud}/{_huella(datos)}_{_nombre_archivo_seguro(nombre)}"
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
        previa = solicitud_con_archivo(contenido)
        if previa is not None:
            errores.append(f"«{nombre}» ya está adjunto en la Solicitud #{previa}.")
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

def guardar_respaldos(numero_solicitud, archivos, tipo_documento: str, id_funcionario) -> tuple:
    """Sube cada archivo y lo registra en respaldo_solicitud. Devuelve (guardados, errores)."""
    guardados, errores = [], []
    for a in archivos or []:
        previa = solicitud_con_archivo(a.getvalue())
        if previa is not None:
            errores.append(f"{a.name}: ese archivo ya está adjunto en la Solicitud #{previa}.")
            continue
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

TIPO_FISICO = "Justificante físico"
POR_PAGINA = 25


def solicitudes_fisicas(df: pd.DataFrame) -> set:
    if df.empty:
        return set()
    return {int(n) for n in df.loc[df["tipo_documento"] == TIPO_FISICO, "numero_solicitud"]}


def _ir_a_pagina(clave: str, n: int):
    st.session_state[clave] = n


def rango_pagina(total: int, clave: str) -> slice:
    paginas = max(1, -(-total // POR_PAGINA))
    actual = min(max(1, st.session_state.get(clave, 1)), paginas)
    st.session_state[clave] = actual
    return slice((actual - 1) * POR_PAGINA, actual * POR_PAGINA)


def botones_paginas(total: int, clave: str):
    paginas = -(-total // POR_PAGINA)
    if paginas <= 1:
        return
    actual = st.session_state.get(clave, 1)
    # Primera, última y las vecinas de la actual
    visibles = sorted({1, paginas, *range(max(1, actual - 2), min(paginas, actual + 2) + 1)})
    for col, n in zip(st.columns([1] * len(visibles) + [max(1, 12 - len(visibles))], gap="small"), visibles):
        col.button(str(n), key=f"{clave}_{n}", type="primary" if n == actual else "secondary",
                   use_container_width=True, on_click=_ir_a_pagina, args=(clave, n))
    desde = (actual - 1) * POR_PAGINA + 1
    st.caption(f"Solicitudes {desde} a {min(actual * POR_PAGINA, total)} de {total}")


def celda_respaldos_html(lista: list, urls: dict, max_items=3, fisico: bool = False) -> str:
    """Celda de tabla con enlaces a los antecedentes de una solicitud (max_items=None: todos)."""
    if not lista:
        if fisico:
            return "<span style='color:#003A70;font-size:12.5px;font-weight:600;'>Justificante físico</span>"
        return "<span style='display:inline-block;background:#F1F4F9;border:1px dashed #B8C2D1;color:#5B6676;border-radius:20px;padding:3px 10px;font-size:12px;'>Sin antecedentes</span>"
    if max_items is None:
        max_items = len(lista)
    partes = []
    for r in lista[:max_items]:
        txt = f"{r.get('nombre_archivo') or 'archivo'}"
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
    with st.expander(f"{etiqueta}", expanded=False):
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
                    incrustar_url(url, 600)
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
LOGO_UCN_NOCHE_B64 = cargar_imagen_base64(["assets/logo_ucn_noche.png", "logo_ucn_noche.png"])


def brand_logos_html() -> str:
    logo_img = (
        f'<div class="ucn-logo-box"><img src="{LOGO_UCN_B64}" class="ucn-brand-logo{" ucn-logo-dia" if LOGO_UCN_NOCHE_B64 else ""}" alt="Universidad Católica del Norte" />'
        + (f'<img src="{LOGO_UCN_NOCHE_B64}" class="ucn-brand-logo ucn-logo-noche" alt="Universidad Católica del Norte" />' if LOGO_UCN_NOCHE_B64 else "")
        + '</div>'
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

# ------------------------------------------------------------------------------
# MI CUENTA (Secretaría y Jefatura): cambio de correo y contraseña
# ------------------------------------------------------------------------------
def _hash_bcrypt(clave: str):
    """Hash compatible con crypt() de Supabase. None si la librería no está instalada."""
    try:
        import bcrypt
    except ImportError:
        return None
    return bcrypt.hashpw(clave.encode("utf-8"), bcrypt.gensalt(prefix=b"2a")).decode("utf-8")

def fila_cuenta(usuario: dict) -> dict:
    """Cuenta del usuario conectado: los docentes están en dim_docente, no en dim_funcionario."""
    if usuario["rol"] != "Docente":
        return fila_funcionario(usuario["id_funcionario"])
    try:
        filas = supabase.table("dim_docente").select("*").eq("id_docente", usuario["id_funcionario"]).execute().data
    except Exception:
        return {}
    return dict(filas[0]) if filas else {}

def actualizar_cuenta(usuario: dict, correo_nuevo: str, clave_actual: str, clave_nueva: str) -> tuple:
    """Guarda correo y/o contraseña y comprueba que se pueda iniciar sesión con ellos.
    Si la comprobación falla, restaura los datos anteriores. Devuelve (ok, mensaje)."""
    uid = usuario["id_funcionario"]
    es_docente = usuario["rol"] == "Docente"
    tabla, col_id = ("dim_docente", "id_docente") if es_docente else ("dim_funcionario", "id_funcionario")

    def puede_entrar(correo: str, clave: str) -> bool:
        args = {"p_email": correo, "p_contrasena": clave}
        if not es_docente:
            args["p_rol"] = usuario["rol"]
        res = supabase.rpc("login_docente" if es_docente else "login_funcionario", args).execute()
        return any(str(f.get(col_id)) == str(uid) for f in res.data or [])

    def guardar(datos: dict):
        supabase.table(tabla).update(datos).eq(col_id, uid).execute()

    previo = fila_cuenta(usuario)
    if not previo.get("contrasena"):
        return False, "No se pudo leer tu cuenta en la base de datos. No se cambió nada."
    try:
        if not puede_entrar(previo["email"], clave_actual):
            return False, "La contraseña actual no es correcta."
    except Exception as exc:
        return False, f"No se pudo verificar tu contraseña. {mensaje_error_bd(exc)}"

    # Solo se guarda el hash bcrypt: nunca la contraseña en texto plano.
    datos, anteriores = {"email": correo_nuevo}, {"email": previo["email"]}
    if clave_nueva:
        cifrada = _hash_bcrypt(clave_nueva)
        if not cifrada:
            return False, "No se puede cambiar la contraseña: falta instalar «bcrypt». No se cambió nada."
        # Docentes: se envía igual que desde Secretaría, para que la base la cifre una sola vez
        datos["contrasena"] = clave_nueva if es_docente else cifrada
        anteriores["contrasena"] = previo["contrasena"]  # solo se restaura si se tocó
    error = "La base de datos no aceptó el cambio."
    try:
        guardar(datos)
        if puede_entrar(correo_nuevo, clave_nueva or clave_actual):
            return True, "Tus datos se actualizaron. Úsalos en el próximo inicio de sesión."
        if es_docente and clave_nueva:  # la base no la cifró: se guarda ya cifrada
            guardar({"contrasena": cifrada})
            if puede_entrar(correo_nuevo, clave_nueva):
                return True, "Tu contraseña se actualizó. Úsala en el próximo inicio de sesión."
    except Exception as exc:
        error = mensaje_error_bd(exc)
    try:
        guardar(anteriores)
    except Exception:
        return False, f"{error} Tampoco se pudieron restaurar los datos anteriores: avisa al administrador."
    return False, f"{error} Se mantuvieron tus datos anteriores."

def render_traspaso_jefatura(usuario: dict):
    """La Jefatura saliente entrega el cargo; pierde su acceso al confirmar."""
    with st.expander("Entregar la jefatura a otra persona"):
        st.caption("Úsalo cuando cambie la Jefatura de Carrera. Perderás el acceso de inmediato.")
        nombre = st.text_input("Nombre de la nueva jefatura", key="tr_nombre").strip()
        correo = st.text_input("Correo institucional nuevo (@ucn.cl)", key="tr_correo").strip().lower()
        seguro = st.checkbox("Confirmo que el correo es correcto y quiero entregar el cargo", key="tr_ok")
        if not st.button("Entregar jefatura", key="tr_boton"):
            return
        if not (nombre and validar_email(correo) and correo.endswith("@ucn.cl") and seguro):
            st.error("Completa el nombre, un correo @ucn.cl válido y marca la confirmación.")
            return
        try:
            res = supabase.table("dim_funcionario").update(
                {"nombre_funcionario": nombre, "email": correo, "contrasena": None}
            ).eq("id_funcionario", usuario["id_funcionario"]).execute()
            assert res.data
        except Exception:
            st.error("No se pudo entregar el cargo. Revisa que ese correo no esté ya registrado.")
            return
        st.cache_data.clear()
        via_google = usuario.get("via_google")
        st.session_state.usuario = None
        if via_google:
            st.logout()
        st.rerun()

def _contenido_mi_cuenta():
    usuario = st.session_state.usuario
    fila = fila_cuenta(usuario)
    correo_actual = str(fila.get("email") or usuario.get("email", "")).strip().lower()
    nombre = str(usuario.get("nombre_funcionario", "")).strip()
    iniciales = "".join(p[0] for p in nombre.split()[:2]).upper()
    st.markdown(
        f'<div class="cta-card"><span class="cta-av">{esc(iniciales)}</span>'
        f'<div><b>{esc(nombre)}</b><small>{esc(usuario["rol"])}</small></div></div>',
        unsafe_allow_html=True,
    )
    # El correo es la llave de acceso: aquí solo se muestra
    st.text_input("Correo institucional", value=correo_actual, disabled=True, key="cta_correo")

    if usuario["rol"] == "Jefatura de Carrera":
        render_traspaso_jefatura(usuario)

    if usuario.get("via_google"):
        st.caption("Ingresaste con Google. La contraseña se administra en tu cuenta Google.")
        return

    if not st.toggle("Cambiar contraseña", key="cta_cambiar"):
        return

    with st.form("form_mi_cuenta", border=False):
        actual = st.text_input("Contraseña actual", type="password",
                               key="cta_actual", autocomplete="current-password")
        nueva = st.text_input("Nueva contraseña", type="password",
                              key="cta_nueva", autocomplete="new-password")
        repetida = st.text_input("Repite la nueva contraseña", type="password",
                                 key="cta_repetida", autocomplete="new-password")
        guardar = st.form_submit_button("Guardar contraseña", type="primary",
                                        use_container_width=True)
    if not guardar:
        return

    error = None
    if not actual:
        error = "Ingresa tu contraseña actual."
    elif len(nueva) < 8:
        error = "La nueva contraseña debe tener al menos 8 caracteres."
    elif len(nueva.encode("utf-8")) > 72:
        error = "La nueva contraseña es demasiado larga (máximo 72 caracteres)."
    elif nueva != repetida:
        error = "Las contraseñas nuevas no coinciden."

    if not error:
        espera = minutos_bloqueado(correo_actual)
        if espera:
            error = f"Demasiados intentos fallidos. Espera {espera} min."
    if not error:
        ok, mensaje = actualizar_cuenta(usuario, correo_actual, actual, nueva)
        if ok:
            _intentos_fallidos().pop(correo_actual, None)
            st.session_state["msg_cuenta"] = mensaje
            st.rerun()
        if mensaje == "La contraseña actual no es correcta.":
            registrar_fallo(correo_actual)
        error = mensaje
    st.markdown(f'<div class="ucn-strip-err">{esc(error)}</div>', unsafe_allow_html=True)

def abrir_mi_cuenta():
    decorador = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)
    if decorador:
        decorador("Mi cuenta")(_contenido_mi_cuenta)()
    else:  # Streamlit muy antiguo: sin ventanas emergentes
        _contenido_mi_cuenta()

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

    col_brand, col_nav1, col_cuenta, col_nav2 = st.columns([6.1, 1.2, 1.3, 1.5], vertical_alignment="center")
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
    with col_cuenta:
        abrir_cuenta = st.button("Mi cuenta", key="nav_top_cuenta", type="secondary", use_container_width=True)
    with col_nav2:
        if st.button("Cerrar sesión", key="nav_top_logout", type="secondary", use_container_width=True):
            cerrar_sesion()
    render_interruptor_carrera(user)
    if abrir_cuenta:
        for k in ("cta_correo", "cta_actual", "cta_nueva", "cta_repetida"):
            st.session_state.pop(k, None)  # la ventana siempre abre limpia
        abrir_mi_cuenta()
    aviso_cuenta = st.session_state.pop("msg_cuenta", None)
    if aviso_cuenta:
        st.markdown(f'<div class="ucn-strip-ok">{esc(aviso_cuenta)}</div>', unsafe_allow_html=True)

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
    if carrera_del_usuario(st.session_state.usuario):
        df_mia = filtrar_por_carrera_usuario(cargar_hechos_detallados(), st.session_state.usuario)
        total_sol = df_mia["numero_solicitud"].nunique() if not df_mia.empty else 0
        en_proc = df_mia[df_mia["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df_mia.empty else 0

    if rol == "Secretaría":
        c1, c2, c3, c4, c5, c6, c7 = st.columns([1.0, 1.55, 1.8, 1.45, 1.45, 1.25, 1.55], gap="small")
        c1.markdown('<span class="ucn-nav-marker"></span>', unsafe_allow_html=True)
        if c1.button("Inicio", type="primary" if pag == "Inicio" else "secondary", use_container_width=True, key="pill_ini"):
            st.session_state.pagina = "Inicio"
            st.rerun()
        if c2.button("Registrar solicitud", type="primary" if pag == "Registrar solicitud" else "secondary", use_container_width=True, key="pill_reg"):
            st.session_state.ultima_solicitud_guardada = None
            st.session_state.pagina = "Registrar solicitud"
            st.rerun()
        if c3.button(f"Consultar ({total_sol})", type="primary" if pag == "Consultar solicitudes" else "secondary", use_container_width=True, key="pill_con"):
            st.session_state.pagina = "Consultar solicitudes"
            st.rerun()
        if c4.button("Cargar planilla", type="primary" if pag == "Cargar planilla" else "secondary", use_container_width=True, key="pill_car"):
            st.session_state.ultima_carga_confirmada = None
            st.session_state.pagina = "Cargar planilla"
            st.rerun()
        if c5.button("Generar reporte", type="primary" if pag == "Generar reporte" else "secondary", use_container_width=True, key="pill_rep"):
            st.session_state.reporte_listo = False
            st.session_state.pagina = "Generar reporte"
            st.rerun()
        if c6.button("Docentes", type="primary" if pag == "Gestionar docentes" else "secondary", use_container_width=True, key="pill_doc"):
            st.session_state.pagina = "Gestionar docentes"
            st.rerun()
        if c7.button(f"Solicitudes ({contar_solicitudes_pendientes()})", type="primary" if pag == "Solicitudes de acceso" else "secondary", use_container_width=True, key="pill_sol"):
            st.session_state.pagina = "Solicitudes de acceso"
            st.rerun()
    elif rol == "Jefatura de Carrera":
        c1, c2, c3, _ = st.columns([1.2, 2.2, 1.8, 4.8], gap="small")
        c1.markdown('<span class="ucn-nav-marker"></span>', unsafe_allow_html=True)
        if c1.button("Inicio", type="primary" if pag == "Inicio" else "secondary", use_container_width=True, key="pill_j_ini"):
            st.session_state.pagina = "Inicio"
            st.rerun()
        if c2.button(f"Consultar y revisar ({en_proc})", type="primary" if pag == "Consultar y revisar" else "secondary", use_container_width=True, key="pill_j_rev"):
            st.session_state.pagina = "Consultar y revisar"
            st.rerun()
        if c3.button("Generar reporte", type="primary" if pag == "Generar reporte" else "secondary", use_container_width=True, key="pill_j_rep"):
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
    "filtro_urgencia": False,
    "filtro_periodo_actual": False,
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
    texto = str(iso or "")
    try:
        momento = datetime.fromisoformat(texto.replace("Z", "+00:00"))
        if momento.tzinfo:
            momento = momento.astimezone(TZ_CHILE)
        return momento.strftime("%d/%m/%Y")
    except Exception:
        pass
    try:
        return datetime.strptime(texto[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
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
            "via_google": True,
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
            carrera = user.get("carrera") or CARRERA_POR_CORREO.get(correo_g)
            if not carrera:
                st.markdown('<div class="ucn-strip-err">Tu cuenta de Jefatura no tiene una carrera asignada.</div>', unsafe_allow_html=True)
                return
            sesion["carrera"] = carrera
        elif user.get("carrera"):
            sesion["carrera"] = user["carrera"]
        sesion["via_google"] = True
        st.session_state.usuario = sesion
        st.session_state.pagina = "Inicio"
        st.rerun()



# ==============================================================================
# PANTALLA 01: INICIAR SESIÓN (SECRETARÍA / JEFATURA / DOCENTE + REGISTRO)
# ==============================================================================
MAX_INTENTOS, MINUTOS_BLOQUEO = 5, 15

@st.cache_resource
def _intentos_fallidos() -> dict:
    """Compartido entre todas las sesiones: recargar la página no reinicia la cuenta."""
    return {}

def minutos_bloqueado(correo: str) -> int:
    ahora = time.time()
    fallos = [t for t in _intentos_fallidos().get(correo, []) if ahora - t < MINUTOS_BLOQUEO * 60]
    _intentos_fallidos()[correo] = fallos
    if len(fallos) < MAX_INTENTOS:
        return 0
    return int((fallos[-MAX_INTENTOS] + MINUTOS_BLOQUEO * 60 - ahora) // 60) + 1

def registrar_fallo(correo: str):
    _intentos_fallidos().setdefault(correo, []).append(time.time())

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
                placeholder_correo = "secre.iicg.eciem@ucn.cl"
            elif perfil == "Jefatura de Carrera":
                placeholder_correo = "natalia.araya@ucn.cl"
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

                espera = minutos_bloqueado(mail_clean)
                if espera:
                    ph_err.markdown(f'<div class="ucn-strip-err">Demasiados intentos fallidos. Espera {espera} min.</div>', unsafe_allow_html=True)
                    return

                if perfil == "Docente":
                    # La contraseña se verifica dentro de Supabase (hash bcrypt), nunca se lee desde la app
                    try:
                        res = supabase.rpc("login_docente", {"p_email": mail_clean, "p_contrasena": contrasena}).execute()
                    except Exception:
                        ph_err.markdown('<div class="ucn-strip-err">No se pudo verificar el acceso. Intenta de nuevo.</div>', unsafe_allow_html=True)
                        return
                    if not res.data:
                        registrar_fallo(mail_clean)
                        ph_err.markdown('<div class="ucn-strip-err">Correo o contraseña incorrectos.</div>', unsafe_allow_html=True)
                        return
                    if not res.data[0].get("activo", True):
                        ph_err.markdown('<div class="ucn-strip-err">Tu cuenta docente se encuentra inactiva.</div>', unsafe_allow_html=True)
                        return
                    doc = res.data[0]
                    _intentos_fallidos().pop(mail_clean, None)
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
                        registrar_fallo(mail_clean)
                        ph_err.markdown('<div class="ucn-strip-err">Usuario o contraseña incorrectos.</div>', unsafe_allow_html=True)
                        return
                    user = res.data[0]
                    if user["rol"] in ROLES_CON_CARRERA:
                        # La carrera guardada en la base tiene prioridad: permite cambiar el correo sin perderla
                        user["carrera"] = user.get("carrera") or fila_funcionario(user["id_funcionario"]).get("carrera")
                    if user["rol"] == "Jefatura de Carrera" and not carrera_asignada(user):
                        ph_err.markdown('<div class="ucn-strip-err">Tu cuenta de Jefatura no tiene una carrera asignada. '
                                    'Pide al administrador que la agregue.</div>', unsafe_allow_html=True)
                        return
                    _intentos_fallidos().pop(mail_clean, None)
                    st.session_state.usuario = {
                        "id_funcionario": user["id_funcionario"],
                        "nombre_funcionario": user["nombre_funcionario"],
                        "rol": user["rol"],
                        "email": user["email"],
                    }
                    if user.get("carrera"):
                        st.session_state.usuario["carrera"] = user["carrera"]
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
        "Visualiza las inasistencias aceptadas de tus asignaturas y paralelos asignados en el período vigente.",
        tag="Portal Docente",
    )

    df_all = cargar_hechos_detallados()
    _, _, _, ofertas = cargar_catalogos()

    mis_ofertas = [o for o in ofertas if int(o["id_docente"]) == int(id_doc)]
    per_sel = periodo_vigente_actual()  # los docentes solo acceden al período vigente

    col_p, col_b = st.columns([1.2, 2.8], gap="medium")
    with col_p:
        st.markdown(f'<div class="ucn-strip-info">Período vigente: <strong>{esc(per_sel)}</strong></div>', unsafe_allow_html=True)
    with col_b:
        busq_est = st.text_input("Buscar estudiante (opcional)", placeholder="Nombre o RUT del alumno...", key="doc_busq_est")

    ofertas_periodo = [o for o in mis_ofertas if str(o["periodo"]) == str(per_sel)]

    if not ofertas_periodo:
        st.markdown(
            f'<div class="ucn-strip-info">No tienes asignaturas asignadas registradas en el período vigente <strong>{esc(per_sel)}</strong>.</div>',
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
            f"Todos mis cursos ({len(df_mis_acc)})",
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
    hace_una_semana = hoy_chile() - timedelta(days=6)  # hoy y los 6 días anteriores
    n_nuevas = sum(isinstance(f, date) and pd.notna(f) and f >= hace_una_semana
                   for f in df_fil["fecha_resolucion"]) if not df_fil.empty else 0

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
            f'<div class="ucn-kpi-card gold-accent"><div><div class="ucn-kpi-info-title">Nuevas esta semana</div>'
            f'<div class="ucn-kpi-info-sub">Aceptadas en los últimos 7 días</div></div><div class="ucn-kpi-number">{n_nuevas}</div></div>',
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
            f"<td>{esc(r['fecha_inicio_ausencia'].strftime('%d/%m/%Y'))}</td>"
            f"<td>{esc(r['fecha_termino_ausencia'].strftime('%d/%m/%Y'))}</td>"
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
        f"Descargado el {hoy_chile().strftime('%d/%m/%Y')} · Solo solicitudes aceptadas por Jefatura de Carrera",
    )

    d1, _ = st.columns([2.8, 7.2])
    d1.download_button(
        label="Descargar mi nómina en Excel (.xlsx)",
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

    total_lista = len(resumen)
    resumen = resumen.iloc[rango_pagina(total_lista, "pag_inicio")]
    fisicas = solicitudes_fisicas(df)

    respaldos_map = cargar_respaldos_por_solicitud(df)
    urls_resp = urls_respaldos(
        [x["ruta_archivo"] for n in resumen["numero_solicitud"] for x in respaldos_map.get(int(n), [])]
    )
    filas_html = []
    for _, r in resumen.iterrows():
        fecha_txt = r["Entrega"].strftime("%d/%m/%Y") if r["Entrega"] else ""
        celda_resp = celda_respaldos_html(respaldos_map.get(int(r["numero_solicitud"]), []), urls_resp,
                                          fisico=int(r["numero_solicitud"]) in fisicas)
        filas_html.append(
            f"<tr>"
            f"<td><span class='ucn-sol-id'>#{esc(r['numero_solicitud'])}</span></td>"
            f"<td><strong>{esc(r['Estudiante'])}</strong></td>"
            f"<td>{esc(r['Carrera'])}</td>"
            f"<td>{esc(r['Período'])}</td>"
            f"<td>{esc(fecha_txt)}</td>"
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
    botones_paginas(total_lista, "pag_inicio")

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
                f'<div class="ucn-strip-info">Se creó la cuenta de {esc(", ".join(info["docentes_nuevos"]))} '
                f'sin datos de acceso. Complétalos en «Docentes».</div>',
                unsafe_allow_html=True,
            )
        for e_resp in info.get("errores_respaldo") or []:
            st.markdown(
                f'<div class="ucn-strip-warn">Antecedente no guardado · {esc(e_resp)} '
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
            mi_carrera = carrera_del_usuario(st.session_state.usuario)
            opciones_carrera = [mi_carrera] if mi_carrera else CARRERAS_OFICIALES
            if st.session_state.get("reg_carrera_sel") not in (None, *opciones_carrera):
                st.session_state["reg_carrera_sel"] = opciones_carrera[0]
            carrera_sel = st.selectbox("Carrera *", opciones_carrera, key="reg_carrera_sel")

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
        id_asig_sel = int(asig_actual_obj["id_asignatura"])
        docs_por_par = {par: doc for (per, ida, par), doc in mapa_ofertas.items()
                        if per == str(periodo_sel) and ida == id_asig_sel and doc}
        if par_preview:
            doc_detectado = docs_por_par.get(par_preview, "")
        else:  # sin paralelo: si la asignatura tiene un único docente en el período, se completa al elegirla
            unicos = sorted(set(docs_por_par.values()))
            doc_detectado = unicos[0] if len(unicos) == 1 else ""

        d1, d2, d3, d4 = st.columns([1.0, 1.0, 1.25, 1.05], gap="small", vertical_alignment="bottom")
        with d1:
            f_inicio = st.date_input("Fecha de inicio", value=hoy_chile(), format="DD/MM/YYYY")
        with d2:
            f_termino = st.date_input("Fecha de término", value=hoy_chile(), format="DD/MM/YYYY")
        with d3:
            docente_input = st.text_input(
                "Docente del paralelo",
                value=doc_detectado,
                placeholder="Ej.: Carlos Silva (opcional)",
                help="Se completa solo al elegir la asignatura si tiene un docente asociado en el período. Si el docente no existe, "
                     "se crea su cuenta automáticamente y luego completas sus datos en «Docentes».",
            )
            if docente_input.strip() and not existe_docente(docente_input, docentes):
                st.caption("Docente nuevo: se creará su cuenta pendiente de datos.")
            elif not par_preview and len(set(docs_por_par.values())) > 1:
                st.caption("Varios docentes según el paralelo: "
                           + "; ".join(f"{p}: {d}" for p, d in sorted(docs_por_par.items()))
                           + ". Escribe el paralelo para completarlo.")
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
            elif periodo_terminado(periodo_sel):
                st.markdown(f'<div class="ucn-strip-err">{esc(aviso_periodo_terminado(periodo_sel))}</div>', unsafe_allow_html=True)
            elif error_periodo(periodo_sel, f_inicio, f_termino):
                st.markdown(f'<div class="ucn-strip-err">{esc(error_periodo(periodo_sel, f_inicio, f_termino))}</div>', unsafe_allow_html=True)
            else:
                cruce_local = any(
                    d["id_asignatura"] == asig_actual_obj["id_asignatura"]
                    and (d["paralelo"] == par_limpio
                         or (f_inicio <= d["fecha_termino"] and f_termino >= d["fecha_inicio"]))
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
                        '<div class="ucn-strip-warn">Esa asignatura ya está en la lista con el mismo paralelo o con fechas que se cruzan. '
                        'Si son días distintos, amplía el rango de fechas o regístralo en otra solicitud.</div>',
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

        m1, m3 = st.columns([1.0, 2.5], gap="medium")
        with m1:
            fecha_entrega = st.date_input("Fecha de entrega", value=hoy_chile(), format="DD/MM/YYYY")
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
        if st.checkbox("Justificante físico (recibido en papel en Secretaría)",
                       key=f"reg_fisico_{st.session_state.reg_uploader_n}") and not archivos_respaldo:
            tipo_doc = TIPO_FISICO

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
        if fecha_entrega > hoy_chile():
            errores.append("La fecha de entrega no puede ser futura.")
        if any(fecha_entrega < d["fecha_inicio"] for d in detalles_a_guardar):
            errores.append("La fecha de entrega no puede ser anterior al inicio de la inasistencia.")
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

        if periodo_terminado(periodo_sel):
            errores.append(aviso_periodo_terminado(periodo_sel))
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
                    fecha_entrega,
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
                "anio_ingreso": est_previo["anio_ingreso"] if est_previo else hoy_chile().year,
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
                    "observacion_revision": f"Solicitud recibida ({fecha_entrega.strftime('%d/%m/%Y')}).",
                }
            )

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
                value=primera["fecha_ingreso"] or hoy_chile(),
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
            if f_ent > hoy_chile():
                errores.append("La fecha de entrega no puede ser futura.")
            if any(f_ent < fi for _, _, fi, _ in cambios):
                errores.append("La fecha de entrega no puede ser anterior al inicio de la inasistencia.")
            df_otros = df[df["numero_solicitud"] != numero]
            vistos = []
            for r, par, fi, ft in cambios:
                asig, p = int(r["id_asignatura"]), par.strip().upper()
                if p and any(asig == a and (p == p2 or (fi <= t and ft >= i)) for a, p2, i, t in vistos):
                    errores.append(f"{r['nombre_asignatura']} quedaría repetida en esta solicitud (mismo paralelo "
                                   "o fechas que se cruzan). Une los rangos de fechas.")
                vistos.append((asig, p, fi, ft))
            for r, par, fi, ft in cambios:
                p = par.strip().upper()
                if not p:
                    errores.append(f"Falta el paralelo en {r['nombre_asignatura']}.")
                elif ft < fi:
                    errores.append(f"{r['nombre_asignatura']}: la fecha de término es anterior al inicio.")
                elif (fi, ft) != (r["fecha_inicio_ausencia"], r["fecha_termino_ausencia"]) and error_periodo(primera["periodo"], fi, ft):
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
        if not lista_resp and int(numero) in solicitudes_fisicas(df):
            st.info("El justificante está en físico. Cuando lo escanees, súbelo aquí.")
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

def dias_sin_resolver(fecha_ingreso) -> int:
    return max(0, (hoy_chile() - fecha_ingreso).days) if isinstance(fecha_ingreso, date) else 0


def entrega_html(fecha_ingreso, estado: str, mostrar_dias: bool) -> str:
    txt = esc(fecha_ingreso.strftime("%d/%m/%Y")) if fecha_ingreso else ""
    if mostrar_dias and estado == "En proceso" and isinstance(fecha_ingreso, date):
        n = dias_sin_resolver(fecha_ingreso)
        txt += f"<br><span style='font-size:12px;color:#B45309;'>{n} día(s) sin resolver</span>"
    return txt


def orden_solicitudes(df_fil: pd.DataFrame, urgencia: bool) -> list:
    """Números de solicitud en el orden de la lista. Con urgencia: primero las «En proceso»,
    de la más antigua a la más reciente; luego las ya resueltas (más nuevas primero)."""
    if df_fil is None or df_fil.empty:
        return []
    res = df_fil.groupby("numero_solicitud", as_index=False).agg(
        estado=("estado", "first"), entrega=("fecha_ingreso", "first"))
    resueltas_o_todas = res.sort_values("numero_solicitud", ascending=False)
    if not urgencia:
        return [int(n) for n in resueltas_o_todas["numero_solicitud"]]
    pend = res[res["estado"] == "En proceso"].copy()
    pend["_f"] = pend["entrega"].map(lambda f: f if isinstance(f, date) else date.max)
    pend = pend.sort_values(["_f", "numero_solicitud"])
    resto = resueltas_o_todas[resueltas_o_todas["estado"] != "En proceso"]
    return [int(n) for n in pend["numero_solicitud"]] + [int(n) for n in resto["numero_solicitud"]]


def render_filtros_rapidos(compacto: bool = False) -> tuple:
    """Dos botones independientes (se activan y desactivan). Devuelve (urgencia, solo_periodo_actual)."""
    act_u = bool(st.session_state.filtro_urgencia)
    act_p = bool(st.session_state.filtro_periodo_actual)
    # En la columna angosta de Jefatura los dos filtros ocupan todo el ancho disponible
    b1, b2 = st.columns(2, gap="small") if compacto else st.columns([2.3, 2.6, 5.1], gap="small")[:2]
    if b1.button("Más urgentes primero", type="primary" if act_u else "secondary",
                 use_container_width=True, key="btn_f_urgencia",
                 help="Muestra arriba las solicitudes que llevan más tiempo sin resolverse."):
        st.session_state.filtro_urgencia = not act_u
        st.rerun()
    if b2.button(f"Solo período actual ({periodo_vigente_actual().replace('-', chr(0x2011))})", type="primary" if act_p else "secondary",
                 use_container_width=True, key="btn_f_periodo",
                 help="Muestra únicamente las solicitudes del período vigente."):
        st.session_state.filtro_periodo_actual = not act_p
        st.rerun()
    return act_u, act_p


def limpiar_filtros_rapidos() -> None:
    st.session_state.filtro_urgencia = False
    st.session_state.filtro_periodo_actual = False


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

        urg, solo_act = render_filtros_rapidos()
        st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

        df_fil = df.copy()
        if not df_fil.empty:
            if rut_q.strip():
                df_fil = filtrar_por_texto(df_fil, rut_q)
            if est_q != "Todos":
                df_fil = df_fil[df_fil["estado"] == est_q]
            if solo_act:
                df_fil = df_fil[df_fil["periodo"] == periodo_vigente_actual()]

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
                    limpiar_filtros_rapidos()
                    st.rerun()
            return

        numeros = orden_solicitudes(df_fil, urg)
        clave_pag = f"pag_cons_{rut_q.strip()}_{est_q}_{int(urg)}{int(solo_act)}"
        visibles = numeros[rango_pagina(len(numeros), clave_pag)]
        df_fil = df_fil[df_fil["numero_solicitud"].isin(visibles)]
        df_fil = (df_fil.assign(_ord=df_fil["numero_solicitud"].map({n: i for i, n in enumerate(visibles)}))
                  .sort_values("_ord", kind="stable").drop(columns="_ord"))
        fisicas = solicitudes_fisicas(df)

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
                rango = formatear_rango_inasistencia(r["fecha_inicio_ausencia"], r["fecha_termino_ausencia"])
                cols = st.columns(anchos, gap="small", vertical_alignment="center")
                _celda_grid(cols[0], "Solicitud", f"<span class='ucn-sol-id'>#{esc(num)}</span>",
                            marcador='<span class="ucn-grid-row"></span>')
                _celda_grid(cols[1], "Estudiante",
                            f"<strong>{esc(r['nombre_estudiante'])}</strong><br>"
                            f"<span style='font-size:12px;color:#64748B;'>{esc(r['rut_estudiante'])}</span>")
                _celda_grid(cols[2], "Período", esc(r["periodo"]))
                _celda_grid(cols[3], "Entrega", entrega_html(r["fecha_ingreso"], r["estado"], urg))
                _celda_grid(cols[4], "Asignatura",
                            f"Nivel {esc(r['semestre'])} · {esc(r['nombre_asignatura'])} · "
                            f"<strong>Par. {esc(r['paralelo'])}</strong>")
                _celda_grid(cols[5], "Inasistencia", esc(rango))
                _celda_grid(cols[6], "Estado", badge_estado_html(r["estado"]))
                _celda_grid(cols[7], "Antecedentes",
                            celda_respaldos_html(respaldos_map.get(num, []), urls_tabla, max_items=None,
                                                 fisico=num in fisicas))
                if cols[8].button("Editar", key=f"editar_fila_{int(r['id_hecho'])}",
                                  type="secondary", use_container_width=True):
                    abrir = num

        botones_paginas(len(numeros), clave_pag)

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

        urg, solo_act = render_filtros_rapidos(compacto=True)
        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

        df_fil = df.copy()
        if not df_fil.empty:
            if rut_q.strip():
                df_fil = filtrar_por_texto(df_fil, rut_q)
            if est_q != "Todos":
                df_fil = df_fil[df_fil["estado"] == est_q]
            if solo_act:
                df_fil = df_fil[df_fil["periodo"] == periodo_vigente_actual()]

        if df_fil.empty:
            with st.container(border=True):
                st.markdown(
                    '<span class="ucn-solid-card"></span>'
                    '<div style="font-size:16px;font-weight:700;color:#1E293B;">Sin resultados</div>'
                    '<div style="font-size:13px;color:#475569;margin:4px 0 10px 0;">No se encontraron coincidencias.</div>',
                    unsafe_allow_html=True,
                )
                otras = filtrar_por_texto(df, rut_q) if rut_q.strip() and not df.empty else df
                if est_q != "Todos" and not otras.empty:
                    conteo = otras.drop_duplicates("numero_solicitud")["estado"].value_counts()
                    detalle = ", ".join(f"{n} en «{e}»" for e, n in conteo.items())
                    st.markdown(f"No hay solicitudes «{est_q}», pero hay {int(conteo.sum())} en otros estados: {detalle}.")
                    if st.button("Ver todas", type="primary"):
                        st.session_state.filtro_consulta_rut = rut_q
                        st.session_state.filtro_revision_estado = "Todos"
                        st.rerun()
                if st.button("Limpiar filtros", type="secondary"):
                    st.session_state.filtro_consulta_rut = ""
                    st.session_state.filtro_revision_estado = "Todos"
                    limpiar_filtros_rapidos()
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
        orden_rev = orden_solicitudes(df_fil, urg)
        resumen_sol = resumen_sol.set_index("numero_solicitud").loc[orden_rev].reset_index()

        total_rev = len(resumen_sol)
        clave_rev = f"pag_rev_{rut_q.strip()}_{est_q}_{int(urg)}{int(solo_act)}"
        resumen_sol = resumen_sol.iloc[rango_pagina(total_rev, clave_rev)]
        fisicas = solicitudes_fisicas(df)

        opciones_sol = [int(n) for n in resumen_sol["numero_solicitud"]]
        sol_sel = st.session_state.get("rev_sel")
        if sol_sel not in opciones_sol:  # al entrar, filtrar o cambiar de página
            sol_sel = opciones_sol[0]

        filas_html = []
        for _, r in resumen_sol.iterrows():
            row_cls = ' class="ucn-row-selected"' if r["numero_solicitud"] == sol_sel else ""
            n_ant = len(respaldos_map.get(int(r["numero_solicitud"]), []))
            filas_html.append(
                f"<tr{row_cls}>"
                f"<td><span class='ucn-sol-id'>#{esc(r['numero_solicitud'])}</span></td>"
                f"<td><strong>{esc(r['Estudiante'])}</strong></td>"
                f"<td>{entrega_html(r['Entrega'], r['Estado'], urg)}</td>"
                f"<td>{n_ant if n_ant or int(r['numero_solicitud']) not in fisicas else 'Físico'}</td>"
                f"<td>{badge_estado_html(r['Estado'])}</td>"
                f"</tr>"
            )

        st.markdown("""<style>
.st-key-rev_tabla tbody tr { cursor:pointer; }
.st-key-rev_tabla tbody tr:hover { background:#EEF4FC; }
.st-key-rev_botones { display:none !important; }
</style>""", unsafe_allow_html=True)
        with st.container(key="rev_tabla"):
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
        # Botones ocultos: tocar una fila de la tabla pulsa el suyo
        with st.container(key="rev_botones"):
            for num in opciones_sol:
                st.button(str(num), key=f"rev_sol_{num}", on_click=st.session_state.__setitem__, args=("rev_sel", num))
        ejecutar_js("""<script>
setInterval(() => {
  const doc = window.parent.document;
  doc.querySelectorAll('.st-key-rev_tabla tbody tr').forEach(fila => {
    fila.onclick = () => {
      const num = fila.querySelector('.ucn-sol-id')?.textContent.replace('#', '').trim();
      doc.querySelector('.st-key-rev_sol_' + num + ' button')?.click();
    };
  });
}, 300);
</script>""")
        botones_paginas(total_rev, clave_rev)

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
                        {len(lista_resp)} antecedente(s) · {esc(primera['tipo_documento'] or 'Sin tipo de documento')}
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
                st.caption("Justificante físico: revísalo en Secretaría." if int(sol_sel) in solicitudes_fisicas(df)
                           else "Esta solicitud no tiene antecedentes adjuntos.")
            for r_resp in lista_resp:
                detalle = " · ".join(
                    x for x in [
                        r_resp.get("nombre_archivo") or "archivo",
                        r_resp.get("tipo_documento") or "",
                        fecha_subida_txt(r_resp.get("fecha_subida")),
                    ] if x
                )
                render_respaldo(r_resp["ruta_archivo"], detalle)

            # Solo una solicitud ya resuelta muestra su motivo en el campo. En las demás, la nota
            # existente (ingreso o pedido de antecedentes) se muestra aparte y el campo parte vacío.
            nota_previa = str(primera["observacion_revision"] or "").strip()
            resuelta = primera["estado"] in ("Aceptado", "Rechazado")
            if nota_previa and not resuelta:
                st.caption(f"Nota anterior: {nota_previa}")

            observacion = st.text_area(
                "Observación de la revisión",
                value=nota_previa if resuelta else "",
                placeholder="Obligatoria al rechazar o solicitar nuevos antecedentes.",
                height=85,
                key=f"obs_rev_{sol_sel}_{st.session_state.get(f'obs_n_{sol_sel}', 0)}",
            )

            # Lo que esta persona tenía en pantalla frente a lo que hay ahora en la base
            actual = (str(df[df["numero_solicitud"] == sol_sel][
                ["estado", "observacion_revision", "fecha_inicio_ausencia", "fecha_termino_ausencia",
                 "id_asignatura", "paralelo"]].values.tolist()), len(lista_resp))
            visto = st.session_state.get(f"visto_{sol_sel}", actual)
            st.session_state[f"visto_{sol_sel}"] = actual

            b1, b2, b3 = st.columns([1.0, 1.0, 1.55], gap="small")
            accion = None
            if b1.button("Aceptar", type="primary", use_container_width=True, key=f"ac_{sol_sel}"):
                accion = "Aceptado"
            if b2.button("Rechazar", type="secondary", use_container_width=True, key=f"re_{sol_sel}"):
                accion = "Rechazado"
            if b3.button("Solicitar antecedentes", type="secondary", use_container_width=True, key=f"an_{sol_sel}"):
                accion = "En proceso"

            if accion and visto != actual:
                st.markdown('<div class="ucn-strip-err">La solicitud cambió mientras la revisabas. No se guardó tu decisión: '
                            'revisa los datos actualizados y vuelve a elegir.</div>', unsafe_allow_html=True)
            elif accion:
                motivo = observacion.strip()
                if resuelta and accion != primera["estado"] and motivo == nota_previa:
                    motivo = ""  # el motivo de la decisión anterior no justifica la nueva
                if accion in ("Rechazado", "En proceso") and not motivo:
                    st.markdown('<div class="ucn-strip-err">Describe el motivo de la decisión.</div>', unsafe_allow_html=True)
                elif accion == "En proceso" and periodo_terminado(primera["periodo"]):
                    st.markdown(f'<div class="ucn-strip-err">El período {esc(primera["periodo"])} ya terminó: la solicitud '
                                'solo puede aceptarse o rechazarse.</div>', unsafe_allow_html=True)
                elif accion == "Aceptado" and not lista_resp and int(sol_sel) not in solicitudes_fisicas(df):
                    st.markdown('<div class="ucn-strip-err">No se puede aceptar: la solicitud no tiene archivos adjuntos '
                                'ni justificante físico declarado.</div>', unsafe_allow_html=True)
                elif accion != "Rechazado" and (choques := [
                    int(o["numero_solicitud"])
                    for _, m in df[df["numero_solicitud"] == sol_sel].iterrows()
                    for _, o in df[(df["numero_solicitud"] != sol_sel)
                                   & df["estado"].isin(["Aceptado"] if accion == "Aceptado" else
                                                       ["Aceptado", "En proceso"] if primera["estado"] == "Rechazado" else [])
                                   & (df["rut_bd"] == m["rut_bd"]) & (df["id_asignatura"] == m["id_asignatura"])].iterrows()
                    if m["fecha_inicio_ausencia"] <= o["fecha_termino_ausencia"]
                    and m["fecha_termino_ausencia"] >= o["fecha_inicio_ausencia"]
                ]):
                    detalle = (f"No se puede aceptar: esta inasistencia ya está aceptada en la Solicitud #{choques[0]}."
                               if accion == "Aceptado" else
                               f"No se puede reabrir: la Solicitud #{choques[0]} ya cubre esta inasistencia.")
                    st.markdown(f'<div class="ucn-strip-err">{detalle}</div>', unsafe_allow_html=True)
                else:
                    hoy = hoy_chile()
                    id_fecha_res = None
                    dias_tram = None

                    if accion in ("Aceptado", "Rechazado"):
                        id_fecha_res = asegurar_fecha_en_dim_tiempo(hoy)
                        f_ing = primera["fecha_ingreso"]
                        dias_tram = max(0, (hoy - f_ing).days) if f_ing else 0

                    obs_final = motivo or "Antecedentes revisados: justifican el período solicitado."

                    guardado = supabase.table("hechos_justificacion").update(
                        {
                            "estado": accion,
                            "id_funcionario": st.session_state.usuario["id_funcionario"],
                            "id_fecha_resolucion": id_fecha_res,
                            "dias_tramitacion": dias_tram,
                            "observacion_revision": obs_final,
                        }
                    ).eq("numero_solicitud", int(sol_sel)).eq("estado", primera["estado"]).execute()
                    if not guardado.data:  # otra persona la resolvió en este mismo instante
                        st.markdown('<div class="ucn-strip-err">Otra persona acaba de cambiar esta solicitud. '
                                    'No se guardó tu decisión; recarga la página.</div>', unsafe_allow_html=True)
                        st.stop()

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
                            motivo,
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
                            "Estado: Aceptada ✓",
                            f"Carrera: {primera.get('nombre_carrera', '')}",
                            f"Período: {primera.get('periodo', '')}",
                            f"Motivo: {obs_final}",
                        ]
                    else:  # Rechazado
                        asunto_est = f"Solicitud #{sol_sel} · Rechazada · {primera.get('nombre_carrera', '')}"
                        lineas_est = [
                            f"Estudiante: {primera['nombre_estudiante']}",
                            f"Solicitud #{sol_sel}",
                            "Estado: Rechazada ✗",
                            f"Carrera: {primera.get('nombre_carrera', '')}",
                            f"Período: {primera.get('periodo', '')}",
                            f"Motivo: {motivo}",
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
                    # Otra clave de widget: tras guardar, el campo vuelve a partir limpio
                    st.session_state[f"obs_n_{sol_sel}"] = st.session_state.get(f"obs_n_{sol_sel}", 0) + 1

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
        t = valor.replace("\xa0", " ").replace("\u200b", "")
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
            f'{res["errores"]} fila(s) omitida(s) por error.</div>',
            unsafe_allow_html=True,
        )
        if res.get("duplicados"):
            st.markdown(
                f'<div class="ucn-strip-warn">{res["duplicados"]} registro(s) duplicado(s) ignorado(s): ya existían en el '
                f'sistema o estaban repetidos en la planilla.</div>',
                unsafe_allow_html=True,
            )
        render_aviso_correo()
        for e in res.get("errores_adjuntos", []):
            st.markdown(f'<div class="ucn-strip-err">{esc(e)}</div>', unsafe_allow_html=True)
        if res.get("docentes_nuevos"):
            st.markdown(
                f'<div class="ucn-strip-info">Se crearon {len(res["docentes_nuevos"])} cuenta(s) docente sin datos de acceso: '
                f'{esc(", ".join(res["docentes_nuevos"]))}. Complétalas en «Docentes».</div>',
                unsafe_allow_html=True,
            )
        with st.container(border=True):
            st.markdown(
                f"""
                <span class="ucn-solid-card"></span>
                <div style="font-size:18px;font-weight:700;color:#003A70;margin-bottom:6px;">{esc(res['archivo'])}</div>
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
                "Plantilla de carga",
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
                f'<div class="ucn-strip-info">Enlace guardado · {esc(detalle)} · período {esc(cfg_gs.get("periodo") or "—")} · '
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
        st.markdown(f'<div class="ucn-strip-info">Usando la planilla de Google Sheets ({origen_txt}). '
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
        st.markdown(f'<div class="ucn-strip-info">{esc(aviso)}</div>', unsafe_allow_html=True)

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
    claves_vistas = {}  # clave de solicitud -> rangos de fechas ya incluidos
    n_dup = 0           # filas duplicadas: se ignoran al cargar

    for _, row in df_raw.iterrows():
        fila_excel = f"{row['_hoja']} · {row['_fila']}" if varias_hojas else row["_fila"]
        errores_fila = []
        es_dup = False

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
        elif f_entrega > hoy_chile():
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
        if estado_txt == "En proceso" and periodo_terminado(periodo_sel):
            errores_fila.append(f"Sin resolver y el período {periodo_sel} ya terminó")
        if estado_txt is None:
            errores_fila.append(f"Estado '{texto_celda(row['Validación JC'])}' no reconocido (usa En proceso, Aceptado o Rechazado)")
        if f_val is not None and f_entrega is not None and f_val < f_entrega:
            errores_fila.append("Fecha Validación anterior a Entrega")

        mi_carrera = carrera_del_usuario(st.session_state.usuario)
        if mi_carrera and asig_obj and asig_obj.get("carrera") != mi_carrera:
            errores_fila.append(f"Es de {asig_obj.get('carrera')}: apaga «Solo mi carrera» para cargarla")

        if not errores_fila:
            clave_u = (rut_norm, asig_obj["id_asignatura"], par_final, f_entrega.isoformat())
            if (f_ini, f_ter) in claves_vistas.get(clave_u, ()):
                es_dup = True
                errores_fila.append("Registro repetido dentro de la planilla")
            elif clave_u in claves_vistas:
                errores_fila.append(
                    "Asignatura y paralelo repetidos para el mismo estudiante y fecha de entrega "
                    "(irían en la misma solicitud: une los rangos de fechas en una sola fila)"
                )
            else:
                msg_bd = verificar_duplicado_o_cruce(
                    df_all, rut_norm, asig_obj["id_asignatura"], par_final, f_ini, f_ter, f_entrega
                )
                if msg_bd:
                    es_dup = True
                    errores_fila.append(msg_bd)
                elif any(
                    v["rut_estudiante"] == rut_norm and v["id_asignatura"] == asig_obj["id_asignatura"]
                    and f_ini <= v["fecha_termino"] and f_ter >= v["fecha_inicio"]
                    for v in filas_validas
                ):
                    es_dup = True
                    errores_fila.append("Inasistencia duplicada o con fechas cruzadas dentro de la planilla")
                else:
                    claves_vistas.setdefault(clave_u, set()).add((f_ini, f_ter))

        if not errores_fila:
            val_txt = "Válida"
        elif es_dup:
            n_dup += 1  # duplicada: se ignora y no aparece en la vista previa
            continue
        else:
            val_txt = "Error: " + "; ".join(errores_fila)
        vista_previa.append(
            (fila_excel, rut_vis or rut_raw, nom_raw, mail_raw or "—", asig_raw, par_final,
             (f"{doc_raw} (nuevo)" if doc_raw and not existe_docente(doc_raw, docentes) else doc_raw) or "—", f_ini.strftime("%d/%m/%Y") if f_ini else texto_celda(row["Fecha inicio"]), f_ter.strftime("%d/%m/%Y") if f_ter else texto_celda(row["Fecha Termino"]), val_txt)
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

    if n_dup:
        st.markdown(
            f'<div class="ucn-strip-warn">{n_dup} registro(s) duplicado(s): ya existen en el sistema o están repetidos '
            f'en la planilla. Se ignorarán al cargar.</div>',
            unsafe_allow_html=True,
        )
    st.markdown(f'<div class="ucn-section-title">Vista previa: {esc(archivo.name)}</div>', unsafe_allow_html=True)
    st.caption("Justificante: apagado = físico; encendido = subes el archivo. Vale para toda la solicitud "
               "(mismo estudiante y fecha de entrega).")
    # La tabla se arma con columnas de Streamlit para poder poner un switch en cada solicitud
    st.markdown("""<style>
.st-key-vista_previa { overflow-x:auto; font-size:13px; }
.st-key-vista_previa [data-testid="stHorizontalBlock"] { min-width:1150px; flex-wrap:nowrap !important; }
.st-key-vista_previa [data-testid="stColumn"] { min-width:0 !important; overflow-wrap:anywhere; }
</style>""", unsafe_allow_html=True)

    anchos = [0.45, 1.05, 1.4, 1.7, 1.3, 0.75, 1.1, 0.95, 0.95, 1.1, 1.15]
    titulos = ["Fila", "RUT", "Nombre", "Correo", "Asignatura", "Paralelo", "Docente",
               "Inicio", "Término", "Validación", "Justificante"]
    justificantes, problemas, primeras = {}, [], {}
    validas = iter(filas_validas)  # mismo orden que las filas «Válida» de la vista previa
    with st.container(border=True, key="vista_previa"):
        for col, titulo in zip(st.columns(anchos, gap="small"), titulos):
            col.markdown(f"**{titulo}**")
        if not vista_previa:
            st.caption("No hay filas nuevas para mostrar: todos los registros de la planilla están duplicados.")
        for f in vista_previa:
            item = next(validas) if f[9] == "Válida" else None
            cols = st.columns(anchos, gap="small", vertical_alignment="center")
            for col, valor in zip(cols[:9], f[:9]):
                col.markdown(f"<span>{esc(valor)}</span>", unsafe_allow_html=True)
            cols[9].markdown(badge_validacion_html(f[9]), unsafe_allow_html=True)
            if item is None or es_auto:
                cols[10].markdown("—")
                continue
            clave = (item["rut_estudiante"], item["fecha_entrega"].isoformat())
            if clave in primeras:  # otra asignatura de una solicitud ya listada
                cols[10].caption(f"Igual que fila {primeras[clave]}")
                continue
            primeras[clave] = f[0]
            k = f"just_{clave[0]}_{clave[1]}"
            encendido = st.session_state.get(k, False)
            if cols[10].toggle("Archivo" if encendido else "Físico", key=k):
                archivos = st.file_uploader(f"Justificante de {f[2]} (fila {f[0]}, PDF o imagen)",
                                            type=list(TIPOS_RESPALDO), accept_multiple_files=True,
                                            key=f"{k}_up") or []
                problemas += validar_archivos_respaldo(archivos)
                if not archivos:
                    problemas.append(f"Fila {f[0]}: sube el archivo o deja el switch en físico.")
                justificantes[clave] = archivos

    n_val = len(filas_validas)
    n_err = len(vista_previa) - n_val
    for p in problemas:
        st.markdown(f'<div class="ucn-strip-err">{esc(p)}</div>', unsafe_allow_html=True)
    b1, b2, _ = st.columns([2.6, 1.5, 5.9], gap="small")

    if es_auto and n_val == 0:
        st.markdown(
            f'<div class="ucn-strip-info">Carga automática: la planilla no tiene filas nuevas válidas '
            f'({n_dup} duplicado(s) ignorado(s), {n_err} fila(s) con error).</div>',
            unsafe_allow_html=True,
        )
        st.session_state["gs_fuente"] = None  # nada que confirmar: no bloquear la próxima carga automática
    boton_cargar = n_val > 0 and b1.button(f"Cargar {n_val} fila(s) válida(s)", type="primary",
                                           use_container_width=True, disabled=bool(problemas))
    if boton_cargar or (es_auto and n_val > 0):
        mapa_sol = {}
        registros_insert = []
        id_func = st.session_state.usuario["id_funcionario"]
        n_docentes_antes = len(docentes)
        correos_actualizados = set()

        for item in filas_validas:
            if item["rut_estudiante"] not in mapa_est:
                supabase.table("dim_estudiante").upsert(
                    {
                        "rut": item["rut_estudiante"],
                        "nombre_estudiante": item["nombre_estudiante"],
                        "nombre_carrera": item["carrera"],
                        "anio_ingreso": hoy_chile().year,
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
                nuevo_num = obtener_siguiente_numero_solicitud()
                while nuevo_num in mapa_sol.values():  # sin la secuencia en la BD, «máximo + 1» se repite
                    nuevo_num += 1
                mapa_sol[clave_g] = nuevo_num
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
                    "cantidad_documentos_adjuntos": len(justificantes.get(clave_g, [])),
                    "tipo_documento": ("Carga masiva" if es_auto else
                                       "Justificante escaneado" if clave_g in justificantes else TIPO_FISICO),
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

        errores_adjuntos = []
        for clave, archivos in justificantes.items():
            num = mapa_sol[clave]
            guardados, errs = guardar_respaldos(num, archivos, "Justificante escaneado", id_func)
            errores_adjuntos += [f"Solicitud #{num}: {e}" for e in errs]
            if len(guardados) != len(archivos):
                actualizar_conteo_respaldos(num, len(guardados))

        conteo_carreras = {}
        for item in filas_validas:
            conteo_carreras[item["carrera"]] = conteo_carreras.get(item["carrera"], 0) + 1
        lineas_mail = [
            f"Se cargó la planilla «{archivo.name}» con información nueva" + (" (carga automática desde Google Sheets)." if es_auto else "."),
            f"Período: {periodo_sel}",
            f"Registros cargados: {n_val} · Solicitudes generadas: {len(mapa_sol)}"
            + (f" · Duplicados ignorados: {n_dup}" if n_dup else ""),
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
            "errores_adjuntos": errores_adjuntos,
            "archivo": archivo.name,
            "periodo": periodo_sel,
            "validas": n_val,
            "duplicados": n_dup,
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
            f'<div class="ucn-strip-ok">inasistencias_{esc(periodo_sel)}.xlsx · Listo para descargar</div>',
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
        f"Carrera: {carrera_usuario or 'Todas'}   |   Estado: {estado_sel}   |   Generado el {hoy_chile().strftime('%d/%m/%Y')}",
    )
    csv_bytes = df_export.map(_celda_csv).to_csv(index=False, sep=";").encode("utf-8-sig")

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
            label="Descargar Excel (.xlsx)",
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
CSS_DOCENTES = """<style>
[class*="st-key-doccard_"] { transition:transform .2s ease; margin-bottom:10px; }
[class*="st-key-doccard_"] [data-testid="stMarkdownContainer"] { margin-bottom:0 !important; }
[class*="st-key-doccard_"]:hover { transform:translateY(-6px); }
.doc-card { box-sizing:border-box; background:#fff; border:1px solid #DCE3EE; border-bottom:4px solid #003A70; border-radius:14px;
  padding:18px 12px 14px; text-align:center; height:240px; overflow:hidden; cursor:pointer;
  transition:box-shadow .2s ease, border-color .2s ease; }
.doc-card.off { background:#F1F3F6; border-bottom-color:#A8B0BC; }
.doc-card.pend { border-bottom-color:#E6B800; }
[class*="st-key-doccard_"]:hover .doc-card { border-color:#E87722; box-shadow:0 12px 24px rgba(0,45,114,.18); }
[class*="st-key-doccard_"]:hover .doc-foto { transform:scale(1.1); }
@media (prefers-reduced-motion: reduce) {
  [class*="st-key-doccard_"], .doc-card, .doc-foto { transition:none !important; transform:none !important; } }
[class*="st-key-doccard_"] [data-testid="stElementContainer"]:has(button),
[class*="st-key-ver_doc_"] { display:none !important; }
.doc-foto { transition:transform .2s ease; position:relative; width:84px; height:84px; margin:0 auto 10px; border-radius:50%; overflow:hidden;
  background:#003A70; color:#fff; font-size:28px; font-weight:700; line-height:84px; text-align:center; }
.doc-foto span { position:absolute; inset:0; background-size:cover; background-position:center; }
.doc-foto.off { filter:grayscale(1); opacity:.65; }
.doc-nombre { font-weight:700; color:#002D72; line-height:1.25; }
.doc-sub { font-size:12px; color:#5B6676; margin-top:4px; overflow-wrap:anywhere; }
.doc-estado { font-size:12px; font-weight:600; margin-top:8px; color:#003A70; }
</style>"""


_CSS_FICHA = (
    "<style>.fd{background:#fff;border:1px solid #DCE3EE;border-radius:18px;overflow:hidden;margin-bottom:12px;"
    "box-shadow:0 8px 24px rgba(0,45,114,.08)}"
    ".fd-top{height:92px;background:linear-gradient(120deg,#002D72,#003A70 60%,#E87722)}"
    ".fd-cab{display:flex;flex-wrap:wrap;gap:20px;padding:0 28px;align-items:flex-end}"
    ".fd-cab .doc-foto{margin:-46px 0 0;border:5px solid #fff;width:104px;height:104px;line-height:94px;font-size:34px}"
    ".fd-id{flex:1;min-width:220px;padding-top:14px}.fd-id b{display:block;font-size:24px;color:#002D72}"
    ".fd-id a{color:#5B6676;overflow-wrap:anywhere}"
    ".fd-pill{padding:5px 14px;border-radius:20px;font-size:13px;font-weight:700;background:#E7F5EC;color:#17663A}"
    ".fd-pill.off{background:#ECEFF3;color:#5B6676}.fd-pill.pend{background:#FFF4CC;color:#7A5B00}"
    ".fd-datos,.fd-cursos{display:grid;gap:12px;padding:0 28px;margin-top:20px}"
    ".fd-datos{grid-template-columns:repeat(auto-fit,minmax(130px,1fr))}"
    ".fd-dato{background:#F5F8FD;border-radius:12px;padding:12px 16px;font-size:12px;color:#5B6676}"
    ".fd-dato b{display:block;font-size:22px;color:#002D72}"
    ".fd h4{margin:22px 28px 0;padding:0;font-size:16px;color:#1E293B}"
    ".fd-cursos{grid-template-columns:repeat(auto-fill,minmax(240px,1fr));margin:10px 0 24px}"
    ".fd-curso{border:1px solid #DCE3EE;border-left:5px solid #E87722;border-radius:12px;padding:14px 16px}"
    ".fd-curso b{display:block;color:#002D72;margin-bottom:8px}"
    ".fd-curso span{display:inline-block;background:#EEF2F8;border-radius:8px;padding:2px 9px;margin-right:6px;font-size:12px}"
    "</style>")

def ficha_docente_html(doc: dict, ofertas_doc: list) -> str:
    """Ficha del docente: cabecera, resumen y una tarjeta por curso."""
    clase, texto = estado_docente(doc)
    correo = ("Sin correo registrado" if docente_pendiente(doc)
              else f'<a href="mailto:{esc(doc["email"])}">{esc(doc["email"])}</a>')
    cursos = sorted(ofertas_doc, key=lambda o: str(o.get("periodo", "")), reverse=True)
    tarjetas = "".join(
        f'<div class="fd-curso"><b>{esc((o.get("dim_asignatura") or {}).get("nombre_asignatura", "?"))}</b>'
        f'<span>Paralelo {esc(o.get("paralelo", "A"))}</span><span>{esc(o.get("periodo", ""))}</span></div>'
        for o in cursos
    ) or '<div class="fd-dato">Sin asignaturas asociadas.</div>'
    datos = [
        (len({(o.get("dim_asignatura") or {}).get("nombre_asignatura") for o in cursos}), "Asignaturas"),
        (len(cursos), "Cursos asignados"),
        (esc(cursos[0].get("periodo", "")) if cursos else "Sin cursos", "Último período"),
    ]
    resumen = "".join(f'<div class="fd-dato"><b>{v}</b>{t}</div>' for v, t in datos)
    return (f'{_CSS_FICHA}<div class="fd"><div class="fd-top"></div><div class="fd-cab">{foto_docente_html(doc)}'
            f'<div class="fd-id"><b>{esc(doc["nombre_docente"])}</b>{correo}</div>'
            f'<span class="fd-pill {clase}">{texto}</span></div><div class="fd-datos">{resumen}</div>'
            f'<h4>Asignaturas que dicta</h4><div class="fd-cursos">{tarjetas}</div></div>')

# Hace que tocar la tarjeta equivalga a pulsar su botón «Ver ficha»
_CLIC_TARJETAS_JS = """<script>
setInterval(() => {
  window.parent.document.querySelectorAll('.doc-card').forEach(card => {
    card.tabIndex = 0;
    card.setAttribute('role', 'button');
    card.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); card.click(); } };
    card.onclick = () => {
      const b = card.closest('[class*="st-key-doccard_"]')?.querySelector('button');
      if (b) b.click();
    };
  });
}, 300);
</script>"""


def estado_docente(d: dict) -> tuple:
    if docente_pendiente(d):
        return "pend", "Pendiente de datos"
    return ("on", "Activo") if d.get("activo") else ("off", "Inactivo")


def foto_docente_html(d: dict) -> str:
    """Foto de Google si existe; si no, las iniciales. En gris si la cuenta está inactiva."""
    iniciales = "".join(p[0] for p in str(d["nombre_docente"]).split()[:2]).upper()
    foto = str(d.get("foto_url") or "")
    capa = ""
    if foto.startswith("https://") and not any(c in foto for c in "\'()\""):
        capa = f"<span style=\"background-image:url('{esc(foto)}')\"></span>"
    correo = str(d.get("email") or "").strip().lower()
    if correo and not docente_pendiente(d):
        huella = hashlib.sha256(correo.encode()).hexdigest()
        # d=404: si el correo no tiene foto, no se pinta nada y se ven las iniciales
        capa = f"<span style=\"background-image:url('https://www.gravatar.com/avatar/{huella}?s=200&d=404')\"></span>" + capa
    gris = " off" if estado_docente(d)[0] != "on" else ""
    return f'<div class="doc-foto{gris}">{esc(iniciales)}{capa}</div>'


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

    st.markdown(CSS_DOCENTES, unsafe_allow_html=True)
    ejecutar_js(_CLIC_TARJETAS_JS)
    ver_id = st.session_state.get("doc_ver")
    doc_sel = next((d for d in docentes if int(d["id_docente"]) == ver_id), None)

    # ---- LISTADO DE DOCENTES (TARJETAS) ----
    if doc_sel is None:
        st.markdown('<div class="ucn-section-title">Docentes registrados</div>', unsafe_allow_html=True)
    if docentes and doc_sel is None:
        pendientes_datos = [d for d in docentes if docente_pendiente(d)]
        completos = [d for d in docentes if not docente_pendiente(d)]
        n_act = sum(1 for d in docentes if d.get("activo"))
        ids_activables = [int(d["id_docente"]) for d in completos if not d.get("activo")]
        n_inact = len(ids_activables)
        if pendientes_datos:
            st.markdown(
                f'<div class="ucn-strip-warn">{len(pendientes_datos)} docente(s) se crearon automáticamente desde '
                f'solicitudes o planillas y esperan sus datos: {esc(", ".join(d["nombre_docente"] for d in pendientes_datos))}. '
                f'Toca su tarjeta, pulsa «Editar cuenta» y completa su correo para activarlos (o autoriza su solicitud de acceso).</div>',
                unsafe_allow_html=True,
            )
        msg_masivo = st.session_state.pop("msg_docentes_masivo", None)
        if msg_masivo:
            clase = "ucn-strip-ok" if msg_masivo["ok"] else "ucn-strip-err"
            st.markdown(f'<div class="{clase}">{esc(msg_masivo["texto"])}</div>', unsafe_allow_html=True)

        pendiente = st.session_state.get("docentes_masivo_pend")  # True = activar, False = desactivar
        if pendiente is None:
            ma1, ma2, ma3 = st.columns([1.6, 1.6, 4.0], gap="small", vertical_alignment="center")
            if ma1.button(f"Activar todos ({n_inact})", type="secondary", use_container_width=True,
                          key="doc_activar_todos", disabled=n_inact == 0):
                st.session_state["docentes_masivo_pend"] = True
                st.rerun()
            if ma2.button(f"Desactivar todos ({n_act})", type="secondary", use_container_width=True,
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

        ordenados = sorted(docentes, key=lambda x: x["nombre_docente"].lower())
        for i in range(0, len(ordenados), 4):
            for col, d in zip(st.columns(4, gap="small"), ordenados[i:i + 4]):
                did = int(d["id_docente"])
                clase, texto = estado_docente(d)
                n = sum(1 for o in ofertas if int(o["id_docente"]) == did)
                with col, st.container(key=f"doccard_{did}"):
                    st.markdown(
                        f'<div class="doc-card {clase}">{foto_docente_html(d)}'
                        f'<div class="doc-nombre">{esc(d["nombre_docente"])}</div>'
                        f'<div class="doc-sub">{n} asignatura{"" if n == 1 else "s"}</div>'
                        f'<div class="doc-estado">{texto}</div></div>',
                        unsafe_allow_html=True,
                    )
                    if st.button("Ver ficha", key=f"ver_doc_{did}", use_container_width=True):
                        st.session_state["doc_ver"] = did
                        st.session_state["edit_doc_id"] = None
                        st.rerun()

    elif doc_sel is not None:
        # ---- FICHA DEL DOCENTE ----
        if st.button("Volver a docentes", key="doc_volver"):
            st.session_state.pop("doc_ver", None)
            st.session_state.pop("confirmar_eliminar_docente", None)
            st.session_state["edit_doc_id"] = None
            st.rerun()
        mis_ofertas = [o for o in ofertas if int(o["id_docente"]) == ver_id]
        st.markdown(ficha_docente_html(doc_sel, mis_ofertas), unsafe_allow_html=True)
        if st.button("Editar cuenta", key=f"edit_doc_{ver_id}", type="primary"):
            st.session_state["edit_doc_id"] = ver_id
            st.session_state["edit_doc_nombre"] = doc_sel["nombre_docente"]
            st.session_state["edit_doc_email"] = "" if docente_pendiente(doc_sel) else doc_sel["email"]
            st.session_state["edit_doc_pendiente"] = docente_pendiente(doc_sel)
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
                    "Contraseña (obligatoria, mínimo 8 caracteres)" if es_pend else "Nueva contraseña (dejar vacío para no cambiar)",
                    type="password", key="edit_pass", placeholder="••••••",
                )
                nuevo_activo = st.checkbox("Cuenta activa", value=st.session_state["edit_doc_activo"], key="edit_activo")
            if es_pend:
                st.markdown(
                    '<div class="ucn-strip-info">Esta cuenta se creó automáticamente. Ingresa su correo institucional '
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
                if st.session_state.get("edit_doc_pendiente") and len(nuevo_pass) < 8:
                    errores.append("Define una contraseña de al menos 8 caracteres para el docente.")
                elif nuevo_pass.strip() and len(nuevo_pass) < 8:
                    errores.append("La contraseña debe tener al menos 8 caracteres.")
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
            st.markdown(f'<div class="{"ucn-strip-ok" if ok_c else "ucn-strip-warn"}">{"" if ok_c else ""} {esc(msg_c)}</div>',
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
                        txt += f"  ya lo dicta {nombre_doc.get(dueno, 'otro docente')}"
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
# GUÍA CON UCNIN
# ==============================================================================
UCNIN_PNG = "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"

# Cada paso: (texto visible del elemento a destacar, título, explicación)
GUIA_PAGINAS = {
    "Ingreso": [
        ("Secretaría", "Paso 1: tu perfil", "Elige Secretaría, Jefatura o Docente según tu cargo."),
        ("Sign in with Google", "Paso 2: entrar", "Usa tu correo institucional autorizado. Si tienes contraseña, también puedes escribir tu correo y clave."),
        ("Ingresar", "Con contraseña", "Tras 5 intentos fallidos, ese correo se bloquea unos minutos."),
    ],
    "Solicitud de acceso": [
        ("Nombre y apellido", "Paso 1: tus datos", "Escribe tu nombre completo."),
        ("Correo", "Paso 2: correo", "Usa el mismo correo de Google con el que vas a ingresar."),
        ("Enviar solicitud", "Paso 3: enviar", "Elige tus asignaturas y envía. Secretaría debe autorizarte antes de que puedas entrar."),
    ],
    "Editar docente": [
        ("Nombre completo", "Datos", "Corrige el nombre o el correo del docente."),
        ("Cuenta activa", "Acceso", "Si la desactivas, el docente no podrá ingresar."),
        ("Guardar cambios", "Guardar", "Revisa las asignaturas y paralelos antes de guardar."),
        ("Eliminar profesor", "Eliminar", "Es definitivo. Si solo quieres quitar el acceso, desactiva la cuenta."),
    ],
    "Inicio": [
        ("Solo mi carrera", "Tu carrera", "Encendido ves solo tu carrera. Apágalo si falta tu compañera y debes atender la otra."),
        ("Registrar solicitud", "1. Registrar", "Úsalo cuando un estudiante entrega un justificante. Ingresas sus datos, las fechas y sus asignaturas."),
        ("Consultar", "2. Consultar", "Sirve para saber en qué quedó una solicitud: En proceso, Aceptado o Rechazado. También puedes editarla."),
        ("Cargar planilla", "3. Cargar planilla", "Si tienes muchas solicitudes en Excel, súbelas juntas en vez de escribirlas una por una."),
        ("Generar reporte", "4. Reportes", "Filtra la información que necesitas y descárgala en Excel."),
        ("Docentes", "5. Docentes", "Fichas de los docentes: corregir datos, activar o desactivar cuentas."),
        ("Solicitudes", "6. Solicitudes de acceso", "Docentes que entraron con Google y esperan que los autorices. El número indica los pendientes."),
        ("Mi cuenta", "Tu cuenta", "Aquí cambias tu contraseña (con Google se administra en tu cuenta Google). Al terminar, usa «Cerrar sesión»."),
    ],
    "Inicio Jefatura": [
        ("Solo mi carrera", "Tu carrera", "Encendido decides solo sobre tu carrera. Apágalo para atender la otra si falta su Jefatura."),
        ("Consultar y revisar", "Tu tarea principal", "El número entre paréntesis son las solicitudes que esperan tu decisión."),
        ("Mi cuenta", "Tu cuenta", "Aquí cambias tu contraseña (con Google se administra en tu cuenta Google). Al terminar, usa «Cerrar sesión»."),
        ("Mi cuenta", "¿Dejas el cargo?", "Abre «Mi cuenta» y luego «Entregar la jefatura a otra persona», también si entras con Google. Pierdes el acceso de inmediato."),
    ],
    "Registrar solicitud": [
        ("Carrera", "Paso 1: carrera", "Elígela primero: define las asignaturas. Para registrar una de la otra carrera, apaga «Solo mi carrera»."),
        ("RUT del estudiante", "Paso 2: estudiante", "Escribe el RUT, por ejemplo 12.345.678-5. La app revisa el dígito verificador. Los campos con * son obligatorios."),
        ("Fecha de inicio", "Paso 3: inasistencia", "Indica el primer y el último día que faltó. Si fue un solo día, usa la misma fecha."),
        ("+ Agregar asignatura", "Paso 4: asignaturas", "Elige nivel, asignatura y paralelo, y presiona este botón. Repite por cada asignatura afectada."),
        ("Fecha de entrega", "Paso 5: entrega", "Es el día en que el estudiante entregó el justificante. No puede ser futura ni anterior a la inasistencia."),
        ("Antecedentes recibidos", "Paso 6: respaldo", "Adjunta el certificado en PDF o imagen. No subas dos veces el mismo archivo."),
        ("Justificante físico", "¿Lo entregó en papel?", "Marca esta casilla. Sin archivo ni marca, Jefatura no podrá aceptar la solicitud."),
        ("Guardar solicitud", "Paso 7: guardar", "Revisa los datos y guarda. Quedará «En proceso» hasta que Jefatura decida. Anota el número de solicitud."),
    ],
    "Consultar solicitudes": [
        ("RUT o nombre del estudiante", "Buscar", "Basta con parte del nombre o el RUT. Déjalo vacío para ver a todos."),
        ("Solo mi carrera", "Carrera", "Apágalo para buscar también en la otra carrera."),
        ("Estado actual", "Filtrar", "«En proceso» espera decisión. «Aceptado» y «Rechazado» ya fueron resueltas."),
        ("Buscar", "Ver resultados", "Presiona aquí para aplicar los filtros."),
        ("Editar", "Corregir", "Permite arreglar datos o agregar antecedentes. No cambia la decisión de Jefatura."),
    ],
    "Consultar y revisar": [
        ("RUT o", "Encontrar", "Busca por estudiante si necesitas una solicitud en particular."),
        ("Solo mi carrera", "Carrera", "Apágalo si necesitas revisar solicitudes de la otra carrera."),
        ("Estado actual", "Pendientes", "Empieza por «En proceso»: son las que esperan tu decisión."),
        ("Buscar", "Abrir", "Aplica el filtro y elige una solicitud para ver su detalle y antecedentes."),
        ("Aceptar", "Aceptar", "Úsalo si el respaldo justifica las fechas. Necesita un archivo o justificante físico."),
        ("Rechazar", "Rechazar", "Antes, escribe el motivo en la observación de la revisión."),
        ("Solicitar antecedentes", "Pedir más datos", "Explica qué falta. La solicitud sigue «En proceso»."),
    ],
    "Cargar planilla": [
        ("Plantilla de carga", "Paso 1: plantilla", "Descárgala y llénala sin cambiar los nombres de las columnas."),
        ("@[data-testid=\"stFileUploader\"]", "Paso 2: subir", "Elige tu archivo. Todavía no se guarda nada."),
        ("Cargar desde Google Sheets", "Otra opción", "También puedes usar el enlace de una planilla de Google compartida."),
        ("@.ucn-table-wrap", "Paso 3: revisar y cargar", "Corrige las filas con errores. Las de la otra carrera requieren apagar «Solo mi carrera». Las cargadas quedan «En proceso»."),
    ],
    "Generar reporte": [
        ("Período académico", "Paso 1: filtros", "Elige el período y el estado de las solicitudes que necesitas."),
        ("Preparar reporte", "Paso 2: preparar", "La app reúne las solicitudes que cumplen tus filtros."),
        ("Descargar Excel", "Paso 3: descargar", "Guarda el archivo en tu equipo y ábrelo con Excel."),
    ],
    "Gestionar docentes": [
        ("@.doc-card", "Tarjetas", "Cada cuadro es un docente. Tócalo para ver su ficha y sus asignaturas."),
        ("Activar todos", "Activar", "Devuelve el acceso a las cuentas con datos completos. Pide confirmación."),
        ("Desactivar todos", "Desactivar", "Quita el acceso a todos, por ejemplo al cerrar un semestre. Pide confirmación."),
    ],
    "Ficha docente": [
        ("Editar cuenta", "Editar", "Cambia nombre, correo, contraseña, estado y asignaturas. La contraseña nueva necesita 8 caracteres."),
        ("Volver a docentes", "Volver", "Regresa a las tarjetas de todos los docentes."),
    ],
    "Solicitudes de acceso": [
        ("Resolución", "Decidir", "Revisa el correo y las asignaturas, y marca Autorizar o Rechazar. Al rechazar puedes indicar el motivo."),
        ("Confirmar", "Confirmar", "Aplica tu decisión y avisa por correo al docente."),
    ],
    "Docente": [
        ("Período académico", "Paso 1: semestre", "Elige el período que quieres revisar."),
        ("Todos mis cursos", "Paso 2: curso", "Muestra todos tus cursos o elige uno solo."),
        ("Buscar estudiante", "Paso 3: buscar", "Escribe un nombre o RUT para ver solo a ese estudiante."),
        ("@.ucn-kpi-card", "Resumen", "Justificaciones aceptadas, estudiantes distintos y otros totales de lo que estás viendo."),
        ("@.ucn-table-wrap", "Nómina", "Indica quién faltó, a qué asignatura y entre qué fechas. Úsala para reprogramar evaluaciones."),
        ("Descargar mi nómina", "Descargar", "Guarda en Excel la nómina que estás viendo."),
    ],
}

GUIA_INTRO = {
    "Ingreso": "¡Hola! Soy Ucnin. Te ayudo a entrar a Gestión de Inasistencias. Encontrarás el botón «Guía» en cada pantalla.",
    "Solicitud de acceso": "¿Eres docente y aún no tienes cuenta? Pídela en tres pasos.",
    "Editar docente": "Aquí cambias los datos, el acceso y las asignaturas de un docente.",
    "Inicio": "Este es tu punto de partida. Te explico para qué sirve cada botón. En cada apartado, presiona «Guía» y te acompaño.",
    "Inicio Jefatura": "Aquí resuelves las justificaciones de tu carrera. Te muestro por dónde empezar.",
    "Registrar solicitud": "Vamos a ingresar una justificación en 7 pasos: carrera, estudiante, fechas, asignaturas, entrega, respaldo y guardar.",
    "Consultar solicitudes": "Aquí encuentras solicitudes ya ingresadas, ves su estado y corriges datos.",
    "Consultar y revisar": "Aquí buscas una solicitud, revisas su respaldo y decides: aceptar, rechazar o pedir antecedentes.",
    "Cargar planilla": "Aquí ingresas muchas solicitudes a la vez: descargar plantilla, llenarla, subirla y revisar.",
    "Generar reporte": "Aquí obtienes un Excel en 3 pasos: filtrar, preparar y descargar.",
    "Gestionar docentes": "Aquí administras quién de los docentes puede ingresar y qué asignaturas dicta.",
    "Ficha docente": "Estos son los datos del docente y las asignaturas que dicta.",
    "Solicitudes de acceso": "Aquí decides si un docente nuevo puede entrar al sistema.",
    "Docente": "Aquí revisas las inasistencias aceptadas de tus cursos y descargas tu nómina.",
}

_GUIA_JS = r"""
<script>
const C = __CONFIG__;
const W = window.parent, D = W.document;
D.querySelectorAll('.ucnin').forEach(e => e.remove());
if (W.ucninLimpiar) { try { W.ucninLimpiar(); } catch (e) {} }

function crear(tag, css, padre) {
  const e = D.createElement(tag); e.className = 'ucnin'; e.style.cssText = css;
  (padre || D.body).appendChild(e); return e;
}
const btnCss = 'border:1px solid #003A70;border-radius:20px;padding:6px 14px;cursor:pointer;font:600 13px Inter,sans-serif;';
const abrir = crear('button', btnCss + 'position:fixed;right:18px;bottom:80px;z-index:999990;background:#003A70;color:#fff;');
abrir.textContent = 'Guía';

// Modo noche: se invierten los colores y se restauran fotos, encabezado y botones principales
if (!D.getElementById('ucn-noche-css')) {
  const css = D.createElement('style'); css.id = 'ucn-noche-css';
  css.textContent = `
    html { transition: filter .35s ease; }
    html.ucn-noche { filter: invert(.91) hue-rotate(180deg); background: #fff; }
    html.ucn-noche img, html.ucn-noche .doc-foto span, html.ucn-noche .ucn-banner,
    html.ucn-noche [data-testid="stBaseButton-primary"], html.ucn-noche .ucn-luna {
      filter: invert(1) hue-rotate(180deg); }`;
  D.head.appendChild(css);
}
const luna = crear('button', btnCss + 'position:fixed;right:96px;bottom:72px;z-index:999990;width:46px;height:46px;padding:0;border-radius:50%;font-size:22px;transition:transform .2s ease, background .3s ease;box-shadow:0 4px 12px rgba(0,0,0,.25);');
luna.className = 'ucnin ucn-luna';
const ICONO_LUNA = '<svg viewBox="0 0 24 24" width="22" height="22" fill="#E6B800" style="display:block;margin:auto"><path d="M20 14.5A8.5 8.5 0 0 1 9.5 4a8.5 8.5 0 1 0 10.500 10.500z"/></svg>';
const ICONO_SOL = '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="#002D72" stroke-width="2" stroke-linecap="round" style="display:block;margin:auto"><circle cx="12" cy="12" r="4.200"/><path d="M12 2v2.500M12 19.500V22M2 12h2.500M19.500 12H22M4.900 4.900l1.800 1.800M17.300 17.300l1.800 1.800M19.100 4.900l-1.800 1.800M6.700 17.300l-1.800 1.800"/></svg>';
function modoNoche(activo) {
  D.documentElement.classList.toggle('ucn-noche', activo);
  luna.innerHTML = activo ? ICONO_SOL : ICONO_LUNA;
  luna.title = activo ? 'Cambiar a modo día' : 'Cambiar a modo noche';
  luna.setAttribute('aria-label', luna.title);
  luna.style.background = activo ? '#87CEEB' : '#000';
  luna.style.borderColor = activo ? '#4FB3DF' : '#000';
}
let noche = false;
try { noche = W.localStorage.getItem('ucn_noche') === '1'; } catch (e) {}
modoNoche(noche);
luna.onclick = () => {
  noche = !noche; modoNoche(noche);
  try { W.localStorage.setItem('ucn_noche', noche ? '1' : '0'); } catch (e) {}
};
luna.onmouseenter = () => { luna.style.transform = 'translateY(-3px)'; };
luna.onmouseleave = () => { luna.style.transform = 'none'; };

// Flecha «atrás» del navegador: vuelve a Inicio sin salir de la app (salir borra la sesión)
if (!W.ucnAtras) {
  const sc = D.createElement('script');
  sc.textContent = `
    window.ucnAtras = true;
    const dentro = () => !!document.querySelector('.ucnin');
    document.addEventListener('click', () => {
      if (dentro() && !(history.state && history.state.ucn)) history.pushState({ucn: 1}, '', location.href);
    }, true);
    window.addEventListener('popstate', () => {
      if (!dentro()) return;
      history.pushState({ucn: 1}, '', location.href);
      [...document.querySelectorAll('button')].find(b => b.innerText.trim() === 'Inicio')?.click();
    });`;
  D.head.appendChild(sc);
}

let i = 0, velo, foco, caja;
function buscar(q) {
  if (!q) return null;
  if (q[0] === '@') return D.querySelector(q.slice(1));
  const els = D.querySelectorAll('button, [data-testid="stWidgetLabel"]');
  for (const e of els) {
    if (e.className === 'ucnin' || !e.getClientRects().length) continue;
    if (e.innerText.trim().startsWith(q)) {
      return e.closest('[data-testid="stElementContainer"], .element-container') || e;
    }
  }
  return null;
}
function ubicar() {
  if (!caja) return;
  const t = buscar(C.pasos[i].q);
  const vw = W.innerWidth, vh = W.innerHeight;
  const r = t ? t.getBoundingClientRect() : null;
  foco.style.left = (r ? r.left - 6 : vw / 2) + 'px';
  foco.style.top = (r ? r.top - 6 : vh / 2) + 'px';
  foco.style.width = (r ? r.width + 12 : 0) + 'px';
  foco.style.height = (r ? r.height + 12 : 0) + 'px';
  foco.style.outline = r ? '3px solid #E87722' : 'none';
  const h = caja.offsetHeight, w = caja.offsetWidth;
  let x = (vw - w) / 2, y = (vh - h) / 2;
  if (r) {
    x = Math.min(Math.max(10, r.left), vw - w - 10);
    y = r.bottom + 16 + h < vh ? r.bottom + 16 : r.top - h - 16;
    if (y < 10) y = vh - h - 10;
  }
  caja.style.left = x + 'px'; caja.style.top = y + 'px';
}
function pintar() {
  const p = C.pasos[i];
  caja.innerHTML = '';
  const fila = crear('div', 'display:flex;gap:12px;align-items:center;', caja);
  crear('img', 'width:84px;flex:none;', fila).src = 'data:image/png;base64,' + C.img;
  const txt = crear('div', '', fila);
  crear('div', 'font-weight:700;color:#003A70;margin-bottom:4px;', txt).textContent = p.t;
  crear('div', 'color:#334155;', txt).textContent = p.d;
  const barra = crear('div', 'display:flex;gap:5px;margin-top:10px;', txt);
  C.pasos.forEach((_, n) => crear('span', 'height:6px;border-radius:3px;width:' + (n === i ? '18px;background:#E87722;' : '6px;background:#CBD5E1;'), barra));
  const pie = crear('div', 'display:flex;gap:8px;margin-top:12px;justify-content:flex-end;', caja);
  function boton(texto, fn, lleno) {
    const b = crear('button', btnCss + (lleno ? 'background:#003A70;color:#fff;' : 'background:#fff;color:#003A70;'), pie);
    b.textContent = texto; b.onclick = fn; return b;
  }
  boton('Saltar guía', cerrar).style.marginRight = 'auto';
  if (i > 0) boton('Volver', () => { i--; pintar(); });
  boton(i === C.pasos.length - 1 ? 'Finalizar' : 'Siguiente',
        () => { if (i === C.pasos.length - 1) cerrar(); else { i++; pintar(); } }, true);
  const t = buscar(p.q);
  if (t) t.scrollIntoView({block: 'center'});
  ubicar(); setTimeout(ubicar, 250);
}
function cerrar() {
  [velo, foco, caja].forEach(e => e && e.remove()); caja = null;
}
function iniciar() {
  cerrar(); i = 0;
  velo = crear('div', 'position:fixed;inset:0;z-index:999991;');
  foco = crear('div', 'position:fixed;z-index:999992;border-radius:10px;pointer-events:none;box-shadow:0 0 0 9999px rgba(8,20,40,.62);transition:all .2s;');
  caja = crear('div', 'position:fixed;z-index:999993;box-sizing:border-box;width:min(380px,calc(100vw - 20px));background:#fff;border-radius:16px;padding:16px;font:14px Inter,sans-serif;box-shadow:0 10px 30px rgba(0,0,0,.3);');
  pintar();
}
abrir.onclick = iniciar;
W.addEventListener('resize', ubicar); D.addEventListener('scroll', ubicar, true);
W.ucninLimpiar = () => { W.removeEventListener('resize', ubicar); D.removeEventListener('scroll', ubicar, true); };
setTimeout(() => {
  let vista = false;
  try { vista = W.localStorage.getItem(C.clave); W.localStorage.setItem(C.clave, '1'); } catch (e) {}
  if (!vista) iniciar();
}, 1200);
</script>
"""

def render_guia():
    """Botón «Guía» en la esquina; la primera vez en cada navegador se abre sola."""
    u = st.session_state.usuario
    if u is None:
        pagina = "Solicitud de acceso" if st.session_state.get("modo_registro_docente") else "Ingreso"
    else:
        pagina = "Docente" if u["rol"] == "Docente" else st.session_state.pagina
    bienvenida = ("", "¡Hola! Soy Ucnin", "Te doy la bienvenida a Gestión de Inasistencias. "
                  "Te mostraré qué hacer. Puedes volver a verme con el botón «Guía».")
    if pagina == "Gestionar docentes" and st.session_state.get("doc_ver"):
        pagina = "Editar docente" if st.session_state.get("edit_doc_id") else "Ficha docente"
    titulo = f"Soy Ucnin: {pagina}"
    if pagina == "Inicio" and u and u["rol"] == "Jefatura de Carrera":
        pagina = "Inicio Jefatura"
    bienvenida = ("", titulo, GUIA_INTRO.get(pagina, bienvenida[2]))
    pasos = [{"q": q, "t": t, "d": d} for q, t, d in [bienvenida] + GUIA_PAGINAS.get(pagina, [])]
    config = {"pasos": pasos, "img": UCNIN_PNG, "clave": f"ucnin_guia_{pagina}"}
    ejecutar_js(_GUIA_JS.replace("__CONFIG__", json.dumps(config)))

# ==============================================================================
# ENRUTADOR PRINCIPAL
# ==============================================================================
if st.session_state.usuario is not None:
    cerrar_periodos_vencidos()  # antes de dibujar, para que la página ya muestre los estados finales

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

render_guia()
