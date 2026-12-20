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
import uuid
from datetime import date, datetime, timedelta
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

# Correos de prueba autorizados fuera de @ucn.cl (retirar al transferir a producción)
CORREOS_PRUEBA_GOOGLE = {
    "jonathan.gonzalez@alumnos.ucn.cl",
}
DOMINIOS_PERMITIDOS_GOOGLE = ("@ucn.cl",)

def correo_google_permitido(email: str) -> bool:
    e = str(email or "").strip().lower()
    return bool(e) and (e in CORREOS_PRUEBA_GOOGLE or e.endswith(DOMINIOS_PERMITIDOS_GOOGLE))

def _usuario_oidc_actual() -> dict:
    """Lee el usuario autenticado por Google OIDC en Streamlit (si existe)."""
    try:
        user_obj = getattr(st, "user", None)
        if not user_obj or not getattr(user_obj, "is_logged_in", False):
            return {}
        if isinstance(user_obj, dict):
            return dict(user_obj)
        return {
            "email": getattr(user_obj, "email", ""),
            "name": getattr(user_obj, "name", ""),
            "email_verified": getattr(user_obj, "email_verified", True),
        }
    except Exception:
        return {}

def carrera_del_usuario(user: dict):
    """Carrera asignada al usuario según su correo (None = sin restricción)."""
    correo = str((user or {}).get("email", "")).strip().lower()
    return CARRERA_POR_CORREO.get(correo)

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

def error_periodo(periodo: str, f_ini, f_ter):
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
.ucn-kpi-card.gold-accent { border-top-color: #E6B800; }
.ucn-kpi-card.green-accent { border-top-color: #256747; }
.ucn-kpi-info-title { font-size: 13.5px; font-weight: 600; color: #475569; margin-bottom: 2px; }
.ucn-kpi-info-sub { font-size: 12px; color: #64748B; }
.ucn-kpi-number { font-size: 32px; font-weight: 800; color: #003A70; line-height: 1; background: #EEF3F8; padding: 10px 18px; border-radius: 12px; }
.ucn-kpi-card.gold-accent .ucn-kpi-number { background: #FBF4E3; color: #825F1A; }
.ucn-kpi-card.green-accent .ucn-kpi-number { background: #EAF5EE; color: #256747; }

/* TABLAS MODERNAS */
.ucn-section-title { font-size: 16.5px; font-weight: 700; color: #1E293B; margin: 18px 0 10px 0; display: flex; align-items: center; gap: 8px; }
.ucn-table-wrap { background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 14px; overflow-x: auto; margin-bottom: 14px; box-shadow: 0 2px 10px rgba(15, 23, 42, 0.03); }
table.ucn-table { width: 100%; border-collapse: collapse; font-size: 13.5px; color: #334155; border: none; }
table.ucn-table thead tr { background-color: #F8FAFC; border-bottom: 1px solid #E2E8F0; }
table.ucn-table th { text-align: left; padding: 13px 18px; font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.4px; color: #64748B; white-space: nowrap; border: none !important; }
table.ucn-table td { padding: 14px 18px; border-bottom: 1px solid #F1F5F9; border-left: none !important; border-right: none !important; vertical-align: middle; }
table.ucn-table tbody tr:last-child td { border-bottom: none; }
table.ucn-table tbody tr { transition: background-color 0.14s ease; }
table.ucn-table tbody tr:hover { background-color: #F8FAFC; }
table.ucn-table tbody tr.ucn-row-selected { background-color: #EEF3F8 !important; }
.ucn-sol-id { font-weight: 700; color: #4E73A3; font-size: 14px; }
.ucn-file-link { color: #B4691E; font-weight: 500; font-size: 13px; }

.ucn-badge { display: inline-block; padding: 5px 14px; border-radius: 999px; font-size: 12px; font-weight: 600; text-align: center; min-width: 94px; white-space: nowrap; }
.ucn-badge-proceso { background-color: #FBF4E3; color: #825F1A; }
.ucn-badge-aceptado { background-color: #EAF5EE; color: #256747; }
.ucn-badge-rechazado { background-color: #FCEEEE; color: #A73535; }

.ucn-step-header { display: flex; align-items: center; gap: 10px; margin: 0 0 14px 0; padding-bottom: 10px; border-bottom: 1px solid #F1F5F9; }
.ucn-step-num { display: inline-flex; align-items: center; justify-content: center; width: 24px; height: 24px; border-radius: 999px; background: #003A70; color: #FFFFFF; font-size: 12px; font-weight: 700; flex-shrink: 0; }
.ucn-step-title { font-size: 15px; font-weight: 700; color: #1E293B; }
.ucn-step-sub { font-size: 12.5px; color: #64748B; margin-left: auto; }

.ucn-strip-ok { background: #EAF5EE; border: 1px solid #CBE6D5; color: #256747; border-radius: 10px; padding: 11px 16px; font-size: 13.5px; font-weight: 600; margin: 8px 0 12px 0; }
.ucn-strip-err { background: #FCEEEE; border: 1px solid #F3CACA; color: #A73535; border-radius: 10px; padding: 11px 16px; font-size: 13px; font-weight: 600; margin: 8px 0 12px 0; }
.ucn-strip-warn { background: #FBF4E3; border: 1px solid #EFE0B8; color: #825F1A; border-radius: 10px; padding: 11px 16px; font-size: 13px; font-weight: 500; margin: 8px 0 12px 0; }
.ucn-strip-info { background: #EEF3F8; border: 1px solid #DCE5F0; color: #334155; border-radius: 10px; padding: 11px 16px; font-size: 13px; font-weight: 500; margin: 8px 0 12px 0; }

.ucn-soft-box { background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 12px; padding: 13px 16px; margin: 0; }
.ucn-soft-box-title { font-size: 15px; font-weight: 700; color: #003A70; margin-bottom: 3px; }
.ucn-soft-box-sub { font-size: 13px; color: #475569; line-height: 1.45; }
.ucn-summary-bar { display: flex; flex-wrap: wrap; gap: 22px; background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px; padding: 12px 18px; font-size: 13px; font-weight: 600; color: #003A70; margin-bottom: 12px; }

div[data-testid="stHorizontalBlock"]:has(.ucn-grid-head) { background: #F8FAFC; border-bottom: 1px solid #E2E8F0; border-radius: 10px 10px 0 0; padding: 10px 6px; margin: 0 !important; }
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) { border-bottom: 1px solid #F1F5F9; padding: 8px 6px; margin: 0 !important; transition: background-color 0.14s ease; }
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row):hover { background: #F8FAFC; }
.ucn-grid-head-txt { font-size: 11.5px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.4px; color: #64748B; }
.ucn-grid-cell { font-size: 13px; color: #334155; line-height: 1.4; word-break: break-word; }
.ucn-grid-lbl { display: none; }
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) div.stButton > button { min-height: 34px !important; height: auto !important; font-size: 12.5px !important; padding: 4px 8px !important; white-space: nowrap !important; min-width: 88px !important; }
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) div.stButton > button p { white-space: nowrap !important; overflow: visible !important; text-overflow: clip !important; }
div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) .ucn-file-link { display: inline-block; margin: 1px 0; word-break: break-all; }
</style>
"""

_COL = ':is(div[data-testid="stColumn"], div[data-testid="column"])'
CSS_MOVIL = """
<style>
div[data-testid="stElementContainer"]:has(.ucn-nav-marker),
.element-container:has(.ucn-nav-marker) { display: none !important; }
@media (max-width: 768px) {
    .block-container { max-width: 100% !important; padding: 0.6rem 0.75rem 6.5rem 0.75rem !important; }
    .stApp:has(.ucn-login-fixedbar) .block-container { padding-top: 4.8rem !important; padding-bottom: 2rem !important; }
    div[data-testid="stHorizontalBlock"] { flex-wrap: wrap !important; gap: 0.6rem !important; }
    div[data-testid="stHorizontalBlock"] > §COL§ { flex: 1 1 100% !important; width: 100% !important; min-width: 100% !important; }
    div[data-testid="stHorizontalBlock"] > §COL§:has(.stButton, .stDownloadButton):not(:has(input, textarea, [data-baseweb="select"], [data-testid="stFileUploader"], [data-testid="stMarkdown"])) { flex: 1 1 calc(50% - 0.6rem) !important; min-width: calc(50% - 0.6rem) !important; width: auto !important; }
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
    html body [data-testid="stVerticalBlockBorderWrapper"],
    html body div[data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"] .ucn-solid-card),
    html body div[data-testid="stVerticalBlock"]:has(> .element-container .ucn-solid-card) { padding: 1rem !important; border-radius: 14px !important; }
    .ucn-kpi-card { padding: 14px 16px; margin-bottom: 8px; }
    .ucn-kpi-number { font-size: 26px; padding: 8px 14px; }
    .ucn-section-title { font-size: 15px; margin: 14px 0 8px 0; }
    .ucn-summary-bar { gap: 8px 16px; padding: 10px 14px; font-size: 12.5px; }
    .ucn-table-wrap { background: transparent; border: none; box-shadow: none; overflow: visible; }
    table.ucn-table, table.ucn-table tbody, table.ucn-table tr, table.ucn-table td { display: block; width: 100%; box-sizing: border-box; }
    table.ucn-table thead { display: none; }
    table.ucn-table tbody tr { background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 14px; padding: 6px 14px; margin-bottom: 10px; box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05); }
    table.ucn-table td { position: relative; padding: 8px 0 8px 40% !important; min-height: 20px; border-bottom: 1px dashed #E8EEF5 !important; word-break: break-word; }
    table.ucn-table tbody tr td:last-child { border-bottom: none !important; }
    table.ucn-table td::before { content: attr(data-label); position: absolute; left: 0; top: 9px; width: 36%; font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.3px; color: #64748B; }
    .ucn-badge { min-width: auto; }
    div[data-testid="stHorizontalBlock"]:has(.ucn-grid-head) { display: none !important; }
    div[data-testid="stHorizontalBlock"]:has(.ucn-grid-row) { border: 1px solid #E2E8F0; border-radius: 14px; padding: 10px 12px !important; margin-bottom: 10px !important; gap: 0.35rem !important; background: #FFFFFF; }
    .ucn-grid-lbl { display: block; font-size: 10.5px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.3px; color: #64748B; margin-bottom: 2px; }
    html body input, html body textarea { font-size: 16px !important; }
    html body div.stButton > button, html body div.stDownloadButton > button, html body div.stFormSubmitButton > button { min-height: 46px !important; height: auto !important; padding: 6px 14px !important; }
    .ucn-login-fixedbar { height: 56px !important; padding: 0 14px !important; }
    .ucn-login-fixedbar .ucn-campus-tag, .ucn-login-fixedbar .ucn-unit-sub { display: none !important; }
    .ucn-login-left-col { min-height: auto !important; border-right: none !important; border-bottom: 4px solid #E6B800 !important; padding: 0 0 18px 0 !important; }
    .ucn-hero-h1 { font-size: 28px !important; }
    .ucn-hero-p { font-size: 15px !important; margin-bottom: 14px !important; max-width: 100% !important; }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) {
        position: fixed !important; left: 0 !important; right: 0 !important; bottom: 0 !important; z-index: 9990 !important;
        width: 100% !important; margin: 0 !important; flex-wrap: nowrap !important; gap: 4px !important;
        background: #FFFFFF; border-top: 1px solid #DCE5F0; box-shadow: 0 -4px 16px rgba(0, 28, 70, 0.10);
        padding: 6px 6px calc(6px + env(safe-area-inset-bottom, 0px)) 6px !important;
    }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) > §COL§:has(.stButton),
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) > §COL§ { flex: 1 1 0 !important; min-width: 0 !important; width: auto !important; }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) > §COL§:not(:has(.stButton)) { display: none !important; }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) div.stButton > button { height: 54px !important; min-height: 54px !important; padding: 2px 3px !important; border-radius: 12px !important; }
    html body .stApp div[data-testid="stHorizontalBlock"]:has(.ucn-nav-marker) div.stButton > button p { font-size: 10.5px !important; line-height: 1.15 !important; white-space: normal !important; text-align: center !important; }
}
</style>
""".replace("§COL§", _COL)

st.markdown(CSS_BASE + CSS_MOVIL, unsafe_allow_html=True)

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
    return str((doc or {}).get("email", "")).lower().endswith("@" + DOMINIO_DOCENTE_PENDIENTE)

def existe_docente(nombre_docente: str, docentes: list) -> bool:
    clave = normalizar_texto_clave(nombre_docente)
    return any(normalizar_texto_clave(d["nombre_docente"]) == clave for d in docentes)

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
    return f"{limpio[:-1]}-{limpio[-1]}" if len(limpio) >= 2 else limpio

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
    suma, multiplicador = 0, 2
    for digito in reversed(cuerpo):
        suma += int(digito) * multiplicador
        multiplicador = 2 if multiplicador == 7 else multiplicador + 1
    resto = 11 - (suma % 11)
    dv_esperado = "0" if resto == 11 else ("K" if resto == 10 else str(resto))
    return dv == dv_esperado

def validar_email(correo: str) -> bool:
    return bool(re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", correo.strip()))

def mensaje_error_bd(exc: Exception) -> str:
    txt = str(exc).lower()
    if "uq_solicitud_asignatura_paralelo" in txt or ("numero_solicitud" in txt and "duplicate" in txt):
        return ("Una misma solicitud no puede tener dos veces la misma asignatura con el mismo paralelo. "
                "Si son días distintos, amplía el rango de fechas o regístralo en otra solicitud.")
    if "uq_oferta_semestral" in txt or ("oferta_docente" in txt and "duplicate" in txt):
        return "Ese curso (asignatura y paralelo) ya tiene un docente asignado en ese período."
    if "email" in txt and ("duplicate" in txt or "unique" in txt):
        return "Ese correo ya está registrado en otra cuenta."
    if "violates check constraint" in txt:
        return "Algún dato no cumple las reglas de la base de datos (revisa carrera, fechas y valores)."
    if "violates foreign key" in txt:
        return "Algún dato hace referencia a un registro que no existe (asignatura, estudiante o funcionario)."
    return f"Error de base de datos ({type(exc).__name__})."

def filtrar_por_texto(df: pd.DataFrame, consulta: str) -> pd.DataFrame:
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
    if (user or {}).get("rol") != "Jefatura de Carrera" or df.empty:
        return df
    carrera = carrera_del_usuario(user)
    if not carrera:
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
    try:
        r = supabase.rpc("siguiente_numero_solicitud", {}).execute()
        if r.data is not None:
            return int(r.data if not isinstance(r.data, list) else r.data[0])
    except Exception:
        pass
    res = (
        supabase.table("hechos_justificacion")
        .select("numero_solicitud")
        .order("numero_solicitud", desc=True)
        .limit(1)
        .execute()
    )
    return int(res.data[0]["numero_solicitud"]) + 1 if res.data else 1001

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
    estudiantes = supabase.table("dim_estudiante").select("*").execute().data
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
        ins = (
            supabase.table("dim_docente")
            .insert(
                {
                    "nombre_docente": nom_limpio,
                    "email": email_docente_provisorio(nom_limpio),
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
        return (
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
            .execute()
        )

    try:
        res = _leer(True)
        st.session_state["col_ruta_ok"] = True
    except Exception:
        res = _leer(False)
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
        & (df_existente["paralelo"].str.upper() == par_norm)
        & (df_existente["estado"].isin(["En proceso", "Aceptado"]))
    ]
    for _, ex in activos.iterrows():
        ex_ini = ex["fecha_inicio_ausencia"]
        ex_ter = ex["fecha_termino_ausencia"]
        if f_ini <= ex_ter and f_ter >= ex_ini:
            tipo = "duplicado exacto" if (f_ini == ex_ini and f_ter == ex_ter) else "cruce de fechas"
            return (
                f"Se detectó un {tipo} con la Solicitud #{ex['numero_solicitud']} "
                f"({ex['estado']}) en {ex['nombre_asignatura']} (Par. {par_norm}, "
                f"{formatear_rango_inasistencia(ex_ini, ex_ter)})."
            )
    return None

def parsear_fecha_flexible(valor):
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
# ENVÍO DE CORREOS POR SMTP
# ==============================================================================
PIE = ("Mensaje automático del sistema de Gestión de Inasistencias · ECIEM UCN. "
       "Ingresa a la plataforma para revisar el detalle.")

def _lista(valor) -> list:
    if not valor:
        return []
    if isinstance(valor, str):
        valor = valor.replace(";", ",").split(",")
    return [str(v).strip() for v in valor if str(v).strip()]

def config_desde(secretos) -> tuple:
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
        clave = clave.replace(" ", "")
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
    if cfg["mode"] == "prueba":
        return list(dict.fromkeys(cfg["test_to"]))
    return list(dict.fromkeys(list(correos_jefatura) + cfg["cc"]))

PIE_ESTUDIANTE = ("Mensaje automático de la Escuela de Ciencias Empresariales · UCN Coquimbo. "
                  "Ante cualquier duda, acércate a la Secretaría de la Escuela.")

def _linea_html(linea) -> str:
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

def _secretos_dict() -> dict:
    try:
        return dict(st.secrets)
    except Exception:
        return {}

def correos_jefatura_por_carrera(carreras) -> list:
    inverso = {normalizar_texto_clave(v): k for k, v in CARRERA_POR_CORREO.items()}
    return sorted({inverso[normalizar_texto_clave(c)] for c in carreras if normalizar_texto_clave(c) in inverso})

def enviar_aviso_correo(asunto: str, lineas: list, carreras) -> tuple:
    return enviar_aviso(_secretos_dict(), asunto, lineas, correos_jefatura_por_carrera(carreras))

def render_aviso_correo():
    aviso = st.session_state.get("aviso_correo")
    if not aviso:
        return
    clase = "ucn-strip-ok" if aviso["ok"] else "ucn-strip-warn"
    icono = "✉️" if aviso["ok"] else "⚠️"
    st.markdown(f'<div class="{clase}">{icono} {esc(aviso["mensaje"])}</div>', unsafe_allow_html=True)

def enviar_notificacion_estudiante(email_estudiante: str, asunto: str, lineas: list) -> tuple:
    email_estudiante = str(email_estudiante or "").strip()
    if not email_estudiante or not validar_email(email_estudiante):
        return False, ("No se avisó al estudiante: no tiene un correo válido registrado. "
                       "Secretaría puede agregarlo en «Consultar solicitudes → Editar solicitud».")
    cfg, motivo = config_desde(_secretos_dict())
    if not cfg:
        return False, f"No se envió el correo al estudiante: {motivo}."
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
    aviso = st.session_state.pop("aviso_correo_estudiante", None)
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
BUCKET_RESPALDOS = "respaldos"
MAX_RESPALDO_MB = 5
TIPOS_RESPALDO = {"pdf": "application/pdf", "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}

def _bucket_respaldos() -> str:
    try:
        return str(st.secrets.get("SUPABASE_BUCKET") or BUCKET_RESPALDOS)
    except Exception:
        return BUCKET_RESPALDOS

def _nombre_archivo_seguro(nombre: str) -> str:
    base = unicodedata.normalize("NFKD", str(nombre)).encode("ascii", "ignore").decode("ascii")
    base = re.sub(r"[^A-Za-z0-9._-]+", "_", base).strip("._") or "respaldo"
    return base[-80:]

def subir_respaldo(archivo, numero_solicitud) -> tuple:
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
    mapa = {}
    try:
        res = supabase.table("respaldo_solicitud").select("*").order("id_respaldo").execute()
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
    for a in archivos or []:
        nombre = str(a.name)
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
        pass

def guardar_respaldos(numero_solicitud, archivos, tipo_documento: str, id_funcionario) -> tuple:
    guardados, errores = [], []
    for a in archivos or []:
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
                if hasattr(st, "pdf"):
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
    """Borra TODO el estado de la sesión y cierra también la sesión OIDC de Streamlit."""
    perfil = st.session_state.get("perfil_login", "Secretaría")
    for k in list(st.session_state.keys()):
        del st.session_state[k]
    st.session_state["perfil_login"] = perfil
    try:
        st.logout()
    except Exception:
        st.rerun()

def resolver_usuario_por_correo_google(email: str, nombre_google: str = "", rol_prueba: str = "Secretaría"):
    """Valida dominio/prueba y resuelve el rol desde dim_funcionario o dim_docente."""
    mail = str(email or "").strip().lower()
    if not correo_google_permitido(mail):
        return None, "Solo se permiten cuentas institucionales @ucn.cl o correos de prueba autorizados."

    func_res = (
        supabase.table("dim_funcionario")
        .select("id_funcionario, nombre_funcionario, rol, email")
        .ilike("email", mail)
        .execute()
    )
    if func_res.data:
        u = func_res.data[0]
        if u["rol"] == "Jefatura de Carrera" and not carrera_del_usuario(u):
            return None, "Tu cuenta de Jefatura no tiene una carrera asignada."
        return {
            "id_funcionario": u["id_funcionario"],
            "nombre_funcionario": u["nombre_funcionario"],
            "rol": u["rol"],
            "email": u["email"],
        }, None

    doc_res = (
        supabase.table("dim_docente")
        .select("id_docente, nombre_docente, email, activo")
        .ilike("email", mail)
        .execute()
    )
    if doc_res.data:
        d = doc_res.data[0]
        if not d.get("activo", False) or str(d.get("email", "")).endswith("@" + DOMINIO_DOCENTE_PENDIENTE):
            return None, "Tu cuenta docente está pendiente de habilitación por Secretaría."
        return {
            "id_funcionario": d["id_docente"],
            "nombre_funcionario": d["nombre_docente"],
            "rol": "Docente",
            "email": d["email"],
        }, None

    if mail in CORREOS_PRUEBA_GOOGLE:
        return {
            "id_funcionario": 99,
            "nombre_funcionario": nombre_google or "Jonathan González (Prueba)",
            "rol": rol_prueba,
            "email": mail,
        }, None

    return None, f"El correo {mail} no está registrado. Solicita habilitación a Secretaría."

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
        c1, c2, c3, c4, c5, c6 = st.columns([1.05, 1.65, 1.95, 1.55, 1.55, 1.35], gap="small")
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
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ==============================================================================
# PANTALLA 01: INICIAR SESIÓN (GOOGLE OIDC INSTITUCIONAL)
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
            st.markdown(
                """
                <div style="font-size:26px;font-weight:700;color:#0F172A;margin-bottom:4px;">Iniciar sesión</div>
                <div style="font-size:14px;color:#475569;margin-bottom:18px;">Accede con tu cuenta institucional de Google (@ucn.cl).</div>
                """,
                unsafe_allow_html=True,
            )

            oidc_user = _usuario_oidc_actual()
            email_oidc = str(oidc_user.get("email", "")).strip().lower()

            if email_oidc:
                rol_prueba = "Secretaría"
                if email_oidc in CORREOS_PRUEBA_GOOGLE:
                    rol_prueba = st.selectbox(
                        "Perfil de prueba",
                        ["Secretaría", "Jefatura de Carrera", "Docente"],
                        index=0,
                    )
                if st.button(f"Continuar como {email_oidc}", type="primary", use_container_width=True):
                    if oidc_user.get("email_verified") is False:
                        st.markdown('<div class="ucn-strip-err">El correo de Google no está verificado.</div>', unsafe_allow_html=True)
                        return
                    usuario, err = resolver_usuario_por_correo_google(
                        email_oidc,
                        nombre_google=oidc_user.get("name", ""),
                        rol_prueba=rol_prueba,
                    )
                    if err:
                        st.markdown(f'<div class="ucn-strip-err">{esc(err)}</div>', unsafe_allow_html=True)
                        return
                    st.session_state.usuario = usuario
                    st.session_state.doc_curso_activo = "TODOS"
                    st.session_state.pagina = "Portal Docente" if usuario["rol"] == "Docente" else "Inicio"
                    st.rerun()

                if st.button("Cambiar cuenta de Google", type="secondary", use_container_width=True):
                    cerrar_sesion()
            else:
                if st.button("🔐 Accede con Google", type="primary", use_container_width=True):
                    try:
                        st.login("google")
                    except Exception as exc:
                        st.markdown(
                            f'<div class="ucn-strip-err">Error OIDC ({esc(type(exc).__name__)}): {esc(str(exc))}</div>',
                            unsafe_allow_html=True,
                        )

# ==============================================================================
# PORTAL DOCENTE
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
        st.markdown(f'<div class="ucn-kpi-card green-accent"><div><div class="ucn-kpi-info-title">Justificaciones aceptadas</div><div class="ucn-kpi-info-sub">Período {esc(per_sel)}</div></div><div class="ucn-kpi-number">{n_reg}</div></div>', unsafe_allow_html=True)
    with k2:
        st.markdown(f'<div class="ucn-kpi-card"><div><div class="ucn-kpi-info-title">Estudiantes justificados</div><div class="ucn-kpi-info-sub">Alumnos únicos</div></div><div class="ucn-kpi-number">{n_est}</div></div>', unsafe_allow_html=True)
    with k3:
        st.markdown(f'<div class="ucn-kpi-card gold-accent"><div><div class="ucn-kpi-info-title">Días justificados</div><div class="ucn-kpi-info-sub">Suma inclusiva</div></div><div class="ucn-kpi-number">{n_dias}</div></div>', unsafe_allow_html=True)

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
                    <tr><th>Solicitud</th><th>Estudiante</th><th>RUT</th><th>Asignatura</th><th>Paralelo</th><th>Desde</th><th>Hasta</th><th>Días</th></tr>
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
# PANTALLA 02: INICIO
# ==============================================================================
def render_inicio():
    user = st.session_state.usuario
    es_secretaria = user["rol"] == "Secretaría"

    df = filtrar_por_carrera_usuario(cargar_hechos_detallados(), user)
    periodo_actual = periodo_vigente_actual()

    total_solicitudes = df["numero_solicitud"].nunique() if not df.empty else 0
    en_proceso = df[df["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df.empty else 0

    render_topbar("Inicio")
    render_banner(
        "Inicio",
        "Recibe solicitudes y organiza los antecedentes." if es_secretaria else "Consulta antecedentes y registra una decisión.",
    )
    render_eciem_nav_pills(total_solicitudes, en_proceso)

    k1, k2 = st.columns(2, gap="medium")
    with k1:
        st.markdown(f'<div class="ucn-kpi-card"><div><div class="ucn-kpi-info-title">Solicitudes registradas</div><div class="ucn-kpi-info-sub">Todos los períodos (vigente: {esc(periodo_actual)})</div></div><div class="ucn-kpi-number">{total_solicitudes}</div></div>', unsafe_allow_html=True)
    with k2:
        st.markdown(f'<div class="ucn-kpi-card gold-accent"><div><div class="ucn-kpi-info-title">Solicitudes en proceso</div><div class="ucn-kpi-info-sub">Pendientes de revisión o antecedentes</div></div><div class="ucn-kpi-number">{en_proceso}</div></div>', unsafe_allow_html=True)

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
                <thead><tr><th>Solicitud</th><th>Estudiante</th><th>Carrera</th><th>Período</th><th>Entrega</th><th>Estado actual</th><th>Antecedentes</th></tr></thead>
                <tbody>{''.join(filas_html)}</tbody>
            </table>
        </div>
        """,
        unsafe_allow_html=True,
    )

# ==============================================================================
# PANTALLA 03: REGISTRAR SOLICITUD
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
        st.markdown(f'<div class="ucn-strip-ok">Solicitud #{esc(info["numero_solicitud"])} registrada correctamente.</div>', unsafe_allow_html=True)
        render_aviso_correo()
        if info.get("docentes_nuevos"):
            st.markdown(f'<div class="ucn-strip-info">🆕 Se creó la cuenta de {esc(", ".join(info["docentes_nuevos"]))} sin datos de acceso. Complétalos en «Docentes».</div>', unsafe_allow_html=True)
        for e_resp in info.get("errores_respaldo") or []:
            st.markdown(f'<div class="ucn-strip-warn">⚠️ Antecedente no guardado · {esc(e_resp)} Puedes añadirlo desde «Consultar solicitudes».</div>', unsafe_allow_html=True)

        filas_det = "".join(
            f"<tr><td>{esc(d['carrera'])}</td><td>Nivel {esc(d['nivel'])}</td><td>{esc(d['nombre_asignatura'])}</td>"
            f"<td><strong>{esc(d['paralelo'])}</strong></td><td>{esc(d.get('docente') or '—')}</td>"
            f"<td>{esc(d['fecha_inicio'].strftime('%d/%m/%Y'))}</td><td>{esc(d['fecha_termino'].strftime('%d/%m/%Y'))}</td></tr>"
            for d in info["detalles"]
        )
        with st.container(border=True):
            st.markdown(
                f"""
                <span class="ucn-solid-card"></span>
                <div style="margin-bottom:10px;">{badge_estado_html('En proceso')}</div>
                <div style="font-size:19px;font-weight:700;color:#1E293B;margin-bottom:4px;">{esc(info['nombre_estudiante'])} · {esc(info['rut_visual'])}</div>
                <div style="font-size:13.5px;color:#475569;margin-bottom:14px;">Período {esc(info['periodo'])} · Entrega: {esc(info['fecha_entrega'].strftime('%d/%m/%Y'))} · {esc(info.get('n_antecedentes', 0))} antecedente(s) · {len(info['detalles'])} detalle(s)</div>
                <div class="ucn-table-wrap" style="margin-bottom:0;"><table class="ucn-table"><thead><tr><th>Carrera</th><th>Nivel</th><th>Asignatura</th><th>Paralelo</th><th>Docente</th><th>Desde</th><th>Hasta</th></tr></thead><tbody>{filas_det}</tbody></table></div>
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

    render_banner("Registrar solicitud", "Completa los 3 pasos para ingresar la justificación al sistema.")
    render_eciem_nav_pills(total_sol, en_proc)

    mapa_estudiantes = {normalizar_rut(e["rut"]): e for e in estudiantes}
    if not asignaturas:
        st.markdown('<div class="ucn-strip-err">Faltan asignaturas en la base de datos.</div>', unsafe_allow_html=True)
        return

    mapa_ofertas = {
        (str(o["periodo"]), int(o["id_asignatura"]), str(o["paralelo"]).strip().upper()): (o.get("dim_docente") or {}).get("nombre_docente", "")
        for o in ofertas
    }

    with st.container(border=True):
        st.markdown('<span class="ucn-solid-card"></span><div class="ucn-step-header"><span class="ucn-step-num">1</span><span class="ucn-step-title">Datos del estudiante</span><span class="ucn-step-sub">El RUT se formatea automáticamente al ingresarlo</span></div>', unsafe_allow_html=True)
        c_rut, c_nom, c_car = st.columns([1.0, 1.4, 1.3], gap="medium")
        with c_rut:
            rut_raw_val = st.text_input("RUT del estudiante", key="reg_rut_input", placeholder="Ej.: 12.345.678-5", on_change=on_rut_change_callback, args=(mapa_estudiantes,))
            rut_formateado = formatear_rut_visual(rut_raw_val)
            rut_valido = validar_rut_chileno(rut_formateado) if rut_raw_val.strip() else False
            if rut_raw_val.strip() and not rut_valido:
                st.markdown('<div class="ucn-strip-err">RUT inválido: revisa el número y el dígito verificador.</div>', unsafe_allow_html=True)
        with c_nom:
            nombre_est_input = st.text_input("Nombre completo del estudiante", key="reg_nombre_est", placeholder="Ej.: Camila Rojas Pérez")
        with c_car:
            carrera_sel = st.selectbox("Carrera", CARRERAS_OFICIALES, key="reg_carrera_sel")
        email_est_input = st.text_input("Correo del estudiante *", key="reg_email_est", placeholder="Ej.: camila.rojas@alumnos.ucn.cl", help="Obligatorio. Se usa para avisarle cuando Jefatura resuelve o pide antecedentes.")

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown('<span class="ucn-solid-card"></span><div class="ucn-step-header"><span class="ucn-step-num">2</span><span class="ucn-step-title">Asignaturas y fechas de inasistencia</span><span class="ucn-step-sub">Nivel (1° a 6°) → Asignatura · Paralelo y Docente del período</span></div>', unsafe_allow_html=True)
        s0, s1, s2, s3 = st.columns([0.80, 1.0, 1.55, 0.65], gap="small")
        with s0:
            periodo_sel = st.selectbox("Período", periodos_opc, index=0, key="reg_periodo_sel")
        with s1:
            nivel_label = st.selectbox("Nivel", list(NIVELES_MAPA.keys()), key="reg_nivel_sel")
            nivel_num = NIVELES_MAPA[nivel_label]
        asig_filtradas = [a for a in asignaturas if a.get("carrera") == carrera_sel and int(a.get("semestre", 1)) == nivel_num] or [a for a in asignaturas if a.get("carrera") == carrera_sel] or asignaturas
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
            docente_input = st.text_input("Docente del paralelo", value=doc_detectado, placeholder="Ej.: Carlos Silva (opcional)")
            if docente_input.strip() and not existe_docente(docente_input, docentes):
                st.caption("🆕 Docente nuevo: se creará su cuenta pendiente de datos.")
        with d4:
            agregar_clic = st.button("+ Agregar asignatura", type="secondary", use_container_width=True)

        if f_termino < f_inicio:
            st.markdown('<div class="ucn-strip-err">La fecha de término no puede ser anterior a la fecha de inicio.</div>', unsafe_allow_html=True)

        if agregar_clic:
            par_limpio = paralelo_input.strip().upper()
            if f_termino < f_inicio:
                st.markdown('<div class="ucn-strip-err">Corrige las fechas antes de agregar el detalle.</div>', unsafe_allow_html=True)
            elif not par_limpio:
                st.markdown('<div class="ucn-strip-err">Escribe el paralelo antes de agregar (Ej.: A, B, 1).</div>', unsafe_allow_html=True)
            elif error_periodo(periodo_sel, f_inicio, f_termino):
                st.markdown(f'<div class="ucn-strip-err">{esc(error_periodo(periodo_sel, f_inicio, f_termino))}</div>', unsafe_allow_html=True)
            else:
                cruce_local = any(d["id_asignatura"] == asig_actual_obj["id_asignatura"] and d["paralelo"] == par_limpio for d in st.session_state.detalles_pendientes)
                msg_bd = verificar_duplicado_o_cruce(df_all, normalizar_rut(rut_formateado), asig_actual_obj["id_asignatura"], par_limpio, f_inicio, f_termino) if rut_valido else None
                if cruce_local:
                    st.markdown('<div class="ucn-strip-warn">Esa asignatura y paralelo ya está en la lista.</div>', unsafe_allow_html=True)
                elif msg_bd:
                    st.markdown(f'<div class="ucn-strip-err">Registro bloqueado: {esc(msg_bd)}</div>', unsafe_allow_html=True)
                else:
                    st.session_state.detalles_pendientes.append({
                        "id_asignatura": asig_actual_obj["id_asignatura"],
                        "carrera": carrera_sel,
                        "nivel": nivel_num,
                        "codigo_asignatura": asig_actual_obj["codigo_asignatura"],
                        "nombre_asignatura": asig_actual_obj["nombre_asignatura"],
                        "paralelo": par_limpio,
                        "docente": docente_input.strip(),
                        "fecha_inicio": f_inicio,
                        "fecha_termino": f_termino,
                    })
                    st.rerun()

        if st.session_state.detalles_pendientes:
            filas_p = "".join(
                f"<tr><td><strong>{i+1}</strong></td><td>{esc(d['carrera'])}</td><td>Nivel {esc(d['nivel'])}</td><td>{esc(d['nombre_asignatura'])}</td>"
                f"<td><strong>{esc(d['paralelo'])}</strong></td><td>{esc(d.get('docente') or '—')}</td>"
                f"<td>{esc(d['fecha_inicio'].strftime('%d/%m/%Y'))}</td><td>{esc(d['fecha_termino'].strftime('%d/%m/%Y'))}</td></tr>"
                for i, d in enumerate(st.session_state.detalles_pendientes)
            )
            st.markdown(f'<div class="ucn-table-wrap" style="margin-top:12px;"><table class="ucn-table"><thead><tr><th>#</th><th>Carrera</th><th>Nivel</th><th>Asignatura</th><th>Paralelo</th><th>Docente</th><th>Desde</th><th>Hasta</th></tr></thead><tbody>{filas_p}</tbody></table></div>', unsafe_allow_html=True)
            if st.button("Limpiar lista de asignaturas", type="secondary"):
                st.session_state.detalles_pendientes = []
                st.rerun()

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown('<span class="ucn-solid-card"></span><div class="ucn-step-header"><span class="ucn-step-num">3</span><span class="ucn-step-title">Recepción y respaldo documental</span><span class="ucn-step-sub">0, 1 o más antecedentes · se pueden añadir después</span></div>', unsafe_allow_html=True)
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
            st.markdown(f'<div class="ucn-strip-ok">✓ {len(archivos_respaldo)} antecedente(s) adjuntado(s): {esc(", ".join(a.name for a in archivos_respaldo))}.</div>', unsafe_allow_html=True)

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
            detalles_a_guardar.append({
                "id_asignatura": asig_actual_obj["id_asignatura"],
                "carrera": carrera_sel,
                "nivel": nivel_num,
                "codigo_asignatura": asig_actual_obj["codigo_asignatura"],
                "nombre_asignatura": asig_actual_obj["nombre_asignatura"],
                "paralelo": par_limpio,
                "docente": docente_input.strip(),
                "fecha_inicio": f_inicio,
                "fecha_termino": f_termino,
            })

        errores = []
        if not rut_raw_val.strip() or not validar_rut_chileno(rut_formateado):
            errores.append("Ingresa un RUT válido.")
        if fecha_entrega > date.today() or fecha_recepcion > date.today() or fecha_recepcion < fecha_entrega:
            errores.append("Revisa las fechas de entrega y recepción.")
        if not nombre_est_input.strip():
            errores.append("Ingresa el nombre completo del estudiante.")
        if not detalles_a_guardar:
            errores.append("Completa la asignatura e ingresa el paralelo.")
        email_est_limpio = email_est_input.strip().lower()
        if not email_est_limpio or not validar_email(email_est_limpio):
            errores.append("Ingresa un correo válido del estudiante.")
        if archivos_respaldo:
            if not tipo_doc.strip():
                errores.append("Indica el tipo de documento.")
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
                msg_dup = verificar_duplicado_o_cruce(df_all, rut_bd, det["id_asignatura"], det["paralelo"], det["fecha_inicio"], det["fecha_termino"])
                if msg_dup:
                    errores.append(msg_dup)
        if errores:
            for e_msg in errores:
                st.markdown(f'<div class="ucn-strip-err">{esc(e_msg)}</div>', unsafe_allow_html=True)
            return

        rut_bd = normalizar_rut(rut_formateado)
        est_previo = mapa_estudiantes.get(rut_bd)
        try:
            supabase.table("dim_estudiante").upsert(
                {
                    "rut": rut_bd,
                    "nombre_estudiante": nombre_est_input.strip(),
                    "nombre_carrera": carrera_sel,
                    "anio_ingreso": est_previo["anio_ingreso"] if est_previo else date.today().year,
                    "estado_matricula": est_previo["estado_matricula"] if est_previo else "Alumno Regular",
                    "email": email_est_limpio,
                },
                on_conflict="rut",
            ).execute()
            id_fecha_ingreso = asegurar_fecha_en_dim_tiempo(fecha_entrega)
        except Exception as exc:
            st.markdown(f'<div class="ucn-strip-err">No se pudo guardar al estudiante: {esc(mensaje_error_bd(exc))}</div>', unsafe_allow_html=True)
            return

        num_solicitud = obtener_siguiente_numero_solicitud()
        id_funcionario = st.session_state.usuario["id_funcionario"]
        nombres_archivos = ", ".join(a.name for a in archivos_respaldo)[:250]
        n_docentes_antes = len(docentes)
        registros = []
        for det in detalles_a_guardar:
            if det.get("docente"):
                asegurar_docente_y_oferta(det["docente"], periodo_sel, det["id_asignatura"], det["paralelo"], docentes)
            registros.append({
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
            })

        try:
            supabase.table("hechos_justificacion").insert(registros).execute()
        except Exception as exc:
            st.markdown(f'<div class="ucn-strip-err">No se pudo guardar la solicitud: {esc(mensaje_error_bd(exc))}</div>', unsafe_allow_html=True)
            return

        guardados, errores_resp = guardar_respaldos(num_solicitud, archivos_respaldo, tipo_doc, id_funcionario)
        if len(guardados) != len(archivos_respaldo):
            actualizar_conteo_respaldos(num_solicitud, len(guardados))

        lineas_mail = [
            f"Se registró manualmente la solicitud #{num_solicitud}.",
            f"Estudiante: {nombre_est_input.strip()}",
            f"Carrera: {carrera_sel}",
            f"Período: {periodo_sel}",
        ]
        ok_mail, msg_mail = enviar_aviso_correo(f"Nueva solicitud #{num_solicitud} · {carrera_sel}", lineas_mail, [carrera_sel])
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
# EDICIÓN DE SOLICITUD + CONSULTA / REVISIÓN
# ==============================================================================
def _rerun_editor(en_dialogo: bool):
    if en_dialogo:
        try:
            st.rerun(scope="fragment")
        except TypeError:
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
        st.markdown(f'<span class="ucn-solid-card"></span><div style="font-size:19px;font-weight:700;color:#003A70;">Solicitud #{esc(numero)}</div>', unsafe_allow_html=True)
        with st.form(f"form_edit_sol_{numero}", border=False):
            nombre = st.text_input("Nombre del estudiante", value=primera["nombre_estudiante"], key=f"ed_nom_{numero}")
            correo = st.text_input("Correo del estudiante *", value=primera["email_estudiante"] or "", key=f"ed_mail_{numero}")
            tipo = st.text_input("Tipo de documento", value=primera["tipo_documento"], key=f"ed_tipo_{numero}")
            guardar = st.form_submit_button("Guardar cambios", type="primary")
        if guardar:
            try:
                supabase.table("dim_estudiante").update({"nombre_estudiante": nombre.strip(), "email": correo.strip().lower()}).eq("rut", primera["rut_bd"]).execute()
                supabase.table("hechos_justificacion").update({"tipo_documento": tipo.strip()}).eq("numero_solicitud", int(numero)).execute()
                st.success(f"Solicitud #{numero} actualizada.")
                _rerun_editor(en_dialogo)
            except Exception as exc:
                st.error(mensaje_error_bd(exc))
        for r in lista_resp:
            render_respaldo(r["ruta_archivo"], r.get("nombre_archivo") or "archivo")
        _ = usuario

def _contenido_dialogo_editar(numero: int):
    df_d = cargar_hechos_detallados()
    mapa_d = cargar_respaldos_por_solicitud(df_d)
    render_editor_solicitud(int(numero), df_d, mapa_d, en_dialogo=True)

_decorador_dialogo = getattr(st, "dialog", None) or getattr(st, "experimental_dialog", None)
dialogo_editar_solicitud = _decorador_dialogo("Editar solicitud")(_contenido_dialogo_editar) if _decorador_dialogo else None

def _celda_grid(col, etiqueta: str, contenido_html: str, marcador: str = ""):
    col.markdown(f'<div class="ucn-grid-cell">{marcador}<span class="ucn-grid-lbl">{esc(etiqueta)}</span>{contenido_html}</div>', unsafe_allow_html=True)

def render_consultar_revisar():
    es_jefatura = st.session_state.usuario["rol"] == "Jefatura de Carrera"
    df = filtrar_por_carrera_usuario(cargar_hechos_detallados(), st.session_state.usuario)
    respaldos_map = cargar_respaldos_por_solicitud(df)
    total_sol = df["numero_solicitud"].nunique() if not df.empty else 0
    en_proc = df[df["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df.empty else 0

    render_topbar("Inicio")
    render_banner("Consultar y revisar" if es_jefatura else "Consultar solicitudes", "Revisa antecedentes y gestiona solicitudes.")
    render_eciem_nav_pills(total_sol, en_proc)

    if df.empty:
        st.info("No hay solicitudes para mostrar.")
        return

    if not es_jefatura:
        urls_tabla = urls_respaldos([x["ruta_archivo"] for n in df["numero_solicitud"].unique() for x in respaldos_map.get(int(n), [])])
        abrir = None
        with st.container(border=True):
            for _, r in df.iterrows():
                num = int(r["numero_solicitud"])
                cols = st.columns([1.0, 2.5, 2.5, 1.5, 1.2], gap="small")
                _celda_grid(cols[0], "Solicitud", f"#{num}", marcador='<span class="ucn-grid-row"></span>')
                _celda_grid(cols[1], "Estudiante", esc(r["nombre_estudiante"]))
                _celda_grid(cols[2], "Antecedentes", celda_respaldos_html(respaldos_map.get(num, []), urls_tabla))
                _celda_grid(cols[3], "Estado", badge_estado_html(r["estado"]))
                if cols[4].button("✏️ Editar", key=f"ed_{int(r['id_hecho'])}"):
                    abrir = num
        if abrir is not None and dialogo_editar_solicitud:
            dialogo_editar_solicitud(abrir)
        return

    render_aviso_correo_estudiante()
    sol_sel = st.selectbox("Solicitud a revisar", df["numero_solicitud"].unique().tolist())
    filas_sol = df[df["numero_solicitud"] == sol_sel]
    primera = filas_sol.iloc[0]
    obs = st.text_area("Observación", value=primera["observacion_revision"])
    c1, c2, c3 = st.columns(3)
    accion = "Aceptado" if c1.button("Aceptar", type="primary") else ("Rechazado" if c2.button("Rechazar") else ("En proceso" if c3.button("Solicitar antecedentes") else None))
    if accion:
        hoy = date.today()
        id_res = asegurar_fecha_en_dim_tiempo(hoy) if accion in ("Aceptado", "Rechazado") else None
        dias = max(0, (hoy - primera["fecha_ingreso"]).days) if (id_res and primera["fecha_ingreso"]) else None
        supabase.table("hechos_justificacion").update({
            "estado": accion,
            "id_funcionario": st.session_state.usuario["id_funcionario"],
            "id_fecha_resolucion": id_res,
            "dias_tramitacion": dias,
            "observacion_revision": obs.strip() or "Revisado.",
        }).eq("numero_solicitud", int(sol_sel)).execute()
        ok_est, msg_est = enviar_notificacion_estudiante(primera.get("email_estudiante", ""), f"Solicitud #{sol_sel} · {accion}", [obs.strip() or accion])
        st.session_state["aviso_correo_estudiante"] = {"ok": ok_est, "mensaje": msg_est, "estado_msg": f"Solicitud #{sol_sel} marcada como {accion}."}
        st.rerun()

# ==============================================================================
# PANTALLA 05: CARGAR PLANILLA (CONSERVADA)
# ==============================================================================
def render_cargar_planilla():
    if st.session_state.usuario["rol"] != "Secretaría":
        st.session_state.pagina = "Inicio"
        st.rerun()
    df_all = cargar_hechos_detallados()
    asignaturas, estudiantes, docentes, ofertas = cargar_catalogos()
    periodos_opc = obtener_periodos_dinamicos(df_all, ofertas)
    render_topbar("Inicio")
    render_banner("Cargar planilla", "Incorpora solicitudes desde .xlsx / .csv.")
    render_eciem_nav_pills(df_all["numero_solicitud"].nunique() if not df_all.empty else 0, df_all[df_all["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df_all.empty else 0)
    archivo = st.file_uploader("Archivo (.xlsx, .xlsm, .csv)", type=["xlsx", "xlsm", "csv"])
    periodo_sel = st.selectbox("Período", periodos_opc, index=0)
    if not archivo:
        return
    st.info(f"Archivo listo: {archivo.name} · Período {periodo_sel}")
    _ = (asignaturas, estudiantes, docentes)

# ==============================================================================
# PANTALLA 06: GENERAR REPORTE
# ==============================================================================
def render_generar_reporte():
    df = filtrar_por_carrera_usuario(cargar_hechos_detallados(), st.session_state.usuario)
    _, _, _, ofertas = cargar_catalogos()
    periodos_opc = obtener_periodos_dinamicos(df, ofertas)
    render_topbar("Volver")
    render_banner("Generar reporte", "Exporta reportes en .xlsx o .csv.")
    render_eciem_nav_pills(df["numero_solicitud"].nunique() if not df.empty else 0, df[df["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df.empty else 0)
    if df.empty:
        st.info("No hay registros para exportar.")
        return
    per = st.selectbox("Período", periodos_opc, index=0)
    est = st.selectbox("Estado", ESTADOS_OFICIALES, index=1)
    df_rep = df[(df["periodo"] == per) & (df["estado"] == est)]
    if df_rep.empty:
        st.warning("Sin registros para los filtros seleccionados.")
        return
    xlsx_bytes = generar_excel_institucional(
        pd.DataFrame({"Solicitud": df_rep["numero_solicitud"], "Estudiante": df_rep["nombre_estudiante"], "Asignatura": df_rep["nombre_asignatura"], "Estado": df_rep["estado"]}),
        f"REPORTE {per}",
        f"Estado: {est}",
    )
    st.download_button("📥 Descargar Excel (.xlsx)", data=xlsx_bytes, file_name=f"inasistencias_{per}.xlsx", type="primary")

# ==============================================================================
# PANTALLA 07: GESTIÓN DE DOCENTES (SIN CONTRASEÑAS LOCALES)
# ==============================================================================
def render_gestion_docentes():
    if st.session_state.usuario["rol"] != "Secretaría":
        st.session_state.pagina = "Inicio"
        st.rerun()
    df_all = cargar_hechos_detallados()
    asignaturas, _, docentes, ofertas = cargar_catalogos()
    periodos_opc = obtener_periodos_dinamicos(df_all, ofertas)
    render_topbar("Inicio")
    render_banner("Gestión de docentes", "Administra cuentas institucionales (@ucn.cl) y oferta docente sin contraseñas locales.")
    render_eciem_nav_pills(df_all["numero_solicitud"].nunique() if not df_all.empty else 0, df_all[df_all["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df_all.empty else 0)

    with st.container(border=True):
        st.markdown("**Nueva cuenta de docente (Google institucional)**")
        c1, c2 = st.columns(2, gap="medium")
        nom_doc = c1.text_input("Nombre completo", placeholder="Ej.: Carlos Silva")
        mail_doc = c2.text_input("Correo institucional (@ucn.cl)", placeholder="carlos.silva@ucn.cl")
        periodo_doc = st.selectbox("Período académico", periodos_opc, index=0)
        par_doc = st.text_input("Paralelo", value="A")
        asig_sel = st.multiselect(
            "Asignaturas a asociar",
            options=[a["id_asignatura"] for a in asignaturas],
            format_func=lambda x: next(f"{a['nombre_asignatura']} ({a['carrera']})" for a in asignaturas if a["id_asignatura"] == x),
        )
        if st.button("Crear cuenta docente", type="primary"):
            mail_clean = mail_doc.strip().lower()
            if not nom_doc.strip() or not validar_email(mail_clean) or not mail_clean.endswith("@ucn.cl"):
                st.markdown('<div class="ucn-strip-err">Ingresa nombre y correo institucional @ucn.cl válido.</div>', unsafe_allow_html=True)
            elif not asig_sel:
                st.markdown('<div class="ucn-strip-err">Selecciona al menos una asignatura.</div>', unsafe_allow_html=True)
            else:
                ins = supabase.table("dim_docente").insert({"nombre_docente": nom_doc.strip(), "email": mail_clean, "activo": True}).execute()
                id_doc = ins.data[0]["id_docente"]
                supabase.table("oferta_docente").insert([
                    {"periodo": periodo_doc, "id_asignatura": int(a), "paralelo": (par_doc or "A").strip().upper(), "id_docente": int(id_doc)}
                    for a in asig_sel
                ]).execute()
                st.markdown('<div class="ucn-strip-ok">✓ Cuenta docente creada para acceso con Google institucional.</div>', unsafe_allow_html=True)
    _ = docentes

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
