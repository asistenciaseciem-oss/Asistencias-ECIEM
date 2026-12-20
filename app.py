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

html body div[data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"] .ucn-solid-card),
html body div[data-testid="stVerticalBlock"]:has(> .element-container .ucn-solid-card),
html body [data-testid="stVerticalBlockBorderWrapper"] {
    background-color: #FFFFFF !important;
    border: 1px solid #DCE5F0 !important;
    border-radius: 16px !important;
    padding: 1.5rem 1.75rem !important;
    box-shadow: 0 8px 26px rgba(0, 28, 70, 0.08) !important;
}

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
.ucn-brand-group { display: flex; align-items: center; gap: 14px; }
.ucn-logo-box { display: inline-flex; align-items: center; justify-content: center; height: 40px; }
.ucn-brand-logo { max-height: 38px; width: auto; object-fit: contain; display: block; }
.ucn-brand-divider { width: 1px; height: 28px; background: #CBD5E1; flex-shrink: 0; }
.ucn-unit-title { font-size: 13.5px; font-weight: 700; color: #003A70; line-height: 1.2; }
.ucn-unit-sub { font-size: 11.5px; font-weight: 500; color: #475569; line-height: 1.2; }
.ucn-role-pill {
    display: inline-flex; align-items: center; height: 28px; font-size: 12.5px;
    font-weight: 600; color: #003A70; background: #EEF3F8; padding: 0 13px;
    border-radius: 999px; white-space: nowrap;
}
.ucn-campus-tag { font-size: 13.5px; font-weight: 600; color: #003A70; white-space: nowrap; }

.ucn-banner {
    background: linear-gradient(100deg, #002D72 0%, #004488 65%, #1E5A99 100%);
    border-left: 6px solid #E6B800; border-radius: 14px; padding: 18px 26px;
    margin-top: 10px; margin-bottom: 16px; color: #FFFFFF;
    box-shadow: 0 4px 14px rgba(0, 45, 114, 0.08);
    display: flex; align-items: center; justify-content: space-between;
}
.ucn-banner h1 { margin: 0 0 3px 0 !important; font-size: 24px !important; font-weight: 700 !important; color: #FFFFFF !important; line-height: 1.2 !important; }
.ucn-banner p { margin: 0 !important; font-size: 13.5px !important; color: #E2ECF7 !important; font-weight: 400 !important; }
.ucn-banner-tag {
    background: rgba(255, 255, 255, 0.14); border: 1px solid rgba(255, 255, 255, 0.22);
    color: #FFFFFF; font-size: 12px; font-weight: 600; padding: 6px 14px; border-radius: 999px; white-space: nowrap;
}

html body div.stButton > button,
html body div.stDownloadButton > button,
html body div.stFormSubmitButton > button {
    border-radius: 999px !important; min-height: 42px !important; height: 42px !important;
    font-weight: 600 !important; font-size: 13.5px !important; padding: 0 18px !important;
    transition: all 0.16s ease !important; box-shadow: none !important; margin: 0 !important;
}

html body div.stButton > button[kind="primary"],
html body div.stButton > button[data-testid="stBaseButton-primary"],
html body div.stDownloadButton > button[kind="primary"],
html body div.stFormSubmitButton > button {
    background-color: #003A70 !important; border: 1px solid #003A70 !important;
    color: #FFFFFF !important; -webkit-text-fill-color: #FFFFFF !important;
}
html body div.stButton > button[kind="secondary"],
html body div.stButton > button[data-testid="stBaseButton-secondary"],
html body div.stDownloadButton > button[kind="secondary"] {
    background-color: #EEF3F8 !important; border: 1px solid #CBD5E1 !important;
    color: #0F172A !important; -webkit-text-fill-color: #0F172A !important;
}

.ucn-kpi-card {
    background: #FFFFFF; border: 1px solid #E2E8F0; border-top: 4px solid #4E73A3;
    border-radius: 14px; padding: 18px 22px; display: flex; align-items: center;
    justify-content: space-between; box-shadow: 0 2px 10px rgba(15, 23, 42, 0.03); margin-bottom: 14px;
}
.ucn-kpi-card.gold-accent { border-top-color: #E6B800; }
.ucn-kpi-card.green-accent { border-top-color: #256747; }
.ucn-kpi-info-title { font-size: 13.5px; font-weight: 600; color: #475569; margin-bottom: 2px; }
.ucn-kpi-info-sub { font-size: 12px; color: #64748B; }
.ucn-kpi-number { font-size: 32px; font-weight: 800; color: #003A70; line-height: 1; background: #EEF3F8; padding: 10px 18px; border-radius: 12px; }

.ucn-section-title { font-size: 16.5px; font-weight: 700; color: #1E293B; margin: 18px 0 10px 0; }
.ucn-table-wrap { background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 14px; overflow-x: auto; margin-bottom: 14px; }
table.ucn-table { width: 100%; border-collapse: collapse; font-size: 13.5px; color: #334155; }
table.ucn-table thead tr { background-color: #F8FAFC; border-bottom: 1px solid #E2E8F0; }
table.ucn-table th { text-align: left; padding: 13px 18px; font-size: 12px; font-weight: 700; text-transform: uppercase; color: #64748B; }
table.ucn-table td { padding: 14px 18px; border-bottom: 1px solid #F1F5F9; vertical-align: middle; }
.ucn-sol-id { font-weight: 700; color: #4E73A3; font-size: 14px; }
.ucn-file-link { color: #B4691E; font-weight: 500; font-size: 13px; }

.ucn-badge { display: inline-block; padding: 5px 14px; border-radius: 999px; font-size: 12px; font-weight: 600; text-align: center; min-width: 94px; }
.ucn-badge-proceso { background-color: #FBF4E3; color: #825F1A; }
.ucn-badge-aceptado { background-color: #EAF5EE; color: #256747; }
.ucn-badge-rechazado { background-color: #FCEEEE; color: #A73535; }

.ucn-step-header { display: flex; align-items: center; gap: 10px; margin: 0 0 14px 0; padding-bottom: 10px; border-bottom: 1px solid #F1F5F9; }
.ucn-step-num { display: inline-flex; align-items: center; justify-content: center; width: 24px; height: 24px; border-radius: 999px; background: #003A70; color: #FFFFFF; font-size: 12px; font-weight: 700; }
.ucn-step-title { font-size: 15px; font-weight: 700; color: #1E293B; }
.ucn-step-sub { font-size: 12.5px; color: #64748B; margin-left: auto; }

.ucn-strip-ok { background: #EAF5EE; border: 1px solid #CBE6D5; color: #256747; border-radius: 10px; padding: 11px 16px; font-size: 13.5px; font-weight: 600; margin: 8px 0 12px 0; }
.ucn-strip-err { background: #FCEEEE; border: 1px solid #F3CACA; color: #A73535; border-radius: 10px; padding: 11px 16px; font-size: 13px; font-weight: 600; margin: 8px 0 12px 0; }
.ucn-strip-warn { background: #FBF4E3; border: 1px solid #EFE0B8; color: #825F1A; border-radius: 10px; padding: 11px 16px; font-size: 13px; font-weight: 500; margin: 8px 0 12px 0; }
.ucn-strip-info { background: #EEF3F8; border: 1px solid #DCE5F0; color: #334155; border-radius: 10px; padding: 11px 16px; font-size: 13px; font-weight: 500; margin: 8px 0 12px 0; }
.ucn-soft-box { background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 12px; padding: 13px 16px; }
.ucn-soft-box-title { font-size: 15px; font-weight: 700; color: #003A70; margin-bottom: 3px; }
.ucn-soft-box-sub { font-size: 13px; color: #475569; }
.ucn-summary-bar { display: flex; flex-wrap: wrap; gap: 22px; background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px; padding: 12px 18px; font-size: 13px; font-weight: 600; color: #003A70; margin-bottom: 12px; }
.ucn-grid-head-txt { font-size: 11.5px; font-weight: 700; text-transform: uppercase; color: #64748B; }
.ucn-grid-cell { font-size: 13px; color: #334155; line-height: 1.4; word-break: break-word; }
.ucn-grid-lbl { display: none; }
</style>
"""
st.markdown(CSS_BASE, unsafe_allow_html=True)

# ==============================================================================
# CONEXIÓN A SUPABASE
# ==============================================================================
@st.cache_resource
def get_supabase_client() -> Client:
    return create_client(st.secrets["SUPABASE_URL"], st.secrets["SUPABASE_KEY"])

supabase: Client = get_supabase_client()

# ==============================================================================
# UTILIDADES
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
    low = (estado or "").strip().lower()
    if low == "aceptado":
        cls = "ucn-badge-aceptado"
    elif low == "rechazado":
        cls = "ucn-badge-rechazado"
    else:
        cls = "ucn-badge-proceso"
    return f'<span class="ucn-badge {cls}">{esc(estado)}</span>'

def badge_validacion_html(texto: str) -> str:
    if texto == "Válida":
        return '<span class="ucn-badge ucn-badge-aceptado">Válida</span>'
    return f'<span class="ucn-badge ucn-badge-rechazado">{esc(texto)}</span>'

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
    suma, mult = 0, 2
    for dig in reversed(cuerpo):
        suma += int(dig) * mult
        mult = 2 if mult == 7 else mult + 1
    resto = 11 - (suma % 11)
    dv_esp = "0" if resto == 11 else ("K" if resto == 10 else str(resto))
    return dv == dv_esp

def validar_email(correo: str) -> bool:
    return bool(re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", correo.strip()))

def mensaje_error_bd(exc: Exception) -> str:
    txt = str(exc).lower()
    if "duplicate" in txt or "unique" in txt:
        return "Registro duplicado en la base de datos."
    if "violates check constraint" in txt:
        return "Algún dato no cumple las restricciones de la base de datos."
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
        {"id_fecha": id_fecha, "fecha_completa": fecha_obj.isoformat(), "dia": fecha_obj.day, "mes": fecha_obj.month, "anio": fecha_obj.year},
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
    res = supabase.table("hechos_justificacion").select("numero_solicitud").order("numero_solicitud", desc=True).limit(1).execute()
    return int(res.data[0]["numero_solicitud"]) + 1 if res.data else 1001

def cargar_catalogos():
    asignaturas = supabase.table("dim_asignatura").select("*").order("carrera").order("semestre").order("id_asignatura").execute().data
    estudiantes = supabase.table("dim_estudiante").select("*").execute().data
    docentes = supabase.table("dim_docente").select("*").order("nombre_docente").execute().data
    ofertas = (
        supabase.table("oferta_docente")
        .select("id_oferta, periodo, id_asignatura, paralelo, id_docente, dim_asignatura(carrera, semestre, nombre_asignatura), dim_docente(nombre_docente, email)")
        .execute()
        .data
    )
    return asignaturas, estudiantes, docentes, ofertas

def cargar_hechos_detallados() -> pd.DataFrame:
    res = (
        supabase.table("hechos_justificacion")
        .select(
            "id_hecho, numero_solicitud, id_fecha_ingreso, id_fecha_resolucion, "
            "fecha_inicio_ausencia, fecha_termino_ausencia, rut_estudiante, "
            "id_asignatura, paralelo, estado, periodo, id_funcionario, "
            "dias_tramitacion, cantidad_documentos_adjuntos, tipo_documento, "
            "nombre_archivo, observacion_revision, "
            "dim_estudiante(rut, nombre_estudiante, nombre_carrera, anio_ingreso, estado_matricula, email), "
            "dim_asignatura(id_asignatura, carrera, semestre, codigo_asignatura, nombre_asignatura), "
            "dim_funcionario(id_funcionario, nombre_funcionario, rol)"
        )
        .order("numero_solicitud", desc=True)
        .execute()
    )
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
        fecha_resolucion = datetime.strptime(str(f_res_val), "%Y%m%d").date() if f_res_val and len(str(f_res_val)) == 8 else None
        f_ini = datetime.strptime(r["fecha_inicio_ausencia"], "%Y-%m-%d").date()
        f_ter = datetime.strptime(r["fecha_termino_ausencia"], "%Y-%m-%d").date()
        filas.append({
            "id_hecho": r["id_hecho"],
            "numero_solicitud": r["numero_solicitud"],
            "fecha_ingreso": fecha_ingreso,
            "fecha_resolucion": fecha_resolucion,
            "fecha_inicio_ausencia": f_ini,
            "fecha_termino_ausencia": f_ter,
            "dias_ausencia": (f_ter - f_ini).days + 1,
            "rut_bd": r["rut_estudiante"],
            "rut_estudiante": formatear_rut_visual(r["rut_estudiante"]),
            "nombre_estudiante": est.get("nombre_estudiante", ""),
            "email_estudiante": est.get("email", ""),
            "nombre_carrera": est.get("nombre_carrera", ""),
            "id_asignatura": r["id_asignatura"],
            "carrera_asignatura": asig.get("carrera", ""),
            "semestre": asig.get("semestre", 1),
            "codigo_asignatura": asig.get("codigo_asignatura", ""),
            "nombre_asignatura": asig.get("nombre_asignatura", ""),
            "paralelo": (r.get("paralelo") or "A").strip().upper(),
            "estado": r.get("estado", "En proceso"),
            "periodo": r.get("periodo", periodo_vigente_actual()),
            "id_funcionario": r["id_funcionario"],
            "nombre_funcionario": func.get("nombre_funcionario", ""),
            "rol_funcionario": func.get("rol", ""),
            "dias_tramitacion": r.get("dias_tramitacion"),
            "cantidad_documentos_adjuntos": r.get("cantidad_documentos_adjuntos", 0),
            "tipo_documento": r.get("tipo_documento") or "",
            "nombre_archivo": r.get("nombre_archivo") or "",
            "ruta_archivo": "",
            "observacion_revision": r.get("observacion_revision") or "",
        })
    return pd.DataFrame(filas)

# ==============================================================================
# AUTENTICACIÓN GOOGLE OIDC + RESOLUCIÓN DE ROL
# ==============================================================================
def resolver_usuario_por_correo_google(email: str, nombre_google: str = "", rol_prueba: str = "Secretaría"):
    mail = str(email or "").strip().lower()
    if not correo_google_permitido(mail):
        return None, "Solo se permiten cuentas institucionales @ucn.cl."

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

def cerrar_sesion():
    for k in list(st.session_state.keys()):
        del st.session_state[k]
    try:
        st.logout()
    except Exception:
        st.rerun()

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

def render_topbar(boton_izq_texto="Inicio"):
    user = st.session_state.usuario
    rol = user["rol"]
    etiqueta_rol = f"Docente · {user['nombre_funcionario']}" if rol == "Docente" else rol
    col_brand, col_nav1, col_nav2 = st.columns([7.2, 1.3, 1.5], vertical_alignment="center")
    with col_brand:
        st.markdown(f'<div class="ucn-header-bar"><div class="ucn-brand-group">{brand_logos_html()}</div><span class="ucn-role-pill">{esc(etiqueta_rol)}</span></div>', unsafe_allow_html=True)
    with col_nav1:
        if st.button(boton_izq_texto, type="secondary", use_container_width=True):
            st.session_state.pagina = "Portal Docente" if rol == "Docente" else "Inicio"
            st.rerun()
    with col_nav2:
        if st.button("Cerrar sesión", type="secondary", use_container_width=True):
            cerrar_sesion()

def render_banner(titulo: str, subtitulo: str, tag: str = "Gestión de Inasistencias"):
    st.markdown(
        f'<div class="ucn-banner"><div><h1>{esc(titulo)}</h1><p>{esc(subtitulo)}</p></div><span class="ucn-banner-tag">{esc(tag)}</span></div>',
        unsafe_allow_html=True,
    )

def render_eciem_nav_pills(total_sol: int = 0, en_proc: int = 0):
    rol = st.session_state.usuario["rol"]
    pag = st.session_state.pagina
    if rol == "Secretaría":
        cols = st.columns(6, gap="small")
        items = [
            ("🏠 Inicio", "Inicio"),
            ("📝 Registrar solicitud", "Registrar solicitud"),
            (f"🔍 Consultar ({total_sol})", "Consultar solicitudes"),
            ("📤 Cargar planilla", "Cargar planilla"),
            ("📊 Generar reporte", "Generar reporte"),
            ("👥 Docentes", "Gestionar docentes"),
        ]
        for col, (lbl, target) in zip(cols, items):
            if col.button(lbl, type="primary" if pag == target else "secondary", use_container_width=True, key=f"nav_{target}"):
                st.session_state.pagina = target
                st.rerun()
    elif rol == "Jefatura de Carrera":
        cols = st.columns(3, gap="small")
        items = [
            ("🏠 Inicio", "Inicio"),
            (f"⚖️ Consultar y revisar ({en_proc})", "Consultar y revisar"),
            ("📊 Generar reporte", "Generar reporte"),
        ]
        for col, (lbl, target) in zip(cols, items):
            if col.button(lbl, type="primary" if pag == target else "secondary", use_container_width=True, key=f"nav_j_{target}"):
                st.session_state.pagina = target
                st.rerun()

# ==============================================================================
# PANTALLA LOGIN (BOTÓN "ACCEDE CON GOOGLE")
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
        .stApp {{ background: {fondo_css} !important; background-size: cover !important; background-position: center !important; }}
        .ucn-login-fixedbar {{
            position: fixed; top: 0; left: 0; right: 0; height: 68px; z-index: 9999;
            background: #FFFFFF; border-bottom: 1px solid #E2E8F0; padding: 0 44px;
            display: flex; align-items: center; justify-content: space-between;
        }}
        .block-container {{ padding-top: 96px !important; }}
        .ucn-hero-h1 {{ color: #FFFFFF; font-size: 40px; font-weight: 800; line-height: 1.12; }}
        .ucn-hero-p {{ color: #FFFFFF; font-size: 17px; }}
        </style>
        <div class="ucn-login-fixedbar">
            <div class="ucn-brand-group">{brand_logos_html()}</div>
            <div class="ucn-campus-tag">Gestión de Inasistencias · Campus Guayacán</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_left, col_right = st.columns([4.2, 5.8], gap="large", vertical_alignment="center")
    with col_left:
        st.markdown(
            """
            <div style="border-right:4px solid #E6B800;padding-right:36px;">
                <div style="color:#E6B800;font-size:13px;font-weight:700;letter-spacing:1.4px;">GESTIÓN ACADÉMICA</div>
                <div class="ucn-hero-h1">Gestión de<br>inasistencias</div>
                <p class="ucn-hero-p">Recepción, revisión, seguimiento y consulta docente de justificaciones.</p>
                <div style="color:#D2E1F0;font-size:12px;">Escuela de Ciencias Empresariales · Coquimbo</div>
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
                            f'<div class="ucn-strip-err">No se pudo iniciar con Google ({esc(type(exc).__name__)}). Revisa [auth] en Secrets.</div>',
                            unsafe_allow_html=True,
                        )

# ==============================================================================
# VISTAS PRINCIPALES (SIN CONTRASEÑAS)
# ==============================================================================
def render_inicio():
    user = st.session_state.usuario
    df = filtrar_por_carrera_usuario(cargar_hechos_detallados(), user)
    total_sol = df["numero_solicitud"].nunique() if not df.empty else 0
    en_proc = df[df["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df.empty else 0
    render_topbar("Inicio")
    render_banner("Inicio", "Resumen operativo de solicitudes de justificación.")
    render_eciem_nav_pills(total_sol, en_proc)

    k1, k2 = st.columns(2, gap="medium")
    with k1:
        st.markdown(f'<div class="ucn-kpi-card"><div><div class="ucn-kpi-info-title">Solicitudes registradas</div><div class="ucn-kpi-info-sub">Período vigente: {esc(periodo_vigente_actual())}</div></div><div class="ucn-kpi-number">{total_sol}</div></div>', unsafe_allow_html=True)
    with k2:
        st.markdown(f'<div class="ucn-kpi-card gold-accent"><div><div class="ucn-kpi-info-title">Solicitudes en proceso</div><div class="ucn-kpi-info-sub">Pendientes de resolución</div></div><div class="ucn-kpi-number">{en_proc}</div></div>', unsafe_allow_html=True)

    if df.empty:
        st.markdown('<div class="ucn-strip-info">No hay solicitudes registradas.</div>', unsafe_allow_html=True)
        return

    resumen = (
        df.groupby("numero_solicitud", as_index=False)
        .agg(Estudiante=("nombre_estudiante", "first"), Carrera=("nombre_carrera", "first"), Período=("periodo", "first"), Estado=("estado", "first"))
        .sort_values("numero_solicitud", ascending=False)
    )
    filas_html = "".join(
        f"<tr><td><span class='ucn-sol-id'>#{esc(r['numero_solicitud'])}</span></td><td><strong>{esc(r['Estudiante'])}</strong></td><td>{esc(r['Carrera'])}</td><td>{esc(r['Período'])}</td><td>{badge_estado_html(r['Estado'])}</td></tr>"
        for _, r in resumen.iterrows()
    )
    st.markdown(f'<div class="ucn-table-wrap"><table class="ucn-table"><thead><tr><th>Solicitud</th><th>Estudiante</th><th>Carrera</th><th>Período</th><th>Estado</th></tr></thead><tbody>{filas_html}</tbody></table></div>', unsafe_allow_html=True)

def render_portal_docente():
    user = st.session_state.usuario
    df = cargar_hechos_detallados()
    _, _, _, ofertas = cargar_catalogos()
    mis_ofertas = [o for o in ofertas if int(o["id_docente"]) == int(user["id_funcionario"])]
    periodos_doc = obtener_periodos_dinamicos(df, mis_ofertas)
    render_topbar("Mis Cursos")
    render_banner(f"Mis Cursos · {user['nombre_funcionario']}", "Inasistencias aceptadas de tus asignaturas asignadas.", tag="Portal Docente")
    per_sel = st.selectbox("Período académico", periodos_doc, index=0)
    claves = {(int(o["id_asignatura"]), str(o["paralelo"]).strip().upper()) for o in mis_ofertas if str(o["periodo"]) == str(per_sel)}
    if df.empty or not claves:
        st.markdown('<div class="ucn-strip-info">No tienes asignaturas asignadas en este período.</div>', unsafe_allow_html=True)
        return
    df_acc = df[(df["estado"] == "Aceptado") & (df["periodo"] == per_sel) & (df.apply(lambda r: (int(r["id_asignatura"]), str(r["paralelo"]).strip().upper()) in claves, axis=1))]
    if df_acc.empty:
        st.markdown('<div class="ucn-strip-info">No hay inasistencias aceptadas para este período.</div>', unsafe_allow_html=True)
        return
    filas_html = "".join(
        f"<tr><td>#{esc(r['numero_solicitud'])}</td><td><strong>{esc(r['nombre_estudiante'])}</strong></td><td>{esc(r['nombre_asignatura'])}</td><td>{esc(r['paralelo'])}</td><td>{esc(r['dias_ausencia'])}</td></tr>"
        for _, r in df_acc.iterrows()
    )
    st.markdown(f'<div class="ucn-table-wrap"><table class="ucn-table"><thead><tr><th>Solicitud</th><th>Estudiante</th><th>Asignatura</th><th>Paralelo</th><th>Días</th></tr></thead><tbody>{filas_html}</tbody></table></div>', unsafe_allow_html=True)

def render_gestion_docentes():
    if st.session_state.usuario["rol"] != "Secretaría":
        st.session_state.pagina = "Inicio"
        st.rerun()
    df_all = cargar_hechos_detallados()
    asignaturas, _, docentes, ofertas = cargar_catalogos()
    periodos_opc = obtener_periodos_dinamicos(df_all, ofertas)
    total_sol = df_all["numero_solicitud"].nunique() if not df_all.empty else 0
    en_proc = df_all[df_all["estado"] == "En proceso"]["numero_solicitud"].nunique() if not df_all.empty else 0
    render_topbar("Inicio")
    render_banner("Gestión de docentes", "Administra cuentas institucionales (@ucn.cl) y oferta docente sin contraseñas locales.")
    render_eciem_nav_pills(total_sol, en_proc)

    with st.container(border=True):
        st.markdown("**Nueva cuenta de docente (acceso por Google institucional)**")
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

# ==============================================================================
# ENRUTADOR PRINCIPAL
# ==============================================================================
if "usuario" not in st.session_state:
    st.session_state.usuario = None
if "pagina" not in st.session_state:
    st.session_state.pagina = "Inicio"

if st.session_state.usuario is None:
    render_login()
elif st.session_state.usuario["rol"] == "Docente":
    render_portal_docente()
else:
    pag = st.session_state.pagina
    if pag == "Gestionar docentes":
        render_gestion_docentes()
    else:
        render_inicio()
