"""
Lectura tolerante de planillas de inasistencias (.xlsx / .xlsm / .csv).

Este módulo no depende de Streamlit ni de Supabase, de modo que puede probarse
por separado (ver tests/test_ingesta.py). La app lo usa en "Cargar planilla".

Qué resuelve frente a una lectura directa con pandas:
  * Encabezado que no está en la fila 1 (títulos, filas en blanco, celdas combinadas).
  * Nombres de columna con otra escritura: tildes, mayúsculas, espacios dobles,
    sinónimos ("RUT alumno", "Desde", "Hasta", "Estado", "Profesor", ...).
  * Varias hojas en el mismo libro (se usan todas las que tengan el formato) y
    hojas ocultas (se ignoran con aviso).
  * RUT leído como número (191234561 o 191234561.0) o con el DV en otra columna.
  * Fechas como fecha de Excel, número de serie, texto dd/mm/aaaa, dd-mm-aa,
    aaaa-mm-dd o "13 de octubre de 2026".
  * Filas vacías, filas de "Total" y errores de fórmula (#N/A, #REF!, ...).
  * CSV con separador ; , o tabulación y codificación UTF-8 o ANSI (Windows).
  * Reportes de salida generados por el propio sistema, que se reconocen y se
    rechazan con un mensaje claro en vez de un error de columnas.
"""
from __future__ import annotations

import csv
import io
import numbers
import re
import unicodedata
from datetime import date, datetime, timedelta

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

# ------------------------------------------------------------------------------
# Columnas canónicas y sinónimos aceptados (se comparan ya normalizados)
# ------------------------------------------------------------------------------
COLUMNAS = {
    "Rut": ["rut", "rut estudiante", "rut alumno", "rut del estudiante", "run"],
    "DV": ["dv", "digito verificador", "dig verificador"],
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
OBLIGATORIAS = ["Rut", "Nombre", "Asignatura", "Fecha Entrega", "Fecha inicio", "Fecha Termino"]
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
for _canon, _lista in COLUMNAS.items():
    for _prio, _alias in enumerate(_lista):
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
    ws.append(["19.123.456-1", "Estudiante de ejemplo", "", "Base de Datos", "A", "Nombre Docente",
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
        "Obligatorias: Rut, Nombre, Asignatura, Fecha Entrega, Fecha inicio, Fecha Termino.",
        "Opcionales: Paralelo (A por defecto), Docente, Validación JC (En proceso por defecto), Fecha Validación.",
        "Mail y Diagnostico no se cargan al sistema (resguardo de datos sensibles); pueden quedar vacías.",
        "Fechas: formato fecha de Excel o texto dd/mm/aaaa.",
        "Validación JC acepta: En proceso / Pendiente, Aceptado / Aprobado / Sí, Rechazado / No.",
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
