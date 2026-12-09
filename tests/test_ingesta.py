"""
Pruebas de lectura de planillas. Ejecutar desde la raíz del proyecto:
    python -m pytest tests -q        (o bien)   python tests/test_ingesta.py
"""
import io
import os
import sys
from datetime import date, datetime

from openpyxl import Workbook

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import ingesta  # noqa: E402

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ENC = ["Rut", "Nombre", "Mail", "Asignatura", "Docente", "Fecha Entrega", "Diagnostico",
       "Fecha inicio", "Fecha Termino", "Validación JC", "Fecha Validación"]


def xlsx(hojas):
    """hojas: lista de (titulo, filas, oculta)"""
    wb = Workbook()
    wb.remove(wb.active)
    for titulo, filas, oculta in hojas:
        ws = wb.create_sheet(titulo)
        for f in filas:
            ws.append(f)
        if oculta:
            ws.sheet_state = "hidden"
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def fila(rut="19.123.456-1", asig="Base de Datos", est="Aprobado"):
    return [rut, "Ana Pérez", "ana@x.cl", asig, "Prof. Juan Soto", datetime(2026, 10, 16), "reservado",
            datetime(2026, 10, 13), datetime(2026, 10, 15), est, datetime(2026, 10, 20)]


def test_formato_basico():
    r = ingesta.leer_planilla(xlsx([("Hoja1", [ENC, fila()], False)]), "a.xlsx")
    assert r["error"] is None
    df = r["df"]
    assert len(df) == 1 and df.loc[0, "_fila"] == 2
    assert df.loc[0, "Rut"] == "19.123.456-1"
    assert ingesta.parsear_fecha(df.loc[0, "Fecha inicio"]) == date(2026, 10, 13)
    assert ingesta.mapear_estado(df.loc[0, "Validación JC"]) == "Aceptado"


def test_encabezado_desplazado_alias_y_totales():
    enc = ["RUT ALUMNO", "Nombre del estudiante", "Ramo", "Sección", "Profesor", "Fecha de entrega",
           "Desde", "Hasta", "Estado", "Fecha resolución"]
    filas = [["Planilla de justificaciones 2026-2"], [], enc,
             [191234561, "Ana", "Base de Datos", "B", "Juan Soto", "16/10/2026", "13-10-26", "2026-10-15",
              "rechazada", 46315],
             [None, None, None, None, None, None, None, None, None, None],
             ["Total", "1 registro", None]]
    r = ingesta.leer_planilla(xlsx([("Datos", filas, False)]), "b.xlsx")
    assert r["error"] is None, r["error"]
    df = r["df"]
    assert len(df) == 1 and df.loc[0, "_fila"] == 4
    assert df.loc[0, "Rut"] == "191234561"
    assert df.loc[0, "Paralelo"] == "B"
    assert ingesta.parsear_fecha(df.loc[0, "Fecha Entrega"]) == date(2026, 10, 16)
    assert ingesta.parsear_fecha(df.loc[0, "Fecha inicio"]) == date(2026, 10, 13)
    assert ingesta.parsear_fecha(df.loc[0, "Fecha Validación"]) == date(2026, 10, 20)  # serie Excel
    assert ingesta.mapear_estado(df.loc[0, "Validación JC"]) == "Rechazado"
    assert any("fila 3" in a for a in r["avisos"])
    assert any("totales" in a for a in r["avisos"])


def test_rut_float_y_dv_separado():
    enc = ["Rut", "DV", "Nombre", "Asignatura", "Fecha Entrega", "Fecha inicio", "Fecha Termino"]
    filas = [enc, [19123456.0, "1", "Ana", "Base de Datos", "16/10/2026", "13/10/2026", "15/10/2026"],
             [20134567, "7", "Bea", "Programación", "16/10/2026", "13/10/2026", "15/10/2026"]]
    df = ingesta.leer_planilla(xlsx([("H", filas, False)]), "c.xlsx")["df"]
    assert list(df["Rut"]) == ["19123456-1", "20134567-7"]


def test_varias_hojas_y_oculta():
    r = ingesta.leer_planilla(xlsx([
        ("Instrucciones", [["Lee esto"], ["bla"]], False),
        ("Octubre", [ENC, fila()], False),
        ("Noviembre", [ENC, fila(asig="Programación"), fila(asig="Estadística I")], False),
        ("Respaldo", [ENC, fila()], True),
    ]), "d.xlsx")
    assert r["error"] is None
    assert r["hojas"] == ["Octubre", "Noviembre"]
    assert len(r["df"]) == 3
    assert list(r["df"]["_hoja"]) == ["Octubre", "Noviembre", "Noviembre"]
    assert any("oculta" in a for a in r["avisos"])


def test_columnas_faltantes_mensaje_claro():
    enc = ["Rut", "Nombre", "Asignatura", "Fecha inicio"]
    r = ingesta.leer_planilla(xlsx([("H", [enc, ["1-9", "A", "B", "1/1/2026"]], False)]), "e.xlsx")
    assert r["error"] and "Fecha Entrega" in r["error"] and "Fecha Termino" in r["error"]


def test_reporte_de_salida_real():
    ruta = os.path.join(RAIZ, "inasistencias_2026-2.xlsx")
    if not os.path.exists(ruta):
        return
    r = ingesta.leer_planilla(open(ruta, "rb").read(), "inasistencias_2026-2.xlsx")
    assert r["error"] and "reporte de salida" in r["error"]


def test_csv_ansi_punto_y_coma():
    txt = ("Rut;Nombre;Asignatura;Docente;Fecha Entrega;Fecha inicio;Fecha Término;Validación JC;Fecha Validación\n"
           "19.123.456-1;José Núñez;Base de Datos - B;Juan Soto;16/10/2026;13/10/2026;15/10/2026;Sí;\n")
    r = ingesta.leer_planilla(txt.encode("cp1252"), "f.csv")
    assert r["error"] is None, r["error"]
    assert r["df"].loc[0, "Nombre"] == "José Núñez"
    assert ingesta.mapear_estado(r["df"].loc[0, "Validación JC"]) == "Aceptado"


def test_csv_utf8_coma_con_bom():
    txt = "﻿Rut,Nombre,Asignatura,Fecha Entrega,Fecha inicio,Fecha Termino\n19.123.456-1,Ana,BD,2026-10-16,2026-10-13,2026-10-15\n"
    r = ingesta.leer_planilla(txt.encode("utf-8"), "g.csv")
    assert r["error"] is None and len(r["df"]) == 1


def test_parsear_fecha_variantes():
    p = ingesta.parsear_fecha
    assert p("13 de octubre de 2026") == date(2026, 10, 13)
    assert p("2026-10-13 00:00:00") == date(2026, 10, 13)
    assert p("13.10.2026") == date(2026, 10, 13)
    assert p("1/2/2026") == date(2026, 2, 1)
    assert p("31/02/2026") is None
    assert p("#N/A") is None
    assert p("") is None and p(None) is None
    assert p(5) is None


def test_mapear_estado_variantes():
    m = ingesta.mapear_estado
    assert m("APROBADA") == m("aceptado") == m("Sí") == "Aceptado"
    assert m("No justificada") == m("Rechazado") == m("NO") == "Rechazado"
    assert m("") == m("Pendiente") == m("en revisión") == "En proceso"
    assert m("quizás") is None


def test_plantilla_se_relee():
    r = ingesta.leer_planilla(ingesta.generar_plantilla_carga(), "plantilla.xlsx")
    assert r["error"] is None and len(r["df"]) == 1 and r["hojas"] == ["Carga"]


if __name__ == "__main__":
    fallas = 0
    for nombre, f in list(globals().items()):
        if nombre.startswith("test_") and callable(f):
            try:
                f()
                print("OK  ", nombre)
            except AssertionError as e:
                fallas += 1
                print("FALLA", nombre, e)
    sys.exit(1 if fallas else 0)
