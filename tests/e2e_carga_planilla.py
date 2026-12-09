"""
Prueba de punta a punta de "Cargar planilla" con Streamlit AppTest:
Supabase simulado en memoria + servidor SMTP local. No toca la base real.
    python tests/e2e_carga_planilla.py
"""
import io
import os
import sys
import time
from datetime import datetime

RAIZ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(RAIZ, "tests", "fake"))   # supabase falso primero
sys.path.insert(0, os.path.join(RAIZ, "tests"))
sys.path.insert(1, RAIZ)
os.chdir(RAIZ)

import supabase as fake  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from streamlit.testing.v1 import AppTest  # noqa: E402
from test_notificaciones import servidor, esperar  # noqa: E402


class ArchivoSubido(io.BytesIO):
    def __init__(self, datos, nombre):
        super().__init__(datos)
        self.name = nombre


def planilla():
    wb = Workbook()
    ws = wb.active
    ws.title = "Octubre"
    ws.append(["Justificaciones ECIEM"])
    ws.append([])
    ws.append(["RUT", "Nombre", "Mail", "Asignatura", "Docente", "Fecha de entrega", "Diagnóstico",
               "Fecha inicio", "Fecha término", "Validación JC", "Fecha Validación"])
    ws.append([191234561, "Ana Pérez", "", "Base de Datos - B", "Prof. Juan Soto", datetime(2026, 10, 16), "",
               "13/10/2026", "15/10/2026", "Aprobada", datetime(2026, 10, 20)])
    ws.append(["20.134.567-7", "Bea Rojas", "", "Marketing 1", "María Díaz", "16/10/2026", "",
               "14/10/2026", "14/10/2026", "", None])
    ws.append(["20.134.567-7", "Bea Rojas", "", "Marketng 1", "María Díaz", "16/10/2026", "",
               "14/10/2026", "14/10/2026", "", None])            # asignatura mal escrita -> error
    ws.append(["11.111.111-2", "RUT malo", "", "Programación", "", "16/10/2026", "",
               "14/10/2026", "13/10/2026", "quizás", None])        # 3 errores
    ws.append(["Total", "4"])
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def main():
    fake.sembrar()
    ctl, buzon = servidor()
    at = AppTest.from_file(os.path.join(RAIZ, "app.py"), default_timeout=60)
    at.secrets["SUPABASE_URL"] = "http://fake"
    at.secrets["SUPABASE_KEY"] = "fake"
    for k, v in {"SMTP_HOST": "127.0.0.1", "SMTP_PORT": ctl.port, "SMTP_USER": "asistencias.eciem@gmail.com",
                 "SMTP_PASSWORD": "x", "SMTP_SECURITY": "none", "NOTIFY_MODE": "prueba",
                 "NOTIFY_TEST_TO": "equipo@prueba.cl"}.items():
        at.secrets[k] = v
    at.session_state["usuario"] = {"id_funcionario": 1, "nombre_funcionario": "Secretaría Prueba",
                                   "rol": "Secretaría", "email": "secretaria@ucn.cl"}
    at.session_state["pagina"] = "Cargar planilla"
    at.run()
    assert not at.exception, at.exception

    # Streamlit AppTest no simula st.file_uploader: se reemplaza por una versión que devuelve el archivo
    import streamlit as st
    datos = planilla()
    st.file_uploader = lambda *a, **k: ArchivoSubido(datos, "justificaciones_octubre.xlsx")
    at.run()
    assert not at.exception, at.exception
    html = " ".join(m.value for m in at.markdown)
    assert "encabezado se detectó en la fila 3" in html
    assert "Válida" in html
    assert "Marketing 1" in html and "quisiste decir" in html
    assert "RUT inválido" in html and "Término anterior a inicio" in html and "no reconocido" in html

    boton = next(b for b in at.button if b.label.startswith("Cargar "))
    assert boton.label == "Cargar 2 fila(s) válida(s)", boton.label
    boton.click().run()
    assert not at.exception, at.exception

    hechos = fake.DB["hechos_justificacion"]
    assert len(hechos) == 2, hechos
    h1 = next(h for h in hechos if h["rut_estudiante"] == "19123456-1")
    assert h1["paralelo"] == "B" and h1["estado"] == "Aceptado" and h1["dias_tramitacion"] == 4
    assert h1["fecha_inicio_ausencia"] == "2026-10-13"
    h2 = next(h for h in hechos if h["rut_estudiante"] == "20134567-7")
    assert h2["estado"] == "En proceso" and h2["id_fecha_resolucion"] is None
    assert any(e["rut"] == "20134567-7" for e in fake.DB["dim_estudiante"])  # estudiante nuevo creado
    assert {d["nombre_docente"] for d in fake.DB["dim_docente"]} == {"Prof. Juan Soto", "María Díaz"}

    esperar(buzon)
    assert len(buzon.mensajes) == 1, buzon.mensajes
    rcpt, m = buzon.mensajes[0]
    assert rcpt == ["equipo@prueba.cl"]
    assert m["Subject"].startswith("[PRUEBA] Nueva carga de planilla · 2 registro(s)")
    html = " ".join(x.value for x in at.markdown)
    assert "Aviso enviado por correo a equipo@prueba.cl" in html

    # recarga del mismo archivo: ahora todo debe salir como duplicado
    at.session_state["ultima_carga_confirmada"] = None
    at.run()
    html = " ".join(x.value for x in at.markdown)
    assert "duplicado exacto" in html
    assert not any(b.label.startswith("Cargar ") for b in at.button)

    ctl.stop()
    print("E2E OK: 2 filas cargadas, 2 rechazadas con motivo, correo capturado:", m["Subject"])


def humo_pantallas():
    """Abre cada pantalla con los datos ya cargados y verifica que ninguna lance excepción."""
    for pagina in ("Inicio", "Registrar solicitud", "Consultar y revisar", "Generar reporte"):
        at = AppTest.from_file(os.path.join(RAIZ, "app.py"), default_timeout=60)
        at.secrets["SUPABASE_URL"], at.secrets["SUPABASE_KEY"] = "http://fake", "fake"
        at.session_state["usuario"] = {"id_funcionario": 1, "nombre_funcionario": "Secretaría Prueba",
                                       "rol": "Secretaría", "email": "secretaria@ucn.cl"}
        at.session_state["pagina"] = pagina
        at.run()
        assert not at.exception, (pagina, at.exception)
    at = AppTest.from_file(os.path.join(RAIZ, "app.py"), default_timeout=60)
    at.secrets["SUPABASE_URL"], at.secrets["SUPABASE_KEY"] = "http://fake", "fake"
    at.run()
    assert not at.exception, ("login", at.exception)
    print("Humo OK: login, Inicio, Registrar, Consultar y revisar, Generar reporte")


if __name__ == "__main__":
    main()
    humo_pantallas()
