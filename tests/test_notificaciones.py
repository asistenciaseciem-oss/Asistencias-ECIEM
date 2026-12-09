"""
Pruebas del envío de correos contra un servidor SMTP local (no sale nada a Internet).
Requiere: pip install aiosmtpd
    python tests/test_notificaciones.py
"""
import os
import socket
import sys
import time
from email import message_from_bytes, policy

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import notificaciones  # noqa: E402

from aiosmtpd.controller import Controller  # noqa: E402


class Buzon:
    def __init__(self):
        self.mensajes = []

    async def handle_DATA(self, server, session, envelope):
        self.mensajes.append((envelope.rcpt_tos, message_from_bytes(envelope.content, policy=policy.default)))
        return "250 OK"


def esperar(buzon, n=1, limite=5.0):
    fin = time.time() + limite
    while len(buzon.mensajes) < n and time.time() < fin:
        time.sleep(0.05)


def puerto_libre():
    s = socket.socket()
    s.bind(("127.0.0.1", 0))
    p = s.getsockname()[1]
    s.close()
    return p


def servidor():
    buzon = Buzon()
    ctl = Controller(buzon, hostname="127.0.0.1", port=puerto_libre())
    ctl.start()
    return ctl, buzon


def base(puerto, **extra):
    d = {"SMTP_HOST": "127.0.0.1", "SMTP_PORT": puerto, "SMTP_USER": "asistencias.eciem@gmail.com",
         "SMTP_PASSWORD": "x", "SMTP_SECURITY": "none"}
    d.update(extra)
    return d


def test_modo_prueba_redirige_y_marca_asunto():
    ctl, buzon = servidor()
    try:
        ok, msg = notificaciones.enviar_aviso(
            base(ctl.port, NOTIFY_TEST_TO="prueba@ucn.cl"),
            "Nueva solicitud #1050 · Ingeniería Comercial",
            ["Estudiante: José Núñez", "• Marketing 1 (Par. A)"],
            ["jc.ico.cqbo@ucn.cl"],
        )
        esperar(buzon)
        assert ok, msg
        assert len(buzon.mensajes) == 1
        rcpt, m = buzon.mensajes[0]
        assert rcpt == ["prueba@ucn.cl"]                      # NO llega a la jefatura real
        assert m["Subject"].startswith("[PRUEBA] Nueva solicitud #1050")
        texto = m.get_body(("plain",)).get_content()
        assert "José Núñez" in texto                          # tildes intactas
        assert "<h3" in m.get_body(("html",)).get_content()
    finally:
        ctl.stop()


def test_modo_produccion_va_a_jefatura_y_cc():
    ctl, buzon = servidor()
    try:
        ok, msg = notificaciones.enviar_aviso(
            base(ctl.port, NOTIFY_MODE="produccion", NOTIFY_CC=["secretaria@ucn.cl"], NOTIFY_TEST_TO="p@x.cl"),
            "Carga de planilla", ["x"], ["jc.iicg.cqbo@ucn.cl", "jc.ico.cqbo@ucn.cl"],
        )
        esperar(buzon)
        assert ok, msg
        rcpt, m = buzon.mensajes[0]
        assert sorted(rcpt) == sorted(["jc.iicg.cqbo@ucn.cl", "jc.ico.cqbo@ucn.cl", "secretaria@ucn.cl"])
        assert not m["Subject"].startswith("[PRUEBA]")
    finally:
        ctl.stop()


def test_sin_configuracion_no_rompe():
    ok, msg = notificaciones.enviar_aviso({}, "x", ["y"], ["a@b.cl"])
    assert not ok and "SMTP_HOST" in msg
    ok, msg = notificaciones.enviar_aviso(base(1, NOTIFY_MODE="prueba"), "x", ["y"], ["a@b.cl"])
    assert not ok and "NOTIFY_TEST_TO" in msg


def test_servidor_caido_devuelve_mensaje():
    ok, msg = notificaciones.enviar_aviso(base(puerto_libre(), NOTIFY_TEST_TO="p@x.cl"), "x", ["y"], [])
    assert not ok and "quedó guardado" in msg


def test_config_por_defecto():
    cfg, _ = notificaciones.config_desde({"SMTP_HOST": "smtp.gmail.com", "SMTP_USER": "a@gmail.com",
                                          "SMTP_PASSWORD": "abcd efgh ijkl mnop", "SMTP_PORT": 465})
    assert cfg["security"] == "ssl" and cfg["password"] == "abcdefghijklmnop" and cfg["mode"] == "prueba"
    cfg, _ = notificaciones.config_desde({"SMTP_HOST": "h", "SMTP_USER": "u", "SMTP_PASSWORD": "p"})
    assert cfg["security"] == "starttls" and cfg["port"] == 587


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
