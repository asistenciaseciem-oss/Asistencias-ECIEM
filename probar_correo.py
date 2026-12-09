"""
Prueba rápida del envío de correos con la configuración real.

    python probar_correo.py                    -> envía al destino de NOTIFY_TEST_TO
    python probar_correo.py alguien@ucn.cl     -> envía a esa dirección

Lee .streamlit/secrets.toml (las mismas claves que usa la app en Streamlit Cloud).
"""
import os
import sys
from datetime import datetime

import notificaciones

RUTA = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".streamlit", "secrets.toml")


def cargar_secretos(ruta=RUTA):
    try:
        import tomllib  # Python 3.11+
        with open(ruta, "rb") as f:
            return tomllib.load(f)
    except ModuleNotFoundError:
        import toml  # viene instalado con streamlit
        return toml.load(ruta)


if __name__ == "__main__":
    secretos = cargar_secretos()
    if len(sys.argv) > 1:
        secretos["NOTIFY_MODE"] = "prueba"
        secretos["NOTIFY_TEST_TO"] = sys.argv[1:]
    cfg, motivo = notificaciones.config_desde(secretos)
    if not cfg:
        sys.exit(f"Configuración incompleta: {motivo}.")
    print(f"Servidor {cfg['host']}:{cfg['port']} ({cfg['security']}) · usuario {cfg['user']} · modo {cfg['mode']}")
    ok, msg = notificaciones.enviar_aviso(
        secretos,
        "Prueba de correo · Gestión de Inasistencias",
        [f"Correo de prueba enviado el {datetime.now():%d/%m/%Y %H:%M}.",
         "Si lo recibes, la configuración SMTP funciona."],
        [],
    )
    print(("OK  " if ok else "ERROR  ") + msg)
    sys.exit(0 if ok else 1)
