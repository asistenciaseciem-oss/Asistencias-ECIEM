"""
Avisos por correo (SMTP) del sistema de Gestión de Inasistencias.

No depende de Streamlit: la app le pasa st.secrets y el script probar_correo.py
le pasa el mismo archivo .streamlit/secrets.toml, así ambos usan idéntica lógica.

Claves en .streamlit/secrets.toml (ver secrets.toml.example):
    SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASSWORD     obligatorias
    SMTP_FROM          remitente visible (por defecto SMTP_USER)
    SMTP_SECURITY      "starttls" | "ssl" | "none"  (por defecto: ssl si el puerto es 465, si no starttls)
    NOTIFY_MODE        "prueba" (defecto) | "produccion"
    NOTIFY_TEST_TO     correo(s) que reciben TODO mientras NOTIFY_MODE = "prueba"
    NOTIFY_CC          correo(s) en copia cuando NOTIFY_MODE = "produccion"
"""
from __future__ import annotations

import html
import smtplib
import ssl
from email import policy as _policy
from email.message import EmailMessage
from email.utils import formatdate, make_msgid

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


def construir_mensaje(cfg: dict, asunto: str, lineas: list, destinos: list) -> EmailMessage:
    if cfg["mode"] == "prueba":
        asunto = f"[PRUEBA] {asunto}"
    cuerpo_html = (
        '<div style="font-family:Arial,sans-serif;color:#1E293B;font-size:14px;">'
        f'<h3 style="color:#003A70;margin:0 0 10px 0;">{html.escape(asunto)}</h3>'
        + "".join(f'<div style="margin:3px 0;">{html.escape(str(l))}</div>' for l in lineas)
        + f'<p style="color:#64748B;font-size:12px;margin-top:16px;">{html.escape(PIE)}</p></div>'
    )
    # Líneas de encabezado largas: evita un error de Python que borra el espacio
    # al partir asuntos con tildes en varias líneas.
    msg = EmailMessage(policy=_policy.SMTP.clone(max_line_length=998))
    msg["Subject"] = asunto
    msg["From"] = cfg["from"]
    msg["To"] = ", ".join(destinos)
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=(cfg["from"].split("@")[-1] or None))
    msg.set_content("\n".join(str(l) for l in lineas) + "\n\n" + PIE)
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
