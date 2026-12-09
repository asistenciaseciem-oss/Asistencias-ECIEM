# Gestión de Inasistencias · ECIEM UCN

Aplicación Streamlit conectada a Supabase para registrar, revisar y reportar las
justificaciones de inasistencia de la Escuela de Ciencias Empresariales (sede Coquimbo).
Proyecto del ramo Integrador Transversal 2026 (IICG).

## Ejecución local

```bash
python -m venv .venv
.venv\Scripts\activate            # Windows  (Linux/Mac: source .venv/bin/activate)
pip install -r requirements.txt
copy secrets.toml.example .streamlit\secrets.toml   # y completar las claves
streamlit run app.py
```

En Streamlit Cloud las mismas claves van en *App settings → Secrets*.

## Perfiles

| Perfil | Qué hace |
|---|---|
| Secretaría | Registra solicitudes, carga planillas, consulta y genera reportes |
| Jefatura de Carrera | Revisa y resuelve las solicitudes de su carrera (según `CARRERA_POR_CORREO` en `app.py`) |
| Docente | Consulta las inasistencias justificadas de sus cursos |

## Carga de planillas (`ingesta.py`)

La pantalla **Cargar planilla** acepta `.xlsx`, `.xlsm` y `.csv`, y ofrece descargar
`plantillas/plantilla_carga_inasistencias.xlsx`.

* Columnas obligatorias: `Rut`, `Nombre`, `Asignatura`, `Fecha Entrega`, `Fecha inicio`, `Fecha Termino`.
* Opcionales: `Paralelo`, `Docente`, `Validación JC`, `Fecha Validación` (`Mail` y `Diagnostico` se ignoran).
* Se aceptan sinónimos (RUT alumno, Ramo, Profesor, Desde, Hasta, Estado…), tildes y mayúsculas indistintas.
* El encabezado puede estar más abajo; se leen todas las hojas visibles con ese formato.
* RUT como número o con DV en columna aparte; fechas como fecha Excel, número de serie o texto.
* Se omiten filas vacías y de totales. El reporte de salida del propio sistema se reconoce y se rechaza.
* Antes de guardar se muestra una vista previa por fila (hoja y fila real) con el motivo de cada error.

## Avisos por correo (`notificaciones.py`)

Al registrar una solicitud o cargar una planilla se envía un resumen (sin RUT ni documentos)
a la Jefatura de la carrera. El modo se controla desde los secretos, sin editar código:

* `NOTIFY_MODE = "prueba"` → todo va a `NOTIFY_TEST_TO`, con `[PRUEBA]` en el asunto.
* `NOTIFY_MODE = "produccion"` → va a la Jefatura correspondiente + `NOTIFY_CC`.

Si el correo falla, la solicitud queda guardada igual y la app muestra el motivo.
Para probar la configuración real sin usar la app:

```bash
python probar_correo.py                    # envía a NOTIFY_TEST_TO
python probar_correo.py alguien@ucn.cl     # envía a esa dirección
```

## Pruebas

```bash
pip install -r requirements-dev.txt
python tests/test_ingesta.py          # lectura de planillas (11 casos)
python tests/test_notificaciones.py   # correo contra un servidor SMTP local
python tests/e2e_carga_planilla.py    # flujo completo con Supabase simulado en memoria
```

Ninguna prueba escribe en la base real ni envía correos a Internet.

## Seguridad

* `.streamlit/secrets.toml` está en `.gitignore`; no publicar claves en el repositorio ni en informes.
* Las contraseñas de usuarios se guardan hoy en texto plano en Supabase (pendiente: hash o Supabase Auth).
