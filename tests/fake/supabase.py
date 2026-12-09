"""Supabase en memoria para pruebas de la app (solo lo que app.py usa)."""
import copy

DB = {}
PK = {"dim_asignatura": "id_asignatura", "dim_docente": "id_docente", "dim_estudiante": "rut",
      "dim_funcionario": "id_funcionario", "dim_tiempo": "id_fecha", "hechos_justificacion": "id_hecho",
      "oferta_docente": "id_oferta"}
JOINS = {
    "hechos_justificacion": [("dim_estudiante", "rut_estudiante", "rut"),
                             ("dim_asignatura", "id_asignatura", "id_asignatura"),
                             ("dim_funcionario", "id_funcionario", "id_funcionario")],
    "oferta_docente": [("dim_asignatura", "id_asignatura", "id_asignatura"),
                       ("dim_docente", "id_docente", "id_docente")],
}


class Client:
    def table(self, nombre):
        DB.setdefault(nombre, [])
        return Query(nombre)


def create_client(url, key):
    return Client()


class Resp:
    def __init__(self, data):
        self.data = data


class Query:
    def __init__(self, t):
        self.t, self.filtros, self.orden, self.lim, self.op, self.payload, self.conf = t, [], [], None, "select", None, None

    def select(self, *a, **k): return self
    def eq(self, c, v): self.filtros.append((c, v)); return self
    def order(self, c, desc=False): self.orden.append((c, desc)); return self
    def limit(self, n): self.lim = n; return self
    def insert(self, p): self.op, self.payload = "insert", p; return self
    def update(self, p): self.op, self.payload = "update", p; return self
    def upsert(self, p, on_conflict=None): self.op, self.payload, self.conf = "upsert", p, on_conflict; return self

    def _match(self, r): return all(r.get(c) == v for c, v in self.filtros)

    def _nuevo_id(self):
        pk = PK.get(self.t)
        nums = [r[pk] for r in DB[self.t] if isinstance(r.get(pk), int)]
        return (max(nums) if nums else 0) + 1

    def execute(self):
        tabla, pk = DB[self.t], PK.get(self.t)
        if self.op in ("insert", "upsert"):
            filas = self.payload if isinstance(self.payload, list) else [self.payload]
            out = []
            for f in filas:
                f = dict(f)
                claves = (self.conf or pk).split(",")
                previo = next((r for r in tabla if self.op == "upsert" and all(r.get(k) == f.get(k) for k in claves)), None)
                if previo:
                    previo.update(f); out.append(dict(previo)); continue
                if pk and pk not in f:
                    f[pk] = self._nuevo_id()
                tabla.append(f); out.append(dict(f))
            return Resp(out)
        if self.op == "update":
            out = []
            for r in tabla:
                if self._match(r):
                    r.update(self.payload); out.append(dict(r))
            return Resp(out)
        filas = [copy.deepcopy(r) for r in tabla if self._match(r)]
        for (otra, fk, pko) in JOINS.get(self.t, []):
            for r in filas:
                r[otra] = next((dict(x) for x in DB.get(otra, []) if x.get(pko) == r.get(fk)), None)
        for c, desc in reversed(self.orden):
            filas.sort(key=lambda r: (r.get(c) is None, r.get(c)), reverse=desc)
        if self.lim:
            filas = filas[: self.lim]
        return Resp(filas)


def sembrar():
    DB.clear()
    DB["dim_funcionario"] = [
        {"id_funcionario": 1, "nombre_funcionario": "Secretaría Prueba", "rol": "Secretaría",
         "email": "secretaria@ucn.cl", "contrasena": "1234"},
    ]
    DB["dim_asignatura"] = [
        {"id_asignatura": 1, "carrera": "Ingeniería en Información y Control de Gestión", "semestre": 3,
         "codigo_asignatura": "IICG-301", "nombre_asignatura": "Base de Datos"},
        {"id_asignatura": 2, "carrera": "Ingeniería en Información y Control de Gestión", "semestre": 2,
         "codigo_asignatura": "IICG-201", "nombre_asignatura": "Programación"},
        {"id_asignatura": 3, "carrera": "Ingeniería Comercial", "semestre": 2,
         "codigo_asignatura": "ICO-201", "nombre_asignatura": "Marketing 1"},
    ]
    DB["dim_estudiante"] = [
        {"rut": "19123456-1", "nombre_estudiante": "Ana Pérez",
         "nombre_carrera": "Ingeniería en Información y Control de Gestión", "anio_ingreso": 2024,
         "estado_matricula": "Alumno Regular"},
    ]
    DB["dim_docente"] = []
    DB["oferta_docente"] = []
    DB["dim_tiempo"] = []
    DB["hechos_justificacion"] = []
