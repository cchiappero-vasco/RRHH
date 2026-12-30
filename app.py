# -*- coding: utf-8 -*-
"""
Sistema de RRHH LOGITEx — versión web para Vercel.

Arquitectura
  index.html          interfaz (sin datos personales)
  app.py              este archivo: la API (Flask) y la entrega de index.html
  Base de datos       PostgreSQL en la nube (Neon, desde el Marketplace de Vercel)

Variables de entorno (Vercel → Settings → Environment Variables)
  DATABASE_URL        la crea sola la integración de Neon (también se acepta POSTGRES_URL)
  ADMIN_USERNAME      usuario administrador inicial (solo se usa si no hay ningún usuario)
  ADMIN_PASSWORD      su contraseña (mínimo 8 caracteres)
  ADMIN_RESET_PASSWORD  opcional: restablece la contraseña de ADMIN_USERNAME (se aplica una vez)

Sin DATABASE_URL usa un SQLite local (solo para pruebas en tu PC):
  pip install -r requirements.txt
  python app.py              → http://127.0.0.1:5000
"""

import csv
import datetime
import hashlib
import hmac
import io
import base64
import re
import json
import os
import secrets
import sqlite3
import ssl
import time
import unicodedata
import urllib.parse

from flask import Flask, Response, jsonify, request, send_file

try:
    import pg8000.dbapi as pg
except ImportError:  # pragma: no cover
    pg = None

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    XLSX = True
except ImportError:  # pragma: no cover
    XLSX = False

APP_VERSION = "12.0-web"
DURACION_SESION = 12 * 3600
MAX_CUERPO = 4 * 1024 * 1024          # Vercel acepta hasta 4,5 MB por pedido
RESPALDOS_A_CONSERVAR = 30
INTENTOS_LOGIN = 8                    # por usuario cada 15 minutos
COOKIE = "logitex_sesion"
COLECCIONES = ["vacPeriodos", "evalData", "evalHist", "empEquiposData", "fotos", "ausencias", "tabTiposExtra", "tabCoberturas", "tabParadas", "tabPlantas",
               "tabSectores", "tabPuestos", "tabActividades", "inventarioITAplicado", "equiposBackup", "tabSubsectores"]

DIR_RAIZ = os.path.dirname(os.path.abspath(__file__))
def _buscar_url_db():
    """Neon/Vercel pueden crear la variable con distintos nombres (o con un prefijo)."""
    for nombre in ("DATABASE_URL", "POSTGRES_URL", "NEON_DATABASE_URL", "POSTGRES_PRISMA_URL", "DATABASE_URL_UNPOOLED"):
        if os.environ.get(nombre, "").startswith(("postgres://", "postgresql://")):
            return nombre, os.environ[nombre]
    for nombre, valor in sorted(os.environ.items()):
        if nombre.endswith(("DATABASE_URL", "POSTGRES_URL")) and valor.startswith(("postgres://", "postgresql://")):
            return nombre, valor
    return "", ""


DB_VAR, DB_URL = _buscar_url_db()
EN_VERCEL = bool(os.environ.get("VERCEL"))
ES_PG = DB_URL.startswith(("postgres://", "postgresql://"))

app = Flask(__name__, static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = MAX_CUERPO


class ErrorAPI(Exception):
    def __init__(self, codigo, mensaje):
        super().__init__(mensaje)
        self.codigo = codigo


def ahora_iso():
    return datetime.datetime.now(datetime.timezone.utc).isoformat(timespec="seconds")


# =============================================================================
# BASE DE DATOS (PostgreSQL en Vercel, SQLite para pruebas locales)
# =============================================================================

def _conectar_pg():
    u = urllib.parse.urlparse(DB_URL)
    params = urllib.parse.parse_qs(u.query)
    local = u.hostname in ("localhost", "127.0.0.1")
    usar_ssl = params.get("sslmode", ["disable" if local else "require"])[0] != "disable"
    return pg.connect(
        user=urllib.parse.unquote(u.username or ""),
        password=urllib.parse.unquote(u.password or ""),
        host=u.hostname, port=u.port or 5432,
        database=(u.path or "/").lstrip("/") or "postgres",
        ssl_context=ssl.create_default_context() if usar_ssl else None,
        timeout=15,
    )


class Db:
    """Conexión por pedido. Usa '?' como marcador en ambos motores."""

    def __init__(self):
        if ES_PG:
            self.con = _conectar_pg()
        else:
            self.con = sqlite3.connect(os.environ.get("SQLITE_PATH", os.path.join(DIR_RAIZ, "rrhh_local.db")), timeout=15)

    def ejecutar(self, sql, params=()):
        cur = self.con.cursor()
        cur.execute(sql.replace("?", "%s") if ES_PG else sql, tuple(params))
        return cur

    def filas(self, sql, params=()):
        cur = self.ejecutar(sql, params)
        if cur.description is None:
            return []
        cols = [d[0] for d in cur.description]
        return [dict(zip(cols, r)) for r in cur.fetchall()]

    def fila(self, sql, params=()):
        r = self.filas(sql, params)
        return r[0] if r else None

    def __enter__(self):
        return self

    def __exit__(self, tipo, *_):
        try:
            if tipo is None:
                self.con.commit()
            else:
                self.con.rollback()
        finally:
            self.con.close()


ESQUEMA = [
    "CREATE TABLE IF NOT EXISTS meta (clave TEXT PRIMARY KEY, valor TEXT)",
    """CREATE TABLE IF NOT EXISTS usuarios (
        id TEXT PRIMARY KEY, username TEXT NOT NULL UNIQUE, nombre TEXT NOT NULL,
        rol TEXT NOT NULL, activo INTEGER NOT NULL DEFAULT 1, pass_hash TEXT NOT NULL,
        creado TEXT, ultimo_acceso TEXT)""",
    """CREATE TABLE IF NOT EXISTS empleados (
        id TEXT PRIMARY KEY, legajo TEXT, nombre TEXT, planta TEXT, sector TEXT,
        activo INTEGER, datos TEXT NOT NULL, actualizado TEXT)""",
    "CREATE TABLE IF NOT EXISTS colecciones (clave TEXT PRIMARY KEY, datos TEXT NOT NULL, actualizado TEXT)",
    "CREATE TABLE IF NOT EXISTS sesiones (token_hash TEXT PRIMARY KEY, usuario_id TEXT NOT NULL, expira DOUBLE PRECISION NOT NULL)",
    ("CREATE TABLE IF NOT EXISTS historial (id SERIAL PRIMARY KEY, fecha TEXT NOT NULL, usuario TEXT, accion TEXT NOT NULL, detalle TEXT)"
     if ES_PG else
     "CREATE TABLE IF NOT EXISTS historial (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, usuario TEXT, accion TEXT NOT NULL, detalle TEXT)"),
    ("CREATE TABLE IF NOT EXISTS respaldos (id SERIAL PRIMARY KEY, fecha TEXT NOT NULL, usuario TEXT, motivo TEXT, empleados INTEGER, datos TEXT NOT NULL)"
     if ES_PG else
     "CREATE TABLE IF NOT EXISTS respaldos (id INTEGER PRIMARY KEY AUTOINCREMENT, fecha TEXT NOT NULL, usuario TEXT, motivo TEXT, empleados INTEGER, datos TEXT NOT NULL)"),
    "INSERT INTO meta (clave, valor) VALUES ('version_datos', '0') ON CONFLICT (clave) DO NOTHING",
]

_inicializada = False


def inicializar():
    """Crea las tablas (una vez por arranque) y el administrador inicial si hace falta."""
    global _inicializada
    if _inicializada:
        return
    with Db() as db:
        for sql in ESQUEMA:
            db.ejecutar(sql)
        if "plantas" not in columnas(db, "usuarios"):
            db.ejecutar("ALTER TABLE usuarios ADD COLUMN plantas TEXT")
        hay = db.fila("SELECT COUNT(*) AS n FROM usuarios")["n"]
        user = (os.environ.get("ADMIN_USERNAME") or "").strip().lower()
        clave = os.environ.get("ADMIN_PASSWORD") or ""
        if not hay and user and len(clave) >= 8:
            db.ejecutar("INSERT INTO usuarios (id, username, nombre, rol, activo, pass_hash, creado) VALUES (?,?,?,?,?,?,?)",
                        ("u" + secrets.token_hex(6), user, user, "admin", 1, hash_password(clave), ahora_iso()))
            registrar(db, "sistema", "crear_usuario", user + " (administrador inicial)")
        restablecer_admin(db, user)
        db.ejecutar("DELETE FROM sesiones WHERE expira < ?", (time.time(),))
    _inicializada = True


def columnas(db, tabla):
    if ES_PG:
        return {r["c"] for r in db.filas("SELECT column_name AS c FROM information_schema.columns WHERE table_name = ?", (tabla,))}
    return {r["name"] for r in db.filas(f"PRAGMA table_info({tabla})")}


def restablecer_admin(db, user):
    """Restablece la contraseña del administrador con la variable ADMIN_RESET_PASSWORD.

    Se aplica una sola vez por cada valor nuevo de la variable: si después cambiás la
    contraseña desde el sistema, no se vuelve a pisar en el próximo arranque.
    """
    clave = os.environ.get("ADMIN_RESET_PASSWORD") or ""
    if not user or len(clave) < 8:
        return
    marca = hashlib.sha256(f"{user}:{clave}".encode()).hexdigest()
    previa = db.fila("SELECT valor FROM meta WHERE clave = 'admin_reset'")
    if previa and previa["valor"] == marca:
        return
    r = db.fila("SELECT id FROM usuarios WHERE username = ?", (user,))
    if r:
        db.ejecutar("UPDATE usuarios SET pass_hash = ?, activo = 1, rol = 'admin' WHERE id = ?", (hash_password(clave), r["id"]))
        db.ejecutar("DELETE FROM sesiones WHERE usuario_id = ?", (r["id"],))
    else:
        db.ejecutar("INSERT INTO usuarios (id, username, nombre, rol, activo, pass_hash, creado) VALUES (?,?,?,?,?,?,?)",
                    ("u" + secrets.token_hex(6), user, user, "admin", 1, hash_password(clave), ahora_iso()))
    # Levanta el bloqueo por intentos fallidos de ese usuario
    db.ejecutar("DELETE FROM historial WHERE accion = 'login_fallido' AND usuario = ?", (user,))
    db.ejecutar("INSERT INTO meta (clave, valor) VALUES ('admin_reset', ?) "
                "ON CONFLICT (clave) DO UPDATE SET valor = excluded.valor", (marca,))
    registrar(db, "sistema", "reset_password", f"{user} (variable ADMIN_RESET_PASSWORD)")


def registrar(db, usuario, accion, detalle=""):
    db.ejecutar("INSERT INTO historial (fecha, usuario, accion, detalle) VALUES (?,?,?,?)",
                (ahora_iso(), (usuario or "")[:60], accion, (detalle or "")[:300]))


# =============================================================================
# CONTRASEÑAS Y SESIONES
# =============================================================================

_ITER = 240_000


def hash_password(clave):
    sal = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", clave.encode(), sal, _ITER)
    return f"pbkdf2_sha256${_ITER}${sal.hex()}${dk.hex()}"


def verificar_password(clave, guardado):
    try:
        alg, it, sal, h = guardado.split("$")
        dk = hashlib.pbkdf2_hmac("sha256", clave.encode(), bytes.fromhex(sal), int(it))
        return alg == "pbkdf2_sha256" and hmac.compare_digest(dk.hex(), h)
    except (ValueError, AttributeError):
        return False


def _hash_token(token):
    return hashlib.sha256(token.encode()).hexdigest()


def _usuario_publico(r):
    try:
        plantas = json.loads(r.get("plantas") or "[]")
    except ValueError:
        plantas = []
    return {"id": r["id"], "username": r["username"], "nombre": r["nombre"], "rol": r["rol"],
            "activo": "1" if r["activo"] else "0", "ultimo_acceso": r.get("ultimo_acceso"),
            "plantas": plantas if r["rol"] != "admin" else []}


# ── Plantas visibles por usuario ──
# Administrador: todas. Operador sin plantas asignadas: todas. Operador con plantas: solo esas.
COLECCIONES_POR_EMPLEADO = ("vacPeriodos", "evalData", "evalHist", "empEquiposData", "fotos", "ausencias")
TIPOS_EXTRA = {"ausencia": "Ausencia", "enfermedad": "Ausencia por enfermedad", "lic_extra": "Licencia extraordinaria",
               "lic_examen": "Licencia por examen", "susp_disc": "Suspensión disciplinaria", "susp_planta": "Suspensión de planta"}
COLECCIONES_COMPARTIDAS = ("tabPlantas", "tabSectores", "tabPuestos", "tabActividades", "tabTiposExtra", "tabCoberturas", "tabParadas", "inventarioITAplicado", "equiposBackup", "tabSubsectores")


def _norm(texto):
    t = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(c for c in t if not unicodedata.combining(c)).strip().lower()


def filtro_plantas(u):
    """Devuelve una función planta -> bool, o None si el usuario ve todas las plantas."""
    if not u or u.get("rol") == "admin" or not u.get("plantas"):
        return None
    permitidas = {_norm(p) for p in u["plantas"]}
    return lambda planta: _norm(planta) in permitidas


def usuario_actual(db=None):
    token = request.cookies.get(COOKIE)
    if not token:
        return None

    def buscar(d):
        r = d.fila("SELECT u.* FROM sesiones s JOIN usuarios u ON u.id = s.usuario_id "
                   "WHERE s.token_hash = ? AND s.expira > ? AND u.activo = 1", (_hash_token(token), time.time()))
        if r:
            d.ejecutar("UPDATE sesiones SET expira = ? WHERE token_hash = ?", (time.time() + DURACION_SESION, _hash_token(token)))
            return _usuario_publico(r)
        return None

    if db:
        return buscar(db)
    with Db() as d:
        return buscar(d)


ROLES = ("admin", "operador", "consulta")


def requiere_usuario(admin=False, escribe=False):
    u = usuario_actual()
    if not u:
        raise ErrorAPI(401, "Sesión vencida. Volvé a ingresar.")
    if admin and u["rol"] != "admin":
        raise ErrorAPI(403, "Solo un administrador puede hacer esto.")
    if escribe and u["rol"] == "consulta":
        raise ErrorAPI(403, "Tu usuario es de consulta: puede ver, filtrar y ordenar, pero no modificar datos.")
    return u


def leer_json():
    if "application/json" not in (request.content_type or ""):
        raise ErrorAPI(415, "Se esperaba JSON.")
    datos = request.get_json(silent=True)
    if datos is None:
        raise ErrorAPI(400, "JSON inválido.")
    return datos


@app.before_request
def antes():
    if not request.path.startswith("/api/"):
        return None
    # Protección CSRF: los pedidos que modifican datos tienen que venir de esta misma página
    if request.method not in ("GET", "HEAD"):
        origen = request.headers.get("Origin")
        if origen and urllib.parse.urlparse(origen).netloc != request.host:
            return jsonify(ok=False, error="Origen no permitido."), 403
    if EN_VERCEL and not ES_PG:
        return jsonify(ok=False, error="Falta conectar la base de datos: en Vercel no existe la variable DATABASE_URL. "
                                       "Conectá Neon desde Storage y hacé Redeploy."), 503
    try:
        inicializar()
    except Exception as e:  # base caída o mal configurada
        app.logger.error("No se pudo conectar a la base (%s): %r", DB_VAR or "SQLite", e)
        return jsonify(ok=False, error=f"La base de datos rechazó la conexión ({type(e).__name__}). "
                                       "El detalle está en Vercel → Logs."), 503
    return None


@app.after_request
def despues(resp):
    resp.headers["Cache-Control"] = "no-store"
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["X-Frame-Options"] = "DENY"
    resp.headers["Referrer-Policy"] = "same-origin"
    resp.headers["X-Robots-Tag"] = "noindex, nofollow"
    return resp


@app.errorhandler(ErrorAPI)
def _err_api(e):
    return jsonify(ok=False, error=str(e)), e.codigo


@app.errorhandler(413)
def _err_grande(_):
    return jsonify(ok=False, error="Los datos superan el límite de 4 MB por envío (revisá las fotos cargadas)."), 413


@app.errorhandler(ValueError)
def _err_valor(e):
    return jsonify(ok=False, error=str(e)), 400


@app.errorhandler(Exception)
def _err_general(e):
    if hasattr(e, "code") and hasattr(e, "description"):  # errores HTTP de Flask (404, 405…)
        return jsonify(ok=False, error=e.description), e.code
    app.logger.exception("Error inesperado")
    return jsonify(ok=False, error="Error interno del servidor."), 500


# =============================================================================
# DATOS
# =============================================================================

def _es_activo(e):
    return str(e.get("activo", "1")).strip().lower() not in ("0", "false", "no", "inactivo", "baja")


def version_datos(db, bloquear=False):
    sql = "SELECT valor FROM meta WHERE clave = 'version_datos'" + (" FOR UPDATE" if bloquear and ES_PG else "")
    return int(db.fila(sql)["valor"])


def leer_datos(db, u=None):
    datos = {"empleados": [json.loads(r["datos"]) for r in db.filas("SELECT datos FROM empleados ORDER BY nombre")]}
    for r in db.filas("SELECT clave, datos FROM colecciones"):
        datos[r["clave"]] = json.loads(r["datos"])
    ver = filtro_plantas(u)
    if ver:
        datos["empleados"] = [e for e in datos["empleados"] if ver(e.get("planta"))]
        ids = {e["id"] for e in datos["empleados"]}
        for clave in COLECCIONES_POR_EMPLEADO:
            if isinstance(datos.get(clave), dict):
                datos[clave] = {k: v for k, v in datos[clave].items() if k in ids}
    if u is not None and u.get("rol") != "admin":
        # La evaluación de los gerentes solo la ve el administrador
        gerentes = {e.get("id") for e in datos["empleados"] if _es_gerente(e)}
        for clave in ("evalData", "evalHist"):
            if isinstance(datos.get(clave), dict):
                datos[clave] = {k: v for k, v in datos[clave].items() if k not in gerentes}
    return datos


def _es_gerente(e):
    return "gerente" in str((e or {}).get("puesto") or "").lower()


def guardar_respaldo(db, usuario, motivo):
    datos = leer_datos(db)
    if not datos["empleados"]:
        return
    db.ejecutar("INSERT INTO respaldos (fecha, usuario, motivo, empleados, datos) VALUES (?,?,?,?,?)",
                (ahora_iso(), usuario, motivo, len(datos["empleados"]), json.dumps(datos, ensure_ascii=False)))
    viejos = db.filas("SELECT id FROM respaldos ORDER BY id DESC")[RESPALDOS_A_CONSERVAR:]
    for r in viejos:
        db.ejecutar("DELETE FROM respaldos WHERE id = ?", (r["id"],))


def escribir_datos(db, datos, u=None):
    empleados = datos.get("empleados")
    if not isinstance(empleados, list):
        raise ValueError("Falta la lista de empleados.")
    ids = set()
    for e in empleados:
        if not isinstance(e, dict) or not e.get("id"):
            raise ValueError("Hay un empleado sin id.")
        if e["id"] in ids:
            raise ValueError(f"Id de empleado repetido: {e['id']}")
        ids.add(e["id"])
    ts = ahora_iso()
    filas = db.filas("SELECT id, datos, planta FROM empleados")
    existentes = {r["id"]: r["datos"] for r in filas}
    ver = filtro_plantas(u)
    if ver:
        planta_actual = {r["id"]: r["planta"] for r in filas}
        for e in empleados:
            if not ver(e.get("planta")):
                raise ValueError(f"No tenés permiso para cargar empleados en la planta {e.get('planta') or '(sin planta)'}.")
            if e["id"] in planta_actual and not ver(planta_actual[e["id"]]):
                raise ValueError("No tenés permiso para modificar empleados de otra planta.")
        mios = {i for i, p in planta_actual.items() if ver(p)}
    for e in empleados:
        js = json.dumps(e, ensure_ascii=False, sort_keys=True)
        if existentes.get(e["id"]) == js:
            continue
        db.ejecutar(
            "INSERT INTO empleados (id, legajo, nombre, planta, sector, activo, datos, actualizado) VALUES (?,?,?,?,?,?,?,?) "
            "ON CONFLICT (id) DO UPDATE SET legajo=excluded.legajo, nombre=excluded.nombre, planta=excluded.planta, "
            "sector=excluded.sector, activo=excluded.activo, datos=excluded.datos, actualizado=excluded.actualizado",
            (e["id"], str(e.get("legajo", "")), e.get("nombre", ""), e.get("planta", ""), e.get("sector", ""),
             1 if _es_activo(e) else 0, js, ts))
    borrados = (mios if ver else set(existentes)) - ids
    for emp_id in borrados:
        db.ejecutar("DELETE FROM empleados WHERE id = ?", (emp_id,))
    for clave in COLECCIONES:
        if clave not in datos:
            continue
        valor = datos[clave]
        if clave in ("evalData", "evalHist") and not (u and u.get("rol") == "admin"):
            continue  # las evaluaciones guardadas solo las cambia el administrador (se cargan con /api/cambios)
        if clave == "tabParadas" and not (u and u.get("rol") == "admin"):
            valor = _paradas_sin_admin(db, valor, u, ver)
        elif ver:
            if clave in COLECCIONES_COMPARTIDAS or not isinstance(valor, dict):
                continue  # las tablas compartidas solo las cambian usuarios sin restricción
            fila = db.fila("SELECT datos FROM colecciones WHERE clave = ?", (clave,))
            base = json.loads(fila["datos"]) if fila else {}
            afectados = mios | ids
            valor = {k: v for k, v in (base if isinstance(base, dict) else {}).items() if k not in afectados}
            valor.update({k: v for k, v in datos[clave].items() if k in ids})
        db.ejecutar("INSERT INTO colecciones (clave, datos, actualizado) VALUES (?,?,?) "
                    "ON CONFLICT (clave) DO UPDATE SET datos=excluded.datos, actualizado=excluded.actualizado",
                    (clave, json.dumps(valor, ensure_ascii=False), ts))
    nueva = version_datos(db) + 1
    db.ejecutar("UPDATE meta SET valor = ? WHERE clave = 'version_datos'", (str(nueva),))
    return nueva, len(borrados)


def _paradas_sin_admin(db, valor, u, ver):
    """Paradas de planta para quien no es administrador: puede agregar, no modificar ni borrar.

    Se conservan tal cual las paradas ya guardadas y solo se suman las nuevas (id que no existe).
    Un usuario restringido solo puede cargarlas para sus plantas (no para "todas las plantas").
    """
    fila = db.fila("SELECT datos FROM colecciones WHERE clave = 'tabParadas'")
    actuales = json.loads(fila["datos"]) if fila else []
    if not isinstance(actuales, list):
        actuales = []
    ids = {str(p.get("id")) for p in actuales if isinstance(p, dict)}
    nuevas = []
    for p in valor if isinstance(valor, list) else []:
        if not isinstance(p, dict) or not p.get("id") or str(p["id"]) in ids:
            continue
        desde, hasta = str(p.get("desde") or "")[:10], str(p.get("hasta") or "")[:10]
        if not (re.fullmatch(r"\d{4}-\d{2}-\d{2}", desde) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", hasta)) or hasta < desde:
            raise ValueError("Las fechas de la parada de planta no son válidas.")
        planta = str(p.get("planta") or "")[:120]
        if ver and not (planta and ver(planta)):
            raise ValueError("Solo podés cargar paradas de las plantas que tenés asignadas.")
        nuevas.append({"id": str(p["id"])[:40], "planta": planta,
                       "tipo": "vacaciones" if p.get("tipo") == "vacaciones" else "suspension",
                       "desde": desde, "hasta": hasta, "obs": str(p.get("obs") or "")[:300],
                       "cargo": u.get("username", "") if u else ""})
        ids.add(str(p["id"]))
    return actuales + nuevas


def _upsert_empleado(db, e, ts):
    db.ejecutar(
        "INSERT INTO empleados (id, legajo, nombre, planta, sector, activo, datos, actualizado) VALUES (?,?,?,?,?,?,?,?) "
        "ON CONFLICT (id) DO UPDATE SET legajo=excluded.legajo, nombre=excluded.nombre, planta=excluded.planta, "
        "sector=excluded.sector, activo=excluded.activo, datos=excluded.datos, actualizado=excluded.actualizado",
        (e["id"], str(e.get("legajo", "")), e.get("nombre", ""), e.get("planta", ""), e.get("sector", ""),
         1 if _es_activo(e) else 0, json.dumps(e, ensure_ascii=False, sort_keys=True), ts))


def _eval_hist_sin_admin(actual, poner, u, nuevas):
    """Historial de evaluaciones para quien no es administrador: conserva lo guardado y suma solo lo nuevo."""
    res = {}
    for emp_id, lista in poner.items():
        previas = actual.get(emp_id) if isinstance(actual.get(emp_id), list) else []
        ids = {str(x.get("id")) for x in previas if isinstance(x, dict)}
        agregadas = []
        for ev in lista if isinstance(lista, list) else []:
            if not isinstance(ev, dict) or not ev.get("id") or str(ev["id"]) in ids:
                continue
            valores = ev.get("valores") if isinstance(ev.get("valores"), dict) else {}
            valores = {str(k): int(v) for k, v in valores.items() if isinstance(v, (int, float)) and -1 <= v <= 10}  # -1 = N/A (no aplica)
            agregadas.append({"id": str(ev["id"])[:40], "fecha": str(ev.get("fecha") or "")[:10],
                              "por": (u.get("username", "") if u and ev.get("fecha") else ""), "valores": valores})
            ids.add(str(ev["id"]))
        if agregadas:
            res[emp_id] = previas + agregadas
            nuevas[emp_id] = agregadas[-1]["valores"]
    return res


def aplicar_cambios(db, c, u=None):
    """Aplica solo lo que cambió un usuario, registro por registro y campo por campo.

    Así varias personas pueden trabajar a la vez: si dos editan empleados distintos, o campos
    distintos del mismo empleado, se guardan los dos cambios. Si tocan el mismo campo, queda el último.
    """
    if not isinstance(c, dict):
        raise ValueError("Formato de cambios inválido.")
    emp = c.get("empleados") or {}
    guardar = emp.get("guardar") or []
    borrar = emp.get("borrar") or []
    colecciones = c.get("colecciones") or {}
    compartidas = c.get("compartidas") or {}
    if not (isinstance(guardar, list) and isinstance(borrar, list) and isinstance(colecciones, dict) and isinstance(compartidas, dict)):
        raise ValueError("Formato de cambios inválido.")
    ts = ahora_iso()
    filas = {r["id"]: r for r in db.filas("SELECT id, datos, planta FROM empleados")}
    ver = filtro_plantas(u)
    permitidos = {i for i, r in filas.items() if ver(r["planta"])} if ver else None
    res = {"guardados": 0, "borrados": 0, "omitidos": 0, "nombres": []}

    for item in guardar:
        e = item.get("datos") if isinstance(item, dict) else None
        if not isinstance(e, dict) or not e.get("id"):
            raise ValueError("Hay un empleado sin id.")
        emp_id = str(e["id"])
        campos = item.get("campos")
        if emp_id in filas:
            if ver and emp_id not in permitidos:
                raise ValueError("No tenés permiso para modificar empleados de otra planta.")
            if isinstance(campos, list):
                nuevo = json.loads(filas[emp_id]["datos"])
                for k in campos:
                    if not isinstance(k, str):
                        continue
                    if k in e:
                        nuevo[k] = e[k]
                    else:
                        nuevo.pop(k, None)
            else:
                nuevo = e
        elif item.get("nuevo"):
            nuevo = e
        else:
            res["omitidos"] += 1  # otra persona lo eliminó mientras se editaba
            continue
        nuevo["id"] = emp_id
        if ver and not ver(nuevo.get("planta")):
            raise ValueError(f"No tenés permiso para cargar empleados en la planta {nuevo.get('planta') or '(sin planta)'}.")
        _upsert_empleado(db, nuevo, ts)
        filas[emp_id] = {"id": emp_id, "datos": json.dumps(nuevo), "planta": nuevo.get("planta", "")}
        if ver:
            permitidos.add(emp_id)
        res["guardados"] += 1
        res["nombres"].append(nuevo.get("nombre") or emp_id)

    for emp_id in borrar:
        emp_id = str(emp_id)
        if emp_id not in filas:
            continue
        if ver and emp_id not in permitidos:
            raise ValueError("No tenés permiso para eliminar empleados de otra planta.")
        db.ejecutar("DELETE FROM empleados WHERE id = ?", (emp_id,))
        res["borrados"] += 1
        res["nombres"].append("baja de " + (json.loads(filas.pop(emp_id)["datos"]).get("nombre") or emp_id))

    es_admin = bool(u) and u.get("rol") == "admin"
    nuevas_eval = {}  # empleado -> valores de la evaluación nueva que se agrega en este pedido
    orden = sorted(colecciones.items(), key=lambda kv: 0 if kv[0] == "evalHist" else 1)
    for clave, cambio in orden:
        if clave not in COLECCIONES_POR_EMPLEADO or not isinstance(cambio, dict):
            continue
        poner = cambio.get("poner") or {}
        quitar = cambio.get("quitar") or []
        if not isinstance(poner, dict) or not isinstance(quitar, list):
            raise ValueError("Formato de cambios inválido.")
        if ver:
            for k in list(poner) + [str(k) for k in quitar]:
                if k in filas and k not in permitidos:
                    raise ValueError("No tenés permiso para modificar datos de empleados de otra planta.")
            # claves que no son de un empleado suyo (ni de nadie): se ignoran
            poner = {k: v for k, v in poner.items() if k in permitidos}
            quitar = [str(k) for k in quitar if str(k) in permitidos or str(k) not in filas]
        fila = db.fila("SELECT datos FROM colecciones WHERE clave = ?", (clave,))
        valor = json.loads(fila["datos"]) if fila else {}
        if not isinstance(valor, dict):
            valor = {}
        if not es_admin and clave in ("evalHist", "evalData"):
            # Quien no es administrador no toca la evaluación de los gerentes
            gerentes = {i for i, r in filas.items() if _es_gerente(json.loads(r["datos"]))}
            poner = {k: v for k, v in poner.items() if k not in gerentes}
            quitar = [k for k in quitar if str(k) not in gerentes]
        if not es_admin and clave == "evalHist":
            # Quien no es administrador solo agrega evaluaciones nuevas: no abre ni cambia las guardadas
            poner, quitar = _eval_hist_sin_admin(valor, poner, u, nuevas_eval), []
        elif not es_admin and clave == "evalData":
            # Los valores vigentes solo cambian al guardar una evaluación nueva (deben coincidir con ella)
            poner = {k: v for k, v in poner.items() if k in nuevas_eval and isinstance(v, dict) and v == nuevas_eval[k]}
            quitar = []
        valor.update(poner)
        for k in quitar:
            valor.pop(k, None)
        db.ejecutar("INSERT INTO colecciones (clave, datos, actualizado) VALUES (?,?,?) "
                    "ON CONFLICT (clave) DO UPDATE SET datos=excluded.datos, actualizado=excluded.actualizado",
                    (clave, json.dumps(valor, ensure_ascii=False), ts))

    es_admin = bool(u) and u.get("rol") == "admin"
    for clave, valor in compartidas.items():
        if clave not in COLECCIONES_COMPARTIDAS:
            continue
        if clave == "tabParadas" and not es_admin:
            valor = _paradas_sin_admin(db, valor, u, ver)  # cualquiera agrega; solo el admin modifica o borra
        elif ver:
            continue  # las demás tablas compartidas solo las cambian usuarios sin restricción de planta
        db.ejecutar("INSERT INTO colecciones (clave, datos, actualizado) VALUES (?,?,?) "
                    "ON CONFLICT (clave) DO UPDATE SET datos=excluded.datos, actualizado=excluded.actualizado",
                    (clave, json.dumps(valor, ensure_ascii=False), ts))

    nueva = version_datos(db) + 1
    db.ejecutar("UPDATE meta SET valor = ? WHERE clave = 'version_datos'", (str(nueva),))
    return nueva, res


@app.get("/api/sesion")
def api_sesion():
    return jsonify(ok=True, usuario=usuario_actual(), version_app=APP_VERSION)


@app.post("/api/login")
def api_login():
    d = leer_json()
    user = str(d.get("username", "")).strip().lower()[:60]
    clave = str(d.get("password", ""))
    with Db() as db:
        if not db.fila("SELECT 1 AS x FROM usuarios"):
            raise ErrorAPI(503, "Todavía no hay usuarios. Configurá ADMIN_USERNAME y ADMIN_PASSWORD en Vercel y volvé a desplegar.")
        desde = (datetime.datetime.now(datetime.timezone.utc) - datetime.timedelta(minutes=15)).isoformat(timespec="seconds")
        fallidos = db.fila("SELECT COUNT(*) AS n FROM historial WHERE accion = 'login_fallido' AND usuario = ? AND fecha > ?",
                           (user, desde))["n"]
        if fallidos >= INTENTOS_LOGIN:
            raise ErrorAPI(429, "Demasiados intentos fallidos. Esperá 15 minutos y volvé a probar.")
        r = db.fila("SELECT * FROM usuarios WHERE username = ?", (user,))
        if not r or not r["activo"] or not verificar_password(clave, r["pass_hash"]):
            registrar(db, user, "login_fallido")
            ok = False
        else:
            token = secrets.token_urlsafe(32)
            db.ejecutar("INSERT INTO sesiones (token_hash, usuario_id, expira) VALUES (?,?,?)",
                        (_hash_token(token), r["id"], time.time() + DURACION_SESION))
            db.ejecutar("UPDATE usuarios SET ultimo_acceso = ? WHERE id = ?", (ahora_iso(), r["id"]))
            registrar(db, r["username"], "login")
            ok = True
    if not ok:
        time.sleep(0.6)
        raise ErrorAPI(401, "Usuario o contraseña incorrectos.")
    resp = jsonify(ok=True, usuario=_usuario_publico(r))
    seguro = request.headers.get("X-Forwarded-Proto", request.scheme) == "https"
    resp.set_cookie(COOKIE, token, httponly=True, samesite="Strict", secure=seguro, path="/")
    return resp


@app.post("/api/logout")
def api_logout():
    token = request.cookies.get(COOKIE)
    if token:
        with Db() as db:
            db.ejecutar("DELETE FROM sesiones WHERE token_hash = ?", (_hash_token(token),))
    resp = jsonify(ok=True)
    resp.delete_cookie(COOKIE, path="/")
    return resp


@app.get("/api/datos")
def api_leer():
    u = requiere_usuario()
    with Db() as db:
        return jsonify(ok=True, version=version_datos(db), datos=leer_datos(db, u), cumpleanios=cumpleanios(db))


def cumpleanios(db):
    """Cumpleaños del personal activo de todas las plantas: el aviso lo ven todos los usuarios."""
    lista = []
    for r in db.filas("SELECT datos FROM empleados"):
        e = json.loads(r["datos"])
        if _es_activo(e) and e.get("fechaNac"):
            lista.append({"nombre": e.get("nombre", ""), "planta": e.get("planta", ""), "fechaNac": e["fechaNac"], "activo": "1"})
    return lista


@app.post("/api/datos")
def api_guardar():
    u = requiere_usuario(escribe=True)
    cuerpo = leer_json()
    with Db() as db:
        actual = version_datos(db, bloquear=True)
        base = cuerpo.get("version")
        if base is not None and int(base) != actual:
            return jsonify(ok=False, conflicto=True, version=actual,
                           error="Otra persona o ventana guardó cambios. Recargá la página para ver la última versión."), 409
        hoy = datetime.date.today().isoformat()
        if not db.fila("SELECT 1 AS x FROM respaldos WHERE fecha >= ? AND motivo = 'diario'", (hoy,)):
            guardar_respaldo(db, "sistema", "diario")
        nueva, borrados = escribir_datos(db, cuerpo.get("datos") or {}, u)
        det = f"{len((cuerpo.get('datos') or {}).get('empleados', []))} empleados" + (f", {borrados} eliminados" if borrados else "")
        registrar(db, u["username"], "guardar", det)
    return jsonify(ok=True, version=nueva)


@app.post("/api/cambios")
def api_cambios():
    """Guarda solo lo que cambió este usuario, sin pisar lo que guardaron otros."""
    u = requiere_usuario(escribe=True)
    cuerpo = leer_json()
    with Db() as db:
        previa = version_datos(db, bloquear=True)
        hoy = datetime.date.today().isoformat()
        if not db.fila("SELECT 1 AS x FROM respaldos WHERE fecha >= ? AND motivo = 'diario'", (hoy,)):
            guardar_respaldo(db, "sistema", "diario")
        nueva, res = aplicar_cambios(db, cuerpo.get("cambios"), u)
        det = ", ".join(res["nombres"][:8]) + (f" y {len(res['nombres']) - 8} más" if len(res["nombres"]) > 8 else "")
        registrar(db, u["username"], "guardar", det or "tablas y datos asociados")
    return jsonify(ok=True, version=nueva, previa=previa, omitidos=res["omitidos"])


@app.get("/api/version")
def api_version():
    requiere_usuario()
    with Db() as db:
        return jsonify(ok=True, version=version_datos(db))


@app.post("/api/importar")
def api_importar():
    u = requiere_usuario(admin=True)
    datos = leer_json()
    if not isinstance(datos.get("empleados"), list):
        raise ValueError("El archivo no tiene una lista de empleados.")
    with Db() as db:
        version_datos(db, bloquear=True)
        guardar_respaldo(db, u["username"], "antes de restaurar")
        nueva, _ = escribir_datos(db, datos)
        registrar(db, u["username"], "importar", f"{len(datos['empleados'])} empleados")
    return jsonify(ok=True, version=nueva)


# ── Importar usuario de sistema y correo laboral desde un Excel ──
_PALABRAS_SUELTAS = {"de", "del", "la", "las", "los", "y"}


def _tokens_nombre(nombre):
    return {t for t in re.split(r"[^a-z0-9]+", _norm(nombre)) if t and t not in _PALABRAS_SUELTAS}


def _buscar_empleado(nombre, empleados):
    """Empareja por palabras del nombre, sin importar el orden, los acentos ni las mayúsculas.
    Coincide si todas las palabras del nombre más corto están en el otro."""
    t = _tokens_nombre(nombre)
    if not t:
        return None, []
    candidatos = []
    for e in empleados:
        te = _tokens_nombre(e.get("nombre", ""))
        if te and (te <= t or t <= te) and len(te & t) >= 2:
            candidatos.append((len(te & t), e))
    if not candidatos:
        return None, []
    candidatos.sort(key=lambda x: -x[0])
    mejores = [e for n, e in candidatos if n == candidatos[0][0]]
    return (mejores[0] if len(mejores) == 1 else None), mejores


@app.post("/api/importar/usuarios-red")
def api_importar_usuarios_red():
    """Lee un Excel (nombre, usuario de red, correo) y completa usuarioRed y emailLaboral en las fichas.
    Con aplicar=false solo devuelve la vista previa."""
    u = requiere_usuario(admin=True)
    cuerpo = leer_json()
    if not XLSX:
        raise ErrorAPI(500, "Falta openpyxl en requirements.txt.")
    try:
        contenido = base64.b64decode(str(cuerpo.get("archivo") or "").split(",")[-1])
        libro = openpyxl.load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
    except Exception:
        raise ValueError("No se pudo leer el archivo. Tiene que ser un Excel (.xlsx).")
    hoja = libro.worksheets[0]
    filas = [r for r in hoja.iter_rows(values_only=True) if r and any(c not in (None, "") for c in r)]
    if not filas:
        raise ValueError("El Excel está vacío.")
    # Columnas: se detectan por el encabezado; si no, nombre / usuario / correo en ese orden
    enc = [_norm(c) for c in filas[0]]
    def col(*claves, defecto):
        for i, c in enumerate(enc):
            if any(k in c for k in claves):
                return i
        return defecto
    c_nom = col("nombre", defecto=0)
    c_mail = col("correo", "mail", defecto=2)
    c_usr = next((i for i, c in enumerate(enc) if i not in (c_nom, c_mail) and any(k in c for k in ("usuario", "red", "user", "legajo"))),
                 next((i for i in range(len(enc)) if i not in (c_nom, c_mail)), 1))
    datos_filas = filas[1:] if any(k in " ".join(enc) for k in ("nombre", "usuario", "correo", "mail")) else filas
    with Db() as db:
        empleados = leer_datos(db, u)["empleados"]
        resultado, cambios, usados = [], [], set()
        for r in datos_filas:
            nombre = str(r[c_nom] or "").strip() if len(r) > c_nom else ""
            usuario = str(r[c_usr] or "").strip() if len(r) > c_usr else ""
            correo = str(r[c_mail] or "").strip().lower() if len(r) > c_mail else ""
            if not nombre:
                continue
            e, opciones = _buscar_empleado(nombre, empleados)
            fila = {"nombre": nombre, "usuario": usuario, "correo": correo}
            if e and e["id"] in usados:
                fila.update(estado="repetido", empleado=e.get("nombre"))
            elif e:
                usados.add(e["id"])
                antes = (e.get("usuarioRed") or "", e.get("emailLaboral") or "")
                fila.update(estado="igual" if antes == (usuario, correo) else "ok", empleado=e.get("nombre"),
                            legajo=e.get("legajo"), planta=e.get("planta"))
                if antes != (usuario, correo):
                    nuevo = dict(e, usuarioRed=usuario, emailLaboral=correo)
                    cambios.append({"datos": nuevo, "campos": ["usuarioRed", "emailLaboral"]})
            elif opciones:
                fila.update(estado="dudoso", opciones=[o.get("nombre") for o in opciones[:4]])
            else:
                fila["estado"] = "sin_coincidencia"
            resultado.append(fila)
        version = None
        if cuerpo.get("aplicar") and cambios:
            version_datos(db, bloquear=True)
            version, _ = aplicar_cambios(db, {"empleados": {"guardar": cambios, "borrar": []}}, u)
            registrar(db, u["username"], "importar", f"usuarios de sistema y correos: {len(cambios)} empleados")
    return jsonify(ok=True, filas=resultado, cambios=len(cambios), aplicado=bool(cuerpo.get("aplicar") and cambios), version=version)


@app.post("/api/leer-excel-coberturas")
def api_leer_excel_coberturas():
    """Lee un Excel de coberturas médicas (entidad, código, RNAS) y devuelve las filas.
    No guarda nada: la página muestra la vista previa y guarda en el Maestro de Datos."""
    requiere_usuario(admin=True)
    cuerpo = leer_json()
    if not XLSX:
        raise ErrorAPI(500, "Falta openpyxl en requirements.txt.")
    try:
        contenido = base64.b64decode(str(cuerpo.get("archivo") or "").split(",")[-1])
        hoja = openpyxl.load_workbook(io.BytesIO(contenido), read_only=True, data_only=True).worksheets[0]
    except Exception:
        raise ValueError("No se pudo leer el archivo. Tiene que ser un Excel (.xlsx).")
    filas = [r for r in hoja.iter_rows(values_only=True) if r and any(c not in (None, "") for c in r)]
    if not filas:
        raise ValueError("El Excel está vacío.")
    enc = [_norm(c) for c in filas[0]]
    con_encabezado = any(k in " ".join(enc) for k in ("entidad", "prestadora", "nombre", "codigo", "rnas"))
    def buscar(cond, defecto):
        return next((i for i, c in enumerate(enc) if cond(c)), defecto)
    c_nom = buscar(lambda c: any(k in c for k in ("entidad", "prestadora", "nombre", "cobertura")), 0)
    c_rnas = buscar(lambda c: "rnas" in c or "registro" in c, 2)
    c_cod = buscar(lambda c: ("codigo" in c or "afip" in c or "arca" in c) and "rnas" not in c, 1)
    def texto(r, i):
        v = r[i] if len(r) > i else None
        if v is None:
            return ""
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        v = str(v).strip()
        return "" if v in ("—", "-", "–") else v
    salida = []
    for r in (filas[1:] if con_encabezado else filas):
        nombre = texto(r, c_nom)
        if not nombre:
            continue
        rnas = texto(r, c_rnas)
        if rnas.upper().startswith("RNAS"):
            rnas = rnas[4:].strip()
        salida.append({"nombre": nombre, "codigo": texto(r, c_cod), "rnas": rnas})
    return jsonify(ok=True, filas=salida)


# =============================================================================
# USUARIOS
# =============================================================================

def _listar(db):
    return [_usuario_publico(r) for r in db.filas("SELECT * FROM usuarios ORDER BY nombre")]


@app.get("/api/usuarios")
def api_usuarios():
    requiere_usuario(admin=True)
    with Db() as db:
        return jsonify(ok=True, usuarios=_listar(db))


@app.post("/api/usuarios")
def api_guardar_usuario():
    actor = requiere_usuario(admin=True)
    d = leer_json()
    user = str(d.get("username") or "").strip().lower()
    nombre = str(d.get("nombre") or "").strip()
    clave = str(d.get("password") or "")
    rol = d.get("rol") if d.get("rol") in ROLES else "operador"
    activo = 0 if str(d.get("activo", "1")) == "0" else 1
    uid = d.get("id")
    plantas = d.get("plantas") or []
    if not isinstance(plantas, list) or not all(isinstance(p, str) and 0 < len(p.strip()) <= 60 for p in plantas):
        raise ValueError("Las plantas del usuario no son válidas.")
    plantas = [] if rol == "admin" else sorted({p.strip() for p in plantas}, key=_norm)
    if not user or not nombre:
        raise ValueError("Usuario y nombre son obligatorios.")
    if not all(c.isalnum() or c in "._-" for c in user):
        raise ValueError("El usuario solo puede tener letras, números, punto, guion y guion bajo.")
    if clave and len(clave) < 8:
        raise ValueError("La contraseña debe tener al menos 8 caracteres.")
    with Db() as db:
        otro = db.fila("SELECT id FROM usuarios WHERE username = ?", (user,))
        if otro and otro["id"] != uid:
            raise ValueError("Ya existe un usuario con ese nombre.")
        if uid:
            if not db.fila("SELECT 1 AS x FROM usuarios WHERE id = ?", (uid,)):
                raise ValueError("Usuario inexistente.")
            if uid == actor["id"] and (rol != "admin" or not activo):
                raise ValueError("No podés quitarte el rol de administrador ni desactivarte.")
            db.ejecutar("UPDATE usuarios SET username=?, nombre=?, rol=?, activo=?, plantas=? WHERE id=?",
                        (user, nombre, rol, activo, json.dumps(plantas, ensure_ascii=False), uid))
            if clave:
                db.ejecutar("UPDATE usuarios SET pass_hash=? WHERE id=?", (hash_password(clave), uid))
                if uid != actor["id"]:
                    db.ejecutar("DELETE FROM sesiones WHERE usuario_id=?", (uid,))
            if not activo:
                db.ejecutar("DELETE FROM sesiones WHERE usuario_id=?", (uid,))
            registrar(db, actor["username"], "editar_usuario", user + (" — plantas: " + ", ".join(plantas) if plantas else ""))
        else:
            if not clave:
                raise ValueError("La contraseña es obligatoria para un usuario nuevo.")
            uid = "u" + secrets.token_hex(6)
            db.ejecutar("INSERT INTO usuarios (id, username, nombre, rol, activo, pass_hash, creado, plantas) VALUES (?,?,?,?,?,?,?,?)",
                        (uid, user, nombre, rol, activo, hash_password(clave), ahora_iso(), json.dumps(plantas, ensure_ascii=False)))
            registrar(db, actor["username"], "crear_usuario", user)
        return jsonify(ok=True, id=uid, usuarios=_listar(db))


@app.delete("/api/usuarios/<uid>")
def api_eliminar_usuario(uid):
    actor = requiere_usuario(admin=True)
    if uid == actor["id"]:
        raise ValueError("No podés eliminar tu propio usuario.")
    with Db() as db:
        r = db.fila("SELECT username FROM usuarios WHERE id = ?", (uid,))
        if not r:
            raise ValueError("Usuario inexistente.")
        db.ejecutar("DELETE FROM sesiones WHERE usuario_id = ?", (uid,))
        db.ejecutar("DELETE FROM usuarios WHERE id = ?", (uid,))
        registrar(db, actor["username"], "eliminar_usuario", r["username"])
        return jsonify(ok=True, usuarios=_listar(db))


@app.post("/api/password")
def api_password():
    u = requiere_usuario()
    d = leer_json()
    nueva = str(d.get("nueva") or "")
    if len(nueva) < 8:
        raise ValueError("La contraseña nueva debe tener al menos 8 caracteres.")
    with Db() as db:
        r = db.fila("SELECT pass_hash FROM usuarios WHERE id = ?", (u["id"],))
        if not r or not verificar_password(str(d.get("actual") or ""), r["pass_hash"]):
            raise ValueError("La contraseña actual no es correcta.")
        db.ejecutar("UPDATE usuarios SET pass_hash = ? WHERE id = ?", (hash_password(nueva), u["id"]))
        registrar(db, u["username"], "cambiar_password")
    return jsonify(ok=True)


@app.get("/api/historial")
def api_historial():
    requiere_usuario(admin=True)
    with Db() as db:
        return jsonify(ok=True, historial=db.filas(
            "SELECT fecha, usuario, accion, detalle FROM historial ORDER BY id DESC LIMIT 300"))


@app.get("/api/respaldos")
def api_respaldos():
    requiere_usuario(admin=True)
    with Db() as db:
        return jsonify(ok=True, respaldos=db.filas(
            "SELECT id, fecha, usuario, motivo, empleados FROM respaldos ORDER BY id DESC"))


# =============================================================================
# DESCARGAS (Excel, CSV, backup)
# =============================================================================

CAMPOS = [
    ("legajo", "Legajo", 12), ("nombre", "Apellido y nombre", 34), ("dni", "DNI", 13), ("cuit", "CUIT", 16),
    ("empresa", "Empresa", 12), ("planta", "Planta", 12), ("sector", "Sector", 12), ("subsector", "Sub sector", 16), ("puesto", "Puesto", 22),
    ("categoria", "Categoría", 13), ("fechaNac", "Fecha nac.", 12), ("inicio", "Ingreso", 12), ("fin", "Egreso", 12),
    ("_antiguedad", "Antigüedad", 12), ("_estado", "Estado", 10), ("celular", "Celular personal", 16),
    ("celularLab", "Celular laboral", 16), ("cobertura", "Cobertura médica", 22), ("plan", "Plan", 14), ("idioma", "Idioma", 16),
    ("direccion", "Dirección", 40), ("banco", "Banco", 14), ("cbu", "CBU", 24), ("alias", "Alias CBU", 18),
    ("consultora", "Consultora", 16), ("consultoraInicio", "Inicio consultora", 14), ("consultoraFin", "Fin consultora", 14),
    ("motivoBaja", "Motivo de baja", 22), ("usuarioRed", "Usuario de sistema", 14), ("emailLaboral", "Correo laboral", 32), ("telFamiliar", "Tel. contacto familiar", 18), ("nombreFamiliar", "Nombre contacto familiar", 24),
    ("relacionFamiliar", "Relación contacto", 16), ("estadoCivil", "Estado civil", 18), ("hijos", "Hijos", 8),
]
FECHAS = {"fechaNac", "inicio", "fin", "consultoraInicio", "consultoraFin"}


def _fecha_ar(v):
    return f"{v[8:10]}/{v[5:7]}/{v[0:4]}" if isinstance(v, str) and len(v) == 10 and v[4] == "-" else (v or "")


def _antiguedad(e):
    try:
        ini = datetime.date.fromisoformat(e.get("inicio", ""))
    except ValueError:
        return ""
    fin = datetime.date.today()
    if not _es_activo(e) and e.get("fin"):
        try:
            fin = datetime.date.fromisoformat(e["fin"])
        except ValueError:
            pass
    m = (fin.year - ini.year) * 12 + fin.month - ini.month - (1 if fin.day < ini.day else 0)
    if m < 0:
        return ""
    a, m = divmod(m, 12)
    return f"{a}a {m}m" if a else f"{m}m"


def _fila(e):
    out = []
    for k, _, _ in CAMPOS:
        if k == "_antiguedad":
            out.append(_antiguedad(e))
        elif k == "_estado":
            out.append("Activo" if _es_activo(e) else "Baja")
        elif k in FECHAS:
            out.append(_fecha_ar(e.get(k, "")))
        else:
            v = e.get(k, "") or ""
            if isinstance(v, list):
                v = ", ".join(str(x) for x in v)
            # Evita que Excel interprete un valor como fórmula
            out.append("'" + v if isinstance(v, str) and v[:1] in ("=", "+", "-", "@") else v)
    return out


def _empleados(u=None):
    with Db() as db:
        return leer_datos(db, u)["empleados"]


def _nombre(ext):
    return f"LOGITEx_Personal_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.{ext}"


@app.get("/api/exportar/csv")
def api_csv():
    u = requiere_usuario()
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=";")
    w.writerow([c for _, c, _ in CAMPOS])
    for e in _empleados(u):
        w.writerow(_fila(e))
    return Response("﻿" + buf.getvalue(), mimetype="text/csv; charset=utf-8",
                    headers={"Content-Disposition": f'attachment; filename="{_nombre("csv")}"'})


@app.get("/api/exportar/excel")
def api_excel():
    u = requiere_usuario()
    if not XLSX:
        raise ErrorAPI(500, "Falta openpyxl en requirements.txt.")
    empleados = _empleados(u)
    libro = openpyxl.Workbook()
    h = libro.active
    h.title = "Personal"
    linea = Side(style="thin", color="E2E8F0")
    borde = Border(left=linea, right=linea, top=linea, bottom=linea)
    for col, (_, enc, ancho) in enumerate(CAMPOS, 1):
        c = h.cell(row=1, column=col, value=enc)
        c.font, c.fill, c.border = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="6366F1"), borde
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        h.column_dimensions[get_column_letter(col)].width = ancho
    h.row_dimensions[1].height = 30
    h.freeze_panes = "C2"
    par, baja = PatternFill("solid", fgColor="F8FAFC"), PatternFill("solid", fgColor="FEE2E2")
    for n, e in enumerate(empleados, 2):
        relleno = baja if not _es_activo(e) else (par if n % 2 == 0 else None)
        for col, v in enumerate(_fila(e), 1):
            c = h.cell(row=n, column=col, value=v)
            c.border = borde
            if relleno:
                c.fill = relleno
    h.auto_filter.ref = f"A1:{get_column_letter(len(CAMPOS))}{max(1, len(empleados) + 1)}"
    r = libro.create_sheet("Resumen")
    r.column_dimensions["A"].width, r.column_dimensions["B"].width = 26, 14
    r["A1"] = "Resumen de personal — LOGITEx RRHH"
    r["A1"].font = Font(bold=True, size=14, color="4338CA")
    activos = [e for e in empleados if _es_activo(e)]
    fila = 3
    for et, v in (("Total en nómina", len(empleados)), ("Activos", len(activos)), ("Bajas", len(empleados) - len(activos)),
                  ("Exportado", datetime.datetime.now().strftime("%d/%m/%Y %H:%M"))):
        r.cell(row=fila, column=1, value=et).font = Font(bold=True)
        r.cell(row=fila, column=2, value=v)
        fila += 1
    for titulo, clave in (("Activos por planta", "planta"), ("Activos por sector", "sector")):
        fila += 1
        r.cell(row=fila, column=1, value=titulo).font = Font(bold=True, color="6366F1")
        fila += 1
        conteo = {}
        for e in activos:
            conteo[e.get(clave) or "(sin dato)"] = conteo.get(e.get(clave) or "(sin dato)", 0) + 1
        for k in sorted(conteo):
            r.cell(row=fila, column=1, value=k)
            r.cell(row=fila, column=2, value=conteo[k])
            fila += 1
    # Hoja de extraordinarias (ausencias, licencias y suspensiones)
    with Db() as db:
        todo = leer_datos(db, u)
    aus = todo.get("ausencias") or {}
    nombres_tipo = _nombres_tipos(todo)
    por_id = {e["id"]: e for e in empleados}
    x = libro.create_sheet("Extraordinarias")
    encab = (("Legajo", 12), ("Empleado", 28), ("Planta", 14), ("Sector", 14), ("Tipo", 26),
             ("Desde", 12), ("Hasta", 12), ("Días", 8), ("Observaciones", 40))
    for col, (enc, ancho) in enumerate(encab, 1):
        c = x.cell(row=1, column=col, value=enc)
        c.font, c.fill, c.border = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="6366F1"), borde
        x.column_dimensions[get_column_letter(col)].width = ancho
    filas = []
    for emp_id, regs in (aus.items() if isinstance(aus, dict) else []):
        e = por_id.get(emp_id)
        if not e or not isinstance(regs, list):
            continue
        for r_ in regs:
            try:
                d1 = datetime.date.fromisoformat(r_.get("desde", ""))
                d2 = datetime.date.fromisoformat(r_.get("hasta", ""))
            except ValueError:
                continue
            filas.append((d1, [str(e.get("legajo", "")), e.get("nombre", ""), e.get("planta", ""), e.get("sector", ""),
                               nombres_tipo.get(r_.get("tipo"), r_.get("tipo", "")), d1, d2, (d2 - d1).days + 1, r_.get("obs", "")]))
    for n, (_, fila_x) in enumerate(sorted(filas, key=lambda t: t[0]), 2):
        for col, v in enumerate(fila_x, 1):
            c = x.cell(row=n, column=col, value=v)
            c.border = borde
            if col in (6, 7):
                c.number_format = "DD/MM/YYYY"
    x.freeze_panes = "C2"
    x.auto_filter.ref = f"A1:I{max(1, len(filas) + 1)}"
    buf = io.BytesIO()
    libro.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=_nombre("xlsx"),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _nombres_tipos(datos):
    """Tipos de extraordinarias del Maestro de Datos (id -> nombre), en su orden."""
    lista = datos.get("tabTiposExtra")
    if isinstance(lista, list) and lista:
        return {str(t.get("id")): str(t.get("valor", "")) for t in lista if isinstance(t, dict)}
    return dict(TIPOS_EXTRA)


@app.get("/api/exportar/extraordinarias")
def api_resumen_extra():
    """Excel con la cantidad de registros y los días de cada tipo de extraordinaria por colaborador en un año."""
    u = requiere_usuario()
    if not XLSX:
        raise ErrorAPI(500, "Falta openpyxl en requirements.txt.")
    try:
        if request.args.get("desde") and request.args.get("hasta"):
            ini = datetime.date.fromisoformat(request.args["desde"])
            fin = datetime.date.fromisoformat(request.args["hasta"])
        else:
            anio = int(request.args.get("anio") or datetime.date.today().year)
            ini, fin = datetime.date(anio, 1, 1), datetime.date(anio, 12, 31)
    except ValueError:
        raise ErrorAPI(400, "Rango de fechas inválido.")
    if fin < ini:
        ini, fin = fin, ini
    if (fin - ini).days > 3 * 366:
        raise ErrorAPI(400, "El rango no puede superar los 36 meses.")
    un_anio = ini.month == 1 and ini.day == 1 and fin.month == 12 and fin.day == 31 and ini.year == fin.year
    periodo = str(ini.year) if un_anio else f"{ini.strftime('%m/%Y')} a {fin.strftime('%m/%Y')}"
    sufijo = str(ini.year) if un_anio else f"{ini.strftime('%Y-%m')}_{fin.strftime('%Y-%m')}"
    with Db() as db:
        datos = leer_datos(db, u)
    tipos = _nombres_tipos(datos)
    aus = datos.get("ausencias") or {}
    por_id = {e["id"]: e for e in datos["empleados"]}
    filas = {}     # id empleado -> {tipo: [registros, días]}
    detalle = []
    for emp_id, regs in (aus.items() if isinstance(aus, dict) else []):
        e = por_id.get(emp_id)
        if not e or not isinstance(regs, list):
            continue
        for r_ in regs:
            try:
                d1 = datetime.date.fromisoformat(r_.get("desde", ""))
                d2 = datetime.date.fromisoformat(r_.get("hasta", ""))
            except ValueError:
                continue
            a, b = max(d1, ini), min(d2, fin)
            if a > b:
                continue
            dias = (b - a).days + 1
            t = r_.get("tipo", "")
            acum = filas.setdefault(emp_id, {}).setdefault(t, [0, 0])
            acum[0] += 1
            acum[1] += dias
            detalle.append((d1, [str(e.get("legajo", "")), e.get("nombre", ""), e.get("planta", ""), tipos.get(t, t),
                                 d1, d2, dias, r_.get("obs", "")]))
    # Tipos en orden del Maestro, más los que ya no existen pero tienen registros
    orden = list(tipos)
    for v in filas.values():
        for t in v:
            if t not in orden:
                orden.append(t)
    libro = openpyxl.Workbook()
    linea = Side(style="thin", color="E5E7EB")
    borde = Border(left=linea, right=linea, top=linea, bottom=linea)
    enc_fill, sub_fill = PatternFill("solid", fgColor="4F46E5"), PatternFill("solid", fgColor="EEF2FF")
    blanco, negrita = Font(bold=True, color="FFFFFF"), Font(bold=True)
    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    h = libro.active
    h.title = "Resumen"
    h["A1"] = f"Extraordinarias por colaborador — {periodo}"
    h["A1"].font = Font(bold=True, size=14, color="4F46E5")
    h["A2"] = "Cant. = cantidad de registros · Días = días corridos dentro del período"
    h["A2"].font = Font(italic=True, color="6B7280")
    fijas = (("Legajo", 12), ("Colaborador", 30), ("Planta", 14), ("Sector", 14), ("Estado", 10))
    col = 1
    for enc, ancho in fijas:
        h.merge_cells(start_row=4, start_column=col, end_row=5, end_column=col)
        c = h.cell(row=4, column=col, value=enc)
        c.font, c.fill, c.alignment = blanco, enc_fill, centro
        h.column_dimensions[get_column_letter(col)].width = ancho
        col += 1
    for t in orden + ["__total"]:
        nombre = "Total" if t == "__total" else (tipos.get(t) or f"{t} (tipo eliminado)")
        h.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col + 1)
        c = h.cell(row=4, column=col, value=nombre)
        c.font, c.fill, c.alignment = blanco, enc_fill, centro
        for k, sub in enumerate(("Cant.", "Días")):
            s_ = h.cell(row=5, column=col + k, value=sub)
            s_.font, s_.fill, s_.alignment = negrita, sub_fill, centro
            h.column_dimensions[get_column_letter(col + k)].width = 9
        col += 2
    h.row_dimensions[4].height = 32
    ultima_col = col - 1
    for cc in range(1, ultima_col + 1):
        for rr in (4, 5):
            h.cell(row=rr, column=cc).border = borde
    emps = sorted((por_id[i] for i in filas), key=lambda e: e.get("nombre", ""))
    fila = 6
    totales = {t: [0, 0] for t in orden}
    for e in emps:
        v = filas[e["id"]]
        valores = [str(e.get("legajo", "")), e.get("nombre", ""), e.get("planta", ""), e.get("sector", ""),
                   "Activo" if _es_activo(e) else "Baja"]
        tr, td = 0, 0
        for t in orden:
            cnt, dias = v.get(t, [0, 0])
            valores += [cnt or None, dias or None]
            tr += cnt
            td += dias
            totales[t][0] += cnt
            totales[t][1] += dias
        valores += [tr, td]
        for cc, val in enumerate(valores, 1):
            c = h.cell(row=fila, column=cc, value=val)
            c.border = borde
            if cc > 5:
                c.alignment = Alignment(horizontal="center")
            if cc >= ultima_col - 1:
                c.font = negrita
        fila += 1
    # Fila de totales
    h.cell(row=fila, column=2, value="TOTAL").font = negrita
    cc = 6
    for t in orden:
        for val in totales[t]:
            c = h.cell(row=fila, column=cc, value=val)
            c.font, c.fill, c.border, c.alignment = negrita, sub_fill, borde, Alignment(horizontal="center")
            cc += 1
    for val in (sum(x[0] for x in totales.values()), sum(x[1] for x in totales.values())):
        c = h.cell(row=fila, column=cc, value=val)
        c.font, c.fill, c.border, c.alignment = negrita, sub_fill, borde, Alignment(horizontal="center")
        cc += 1
    if not emps:
        h.cell(row=6, column=2, value="Sin registros en el período.")
    h.freeze_panes = "C6"
    d = libro.create_sheet("Detalle")
    enc_d = (("Legajo", 12), ("Colaborador", 30), ("Planta", 14), ("Tipo", 26), ("Desde", 12), ("Hasta", 12),
             ("Días en el período", 10), ("Observaciones", 40))
    for cc, (enc, ancho) in enumerate(enc_d, 1):
        c = d.cell(row=1, column=cc, value=enc)
        c.font, c.fill, c.border, c.alignment = blanco, enc_fill, borde, centro
        d.column_dimensions[get_column_letter(cc)].width = ancho
    for n, (_, vals) in enumerate(sorted(detalle, key=lambda x: x[0]), 2):
        for cc, val in enumerate(vals, 1):
            c = d.cell(row=n, column=cc, value=val)
            c.border = borde
            if cc in (5, 6):
                c.number_format = "DD/MM/YYYY"
    d.freeze_panes = "C2"
    d.auto_filter.ref = f"A1:H{max(1, len(detalle) + 1)}"
    buf = io.BytesIO()
    libro.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"Extraordinarias_por_colaborador_{sufijo}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/api/backup")
def api_backup():
    u = requiere_usuario()
    with Db() as db:
        datos = {"_version": APP_VERSION, "_exportadoEn": ahora_iso(), "_exportadoPor": u["username"], **leer_datos(db, u)}
        registrar(db, u["username"], "descargar_backup")
    nombre = f"LOGITEx_backup_{datetime.datetime.now().strftime('%Y%m%d_%H%M')}.json"
    return Response(json.dumps(datos, ensure_ascii=False, indent=1), mimetype="application/json",
                    headers={"Content-Disposition": f'attachment; filename="{nombre}"'})


@app.get("/api/respaldos/<int:rid>")
def api_respaldo(rid):
    requiere_usuario(admin=True)
    with Db() as db:
        r = db.fila("SELECT fecha, datos FROM respaldos WHERE id = ?", (rid,))
    if not r:
        raise ErrorAPI(404, "Respaldo inexistente.")
    nombre = f"LOGITEx_respaldo_{r['fecha'][:10]}_{rid}.json"
    return Response(r["datos"], mimetype="application/json",
                    headers={"Content-Disposition": f'attachment; filename="{nombre}"'})


# ── La interfaz ──
@app.get("/")
@app.get("/index.html")
def raiz():
    resp = send_file(os.path.join(DIR_RAIZ, "index.html"), mimetype="text/html")
    resp.headers["Strict-Transport-Security"] = "max-age=63072000"
    return resp


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", 5000)), debug=False)
