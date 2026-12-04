from fastapi import FastAPI, Query, BackgroundTasks, Response, Request
from fastapi.responses import FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel, Field
import jwt as pyjwt
from werkzeug.security import generate_password_hash, check_password_hash
import requests
import json
import logging
import os
import re
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from io import BytesIO
import math
import concurrent.futures
import gzip
import asyncio
import time
import tempfile
import openai
import gc
import threading
import uuid
import resource
import collections
import signal
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import minmax_engine

# Load environment variables from .env file if it exists
try:
    from dotenv import load_dotenv
    # Look for .env in parent directory (project root)
    env_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '.env')
    if os.path.exists(env_path):
        load_dotenv(env_path)
        logger_temp = logging.getLogger(__name__)
        logger_temp.info(f"Loaded environment variables from {env_path}")
except ImportError:
    # python-dotenv not installed, skip
    pass

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# El servidor corre con reloj de sistema en UTC (independiente de la zona horaria
# configurada a nivel de SO). Todos los timestamps que se muestran al usuario
# (última/próxima sincro, fechas de reportes) deben calcularse en hora de Bolivia,
# no en la hora del sistema. Se devuelve naive (sin tzinfo) para mantener el mismo
# formato ISO que ya interpreta el frontend como "hora local".
LOCAL_TZ = ZoneInfo("America/La_Paz")


def now_local() -> datetime:
    return datetime.now(LOCAL_TZ).replace(tzinfo=None)


app = FastAPI()

_cors_env = os.environ.get(
    "CORS_ORIGINS",
    "http://localhost:5173,http://localhost:5176,http://127.0.0.1:5173,http://127.0.0.1:5176",
)
CORS_ORIGINS = [o.strip() for o in _cors_env.split(",") if o.strip()]

app.add_middleware(
    CORSMiddleware,
    allow_origins=CORS_ORIGINS,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# Simple Auth Security (For production use environment variables and a real DB)
SECRET_TOKEN = os.environ.get("SECRET_TOKEN", "change-this-secret-token")
JWT_ALGORITHM = "HS256"
JWT_EXPIRE_HOURS = int(os.environ.get("JWT_EXPIRE_HOURS", "24"))


def create_token(username: str) -> str:
    payload = {
        "sub": username,
        "exp": datetime.utcnow() + timedelta(hours=JWT_EXPIRE_HOURS),
        "iat": datetime.utcnow(),
    }
    return pyjwt.encode(payload, SECRET_TOKEN, algorithm=JWT_ALGORITHM)


def decode_token(token: str) -> str | None:
    if not token:
        return None
    try:
        payload = pyjwt.decode(token, SECRET_TOKEN, algorithms=[JWT_ALGORITHM])
        return payload.get("sub")
    except pyjwt.ExpiredSignatureError:
        return None
    except pyjwt.InvalidTokenError:
        pass
    # Backward compat: legacy username_SECRET_TOKEN sessions
    if "_" in token:
        username = token.split("_")[0]
        if token == f"{username}_{SECRET_TOKEN}":
            return username
    return None


def verify_password(stored: str, provided: str) -> bool:
    if stored.startswith(("pbkdf2:", "scrypt:")):
        return check_password_hash(stored, provided)
    return stored == provided


class LoginRequest(BaseModel):
    username: str = Field(..., min_length=1, max_length=64)
    password: str = Field(..., min_length=1, max_length=128)
DEFAULT_WAREHOUSE_ACCESS = "ALL"
RESTRICTED_ANDYS_ONLY_USERS = {"Dayana", "DiegoH", "DiegoU", "Pablo", "Edwin"}
# Acceso ultra-restringido: solo estas 5 salas puntuales (nombres EXACTOS en Odoo), sin
# almacenes (Almacén Central, Piso 3, Inventario Observado quedan afuera a propósito).
RESTRICTED_ANDYS_YY_SALAS_USERS = {"carlos"}
ANDYS_YY_SALAS_WHITELIST = {"ANDYS SAN MIGUEL", "ANDYS OBRAJES", "ANDYS ACHUMANI", "YAM YAM POTOSI", "YAM YAM SOPOCACHI"}
RESTRICTED_WAREHOUSE_ACCESS_MODES = {"ANDYS_ONLY", "ANDYS_YY_SALAS_ONLY"}
ADMIN_PERMISSION_USERS = {"gabriel"}  # fallback duro: nunca se puede perder acceso de admin vía la tabla de permisos
WAREHOUSE_ACCESS_MODES = {"ALL", "ANDYS_ONLY", "ANDYS_YY_SALAS_ONLY"}

# Defaults por username (minúsculas) para los flags de permisos granulares. Reproducen el
# comportamiento hardcodeado que tenía el frontend antes de existir la tabla de permisos;
# a partir de acá cada flag se guarda por-usuario en users_data.json y es editable desde
# el panel de Permisos de Visualización (switches).
COST_VISIBILITY_DEFAULT_USERS = {"pedro", "ivar", "gabriel", "silvana", "carlos"}
WAREHOME_VISIBILITY_DEFAULT_USERS = {"pedro", "ivar", "gabriel"}
HIDE_NUBA_DEFAULT_USERS = {"silvana"}
ODOO_EXPORT_DEFAULT_USERS = {"annett", "pedro", "diegou", "ivar", "gabriel"}
ADMIN_DEFAULT_USERS = {"gabriel"}

# Flags que arrancan ENCENDIDOS para todos los usuarios (ABC y XYZ son visibles por
# defecto; el admin puede apagarlos por usuario desde el panel de permisos).
PERMISSION_FLAG_DEFAULT_ON_ALL = ("can_view_abc", "can_view_xyz")

# flag_key → set de usernames (minúsculas) que lo tienen encendido por defecto. Reproduce
# el comportamiento hardcodeado que tenía el frontend antes de existir la tabla de permisos.
PERMISSION_FLAG_DEFAULTS = {
    "can_view_cost": COST_VISIBILITY_DEFAULT_USERS,
    "can_view_warehome": WAREHOME_VISIBILITY_DEFAULT_USERS,
    "hide_nuba": HIDE_NUBA_DEFAULT_USERS,
    "can_export_odoo": ODOO_EXPORT_DEFAULT_USERS,
    "is_admin": ADMIN_DEFAULT_USERS,
}
# Orden estable expuesto al frontend (default-on primero).
PERMISSION_FLAG_FIELDS = PERMISSION_FLAG_DEFAULT_ON_ALL + tuple(PERMISSION_FLAG_DEFAULTS.keys())

# VALID_USERS: Load from environment or use defaults for development
# Format in .env: VALID_USERS=admin:change_me_1,user2:change_me_2
_users_env = os.environ.get("VALID_USERS", "")
if _users_env:
    VALID_USERS = {}
    for user_pass in _users_env.split(","):
        if ":" in user_pass:
            user, pwd = user_pass.split(":", 1)
            VALID_USERS[user.strip()] = pwd.strip()
else:
    # Fallback defaults (CHANGE THESE IN PRODUCTION via .env)
    VALID_USERS = {
        "admin": "change_this_password",
        "demo": "demo_password"
    }




# Global variables to serve as In-Memory Cache
_data_cache = None
_cache_last_modified = 0

# Payload filtrado por warehouse_access (Carlos/Edwin/dayis = ANDYS_ONLY, etc.) es caro:
# json.load() del cache completo (18-20MB) + filtro en Python en cada request. Se memoiza
# por modo de acceso, invalidado por mtime de CACHE_FILE, guardando también la versión
# gzip lista para servir (antes se devolvía sin comprimir en esta rama).
_filtered_payload_cache: dict = {}

# Mismo propósito que _filtered_payload_cache, para las líneas de purchase_orders_cache.json
# filtradas por warehouse_access (formato distinto: {"lines": [...]}, no el payload de productos).
_po_filtered_payload_cache: dict = {}

# Odoo Configuration (from environment variables)
ODOO_URL = os.environ.get("ODOO_URL", "https://your-odoo-instance.com")
ODOO_DB = os.environ.get("ODOO_DB", "your_database")
ODOO_USER = os.environ.get("ODOO_USER", "your_user@example.com")
ODOO_PASS = os.environ.get("ODOO_PASS", "your_password")

# OpenAI Configuration
OPENAI_API_KEY = os.environ.get("OPENAI_API_KEY", "your-fallback-key-here")
openai_client = openai.OpenAI(api_key=OPENAI_API_KEY)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# Vive en un subdirectorio DEDICADO bind-mounteado como directorio (runtime-cache/),
# no como archivo individual — requisito para que _atomic_write_bytes() (rename
# atómico) funcione. Ver docstring de _atomic_write_bytes para el porqué.
CACHE_FILE = os.path.join(BASE_DIR, "runtime-cache", "last_sync_cache.json")
USER_DATA_FILE = os.path.join(BASE_DIR, "users_data.json")
# Sidecar de ventas diarias (para rangos de fechas instantáneos sin tocar Odoo)
# Tolerancia de sobrepaso de cobertura (compra y traspaso): se acepta llegar hasta un 10%
# por encima del máximo del ABC ("un poquito") y hasta 10% por debajo; si una acción rebasa
# +10% no se hace (la compra se rechaza y se resuelve por traspaso dimensionado al máximo).
COVERAGE_OVERSHOOT_TOL = 0.10

# Tolerancia de sobrepaso por clase ABC para el sugerido de compra (redondeo a múltiplo de
# UxC): A y B tienen más margen hacia arriba porque quedarse corto en los productos más
# vendidos es más caro que sobrestockearse un poco. Clase D no usa este dict (ver rounding
# a la baja más abajo). Fallback a COVERAGE_OVERSHOOT_TOL (10%) para cualquier clase no listada.
COVERAGE_OVERSHOOT_TOL_BY_ABC = {"A": 0.20, "B": 0.15, "C": 0.10}

# Exclusiones duras del PEDIDO SUGERIDO en /api/purchase-suggestion (doc procedimiento 10.1):
# el producto sigue apareciendo en el reporte con su stock/venta/cobertura normales, pero no
# se le calcula ni sugiere cantidad de pedido. NO afecta al resto del reporte ni al ABC.
EXCLUDED_SUGGESTION_TAGS = {"DESCONTINUADO", "POR ARCHIVAR"}
EXCLUDED_SUGGESTION_BARCODE_PREFIXES = ("2701", "2702")

DAILY_SALES_FILE = os.path.join(BASE_DIR, "daily_sales_cache.json")
DAILY_SALES_COVER_DAYS = 190         # ventana histórica precalculada (180d de rotación + margen)
DAILY_SALES_REBUILD_HOURS = 6        # cada cuánto reconstruye en background
_daily_sales_cache = None            # {date_from, date_to, daily: {pid:{wid:{iso_day: net}}}}
_daily_sales_mtime = 0.0
_daily_sales_building = False

# --- ATI-SYNC-OPT-001: rotación del sync vía sidecar diario (evita re-consultar Odoo
# 30/90/180d completos cada 30 min) --------------------------------------------------
# off    = comportamiento actual sin cambios (6 llamadas read_group por ciclo, como siempre).
# shadow = sigue sirviendo el resultado en vivo de siempre, pero ADEMÁS calcula la versión
#          basada en el sidecar y compara (sin usarla) — para validar antes de confiar en ella.
# on     = sirve la versión basada en sidecar (histórico cacheado + "hoy" en vivo).
ROTATION_SIDECAR_MODE = os.environ.get("ROTATION_SIDECAR_MODE", "off").strip().lower()
if ROTATION_SIDECAR_MODE not in ("off", "shadow", "on"):
    ROTATION_SIDECAR_MODE = "off"
_rotation_shadow_log = collections.deque(maxlen=200)  # últimas comparaciones vivo-vs-sidecar

# --- ATI-SYNC-OPT-002: cache de meses XYZ cerrados (11 de los 12 buckets mensuales no
# cambian nunca — recorrerlos en vivo cada 30 min es puro desperdicio). Mismos 3 modos
# que ROTATION_SIDECAR_MODE. Vive en runtime-cache/ (bind mount de DIRECTORIO, ya
# soluciona el bug EBUSY documentado más abajo) con escritura atómica desde el día 1.
XYZ_CACHE_FILE = os.path.join(BASE_DIR, "runtime-cache", "xyz_monthly_cache.json")
XYZ_CACHE_MODE = os.environ.get("XYZ_CACHE_MODE", "off").strip().lower()
if XYZ_CACHE_MODE not in ("off", "shadow", "on"):
    XYZ_CACHE_MODE = "off"
_xyz_shadow_log = collections.deque(maxlen=200)

# --- ATI-SYNC-OPT-003 (Fase 4 de /home/gabrielb/.claude/plans/ok-puedes-revisar-el-
# shimmering-fountain.md): las 6 llamadas read_group de rotación/devoluciones piden HOY
# TODAS las ubicaciones internas de la empresa (internal_loc_ids) y recién filtran a las
# de venta ("EXISTENCIAS" en el nombre) YA con los datos en RAM — justo la fase señalada
# en ese informe como el pico de +14GB del incidente 2026-08-31. La lista de ubicaciones
# "Existencias" se arma sin ninguna consulta nueva (mismo locations_int del discovery).
# off    = comportamiento actual sin cambios (domain con internal_loc_ids, filtro por
#          nombre después de traer los datos).
# shadow = sigue sirviendo el resultado de siempre (internal_loc_ids), pero ADEMÁS
#          recalcula el mismo raw ya traído filtrando por existencias_loc_ids (sin pedir
#          nada nuevo a Odoo) y compara contra el resultado servido — si coinciden,
#          confirma que acotar el domain en Odoo no cambiaría ningún número.
# on     = el domain de las 6 llamadas usa existencias_loc_ids directamente -> Odoo
#          devuelve menos filas por consulta, mismo resultado esperado.
# NO se toca _fetch_stock_raw a propósito: el stock sí necesita ver todas las ubicaciones
# internas (un producto con stock fuera de "Existencias" igual debe contarse como stock).
ROTATION_LOCATION_FILTER_MODE = os.environ.get("ROTATION_LOCATION_FILTER_MODE", "off").strip().lower()
if ROTATION_LOCATION_FILTER_MODE not in ("off", "shadow", "on"):
    ROTATION_LOCATION_FILTER_MODE = "off"
_location_filter_shadow_log = collections.deque(maxlen=200)


def _load_xyz_monthly_cache():
    try:
        with open(XYZ_CACHE_FILE) as f:
            return json.load(f)
    except Exception:
        return None


def _save_xyz_monthly_cache(data):
    try:
        _atomic_write_bytes(XYZ_CACHE_FILE, json.dumps(data).encode("utf-8"))
    except Exception as e:
        logger.warning(f"_save_xyz_monthly_cache: {e}")
_is_syncing = False
_sync_start_time = None # Timestamp cuando empezó el sync
_next_sync_time = None # ISO format string
SYNC_TIMEOUT_SEC = 600  # 10 minutos - umbral para marcar STALLED en el watchdog (YA NO libera el lock)

# --- Reparación RAM 2026-09-01 / FASE 1: interruptor real de emergencia -----------
# Permite servir el cache existente (/api/products) SIN correr el cuerpo pesado del
# sync mientras se repara fetch_active_products_data(). Default "true" para no
# cambiar el comportamiento de ningún entorno que no lo configure explícitamente.
# Cuando está en false: startup_event() NO arranca auto_sync_task(), y
# GET /api/products?sync=true NO dispara fetch_active_products_data() en background
# — en ambos casos la API sigue sirviendo el cache tal cual está en disco. El
# watchdog y daily_sales_builder_task (no depende del sync pesado, tiene sus propias
# llamadas a Odoo) siguen corriendo normalmente.
SYNC_ENABLED = os.environ.get("SYNC_ENABLED", "true").strip().lower() not in ("false", "0", "no")
if not SYNC_ENABLED:
    logger.warning(
        "SYNC_ENABLED=false: la sincronización pesada está DESHABILITADA. "
        "auto_sync_task no arrancará y ?sync=true no disparará fetch_active_products_data(). "
        "Se sigue sirviendo el cache existente en disco tal cual."
    )

# --- P0-1: candado real de sincronización ----------------------------------
# _sync_lock es la ÚNICA fuente de verdad sobre si fetch_active_products_data()
# está físicamente corriendo. _is_syncing/_sync_start_time se conservan tal cual
# por compatibilidad con /api/sync/status y el header X-Is-Syncing existentes,
# pero a partir de ahora solo los escribe el dueño del lock (fetch_active_products_data,
# vía set_sync_state), nunca el watchdog ni el timeout de auto_sync_task.
_sync_lock = threading.Lock()
_sync_stalled = False        # True si el watchdog detectó que se superó SYNC_TIMEOUT_SEC
_sync_cycle_id = None        # id corto correlacionable del ciclo de sync en curso/último
_sync_cycle_started_at = None  # ISO local del inicio del ciclo en curso
_sync_phase = "idle"         # discovery|rotation|stock|xyz|pos_revenue_wh|pending_po|last_rule_runs|product_details|abc|final_assembly|cache_write
_sync_phase_started_at = None
_sync_last_stall_log = 0.0   # throttle: no repetir el log STALLED más de 1 vez/min

# --- P0-2 / P1: instrumentación (solo lectura desde /api/sync/metrics) -----
_odoo_call_log = collections.deque(maxlen=500)   # últimas llamadas a Odoo (modelo/método/dur/tamaño/estado)
_sync_phase_log = collections.deque(maxlen=200)  # historial de fases (últimos ciclos)
_sync_last_summary = None    # resumen (duración total, RSS pico, etc.) del último ciclo terminado
_sync_cycle_peak_rss_start_kb = None  # ru_maxrss (pico de TODO el proceso) al iniciar el ciclo en curso

# --- FASE 2: liberación de memoria + reciclado preventivo del proceso -----
# Evidencia real (24 ciclos observados el 27-28/ago/2026, ver informe de diagnóstico):
#   - El RSS "de reposo" (justo al arrancar cada ciclo) NO crece monótono — sube y a veces
#     baja — consistente con fragmentación/retención del allocator, no con un leak de
#     referencias Python puro.
#   - Segmento 1 (post-deploy, 15 ciclos): reposo pasó de 0.5 GiB a picos de ~11-12 GiB
#     antes del OOM real (ciclo 15, tras ~10h42min de uptime, exitCode=137).
#   - Segmento 2 (post-restart, 9 ciclos observados): mismo patrón, reposo ya en ~8-9.5 GiB
#     hacia el ciclo 8-9 (~5-6h de uptime).
#   - En AMBOS segmentos, el reposo cruzó los 8 GiB por primera vez entre el ciclo 5 y 6
#     (~3.5-4.5h de uptime) — mucho antes de acercarse al límite de 24 GiB.
# Con esa evidencia, los tres criterios (cualquiera dispara el reciclado) se fijan así:
#   - RECYCLE_IDLE_RSS_KB_THRESHOLD = 8 GiB: es el punto donde AMBOS segmentos ya
#     mostraban la tendencia de fragmentación instalada, con margen amplio (16 GiB) antes
#     del límite real de 24 GiB + el consumo transitorio típico de un ciclo (~15-19 GiB).
#   - RECYCLE_MAX_CYCLES = 8: en ambos segmentos el reposo ya superaba los 8 GiB para
#     este punto — actúa como respaldo si por alguna razón el reposo creciera más lento.
#   - RECYCLE_MAX_UPTIME_SEC = 8h: respaldo independiente del conteo de ciclos, por si el
#     GAP entre syncs cambiara; ~8h es menos de la mitad del tiempo que tardó en ocurrir
#     el OOM real (10h42min), dando margen de sobra.
RECYCLE_IDLE_RSS_KB_THRESHOLD = 8 * 1024 * 1024   # 8 GiB
RECYCLE_MAX_CYCLES = 8
RECYCLE_MAX_UPTIME_SEC = 8 * 3600                 # 8 horas

# --- FASE 2 (pre-sync memory gate): barrera ANTES de arrancar el cuerpo pesado --------
# El recycler de arriba actúa DESPUÉS de terminar un ciclo — protege contra la
# acumulación entre ciclos, pero no evita que un ciclo arranque con una base de RAM ya
# peligrosamente alta. Este umbral es deliberadamente más bajo y se calcula distinto:
# no parte de "cuándo se instaló la fragmentación" (RECYCLE_IDLE_RSS_KB_THRESHOLD) sino
# de cuánta RAM le queda al proceso para poder completar UN ciclo más sin acercarse al
# límite duro de Docker.
#
#   HARD_MEM_LIMIT_KB                 = 24 GiB   (mem_limit del compose; NO se toca)
#   MAX_OBSERVED_CYCLE_RSS_INCREASE_KB = 19 GiB   (peor caso observado del incremento
#                                                   TRANSITORIO dentro de un solo ciclo:
#                                                   picos reales de 19-25 GiB partiendo de
#                                                   un reposo de ~0.5-12 GiB; el propio
#                                                   comentario de _try_release_memory ya
#                                                   documentaba este rango de ~15-19 GiB.
#                                                   Se usa el extremo superior, no el
#                                                   promedio, porque el criterio pedido es
#                                                   "conservador aunque implique reciclar
#                                                   cada pocos ciclos".)
#   PRE_SYNC_SAFETY_MARGIN_KB          = 2 GiB    (colchón extra por variabilidad
#                                                   ciclo a ciclo; deja además ~2 GiB de
#                                                   margen ANTES de que el proceso toque
#                                                   siquiera el techo de 26 GiB con swap,
#                                                   que nunca debería usarse en la
#                                                   práctica bajo este esquema)
#
#   PRE_SYNC_RSS_LIMIT_KB = HARD_MEM_LIMIT_KB - MAX_OBSERVED_CYCLE_RSS_INCREASE_KB
#                            - PRE_SYNC_SAFETY_MARGIN_KB
#                          = 24 - 19 - 2 = 3 GiB
#
# Con los 24 ciclos reales, el reposo cruzó 8 GiB recién hacia el ciclo 5-6; un umbral
# de 3 GiB dispara bastante antes (probablemente entre el ciclo 2 y 4), lo cual es
# exactamente el comportamiento pedido: preferir reciclar seguido a arriesgar otro OOM.
# --- Reparación RAM 2026-09-01: docker-compose.yml bajó mem_limit de 24g a 10g (ver
# FASE 6 del informe), y la corrección de la fase rotation (más abajo) baja el objetivo
# de incremento transitorio de ~19 GiB (peor caso viejo, con las 10 queries pesadas
# disparadas todas a la vez) a un techo de 6 GiB. Este valor es la meta declarada de la
# reparación (<=6 GiB aceptable, <=4 GiB ideal) — se revisa contra el pico real medido
# en la prueba controlada de FASE 9 y se ajusta si hiciera falta.
# 2026-09-02: ambos configurables por env (mismo criterio que MID_CYCLE_*) para poder
# retunear junto con mem_limit/ROTATION_PRODUCT_CHUNKS sin rebuild — el host tiene RAM
# de sobra (62 GiB) y bajar ROTATION_PRODUCT_CHUNKS de 4 a 2 para acelerar el sync
# implica un pico por ciclo mayor al de 6 GiB medido con 4 chunks; el valor puesto acá
# por env es una ESTIMACIÓN conservadora hasta confirmar contra el pico real de un
# ciclo de prueba (mismo criterio "medir y ajustar" que dejó el informe de ayer).
HARD_MEM_LIMIT_KB = int(os.environ.get("HARD_MEM_LIMIT_KB", 10 * 1024 * 1024))
MAX_OBSERVED_CYCLE_RSS_INCREASE_KB = int(os.environ.get("MAX_OBSERVED_CYCLE_RSS_INCREASE_KB", 6 * 1024 * 1024))
PRE_SYNC_SAFETY_MARGIN_KB = 2 * 1024 * 1024
PRE_SYNC_RSS_LIMIT_KB = HARD_MEM_LIMIT_KB - MAX_OBSERVED_CYCLE_RSS_INCREASE_KB - PRE_SYNC_SAFETY_MARGIN_KB  # 2 GiB

# --- Estabilidad-2026-08-31: freno a MITAD de ciclo (off|shadow|on) --------
# Ninguno de los mecanismos de arriba puede interrumpir un ciclo ya en marcha — solo
# evitan que arranque uno nuevo (PRE_SYNC_RSS_LIMIT_KB) o reciclan el proceso DESPUÉS
# de que termina (RECYCLE_*). El 2026-08-31 un ciclo sin nada experimental activo
# tumbó el servidor compartido dos veces y nada pudo frenarlo — esto le da a
# _set_sync_phase() (que ya corre en cada cambio de fase y ya lee el RSS) la
# capacidad de abortar el ciclo si cruza un umbral, siempre ANTES de cache_write, así
# que el cache en disco que ya sirve a los usuarios nunca se toca.
# off = sin cambio de comportamiento. shadow = solo loguea "habría abortado acá" para
# validar que el umbral no se dispare en ciclos normales. on = aborta de verdad.
# Reparación RAM 2026-09-01 / FASE 4: con mem_limit=10g (antes 24g), un umbral de abort
# de 21 GiB nunca podía dispararse — Docker mata el proceso con OOM (exit 137) mucho
# antes de llegar ahí. Default ahora "on" (antes "off": la protección real estaba
# apagada) y umbral bajado a ~7.5 GiB, dentro del rango 7.5-8 GiB pedido, dejando
# margen antes del límite duro de 10 GiB. Se agrega además un umbral de WARNING (no
# aborta, solo loguea) en ~6 GiB para tener visibilidad temprana. Ambos configurables
# por env sin tocar código.
MID_CYCLE_ABORT_MODE = os.environ.get("MID_CYCLE_ABORT_MODE", "on").strip().lower()
if MID_CYCLE_ABORT_MODE not in ("off", "shadow", "on"):
    MID_CYCLE_ABORT_MODE = "on"
MID_CYCLE_ABORT_RSS_KB_THRESHOLD = int(os.environ.get("MID_CYCLE_ABORT_RSS_KB_THRESHOLD", int(7.5 * 1024 * 1024)))  # 7.5 GiB
MID_CYCLE_WARN_RSS_KB_THRESHOLD = int(os.environ.get("MID_CYCLE_WARN_RSS_KB_THRESHOLD", 6 * 1024 * 1024))          # 6 GiB, solo loguea
MID_CYCLE_ABORT_MAX_DURATION_SEC = int(os.environ.get("MID_CYCLE_ABORT_MAX_DURATION_SEC", 1800))              # 30 min
_mid_cycle_abort_shadow_log = collections.deque(maxlen=200)
_mid_cycle_warn_last_ts = 0.0  # throttle: no repetir el warning de RAM más de 1 vez cada 20s


class SyncAbortedForSafety(Exception):
    """Señal de control interna, no un bug: un ciclo cruzó un umbral de seguridad (RSS o
    duración) a mitad de camino y se aborta a propósito. La capturamos aparte en
    fetch_active_products_data() y reusamos el mismo finally de siempre (libera el lock,
    corre _try_release_memory, evalúa reciclado) — nunca puede corromper el cache porque
    _check_mid_cycle_abort() no actúa durante la fase cache_write."""
    pass


def _check_mid_cycle_abort(phase: str):
    """Se llama desde _set_sync_phase() en cada cambio de fase, y además desde dentro de
    la fase rotation en varios checkpoints (FASE 3/4 de la reparación 2026-09-01) porque
    ese es el punto donde el pico real ocurre — esperar al siguiente cambio de fase llega
    demasiado tarde. No actúa durante discovery (todavía no hay datos grandes) ni
    cache_write (ya es tarde para abortar sin arriesgar justo lo que se quiere evitar: un
    cache a medio escribir).

    El WARNING (MID_CYCLE_WARN_RSS_KB_THRESHOLD) es puramente informativo y se evalúa
    SIEMPRE, incluso con MID_CYCLE_ABORT_MODE=off — el abort real sigue gateado por MODE."""
    global _mid_cycle_warn_last_ts
    if phase in ("discovery", "cache_write"):
        return
    rss = _rss_kb()
    if rss is not None and rss >= MID_CYCLE_WARN_RSS_KB_THRESHOLD:
        now_ts = time.time()
        if now_ts - _mid_cycle_warn_last_ts >= 20:
            _mid_cycle_warn_last_ts = now_ts
            logger.warning(
                f"[mid-cycle-warn] cycle={_sync_cycle_id} phase={phase} rss_kb={rss} "
                f">= warn_kb={MID_CYCLE_WARN_RSS_KB_THRESHOLD} (solo aviso, no aborta)"
            )
    if MID_CYCLE_ABORT_MODE == "off":
        return
    elapsed = (time.time() - _sync_start_time) if _sync_start_time else 0
    reason = None
    if rss is not None and rss >= MID_CYCLE_ABORT_RSS_KB_THRESHOLD:
        reason = f"rss_kb={rss} >= umbral_kb={MID_CYCLE_ABORT_RSS_KB_THRESHOLD}"
    elif elapsed >= MID_CYCLE_ABORT_MAX_DURATION_SEC:
        reason = f"elapsed_sec={round(elapsed)} >= umbral_sec={MID_CYCLE_ABORT_MAX_DURATION_SEC}"
    if reason is None:
        return
    entry = {"cycle_id": _sync_cycle_id, "phase": phase, "reason": reason, "ts": now_local().isoformat()}
    if MID_CYCLE_ABORT_MODE == "shadow":
        _mid_cycle_abort_shadow_log.append(entry)
        logger.warning(f"[mid-cycle-abort][shadow] habría abortado acá: {entry}")
        return
    logger.error(f"[mid-cycle-abort] ABORTANDO ciclo por seguridad: {entry}")
    raise SyncAbortedForSafety(reason)


_process_start_time = time.time()   # uptime del proceso actual (se resetea solo con un recycle real)
_completed_cycles_count = 0         # ciclos de fetch_active_products_data() terminados desde el arranque
_recycle_pending = False            # True si se pidió reciclar mientras el lock seguía tomado
_recycle_reason_pending = None
_last_recycle_reason = None         # dict con la razón/momento del último recycle solicitado (si hubo)
_last_memory_release = None         # dict con el resultado de la última liberación de memoria (P0-1)
_idle_rss_kb_after_last_sync = None  # RSS de reposo tras el cleanup del último ciclo terminado


def set_sync_state(is_syncing: bool, reason: str = ""):
    global _is_syncing, _sync_start_time

    _is_syncing = is_syncing
    _sync_start_time = time.time() if is_syncing else None

    if reason:
        logger.info(
            "Estado de sincronización actualizado: %s (%s)",
            "en curso" if is_syncing else "inactivo",
            reason,
        )


def _rss_kb():
    """RSS actual del proceso en KB, leído de /proc (Linux). None si no está disponible."""
    try:
        with open("/proc/self/status", "r") as f:
            for line in f:
                if line.startswith("VmRSS:"):
                    return int(line.split()[1])
    except Exception:
        pass
    return None


def _peak_rss_kb():
    """Peak RSS histórico del proceso en KB. En Linux ru_maxrss ya viene en KB."""
    try:
        return resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    except Exception:
        return None


def _set_sync_phase(phase: str):
    """Marca el inicio de una nueva fase del sync en curso. Registra en _sync_phase_log
    la duración y el RSS al cierre de la fase anterior. No cambia ningún cálculo, es
    puramente observabilidad (P0-2/P1)."""
    global _sync_phase, _sync_phase_started_at
    now = time.time()
    if _sync_phase_started_at is not None and _sync_phase != "idle":
        _sync_phase_log.append({
            "cycle_id": _sync_cycle_id,
            "phase": _sync_phase,
            "duration_sec": round(now - _sync_phase_started_at, 2),
            "rss_kb_end": _rss_kb(),
        })
    logger.info(f"[sync-phase] {phase} (cycle={_sync_cycle_id}, rss={_rss_kb()}KB)")
    _sync_phase = phase
    _sync_phase_started_at = now
    _check_mid_cycle_abort(phase)


def _record_sync_summary():
    """Guarda el resumen del ciclo que está terminando (duración total, RSS pico/actual).
    Debe llamarse ANTES de que set_sync_state(False, ...) borre _sync_start_time.

    OJO con RSS: resource.getrusage().ru_maxrss es el pico de TODA la vida del proceso
    (monótono, nunca baja) — NO es el pico de este ciclo en particular. Para aproximar
    "cuánto pico nuevo aportó este ciclo" se compara contra el valor que tenía al
    arrancar (_sync_cycle_peak_rss_start_kb, capturado en fetch_active_products_data).
    Si el proceso ya venía con RSS alto de un ciclo anterior y este ciclo no lo supera,
    el incremento sale en 0 aunque el ciclo haya usado bastante RAM — es una cota
    inferior/aproximación, no una medición aislada real del ciclo."""
    global _sync_last_summary
    dur = round(time.time() - _sync_start_time, 2) if _sync_start_time else None
    peak_now = _peak_rss_kb()
    peak_increase = (
        (peak_now - _sync_cycle_peak_rss_start_kb)
        if (peak_now is not None and _sync_cycle_peak_rss_start_kb is not None)
        else None
    )
    _sync_last_summary = {
        "cycle_id": _sync_cycle_id,
        "started_at": _sync_cycle_started_at,
        "finished_at": now_local().isoformat(),
        "duration_sec": dur,
        "rss_kb_end": _rss_kb(),
        "peak_rss_kb_process_lifetime": peak_now,
        "peak_rss_kb_at_cycle_start": _sync_cycle_peak_rss_start_kb,
        "peak_rss_kb_increase_this_cycle_approx": peak_increase,
        "last_phase": _sync_phase,
        "stalled_at_some_point": _sync_stalled,
    }
    logger.info(
        f"[sync-summary] cycle={_sync_cycle_id} duration={dur}s "
        f"peak_rss_process_lifetime={peak_now}KB peak_increase_this_cycle_approx={peak_increase}KB "
        f"stalled={_sync_stalled}"
    )


def _log_odoo_call(model, method, duration_sec, result_size, status, cycle_id):
    """Instrumentación P0-2: nunca registra args/kwargs (pueden llevar filtros con datos
    de negocio) ni credenciales — solo modelo, método, duración, tamaño y estado."""
    entry = {
        "ts": now_local().isoformat(),
        "cycle_id": cycle_id,
        "model": model,
        "method": method,
        "duration_sec": duration_sec,
        "result_size": result_size,
        "status": status,
    }
    _odoo_call_log.append(entry)
    if status == "ERROR" or duration_sec >= 5:
        logger.warning(f"[odoo-call] {model}.{method} dur={duration_sec}s size={result_size} status={status} cycle={cycle_id}")
    else:
        logger.debug(f"[odoo-call] {model}.{method} dur={duration_sec}s size={result_size} status={status} cycle={cycle_id}")


# --- FASE 2 P0-1: liberación de memoria al terminar cada ciclo ------------
def _try_release_memory(cycle_id):
    """Best-effort, nunca debe romper el ciclo ni impedir liberar el lock.

    1) gc.collect() — recolector normal de Python (referencias circulares, etc.).
    2) malloc_trim(0) vía ctypes, SOLO si existe glibc y expone esa función — le pide
       al allocator de C que devuelva al SO la memoria libre que esté reteniendo en sus
       arenas. No es una solución garantizada: se mide empíricamente cuánto libera de
       verdad en cada ciclo (bytes_released_by_malloc_trim_kb) en vez de asumirlo.
    Cualquier fallo en cualquiera de los dos pasos se captura y se loguea; jamás propaga
    la excepción hacia fetch_active_products_data().
    """
    rss_before = _rss_kb()

    collected = None
    try:
        collected = gc.collect()
    except Exception as e:
        logger.warning(f"[memory-release] gc.collect() falló (no crítico): {e}")
    rss_after_gc = _rss_kb()

    trim_attempted = False
    trim_ok = False
    try:
        import ctypes
        import ctypes.util
        libc = None
        libc_name = ctypes.util.find_library("c")
        if libc_name:
            libc = ctypes.CDLL(libc_name)
        else:
            libc = ctypes.CDLL("libc.so.6")  # fallback típico en glibc/Debian (imagen python:3.10-slim)
        if libc is not None and hasattr(libc, "malloc_trim"):
            trim_attempted = True
            libc.malloc_trim(ctypes.c_size_t(0))
            trim_ok = True
    except Exception as e:
        # Esperado en musl/Alpine u otros libc sin malloc_trim — no es un error real.
        logger.info(f"[memory-release] malloc_trim no disponible o falló (no crítico, best-effort): {e}")
    rss_after_trim = _rss_kb()

    released_by_gc_kb = (rss_before - rss_after_gc) if (rss_before is not None and rss_after_gc is not None) else None
    released_by_trim_kb = (rss_after_gc - rss_after_trim) if (rss_after_gc is not None and rss_after_trim is not None) else None

    result = {
        "cycle_id": cycle_id,
        "rss_kb_before": rss_before,
        "rss_kb_after_gc": rss_after_gc,
        "rss_kb_after_trim": rss_after_trim,
        "gc_collected_objects": collected,
        "bytes_released_by_gc_kb": released_by_gc_kb,
        "malloc_trim_attempted": trim_attempted,
        "malloc_trim_ok": trim_ok,
        "bytes_released_by_malloc_trim_kb": released_by_trim_kb,
    }
    logger.info(
        "[memory-release] cycle=%s rss_before=%sKB rss_after_gc=%sKB (gc~%sKB) "
        "rss_after_trim=%sKB (trim~%sKB) trim_attempted=%s trim_ok=%s",
        cycle_id, rss_before, rss_after_gc, released_by_gc_kb,
        rss_after_trim, released_by_trim_kb, trim_attempted, trim_ok,
    )
    return result


# --- FASE 2 P0-3: única forma permitida de pedir el reinicio del proceso ---
def request_graceful_recycle(reason: str):
    """Envía SIGTERM al propio proceso. NO se llama nunca directamente desde fuera de
    request_recycle_when_safe() — esta función además verifica, como última barrera de
    seguridad, que el lock esté libre antes de actuar (si no lo está, se niega y solo
    loguea un error; eso no debería poder pasar nunca dado cómo se invoca).

    Por qué SIGTERM y no os._exit()/sys.exit(): uvicorn (con la config por defecto que
    usa este proyecto, uvicorn.run(app, ...)) ya instala manejadores de SIGTERM/SIGINT
    que hacen shutdown grácil real: dejan de aceptar conexiones nuevas, drenan las
    requests en vuelo, corren los shutdown handlers de FastAPI y recién ahí terminan el
    proceso. sys.exit() llamado desde un hilo del executor (que es donde corre
    fetch_active_products_data) solo terminaría ESE hilo, no el proceso. os._exit()
    termina el proceso al instante sin drenar nada — exactamente lo que no queremos.
    Enviarnos SIGTERM a nosotros mismos reutiliza el mecanismo de shutdown que uvicorn
    ya tiene probado, y además Docker con restart: unless-stopped ya sabe levantar el
    contenedor de nuevo cuando el proceso termina así (es la misma señal que docker
    stop/compose down usan normalmente)."""
    global _last_recycle_reason
    if _sync_lock.locked():
        logger.error(
            "request_graceful_recycle: llamado con el lock TOMADO — abortando por seguridad. "
            "Esto NO debería ocurrir nunca (revisar el llamador). reason=%s", reason,
        )
        return False

    _last_recycle_reason = {
        "reason": reason,
        "cycle_id": _sync_cycle_id,
        "rss_kb": _rss_kb(),
        "completed_cycles": _completed_cycles_count,
        "uptime_sec": round(time.time() - _process_start_time, 1),
        "ts": now_local().isoformat(),
    }
    logger.warning(
        "RECYCLE: solicitando reinicio grácil del proceso (SIGTERM propio). reason=%s "
        "cycle_id=%s rss=%sKB completed_cycles=%s uptime_sec=%s",
        reason, _sync_cycle_id, _rss_kb(), _completed_cycles_count,
        _last_recycle_reason["uptime_sec"],
    )
    for handler in list(logging.getLogger().handlers) + list(logger.handlers):
        try:
            handler.flush()
        except Exception:
            pass
    os.kill(os.getpid(), signal.SIGTERM)
    return True


def request_recycle_when_safe(reason: str):
    """Punto de entrada seguro para pedir un recycle. Si el lock está libre AHORA MISMO,
    recicla de inmediato. Si está tomado (un sync está corriendo), NO actúa — solo deja
    la solicitud marcada como pendiente; el propio fetch_active_products_data() la
    revisa (junto con sus propios criterios) recién en su finally, después de soltar
    el lock y de terminar de escribir los caches. Así se garantiza que jamás se dispare
    un recycle en medio de un sync ni durante cache_write."""
    global _recycle_pending, _recycle_reason_pending
    if not _sync_lock.locked():
        request_graceful_recycle(reason)
        return
    _recycle_pending = True
    _recycle_reason_pending = reason
    logger.info(f"RECYCLE: solicitud diferida (lock tomado) — se evaluará al terminar el ciclo en curso. reason={reason}")


def _check_recycle_criteria(idle_rss_kb):
    """Evalúa los 3 criterios (OR) contra la evidencia real de los 24 ciclos observados.
    Devuelve la razón (string) si corresponde reciclar, o None."""
    if idle_rss_kb is not None and idle_rss_kb >= RECYCLE_IDLE_RSS_KB_THRESHOLD:
        return f"idle_rss_kb={idle_rss_kb} >= threshold={RECYCLE_IDLE_RSS_KB_THRESHOLD}"
    if _completed_cycles_count >= RECYCLE_MAX_CYCLES:
        return f"completed_cycles={_completed_cycles_count} >= max={RECYCLE_MAX_CYCLES}"
    uptime_sec = time.time() - _process_start_time
    if uptime_sec >= RECYCLE_MAX_UPTIME_SEC:
        return f"uptime_sec={round(uptime_sec)} >= max={RECYCLE_MAX_UPTIME_SEC}"
    return None


# --- P0-3: cache compartida de last_sync_cache.json (evita json.load() por request) ---
_cache_data_lock = threading.Lock()
_cache_data_parsed = None   # dict ya parseado (compartido, NO debe mutarse in-place)
_cache_data_mtime = None
_cache_data_size = None


def get_cache_data():
    """Devuelve el dict parseado de CACHE_FILE, reutilizando el objeto en memoria si el
    archivo no cambió (mismo mtime+tamaño) desde la última lectura. Thread-safe.

    IMPORTANTE: el dict devuelto es COMPARTIDO entre requests. Ningún handler debe
    mutarlo in-place (ni sus sub-listas/sub-dicts existentes). Si un handler necesita
    modificar algo, debe construir una copia nueva de esa parte (ver uso en
    get_products / purchase-orders / purchase-suggestion)."""
    if not os.path.exists(CACHE_FILE):
        return None
    st = os.stat(CACHE_FILE)
    mtime, size = st.st_mtime, st.st_size
    global _cache_data_parsed, _cache_data_mtime, _cache_data_size
    with _cache_data_lock:
        if _cache_data_parsed is not None and _cache_data_mtime == mtime and _cache_data_size == size:
            return _cache_data_parsed
        with open(CACHE_FILE, "r") as f:
            data = json.load(f)
        _cache_data_parsed = data
        _cache_data_mtime = mtime
        _cache_data_size = size
        return data


# --- misma idea que get_cache_data(), para purchase_orders_cache.json (sucursales
# con warehouse_access restringido no pueden usar el FileResponse directo porque hay
# que filtrar líneas por entregar_a antes de responder). ---
_po_cache_data_lock = threading.Lock()
_po_cache_data_parsed = None
_po_cache_data_mtime = None
_po_cache_data_size = None


def get_po_cache_data(po_sidecar_path):
    """Devuelve el dict parseado de purchase_orders_cache.json, reutilizando el objeto
    en memoria si el archivo no cambió desde la última lectura. Thread-safe. El dict
    devuelto es COMPARTIDO — no mutarlo in-place."""
    if not os.path.exists(po_sidecar_path):
        return None
    st = os.stat(po_sidecar_path)
    mtime, size = st.st_mtime, st.st_size
    global _po_cache_data_parsed, _po_cache_data_mtime, _po_cache_data_size
    with _po_cache_data_lock:
        if _po_cache_data_parsed is not None and _po_cache_data_mtime == mtime and _po_cache_data_size == size:
            return _po_cache_data_parsed
        with open(po_sidecar_path, "r") as f:
            data = json.load(f)
        _po_cache_data_parsed = data
        _po_cache_data_mtime = mtime
        _po_cache_data_size = size
        return data


def get_cache_last_update_iso():
    if not os.path.exists(CACHE_FILE):
        return None

    try:
        return datetime.fromtimestamp(os.path.getmtime(CACHE_FILE), tz=LOCAL_TZ).replace(tzinfo=None).isoformat()
    except Exception:
        return None


def get_cache_version():
    """Return a cheap, stable cache revision for connected clients."""
    if not os.path.exists(CACHE_FILE):
        return None

    try:
        return os.path.getmtime(CACHE_FILE)
    except OSError:
        return None


def _atomic_write_bytes(file_path: str, content: bytes) -> None:
    """FASE 2 P0-4 (revisado 2026-08-28 tras incidente en producción + migración a
    bind mount de directorio): escritura REALMENTE atómica vía temporal+os.replace().

    Requisito CRÍTICO para que esto funcione: file_path debe vivir dentro de un
    directorio que esté bind-mounteado COMO DIRECTORIO (ver runtime-cache/ en
    docker-compose.yml), nunca como bind mount de archivo individual. Un mount point
    de archivo individual no puede ser destino de rename() (el kernel Linux lo
    rechaza con [Errno 16] Device or resource busy) — así falló la primera versión
    de este fix en producción, confirmado vía /proc/mounts y reproducido en un
    contenedor descartable. Renombrar DENTRO de un directorio montado (sin tocar el
    mount point en sí) sí es válido y atómico — verificado también en un contenedor
    descartable antes de este cambio.

    Escribe a un temporal en el MISMO directorio (mismo filesystem, requisito para
    que os.replace() sea atómico en POSIX) y recién al final lo reemplaza. Un lector
    concurrente nunca puede ver un archivo parcial: o ve la versión anterior
    completa, o la nueva completa. Si algo falla a mitad de camino, el archivo final
    original queda intacto y el temporal se borra — no se cambia el contenido/
    estructura lógica de lo que se escribe."""
    directory = os.path.dirname(file_path) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=os.path.basename(file_path) + ".", suffix=".tmp", dir=directory)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(content)
            f.flush()
            os.fsync(f.fileno())
        try:
            # mkstemp crea el temporal con permisos 0600 (más restrictivo que el
            # resto de los caches del proyecto) — conservar los del archivo previo
            # si existía, para no cambiar accidentalmente quién puede leerlo.
            st = os.stat(file_path)
            os.chmod(tmp_path, st.st_mode)
        except FileNotFoundError:
            pass  # primera escritura de este archivo, no hay permisos previos que copiar
        os.replace(tmp_path, file_path)
    except Exception:
        try:
            os.remove(tmp_path)
        except OSError:
            pass
        raise

def load_user_data():
    if os.path.exists(USER_DATA_FILE):
        with open(USER_DATA_FILE, "r") as f:
            return json.load(f)
    return {}

def save_user_data(data):
    with open(USER_DATA_FILE, "w") as f:
        json.dump(data, f)


def get_default_warehouse_access_for_user(username: str) -> str:
    if username in RESTRICTED_ANDYS_YY_SALAS_USERS:
        return "ANDYS_YY_SALAS_ONLY"
    return "ANDYS_ONLY" if username in RESTRICTED_ANDYS_ONLY_USERS else DEFAULT_WAREHOUSE_ACCESS


def ensure_profile_defaults(username: str, profile: dict | None = None) -> dict:
    profile_data = dict(profile or {})
    profile_data.setdefault("username", username)
    profile_data.setdefault("avatar", None)
    profile_data.setdefault("warehouse_access", get_default_warehouse_access_for_user(username))
    uname_lower = (username or "").strip().lower()
    for flag in PERMISSION_FLAG_DEFAULT_ON_ALL:
        profile_data.setdefault(flag, True)
    for flag, default_users in PERMISSION_FLAG_DEFAULTS.items():
        profile_data.setdefault(flag, uname_lower in default_users)
    return profile_data


def get_profile_warehouse_access(username: str, profile: dict | None = None) -> str:
    return ensure_profile_defaults(username, profile).get("warehouse_access", DEFAULT_WAREHOUSE_ACCESS)


def get_authenticated_profile_from_token(token: str):
    username = decode_token(token)
    if not username:
        return None, None

    profiles = load_user_data()
    profile = profiles.get(username)
    if profile is None:
        return None, None

    return username, ensure_profile_defaults(username, profile)


def get_request_profile(request: Request):
    token = request.headers.get("X-Token") or request.query_params.get("token", "")
    return get_authenticated_profile_from_token(token)


def can_manage_permissions(username: str | None, profile: dict | None = None) -> bool:
    if (username or "").strip().lower() in ADMIN_PERMISSION_USERS:
        return True
    return bool((profile or {}).get("is_admin"))


def public_user_permissions(username: str, profile: dict) -> dict:
    profile = ensure_profile_defaults(username, profile)
    access = profile.get("warehouse_access", DEFAULT_WAREHOUSE_ACCESS)
    if access not in WAREHOUSE_ACCESS_MODES:
        access = DEFAULT_WAREHOUSE_ACCESS
    result = {
        "username": profile.get("username") or username,
        "warehouse_access": access,
    }
    for flag in PERMISSION_FLAG_FIELDS:
        result[flag] = bool(profile.get(flag))
    return result


def warehouse_name_upper(warehouse: dict) -> str:
    return str(warehouse.get("name") or "").upper()


def matches_warehouse_access(warehouse: dict, warehouse_access: str) -> bool:
    name = warehouse_name_upper(warehouse)
    if warehouse_access == "ANDYS_YY_SALAS_ONLY":
        return name in ANDYS_YY_SALAS_WHITELIST

    if warehouse_access != "ANDYS_ONLY":
        return True

    return (
        "ANDY" in name
        or "YAM YAM" in name
        or name == "ALMACEN CENTRAL"
        or "ALMACEN PISO 3" in name
    )


def _filter_numeric_dict_by_allowed_ids(values: dict | None, allowed_ids: set[str]) -> dict:
    if not values:
        return {}
    return {
        str(key): value
        for key, value in values.items()
        if str(key) in allowed_ids
    }


def filter_cache_payload_for_access(payload: dict, warehouse_access: str) -> dict:
    if warehouse_access not in RESTRICTED_WAREHOUSE_ACCESS_MODES:
        return payload

    warehouses = payload.get("warehouses") or []
    allowed_warehouses = [wh for wh in warehouses if matches_warehouse_access(wh, warehouse_access)]
    allowed_ids = {str(wh.get("id")) for wh in allowed_warehouses if wh.get("id") is not None}
    allowed_names = [warehouse_name_upper(wh) for wh in allowed_warehouses if wh.get("name")]

    filtered_products = []
    for product in payload.get("products") or []:
        stock_by_wh = _filter_numeric_dict_by_allowed_ids(product.get("stock_by_wh"), allowed_ids)
        sales_by_wh = _filter_numeric_dict_by_allowed_ids(product.get("sales_by_wh"), allowed_ids)
        sales_by_wh_90d = _filter_numeric_dict_by_allowed_ids(product.get("sales_by_wh_90d"), allowed_ids)
        sales_by_wh_180d = _filter_numeric_dict_by_allowed_ids(product.get("sales_by_wh_180d"), allowed_ids)
        pending_by_wh = _filter_numeric_dict_by_allowed_ids(product.get("pending_by_wh"), allowed_ids)
        sale_price_by_wh = _filter_numeric_dict_by_allowed_ids(product.get("sale_price_by_wh"), allowed_ids)
        abc_by_wh = _filter_numeric_dict_by_allowed_ids(product.get("abc_by_wh"), allowed_ids)
        orderpoints_by_wh = _filter_numeric_dict_by_allowed_ids(product.get("orderpoints_by_wh"), allowed_ids)
        pending_orders = [
            order for order in (product.get("pending_orders") or [])
            if str(order.get("warehouse_id")) in allowed_ids
        ]
        # Monto en Bs (POS) por sala: se filtra igual que sales_by_wh para que "ventas
        # totales"/"costo total" en el export de Carlos nunca incluyan salas que no ve.
        revenue_by_wh = _filter_numeric_dict_by_allowed_ids(product.get("revenue_by_wh"), allowed_ids)
        revenue_by_wh_90d = _filter_numeric_dict_by_allowed_ids(product.get("revenue_by_wh_90d"), allowed_ids)
        revenue_by_wh_180d = _filter_numeric_dict_by_allowed_ids(product.get("revenue_by_wh_180d"), allowed_ids)

        filtered_products.append({
            **product,
            "total_stock": sum(float(value or 0) for value in stock_by_wh.values()),
            "stock_by_wh": stock_by_wh,
            "sales_30d": sum(float(value or 0) for value in sales_by_wh.values()),
            "sales_30d_global": sum(float(value or 0) for value in sales_by_wh.values()),
            "sales_by_wh": sales_by_wh,
            "sales_90d": sum(float(value or 0) for value in sales_by_wh_90d.values()),
            "sales_by_wh_90d": sales_by_wh_90d,
            "sales_180d": sum(float(value or 0) for value in sales_by_wh_180d.values()),
            "sales_by_wh_180d": sales_by_wh_180d,
            "total_pending": sum(float(value or 0) for value in pending_by_wh.values()),
            "pending_by_wh": pending_by_wh,
            "pending_orders": pending_orders,
            "orderpoints_by_wh": orderpoints_by_wh,
            "abc_by_wh": abc_by_wh,
            "sale_price_by_wh": sale_price_by_wh,
            "revenue_30d": sum(float(value or 0) for value in revenue_by_wh.values()),
            "revenue_90d": sum(float(value or 0) for value in revenue_by_wh_90d.values()),
            "revenue_180d": sum(float(value or 0) for value in revenue_by_wh_180d.values()),
            "revenue_by_wh": revenue_by_wh,
            "revenue_by_wh_90d": revenue_by_wh_90d,
            "revenue_by_wh_180d": revenue_by_wh_180d,
        })

    filtered_global_stats = {
        "pending": sum(1 for product in filtered_products if float(product.get("total_pending") or 0) > 0),
        "out_of_stock": sum(1 for product in filtered_products if float(product.get("total_stock") or 0) <= 0),
    }

    return {
        **payload,
        "warehouses": allowed_warehouses,
        "products": filtered_products,
        "global_stats": filtered_global_stats,
        "_allowed_warehouse_names": allowed_names,
    }

# Initialize user data with defaults if empty
_user_profiles = load_user_data()
profiles_changed = False
for user in VALID_USERS:
    expected_access = get_default_warehouse_access_for_user(user)
    if user not in _user_profiles:
        _user_profiles[user] = {
            "username": user,
            "avatar": None,
            "password": VALID_USERS[user],
            "warehouse_access": expected_access,
        }
        profiles_changed = True
        continue

    original_profile = dict(_user_profiles[user])
    _user_profiles[user] = ensure_profile_defaults(user, _user_profiles[user])
    if "password" not in _user_profiles[user]:
        _user_profiles[user]["password"] = VALID_USERS[user]
    elif _user_profiles[user]["password"] != original_profile.get("password"):
        pass

    if _user_profiles[user] != original_profile:
        profiles_changed = True

if profiles_changed:
    save_user_data(_user_profiles)

# Restore next_sync from cache if available to persist timer across restarts
if os.path.exists(CACHE_FILE):
    try:
        with open(CACHE_FILE, "r") as f:
            cdata = json.load(f)
            _next_sync_time = cdata.get("next_sync")
            # If next sync is in the past, reset it (auto-sync will pick it up)
            if _next_sync_time:
                ns = datetime.fromisoformat(_next_sync_time)
                if ns < now_local():
                    _next_sync_time = None
    except: pass

def load_provider_origins():
    origins = {}
    root_dir = os.path.dirname(BASE_DIR)
    preferred_csv = os.path.join(root_dir, "nombresjiji.csv")
    fallback_csv = os.path.join(root_dir, "clasificacion proveedores.csv")
    csv_path = preferred_csv if os.path.exists(preferred_csv) else fallback_csv
    if os.path.exists(csv_path):
        try:
            import csv
            with open(csv_path, mode='r', encoding='utf-8-sig', newline='') as f:
                reader = csv.reader(f, delimiter=';')
                for row in reader:
                    if len(row) >= 2:
                        provider = row[0].strip()
                        origin = row[1].strip()
                        if not provider or provider.upper() == "PROVEEDOR":
                            continue
                        origins[provider.upper()] = origin
        except Exception as e:
            logger.error(f"Error loading provider origins from {csv_path}: {e}")
    return origins


def load_provider_abc():
    abc_path = os.path.join(BASE_DIR, "clasificacion_proveedores_abc.json")
    if not os.path.exists(abc_path):
        return {}
    try:
        with open(abc_path, "r", encoding="utf-8") as f:
            return {str(k).strip().upper(): str(v).strip().upper() for k, v in json.load(f).items()}
    except Exception as e:
        logger.error(f"Error loading provider ABC classification from {abc_path}: {e}")
        return {}


def is_internal_supplier_name(name: str) -> bool:
    upper = (name or "").strip().upper()
    # Normalize to catch "Andy's" with "ANDYS" and handle different apostrophes
    normalized = upper.replace("'", "").replace("’", "").replace("`", "")
    internal_tokens = (
        "NUBA",
        "ANDYS",
        "YAM YAM",
        "ALMACEN",
        "INVENTARIO",
        "PISO",
        "BODEGA",
        "DEPOSITO",
        "ADAPTIA",
        "EXPANDIA",
        "TIENDA",
        "SUCURSAL",
    )
    return any(token in normalized for token in internal_tokens)



def is_store_fallback_supplier(name: str) -> bool:
    upper = (name or "").strip().upper()
    return "ANDY" in upper and ("STORE" in upper or "TIENDA" in upper or "SRL" in upper)


def pick_best_supplier(product: dict, supplier_map: dict):
    seller_ids = product.get("seller_ids") or []
    if not seller_ids:
        return None

    product_id = product.get("id")
    tmpl_value = product.get("product_tmpl_id")
    product_tmpl_id = tmpl_value[0] if isinstance(tmpl_value, list) else tmpl_value
    ranked = []

    for sid in seller_ids:
        supplier = supplier_map.get(sid)
        if not supplier:
            continue

        supplier_product_id = supplier.get("product_id")
        supplier_tmpl_id = supplier.get("product_tmpl_id")

        if supplier_tmpl_id and product_tmpl_id and supplier_tmpl_id != product_tmpl_id:
            continue

        # Odoo can surface supplierinfo lines from sibling variants of the same template
        # in the Purchase tab. Keep those as candidates, but rank them below exact matches.
        if supplier_product_id == product_id:
            specificity_rank = 0
        elif supplier_tmpl_id and product_tmpl_id and supplier_tmpl_id == product_tmpl_id:
            specificity_rank = 1 if not supplier_product_id else 2
        elif supplier_product_id:
            continue
        else:
            specificity_rank = 3

        name = supplier.get("name", "")
        penalty_rank = 0
        if is_internal_supplier_name(name):
            penalty_rank += 2000
        if is_store_fallback_supplier(name):
            penalty_rank += 1000

        ranked.append((penalty_rank + specificity_rank, sid, supplier))

    if not ranked:
        return None

    ranked.sort(key=lambda item: (item[0], item[1]))
    return ranked[0][2]

class OdooClient:
    def __init__(self):
        self.session = requests.Session()
        # Increase pool size for concurrent tasks
        adapter = requests.adapters.HTTPAdapter(pool_connections=20, pool_maxsize=20)
        self.session.mount("http://", adapter)
        self.session.mount("https://", adapter)
        self.url = ODOO_URL

    def authenticate(self):
        try:
            payload = {
                "jsonrpc": "2.0",
                "params": {
                    "db": ODOO_DB,
                    "login": ODOO_USER,
                    "password": ODOO_PASS
                }
            }
            response = self.session.post(f"{self.url}/web/session/authenticate", json=payload, timeout=20)
            result = response.json()
            if result.get("error"):
                logger.error(f"Odoo Auth Error: {result['error']}")
                return False
            return True
        except Exception as e:
            logger.error(f"Odoo Connection Error: {e}")
            return False

    def call_kw(self, model, method, args=None, kwargs=None):
        payload = {
            "jsonrpc": "2.0",
            "method": "call",
            "params": {
                "model": model,
                "method": method,
                "args": args or [],
                "kwargs": kwargs or {}
            },
            "id": 1
        }
        # P0-2: instrumentación de duración/tamaño/estado por llamada. NUNCA se loguean
        # args/kwargs (pueden contener dominios de negocio) ni credenciales. El resultado
        # y la excepción se propagan exactamente igual que antes (mismo comportamiento).
        t0 = time.time()
        status = "OK"
        result_size = None
        try:
            response = self.session.post(f"{self.url}/web/dataset/call_kw", json=payload, timeout=120)
            data = response.json()
            if data.get("error"):
                status = "ERROR"
            result = data.get("result")
            if isinstance(result, (list, dict)):
                result_size = len(result)
            return result
        except Exception:
            status = "ERROR"
            raise
        finally:
            _log_odoo_call(model, method, round(time.time() - t0, 3), result_size, status, _sync_cycle_id)


def resolve_company_context(client, company_keyword="ADAPTIA"):
    try:
        companies = client.call_kw(
            "res.company",
            "search_read",
            [[("name", "ilike", company_keyword)]],
            {"fields": ["id", "name"], "limit": 5},
        ) or []
    except Exception as e:
        logger.warning(f"No se pudo resolver compañía {company_keyword}: {e}")
        return None

    if not companies:
        logger.warning(f"No se encontró compañía para keyword={company_keyword}")
        return None

    company = companies[0]
    logger.info(f"Usando contexto de compañía para costos: {company['name']} (ID {company['id']})")
    return {
        "allowed_company_ids": [company["id"]],
        "company_id": company["id"],
        "force_company": company["id"],
    }

def calculate_abc_segments(data_dict, force_aa_threshold=None):
    """
    Clasifica productos en categorías ABC usando porcentaje acumulado (Pareto).
    - Ordena de MAYOR a MENOR ventas.
    - Calcula % individual y % acumulado SOLO sobre productos con ventas > 0.
    - Productos sin ventas reciben cat='' (sin categoría), igual que la fórmula Excel:
      =SI(G>=0; SI(cum%<=70%;"A"; SI(cum%<=85%;"B"; ...)); "")
    - Thresholds: <=70% A | <=85% B | <=95% C | <=100% D
    """
    if not data_dict:
        return {}

    # 1. Convertir a numérico
    all_items = [(pid, float(v or 0)) for pid, v in data_dict.items()]

    # 2. Separar activos (ventas > 0) e inactivos
    active_items = sorted(
        [(pid, val) for pid, val in all_items if val > 0.000001],
        key=lambda x: x[1],
        reverse=True  # Mayor a menor
    )
    inactive_pids = [pid for pid, val in all_items if val <= 0.000001]

    # 3. Productos sin ventas -> sin categoría ABC
    results = {pid: {'cat': '', 'part': 0, 'cum': 0} for pid in inactive_pids}

    if not active_items:
        return results

    # 4. Total SOLO de activos
    total_val = sum(val for _, val in active_items)
    if total_val <= 0:
        for pid, _ in active_items:
            results[pid] = {'cat': '', 'part': 0, 'cum': 0}
        return results

    # 5. Calcular % individual y % acumulado → clasificar
    cum_sum = 0
    for pid, val in active_items:
        cum_sum += val
        part = (val / total_val) * 100          # % individual
        cum_perc = (cum_sum / total_val) * 100  # % acumulado

        # Clasificar por % ACUMULADO (lógica Pareto)
        if cum_perc <= 70:
            cat = 'A'
        elif cum_perc <= 85:
            cat = 'B'
        elif cum_perc <= 95:
            cat = 'C'
        else:
            cat = 'D'

        # Override opcional por umbral absoluto
        if force_aa_threshold and val >= force_aa_threshold:
            cat = 'A'

        results[pid] = {'cat': cat, 'part': round(part, 4), 'cum': round(cum_perc, 4)}

    return results

def build_consolidated_abc_map(sales_by_wh, wh_ids):
    """ABC consolidado por SCOPE: ranquea Pareto sobre las ventas sumadas SOLO de las
    salas seleccionadas (no el ABC global de toda la empresa). Replica
    buildConsolidatedAbcMap del frontend (App.tsx), incluida la guardia anti-outlier
    que winsoriza dominadores (>25% del total). Umbrales idénticos a
    calculate_abc_segments: <=70 A | <=85 B | <=95 C | <=100 D.
    Productos sin ventas en el scope -> sin entrada (el caller decide el fallback).
    Devuelve {pid:int -> cat:str}."""
    # 1. Sumar ventas por producto sobre las salas del scope
    cons: dict = {}
    for wh_id in wh_ids:
        for pid, qty in (sales_by_wh.get(wh_id) or {}).items():
            cons[pid] = cons.get(pid, 0.0) + float(qty or 0)

    active = sorted(
        [[pid, val] for pid, val in cons.items() if val > 0.000001],
        key=lambda x: x[1], reverse=True
    )
    if not active:
        return {}

    # 2. Guardia anti-outlier (idéntica al frontend): si un producto supera el 25% del
    #    total del grupo, lo winsorizamos al valor del siguiente y recalculamos, hasta
    #    que nadie domine. Evita que un error de captura en Odoo mande todo el grupo a 'D'.
    DOMINANCE = 0.25
    for _ in range(5):
        if len(active) < 2:
            break
        t = sum(x[1] for x in active)
        if t <= 0:
            break
        j = next((idx for idx, x in enumerate(active) if x[1] / t <= DOMINANCE), -1)
        if j <= 0:
            break
        for k in range(j):
            active[k][1] = active[j][1]

    # 3. Pareto acumulado
    total = sum(x[1] for x in active)
    result: dict = {}
    if total <= 0:
        return result
    cum = 0.0
    for pid, val in active:
        cum += val
        pct = (cum / total) * 100
        result[pid] = 'A' if pct <= 70 else 'B' if pct <= 85 else 'C' if pct <= 95 else 'D'
    return result

def _xyz_letter(vals):
    """CV (coeficiente de variación) sobre los meses con actividad -> X/Y/Z.
    vals = cantidades por bucket mensual. Un solo mes con venta -> CV 0 -> X."""
    active = [x for x in vals if x > 0]
    n = len(active)
    if n < 1:
        return ''
    mean = sum(active) / n
    if mean <= 0:
        return ''
    var = sum((x - mean) ** 2 for x in active) / n  # poblacional (STDEV.P)
    cv = (var ** 0.5) / mean
    return 'X' if cv <= 0.25 else 'Y' if cv <= 0.6 else 'Z'

def build_consolidated_xyz_map(products_list, wh_ids):
    """XYZ consolidado por SCOPE: mismo criterio que build_consolidated_abc_map pero para
    variabilidad de demanda, sumando los 12 buckets mensuales de 'xyz_wh' (cache, claves de
    almacén en string) SOLO de las salas seleccionadas. Devuelve {pid:int -> 'X'|'Y'|'Z'|''}."""
    wh_keys = [str(w) for w in wh_ids]
    result = {}
    for p in products_list:
        xyz_wh = p.get("xyz_wh") or {}
        combined = [0] * 12
        for wk in wh_keys:
            arr = xyz_wh.get(wk)
            if arr:
                for i in range(min(12, len(arr))):
                    combined[i] += arr[i]
        pid = p.get("id")
        if pid:
            result[pid] = _xyz_letter(combined)
    return result

def _abc_letter_from_pct(pct):
    """Umbrales Excel sobre fracción 0-1 (col F/H/J/L de la hoja `abc`):
    <=0.70 A | <=0.85 B | <=0.95 C | <=1.0 D."""
    if pct <= 0.70: return 'A'
    if pct <= 0.85: return 'B'
    if pct <= 0.95: return 'C'
    return 'D'

def calculate_abc_excel(data_dict, nonpositive_to_worst=False):
    """ABC estilo Excel (hoja `abc` de 'nuba ventas pv-1.xlsx').

    % acumulado de cada item = suma de TODOS los valores >= al suyo / total positivo,
    replicando =SUMIFS(rango, ">="&valor, ">0") / SUMIF(">0"). Por eso los EMPATES
    comparten el mismo % (el peor del grupo), a diferencia del acumulado corriente de
    calculate_abc_segments. Umbrales 70/85/95/100 -> A/B/C/D.

    Valores <= 0 (fila presente en el pivote):
      - nonpositive_to_worst=True (columnas globales Subtotal/Margen del Excel): MAX(v,0)=0 ->
        el filtro ">0" suma todo el positivo -> % = 100% -> 'D'. pct=1.0. Esto replica
        exactamente que Subtotal=0 y Margen<=0 caen en la peor categoría, no en blanco.
      - nonpositive_to_worst=False (por-sala: 0 = "no vendió en esta sala"): cat='' y pct=1.0.

    Devuelve {pid: {'cat': str, 'pct': float}} con pct como fracción 0-1 (1.0 para
    inactivos), que el consolidado promedia.
    """
    if not data_dict:
        return {}
    items = [(pid, float(v or 0)) for pid, v in data_dict.items()]
    total = sum(v for _, v in items if v > 0)
    results = {}
    if total <= 0:
        for pid, v in items:
            results[pid] = {'cat': ('D' if (nonpositive_to_worst and v <= 0) else ''), 'pct': 1.0}
        return results

    # Positivos ordenados de mayor a menor; a cada bloque de empate se le asigna la suma
    # acumulada AL FINAL del bloque (= sum de todos los valores >= val).
    positives = sorted([(pid, v) for pid, v in items if v > 0],
                       key=lambda x: x[1], reverse=True)
    cum = 0.0
    i, n = 0, len(positives)
    while i < n:
        val = positives[i][1]
        j = i
        block = 0.0
        while j < n and positives[j][1] == val:
            block += positives[j][1]
            j += 1
        cum += block
        pct = cum / total
        cat = _abc_letter_from_pct(pct)
        for k in range(i, j):
            results[positives[k][0]] = {'cat': cat, 'pct': pct}
        i = j

    # No positivos (subtotal en 0, o margen <= 0): 'D' si el pivote los muestra (global),
    # '' si es un dataset por-sala donde 0 = "no vendió acá".
    for pid, v in items:
        if pid not in results:
            results[pid] = {'cat': ('D' if nonpositive_to_worst else ''), 'pct': 1.0}
    return results

def build_abc_consolidado(qty_res, rev_res, mrg_res):
    """CONSOLIDADO Excel (col L de la hoja `abc`): K = (%cantidad + %subtotal + %margen)/3,
    luego letra con los mismos umbrales. pct=1.0 si el pid falta en una métrica (sin venta
    en ella = 100% en el pivote). Solo se clasifica el producto si vendió (qty o ventas > 0);
    los inactivos quedan fuera (el caller asigna '')."""
    out = {}
    for pid in set(qty_res) | set(rev_res) | set(mrg_res):
        q = qty_res.get(pid)
        r = rev_res.get(pid)
        m = mrg_res.get(pid)
        # Activo = tuvo movimiento (cantidad o ventas positivas). Margen puede ser negativo.
        if not ((q and q['cat']) or (r and r['cat'])):
            continue
        pq = q['pct'] if q else 1.0
        pr = r['pct'] if r else 1.0
        pm = m['pct'] if m else 1.0
        out[pid] = _abc_letter_from_pct((pq + pr + pm) / 3.0)
    return out

def fetch_active_products_data():
    global _next_sync_time, _sync_cycle_id, _sync_cycle_started_at, _sync_stalled
    global _sync_phase, _sync_phase_started_at, _sync_cycle_peak_rss_start_kb
    global _completed_cycles_count, _idle_rss_kb_after_last_sync, _last_memory_release
    global _recycle_pending, _recycle_reason_pending

    # P0-1: el lock físico es la única guarda real. acquire(blocking=False) es atómico
    # a nivel de SO -> no hay ventana de carrera posible entre "chequear" y "tomar".
    if not _sync_lock.acquire(blocking=False):
        logger.warning("Sincronización ya está en curso (lock ocupado). Saltando.")
        return None

    # FASE 2: solo pasa a True justo antes del "Cache saved" final, cuando el ciclo
    # realmente terminó de escribir el cache con éxito. Se usa en el finally para NO
    # contar como completed_cycle un rechazo del pre-sync gate, una excepción a mitad
    # de camino, ni cualquier return temprano (ej. fallo de autenticación) — ninguno de
    # esos hizo el trabajo real de un ciclo.
    cycle_completed_ok = False

    # Todo lo que sigue a un acquire() exitoso vive DENTRO del try/finally: si cualquiera
    # de estas líneas de bookkeeping lanzara una excepción (ej. MemoryError bajo presión
    # de RAM, que es precisamente el escenario que nos ocupa), el lock igual se libera
    # en el finally — nunca queda tomado para siempre.
    try:
        _sync_cycle_id = uuid.uuid4().hex[:8]
        _sync_cycle_started_at = now_local().isoformat()
        _sync_stalled = False
        # Snapshot del pico HISTÓRICO del proceso al arrancar el ciclo, para poder
        # aproximar más abajo (en _record_sync_summary) cuánto pico nuevo aportó este
        # ciclo en particular — ru_maxrss por sí solo es acumulado de toda la vida del
        # proceso, no del ciclo.
        _sync_cycle_peak_rss_start_kb = _peak_rss_kb()

        # --- FASE 2: PRE-SYNC MEMORY GATE ---------------------------------------
        # Se evalúa ANTES de tocar Odoo (antes de instanciar OdooClient siquiera) y
        # con el lock YA tomado por este mismo hilo/llamado: como acquire(blocking=False)
        # ya rechazó arriba a cualquier otro caller concurrente (auto_sync_task, el
        # ?sync=true manual o el fallback sin cache), es físicamente imposible que dos
        # evaluaciones del gate pasen a la vez — solo puede haber un dueño del lock.
        _pre_sync_rss_kb = _rss_kb()
        _cache_usable_exists = os.path.exists(CACHE_FILE)
        if _pre_sync_rss_kb is not None and _pre_sync_rss_kb >= PRE_SYNC_RSS_LIMIT_KB:
            if _cache_usable_exists:
                logger.warning(
                    "[sync-preflight] recycle_required rss_kb=%s limit_kb=%s cycle_id=%s "
                    "— NO se inicia el cuerpo pesado ni ninguna llamada a Odoo en este "
                    "ciclo. Se solicita reciclado grácil; el próximo intento (scheduler "
                    "automático o el siguiente ?sync=true) correrá con RAM baja tras el "
                    "restart del proceso.",
                    _pre_sync_rss_kb, PRE_SYNC_RSS_LIMIT_KB, _sync_cycle_id,
                )
                # El lock sigue tomado por NOSOTROS en este instante -> request_recycle_when_safe
                # necesariamente difiere (marca _recycle_pending) en vez de actuar ya mismo;
                # el propio finally de este ciclo, después de soltar el lock, es quien
                # dispara el SIGTERM real. Así se reutiliza el mismo camino ya probado del
                # recycler post-sync en vez de duplicar lógica de terminar el proceso.
                request_recycle_when_safe(f"pre_sync_gate: rss_kb={_pre_sync_rss_kb} >= limit_kb={PRE_SYNC_RSS_LIMIT_KB}")
                return None
            else:
                # Excepción explícita: no existe NINGÚN cache utilizable en disco. Bloquear
                # acá dejaría al sistema sin poder servir jamás /api/products (y como
                # CACHE_FILE persiste en disco entre restarts, este caso solo ocurre en un
                # arranque desde cero real -por ejemplo un volumen nuevo-, nunca como
                # consecuencia de nuestro propio recycle). Se prioriza poder sincronizar
                # sobre respetar el gate.
                logger.warning(
                    "[sync-preflight] rss_kb=%s >= limit_kb=%s PERO no existe cache utilizable "
                    "en %s — se PERMITE igual este ciclo para no dejar el sistema sin datos ni "
                    "provocar un loop de reinicios. cycle_id=%s",
                    _pre_sync_rss_kb, PRE_SYNC_RSS_LIMIT_KB, CACHE_FILE, _sync_cycle_id,
                )

        set_sync_state(True, "inicio de fetch_active_products_data")
        _set_sync_phase("discovery")
        client = OdooClient()

        if not client.authenticate():
            logger.error("Failed to authenticate with Odoo")
            return None

        adaptia_company_context = resolve_company_context(client)

        # 1. Start discovery (Warehouses and internal location IDs)
        with concurrent.futures.ThreadPoolExecutor(max_workers=5) as executor:
            fut_wh = executor.submit(client.call_kw, "stock.warehouse", "search_read", [], {"fields": ["id", "name", "code", "lot_stock_id", "company_id"]})
            fut_loc_int = executor.submit(client.call_kw, "stock.location", "search_read", [[('usage', '=', 'internal')]], {"fields": ["id", "warehouse_id", "complete_name"]})
            fut_loc_cust = executor.submit(client.call_kw, "stock.location", "search", [[('usage', '=', 'customer')]])
            fut_loc_transit = executor.submit(client.call_kw, "stock.location", "search", [[('usage', '=', 'transit')]])
            fut_pts = executor.submit(client.call_kw, "stock.picking.type", "search_read", [], {"fields": ["id", "warehouse_id"]})
            fut_tags = executor.submit(client.call_kw, "product.tag", "search_read", [], {"fields": ["id", "name"]})

            warehouses = fut_wh.result() or []
            locations_int = fut_loc_int.result() or []
            customer_loc_ids = fut_loc_cust.result() or []
            transit_loc_ids = fut_loc_transit.result() or []
            pts = fut_pts.result() or []
            tags_res = fut_tags.result() or []
            
        tag_map = {t['id']: t['name'] for t in tags_res}
            
        logger.info(f"Discovery: WH={len(warehouses)}, LocInt={len(locations_int)}, LocCust={len(customer_loc_ids)}, PTs={len(pts)}")

        wh_map = {wh['id']: wh for wh in warehouses}
        # Improved Keyword Map: map 'ACHUMANI' -> wh_id
        wh_keywords = {}
        for wh_id, wh in wh_map.items():
            name = wh['name'].upper()
            # Extract distinctive part (after ANDYS)
            clean = name.replace("ANDYS", "").strip()
            if clean:
                wh_keywords[clean.split()[0]] = wh_id
            wh_keywords[wh['code'].upper()] = wh_id

        pt_to_wh = {}
        for pt in pts:
            if pt.get('warehouse_id'): 
                pt_to_wh[pt['id']] = pt['warehouse_id'][0]
            else:
                pt_name = pt.get('name', '').upper()
                # Try keyword matching (e.g., if 'ACHUMANI' is in 'PoS Orders Achumani')
                matched = False
                for kw, wh_id in wh_keywords.items():
                    if kw in pt_name:
                        pt_to_wh[pt['id']] = wh_id
                        matched = True
                        break
                if not matched:
                    # Fallback to prefix matching
                    for wh_id, wh in wh_map.items():
                        if wh['code'].upper() in pt_name:
                            pt_to_wh[pt['id']] = wh_id; break

        internal_loc_ids = [l['id'] for l in locations_int]
        # ATI-SYNC-OPT-003 (Fase 4): mismo criterio que ya usa _build_rotation_maps para
        # filtrar DESPUÉS de traer los datos — acá se arma antes, del mismo locations_int,
        # sin ninguna consulta extra a Odoo.
        existencias_loc_ids = [l['id'] for l in locations_int if "EXISTENCIAS" in (l.get('complete_name') or '').upper()]
        _existencias_loc_ids_set = set(existencias_loc_ids)
        loc_to_wh = {}
        for l in locations_int:
            if l.get('warehouse_id'): 
                loc_to_wh[l['id']] = l['warehouse_id'][0]
            else:
                l_name = l['complete_name'].upper()
                for kw, wh_id in wh_keywords.items():
                    if kw in l_name:
                        loc_to_wh[l['id']] = wh_id; break

        # ATI-SYNC-OPT-001: las 3 ventanas se truncan a medianoche (antes solo 30d lo
        # hacía) — evita diffs inexplicables de <1 día contra el sidecar diario, que
        # bucketea por día calendario.
        date_365_ago = (now_local() - timedelta(days=365)).replace(hour=0, minute=0, second=0).strftime('%Y-%m-%d %H:%M:%S')
        date_180_ago = (now_local() - timedelta(days=180)).replace(hour=0, minute=0, second=0).strftime('%Y-%m-%d %H:%M:%S')
        date_90_ago = (now_local() - timedelta(days=90)).replace(hour=0, minute=0, second=0).strftime('%Y-%m-%d %H:%M:%S')
        date_30_ago = (now_local() - timedelta(days=30)).replace(hour=0, minute=0, second=0).strftime('%Y-%m-%d %H:%M:%S')

        loc_names = {l['id']: l.get('complete_name', '') for l in locations_int}

        # Helper: build rotation maps from raw groups, then discard raw data
        def _build_rotation_maps(groups, loc_key='location_id'):
            rmap, rby_wh = {}, {}
            for g in groups:
                if not g.get('product_id') or not g.get(loc_key): continue
                pid, lid, qty = g['product_id'][0], g[loc_key][0], g.get('quantity') or 0

                loc_name = loc_names.get(lid, "").upper()
                if "EXISTENCIAS" not in loc_name: continue

                wh_id = loc_to_wh.get(lid)
                rmap[pid] = rmap.get(pid, 0) + qty
                if wh_id:
                    if pid not in rby_wh: rby_wh[pid] = {}
                    rby_wh[pid][wh_id] = rby_wh[pid].get(wh_id, 0) + qty
            return rmap, rby_wh

        # Devoluciones POS/cliente (customer -> internal). Se RESTAN de la rotación para
        # obtener venta NETA. Sin esto una venta reembolsada sigue contando como venta:
        # p.ej. POS N21/129501 tecleó 4.018.990 uds y las reembolsó 23 min después —
        # la pierna de venta inflaba la rotación a 4M y disparaba el ABC global a 'E'.
        # ATI-SYNC-OPT-003 (Fase 4): en "off"/"shadow" el domain servido sigue pidiendo
        # TODAS las ubicaciones internas (internal_loc_ids), igual que siempre — el filtro
        # a "Existencias" sigue pasando después, en _build_rotation_maps. Solo "on" acota
        # el domain mismo a existencias_loc_ids.
        _rotation_loc_ids = existencias_loc_ids if ROTATION_LOCATION_FILTER_MODE == "on" else internal_loc_ids
        # Corrección 2026-09-24: ver EXCLUDED_SALE_WAREHOUSE_NAMES/EXCLUDED_SALE_PARTNER_NAMES
        # más arriba — ALMACEN PISO 3 no debe aportar a "venta" (ni como origen ni como
        # destino de una devolución), y los despachos a Expandia (empresa hermana) tampoco.
        _wh_name_by_id = {wid: wh.get('name') for wid, wh in wh_map.items()}
        _rotation_loc_ids = _drop_excluded_sale_warehouse_locations(_rotation_loc_ids, loc_to_wh, _wh_name_by_id)
        _excluded_sale_partner_ids = _get_excluded_sale_partner_ids(client)
        _not_excluded_partner_clause = [('picking_id.partner_id.commercial_partner_id', 'not in', _excluded_sale_partner_ids)] if _excluded_sale_partner_ids else []
        ret_base_domain = [('state', '=', 'done'),
                           ('location_id', 'in', customer_loc_ids), ('location_dest_id', 'in', _rotation_loc_ids)] + _not_excluded_partner_clause
        def _fetch_returns_raw(date_from, pid_range=None):
            dom = [('date', '>=', date_from)] + ret_base_domain
            if pid_range:
                dom = dom + [('product_id', '>=', pid_range[0]), ('product_id', '<', pid_range[1])]
            try:
                return client.call_kw("stock.move.line", "read_group",
                    [dom,
                     ['product_id', 'location_dest_id', 'quantity:sum'],
                     ['product_id', 'location_dest_id']], {"lazy": False}) or []
            except Exception as e:
                logger.warning(f"Returns fetch failed: {e}")
                return []

        def _log_location_filter_shadow_diff(cycle_id, live_map, live_by_wh, ef_map, ef_by_wh):
            """ATI-SYNC-OPT-003 (Fase 4): compara, SOLO para la ventana 30d, el resultado
            servido (domain con internal_loc_ids + filtro por nombre post-fetch) contra uno
            recalculado acotando el domain mismo a existencias_loc_ids. Deberían ser
            idénticos — cualquier diff acá es una señal real de que acotar el domain en Odoo
            cambia qué filas vuelven (no solo cuántas), y ROTATION_LOCATION_FILTER_MODE=on
            no debe activarse hasta entenderlo. Puramente observabilidad, nunca decide qué
            se sirve."""
            diffs = []
            for pid in set(live_map) | set(ef_map):
                lv, ev = live_map.get(pid, 0.0), ef_map.get(pid, 0.0)
                d = round(ev - lv, 2)
                if abs(d) > 0.0001:
                    diffs.append((pid, lv, ev, d))
            diffs.sort(key=lambda x: abs(x[3]), reverse=True)
            entry = {
                "cycle_id": cycle_id, "window": "30d", "ts": now_local().isoformat(),
                "compared": len(set(live_map) | set(ef_map)),
                "diff_count": len(diffs), "worst_5": diffs[:5],
            }
            _location_filter_shadow_log.append(entry)
            if diffs:
                logger.warning(f"[location-filter-shadow] cycle={cycle_id} window=30d "
                                f"{len(diffs)} diffs entre domain-completo-post-filtrado y "
                                f"domain-acotado-a-existencias, peores={diffs[:3]} — "
                                f"NO activar ROTATION_LOCATION_FILTER_MODE=on todavía")
            else:
                logger.info(f"[location-filter-shadow] cycle={cycle_id} window=30d limpio, "
                            f"0 diffs ({entry['compared']} productos comparados)")

        def _net_returns(smap, sby_wh, ret_map, ret_by_wh):
            for pid, q in ret_map.items():
                if pid in smap: smap[pid] = max(0.0, smap[pid] - q)
            for pid, whd in ret_by_wh.items():
                tgt = sby_wh.get(pid)
                if not tgt: continue
                for wh, q in whd.items():
                    if wh in tgt: tgt[wh] = max(0.0, tgt[wh] - q)

        # --- ATI-SYNC-OPT-001: helpers para combinar sidecar diario (histórico) + "hoy"
        # en vivo, recortando a >=0 UNA sola vez al final (recortar dos veces sobrestima
        # ventas de productos con devoluciones históricas grandes). Solo se usan si
        # ROTATION_SIDECAR_MODE está en "shadow" u "on" — en "off" el bloque de abajo
        # nunca los llama y el comportamiento queda idéntico al de siempre.
        def _net_returns_raw(smap, sby_wh, ret_map, ret_by_wh):
            """Igual que _net_returns pero SIN recortar a >=0 (para poder sumar más
            términos antes del recorte final en _combine_rotation_window)."""
            for pid, q in ret_map.items():
                smap[pid] = smap.get(pid, 0.0) - q
            for pid, whd in ret_by_wh.items():
                tgt = sby_wh.setdefault(pid, {})
                for wh, q in whd.items():
                    tgt[wh] = tgt.get(wh, 0.0) - q

        def _combine_rotation_window(raw_sidecar_by_wh, today_map, today_by_wh):
            """raw_sidecar_by_wh: {pid_str: {wid_str: raw_net}} de
            _sales_from_daily_sidecar(clamp=False) — histórico hasta AYER.
            today_map/today_by_wh: {pid_int: raw_net} / {pid_int: {wid_int: raw_net}} de
            _fetch_rotation_raw/_fetch_returns_raw de HOY, ya netos vía _net_returns_raw.
            Devuelve (rotation_map, rotation_by_wh) con la MISMA forma (claves int, ya
            recortadas a >=0) que produce hoy _build_rotation_maps + _net_returns."""
            raw_sidecar_by_wh = raw_sidecar_by_wh or {}
            by_wh_raw: dict = {}
            global_raw: dict = {}
            for pid_str, whm in raw_sidecar_by_wh.items():
                pid = int(pid_str)
                for wid_str, v in whm.items():
                    wid = int(wid_str)
                    by_wh_raw.setdefault(pid, {})[wid] = by_wh_raw.get(pid, {}).get(wid, 0.0) + v
                    global_raw[pid] = global_raw.get(pid, 0.0) + v
            for pid, whd in today_by_wh.items():
                for wid, v in whd.items():
                    by_wh_raw.setdefault(pid, {})[wid] = by_wh_raw.get(pid, {}).get(wid, 0.0) + v
            for pid, v in today_map.items():
                global_raw[pid] = global_raw.get(pid, 0.0) + v

            rotation_by_wh: dict = {}
            for pid, whd in by_wh_raw.items():
                clamped = {wid: round(v, 2) for wid, v in whd.items() if v > 0.0001}
                if clamped:
                    rotation_by_wh[pid] = clamped
            rotation_map = {pid: round(v, 2) for pid, v in global_raw.items() if v > 0.0001}
            return rotation_map, rotation_by_wh

        def _log_rotation_shadow_diff(cycle_id, window_label, live_map, live_by_wh, shadow_map, shadow_by_wh):
            """Compara vivo vs. sidecar para UNA ventana (30/90/180d). Puramente
            observabilidad durante ROTATION_SIDECAR_MODE=shadow — nunca decide qué se
            sirve. Tolerancia: ruido de redondeo de hasta 0.5 unidades (suma de hasta 190
            buckets diarios con 2 decimales cada uno)."""
            ROUND_NOISE_ABS = 0.5
            diffs = []
            for pid in set(live_map) | set(shadow_map):
                lv, sv = live_map.get(pid, 0.0), shadow_map.get(pid, 0.0)
                d = round(sv - lv, 2)
                if abs(d) > 0.0001:
                    diffs.append((pid, lv, sv, d))
            diffs.sort(key=lambda x: abs(x[3]), reverse=True)
            material = [x for x in diffs if abs(x[3]) > ROUND_NOISE_ABS]
            entry = {
                "cycle_id": cycle_id, "window": window_label, "ts": now_local().isoformat(),
                "compared": len(set(live_map) | set(shadow_map)),
                "diff_count_total": len(diffs), "diff_count_material": len(material),
                "worst_5": diffs[:5],
            }
            _rotation_shadow_log.append(entry)
            if material:
                logger.warning(f"[rotation-shadow] cycle={cycle_id} window={window_label} "
                                f"{len(material)} diffs fuera de ruido de redondeo, peores={material[:3]}")
            else:
                logger.info(f"[rotation-shadow] cycle={cycle_id} window={window_label} limpio "
                            f"({len(diffs)} diffs de ruido de redondeo, 0 material)")

        def _log_xyz_shadow_diff(cycle_id, month_key, cached_by_wh, live_by_wh):
            """ATI-SYNC-OPT-002: compara lo que ya había en el cache de un mes CERRADO
            contra lo recién traído en vivo en modo shadow. Un mes cerrado no debería
            cambiar nunca — cualquier diff acá es o una corrección tardía real de Odoo
            (rara) o un bug a investigar antes de pasar a XYZ_CACHE_MODE=on."""
            diffs = []
            for wh_str in set(cached_by_wh) | set(live_by_wh):
                cached_pids = cached_by_wh.get(wh_str, {})
                live_pids = live_by_wh.get(wh_str, {})
                for pid_str in set(cached_pids) | set(live_pids):
                    cv, lv = cached_pids.get(pid_str, 0), live_pids.get(pid_str, 0)
                    if abs(cv - lv) > 0.0001:
                        diffs.append((wh_str, pid_str, cv, lv))
            entry = {
                "cycle_id": cycle_id, "month": month_key, "ts": now_local().isoformat(),
                "diff_count": len(diffs), "worst_5": diffs[:5],
            }
            _xyz_shadow_log.append(entry)
            if diffs:
                logger.warning(f"[xyz-shadow] cycle={cycle_id} mes={month_key} {len(diffs)} diffs "
                                f"contra el cache (mes cerrado no debería cambiar), ej={diffs[:3]}")
            else:
                logger.info(f"[xyz-shadow] cycle={cycle_id} mes={month_key} limpio, 0 diffs")

        # 2. PARALLEL Core Data — las 10 llamadas pesadas (rotación x3, devoluciones x3,
        # stock, POS value x3) se disparan juntas en un solo ThreadPoolExecutor en vez de
        # una por una. Antes iban secuenciales para limitar RAM, pero el host tiene ~40GB
        # libres de sobra para tener los 10 resultados crudos en memoria a la vez — el
        # cuello de botella real es la latencia de red/Odoo, no la memoria local.
        rot_base_domain = [('state', '=', 'done'),
                           ('location_dest_id', 'in', customer_loc_ids), ('location_id', 'in', _rotation_loc_ids)] + _not_excluded_partner_clause
        rg_fields = ['product_id', 'location_id', 'quantity:sum']
        rg_groupby = ['product_id', 'location_id']

        def _fetch_rotation_raw(date_from, pid_range=None):
            dom = [('date', '>=', date_from)] + rot_base_domain
            if pid_range:
                dom = dom + [('product_id', '>=', pid_range[0]), ('product_id', '<', pid_range[1])]
            try:
                return client.call_kw("stock.move.line", "read_group",
                    [dom, rg_fields, rg_groupby], {"lazy": False}) or []
            except Exception as e:
                logger.warning(f"Rotation fetch failed ({date_from}): {e}")
                return []

        # ATI-SYNC-OPT-003 (Fase 4): SOLO para ROTATION_LOCATION_FILTER_MODE="shadow" —
        # domain explícito a existencias_loc_ids, independiente de _rotation_loc_ids (que en
        # shadow sigue siendo internal_loc_ids para no tocar lo servido). Se usa nada más
        # para la ventana 30d, chunked igual que el fetch servido, para no duplicar el pico
        # de RAM de rotation completo (ver incidente 2026-08-31 en el plan de estabilidad).
        def _fetch_rotation_raw_ef(date_from, pid_range=None):
            dom = [('date', '>=', date_from), ('state', '=', 'done'),
                   ('location_dest_id', 'in', customer_loc_ids), ('location_id', 'in', existencias_loc_ids)]
            if pid_range:
                dom = dom + [('product_id', '>=', pid_range[0]), ('product_id', '<', pid_range[1])]
            try:
                return client.call_kw("stock.move.line", "read_group",
                    [dom, rg_fields, rg_groupby], {"lazy": False}) or []
            except Exception as e:
                logger.warning(f"[location-filter-shadow] Rotation fetch (existencias) failed ({date_from}): {e}")
                return []

        def _fetch_returns_raw_ef(date_from, pid_range=None):
            dom = [('date', '>=', date_from), ('state', '=', 'done'),
                   ('location_id', 'in', customer_loc_ids), ('location_dest_id', 'in', existencias_loc_ids)]
            if pid_range:
                dom = dom + [('product_id', '>=', pid_range[0]), ('product_id', '<', pid_range[1])]
            try:
                return client.call_kw("stock.move.line", "read_group",
                    [dom,
                     ['product_id', 'location_dest_id', 'quantity:sum'],
                     ['product_id', 'location_dest_id']], {"lazy": False}) or []
            except Exception as e:
                logger.warning(f"[location-filter-shadow] Returns fetch (existencias) failed ({date_from}): {e}")
                return []

        def _fetch_stock_raw(pid_range=None):
            dom = [('location_id', 'in', internal_loc_ids), ('quantity', '!=', 0)]
            if pid_range:
                dom = dom + [('product_id', '>=', pid_range[0]), ('product_id', '<', pid_range[1])]
            try:
                return client.call_kw("stock.quant", "read_group",
                    [dom,
                     ['product_id', 'location_id', 'quantity:sum'], ['product_id', 'location_id']], {"lazy": False}) or []
            except Exception as e:
                logger.warning(f"Stock data failed: {e}")
                return []

        # --- POS Value (Ventas $ + Margen) Global por ventana ---
        # Ventas = sum(price_subtotal_incl)  (= columna "Subtotal" del export POS "dpl Vnt").
        # Margen = sum(price_subtotal) - sum(total_cost). El campo pos.order.line.margin es
        #          computado NO-stored → no se puede sumar en read_group; se reconstruye así
        #          (margin = subtotal sin imp - costo total), ambos stored.
        def _fetch_pos_value_raw(date_from):
            try:
                return client.call_kw("pos.order.line", "read_group",
                    [[('order_id.date_order', '>=', date_from)],
                     ['product_id', 'price_subtotal_incl:sum', 'price_subtotal:sum', 'total_cost:sum'],
                     ['product_id']], {"lazy": False}) or []
            except Exception as e:
                logger.warning(f"POS value fetch failed for {date_from}: {e}")
                return []

        def _build_pos_value_maps(grp):
            vmap, mmap = {}, {}
            for g in grp:
                if not g.get('product_id'): continue
                pid = g['product_id'][0]
                vmap[pid] = g.get('price_subtotal_incl') or 0
                mmap[pid] = (g.get('price_subtotal') or 0) - (g.get('total_cost') or 0)
            return vmap, mmap

        _set_sync_phase("rotation")
        logger.info("Fetching Rotation 30/90/180d + Devoluciones + Stock + POS Value 30/90/180d (por etapas, memoria acotada)...")

        # ATI-SYNC-OPT-001: en shadow/on, arma la porción cacheada del sidecar diario
        # (histórico hasta AYER; "hoy" siempre se trae en vivo, nunca del sidecar, para
        # que ninguna venta del día quede invisible hasta el próximo rebuild del sidecar
        # cada 6h). sidecar_covered=False si el sidecar todavía no cubre la ventana
        # pedida (recién desplegado, sin 180d de historia aún) → cae al camino de
        # siempre sin arriesgar nada.
        sidecar_covered = False
        raw_30 = raw_90 = raw_180 = None
        today_start_str = now_local().replace(hour=0, minute=0, second=0).strftime('%Y-%m-%d %H:%M:%S')
        yesterday_day = (now_local() - timedelta(days=1)).strftime('%Y-%m-%d')
        if ROTATION_SIDECAR_MODE in ("shadow", "on"):
            raw_30 = _sales_from_daily_sidecar(date_30_ago[:10], yesterday_day, None, None, clamp=False)
            raw_90 = _sales_from_daily_sidecar(date_90_ago[:10], yesterday_day, None, None, clamp=False)
            raw_180 = _sales_from_daily_sidecar(date_180_ago[:10], yesterday_day, None, None, clamp=False)
            sidecar_covered = raw_30 is not None and raw_90 is not None and raw_180 is not None
        use_sidecar_serve = sidecar_covered and ROTATION_SIDECAR_MODE == "on"
        want_shadow_compare = sidecar_covered and ROTATION_SIDECAR_MODE == "shadow"

        # --- Reparación RAM 2026-09-01 / FASE 2-3-4 -----------------------------------
        # ANTES: las 10 consultas pesadas (rotación x3, devoluciones x3, stock, POS value
        # x3) se disparaban TODAS a la vez en un solo ThreadPoolExecutor(max_workers=10) y
        # recién se procesaban/liberaban DESPUÉS de que las 10 terminaran — eso mantenía
        # simultáneamente en RAM hasta 7 resultados RAW de stock.move.line/stock.quant
        # (decenas/cientos de miles de grupos cada uno: evidencia real
        # stock.move.line.read_group size=61754/86792/108883, stock.quant.read_group
        # size=89164), lo que hizo explotar el proceso a ~15GB RSS durante esta fase
        # (cycle=1f84d97a, cycle=f0d7ac53 murió acá con el límite de Docker en 10GB).
        #
        # AHORA: cada consulta pesada se trae, se transforma a mapa compacto y se libera
        # (del) el RAW ANTES de lanzar la siguiente — acotando el pico a como mucho 2
        # resultados RAW pesados en vuelo a la vez (una ventana rotación+devoluciones, que
        # comparten fecha y se procesan juntas de todos modos vía _net_returns). Las 3
        # ventanas (30/90/180d) SIGUEN siendo 3 llamadas independientes a Odoo — ninguna se
        # deriva de otra, mismo dominio/campos/groupby que antes, mismo resultado exacto;
        # solo cambia CUÁNDO se libera cada una. POS value (30/90/180d) es mucho más
        # liviano (~12k-17k grupos, agregado solo por producto — no por producto+ubicación)
        # y se mantiene concurrente, no fue el causante del pico.
        def _rot_mem_ckpt(step):
            logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step={step} rss_kb={_rss_kb()}")

        # --- Reparación RAM 2026-09-01 (segunda vuelta, ver informe): el fix de arriba
        # (no mantener 7 RAW simultáneos + no dejar Futures colgados) bajó el pico pero
        # NO fue suficiente por sí solo — cada consulta INDIVIDUAL de stock.move.line/
        # stock.quant sigue siendo enorme (61k-109k grupos con lazy:False, que además
        # incluye un `__domain` por grupo). Un ciclo de prueba real mostró RSS subiendo
        # 441MB -> 3.8GB -> 6.1GB -> 7.4GB -> 8.4GB pese a liberar bien entre ventanas:
        # cada fetch individual seguía siendo demasiado grande para que el allocator
        # recupere lo suficiente antes del siguiente. Solución: partir cada consulta
        # pesada en rangos de product_id y procesar/descartar cada tramo ANTES de pedir
        # el siguiente — MISMO dominio/campos/groupby que antes (los rangos son
        # disjuntos y agotan el mismo universo de productos), así que el resultado final
        # es matemáticamente idéntico a la consulta sin partir; solo cambia cuánto RAW
        # está vivo a la vez. Configurable por env para poder ajustar sin tocar código.
        ROTATION_PRODUCT_CHUNKS = max(1, int(os.environ.get("ROTATION_PRODUCT_CHUNKS", 4)))
        _pid_lo = _pid_hi = None
        if ROTATION_PRODUCT_CHUNKS > 1:
            try:
                _pid_lo_res = client.call_kw("product.product", "search", [[]], {"limit": 1, "order": "id asc"})
                _pid_hi_res = client.call_kw("product.product", "search", [[]], {"limit": 1, "order": "id desc"})
                _pid_lo = _pid_lo_res[0] if _pid_lo_res else None
                _pid_hi = _pid_hi_res[0] if _pid_hi_res else None
            except Exception as _e:
                logger.warning(f"No se pudo determinar el rango de product_id para chunking (se sigue sin partir): {_e}")

        def _product_id_ranges():
            """Rangos [lo, hi) que particionan TODO el universo de product_id posible —
            no se pierde ningún producto aunque la distribución real de IDs sea despareja
            (un rango sin productos simplemente devuelve una respuesta vacía, no es un error)."""
            if not ROTATION_PRODUCT_CHUNKS or ROTATION_PRODUCT_CHUNKS <= 1 or _pid_lo is None or _pid_hi is None or _pid_hi < _pid_lo:
                return [None]
            span = _pid_hi - _pid_lo + 1
            step = max(1, math.ceil(span / ROTATION_PRODUCT_CHUNKS))
            ranges = []
            lo = _pid_lo
            while lo <= _pid_hi:
                hi = min(lo + step, _pid_hi + 1)
                ranges.append((lo, hi))
                lo = hi
            return ranges or [None]

        _pid_ranges = _product_id_ranges()
        logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=chunking_plan rss_kb={_rss_kb()} chunks={len(_pid_ranges)} pid_range=({_pid_lo},{_pid_hi})")

        # --- Stock (stock.quant): el 4to dataset pesado, independiente de rotación/devoluciones.
        # Se procesa CHUNK A CHUNK e incrementalmente hacia stock_by_wh/products_with_internal_stock
        # (misma lógica exacta que antes tenía "--- Procesar stock ---" más abajo) — así el RAW de
        # cada tramo se descarta antes de pedir el siguiente, en vez de acumular las ~89k filas
        # completas en una sola lista antes de procesar nada.
        stock_by_wh = {}
        products_with_internal_stock = set()
        _stock_rows_total = 0
        _rot_mem_ckpt("stock_before")
        for _rng in _pid_ranges:
            _check_mid_cycle_abort("rotation")
            _stock_chunk = _fetch_stock_raw(_rng)
            _stock_rows_total += len(_stock_chunk)
            for g in _stock_chunk:
                if not g.get('product_id'): continue
                pid, lid, qty = g['product_id'][0], g['location_id'][0], g.get('quantity') or 0
                if qty > 0:
                    products_with_internal_stock.add(pid)
                loc_name = loc_names.get(lid, "").upper()
                if "EXISTENCIAS" not in loc_name: continue
                wh_id = loc_to_wh.get(lid)
                if wh_id:
                    if pid not in stock_by_wh: stock_by_wh[pid] = {}
                    stock_by_wh[pid][wh_id] = stock_by_wh[pid].get(wh_id, 0) + qty
            del _stock_chunk
        _check_mid_cycle_abort("rotation")
        logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=stock_received rss_kb={_rss_kb()} rows={_stock_rows_total}")
        _rel = _try_release_memory(_sync_cycle_id)
        logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=stock_released rss_kb={_rel.get('rss_kb_after_trim')}")

        if use_sidecar_serve:
            # Solo 2 llamadas pesadas en vez de 8: hoy rotación + hoy devoluciones (el
            # histórico 30/90/180d ya viene del sidecar en raw_30/90/180). POS value sigue
            # abajo, más liviano.
            _check_mid_cycle_abort("rotation")
            _rot_mem_ckpt("today_window_before")
            with concurrent.futures.ThreadPoolExecutor(max_workers=2) as _rot_ex:
                _fut_rot = _rot_ex.submit(_fetch_rotation_raw, today_start_str)
                _fut_ret = _rot_ex.submit(_fetch_returns_raw, today_start_str)
                today_rot_groups = _fut_rot.result()
                today_ret_groups = _fut_ret.result()
                # P0 (hallazgo real del ciclo de prueba, ver informe): un concurrent.futures.Future
                # sigue reteniendo internamente su resultado (._result) DESPUÉS de que .result()
                # ya lo devolvió — el `with` de arriba NO crea scope propio en Python, así que
                # _fut_rot/_fut_ret seguirían vivos como variables locales de la función hasta la
                # SIGUIENTE reasignación. Eso mantenía el RAW pesado retenido un ciclo entero de
                # más (gc.collect()/malloc_trim no liberaban nada: no era fragmentación, eran
                # referencias vivas de verdad). Se borran explícitamente ACÁ, apenas extraído el
                # resultado, para que el `del today_rot_groups/today_ret_groups` de abajo sea la
                # ÚLTIMA referencia y el objeto quede colectable de inmediato.
                del _fut_rot, _fut_ret
            _check_mid_cycle_abort("rotation")
            logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=today_window_received rss_kb={_rss_kb()} rows_rot={len(today_rot_groups)} rows_ret={len(today_ret_groups)}")
            today_map, today_by_wh = _build_rotation_maps(today_rot_groups); del today_rot_groups
            ret_today_map, ret_today_by_wh = _build_rotation_maps(today_ret_groups, loc_key='location_dest_id'); del today_ret_groups
            _net_returns_raw(today_map, today_by_wh, ret_today_map, ret_today_by_wh)
            del ret_today_map, ret_today_by_wh
            _rot_mem_ckpt("today_window_compacted")
            _rel = _try_release_memory(_sync_cycle_id)
            logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=today_window_released rss_kb={_rel.get('rss_kb_after_trim')}")
            rotation_map,     rotation_by_wh     = _combine_rotation_window(raw_30,  today_map, today_by_wh)
            rotation_map_90,  rotation_by_wh_90  = _combine_rotation_window(raw_90,  today_map, today_by_wh)
            rotation_map_180, rotation_by_wh_180 = _combine_rotation_window(raw_180, today_map, today_by_wh)
            logger.info(f"Rotation (sidecar ATI-SYNC-OPT-001): stock={_stock_rows_total} groups, "
                        f"today_rot pids={len(today_map)}")
        else:
            _window_specs = [("30d", date_30_ago), ("90d", date_90_ago), ("180d", date_180_ago)]
            _window_maps = {}
            for _label, _d_from in _window_specs:
                _rot_mem_ckpt(f"rotation{_label}_before")
                _rmap, _rby_wh = {}, {}
                _rows_rot_total = _rows_ret_total = 0
                for _rng in _pid_ranges:
                    _check_mid_cycle_abort("rotation")
                    with concurrent.futures.ThreadPoolExecutor(max_workers=2) as _rot_ex:
                        _fut_rot = _rot_ex.submit(_fetch_rotation_raw, _d_from, _rng)
                        _fut_ret = _rot_ex.submit(_fetch_returns_raw, _d_from, _rng)
                        _rot_groups = _fut_rot.result()
                        _ret_groups = _fut_ret.result()
                        # Ver comentario arriba (today_window): el Future retiene el RAW aunque ya
                        # se haya leído .result() — hay que borrarlo explícitamente, si no queda
                        # vivo hasta la reasignación de _fut_rot/_fut_ret en el SIGUIENTE tramo,
                        # solapando el pico del tramo anterior con el que recién empieza.
                        del _fut_rot, _fut_ret
                    _rows_rot_total += len(_rot_groups); _rows_ret_total += len(_ret_groups)

                    # --- Procesar rotación y netear devoluciones (comportamiento sin cambios,
                    # ahora por tramo de product_id en vez de en un solo lote) ---
                    _chunk_rmap, _chunk_rby_wh = _build_rotation_maps(_rot_groups); del _rot_groups
                    _net_returns(_chunk_rmap, _chunk_rby_wh, *_build_rotation_maps(_ret_groups, loc_key='location_dest_id')); del _ret_groups
                    # Los rangos de product_id son disjuntos -> ningún pid se repite entre
                    # tramos, así que mezclar con update() es exactamente igual a construir
                    # todo de una vez con el resultado completo sin partir.
                    _rmap.update(_chunk_rmap); _rby_wh.update(_chunk_rby_wh)
                    del _chunk_rmap, _chunk_rby_wh
                _check_mid_cycle_abort("rotation")
                logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=rotation{_label}_received rss_kb={_rss_kb()} rows_rot={_rows_rot_total} rows_ret={_rows_ret_total} chunks={len(_pid_ranges)}")
                _window_maps[_label] = (_rmap, _rby_wh)
                _rot_mem_ckpt(f"rotation{_label}_compacted")
                _rel = _try_release_memory(_sync_cycle_id)
                logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=rotation{_label}_released rss_kb={_rel.get('rss_kb_after_trim')}")

                # ATI-SYNC-OPT-003 (Fase 4): validación en shadow, SOLO ventana 30d (la más
                # barata) y chunked igual que arriba, para no repetir el patrón que causó el
                # incidente 2026-08-31 (duplicar una fase pesada completa en modo shadow).
                if _label == "30d" and ROTATION_LOCATION_FILTER_MODE == "shadow":
                    _check_mid_cycle_abort("rotation")
                    _rot_mem_ckpt("location_filter_shadow_30d_before")
                    _rmap_ef, _rby_wh_ef = {}, {}
                    for _rng in _pid_ranges:
                        _check_mid_cycle_abort("rotation")
                        with concurrent.futures.ThreadPoolExecutor(max_workers=2) as _ef_ex:
                            _fut_rot_ef = _ef_ex.submit(_fetch_rotation_raw_ef, _d_from, _rng)
                            _fut_ret_ef = _ef_ex.submit(_fetch_returns_raw_ef, _d_from, _rng)
                            _rot_groups_ef = _fut_rot_ef.result()
                            _ret_groups_ef = _fut_ret_ef.result()
                            del _fut_rot_ef, _fut_ret_ef
                        _chunk_rmap_ef, _chunk_rby_wh_ef = _build_rotation_maps(_rot_groups_ef); del _rot_groups_ef
                        _net_returns(_chunk_rmap_ef, _chunk_rby_wh_ef,
                                     *_build_rotation_maps(_ret_groups_ef, loc_key='location_dest_id')); del _ret_groups_ef
                        _rmap_ef.update(_chunk_rmap_ef); _rby_wh_ef.update(_chunk_rby_wh_ef)
                        del _chunk_rmap_ef, _chunk_rby_wh_ef
                    _log_location_filter_shadow_diff(_sync_cycle_id, _rmap, _rby_wh, _rmap_ef, _rby_wh_ef)
                    del _rmap_ef, _rby_wh_ef
                    _rel = _try_release_memory(_sync_cycle_id)
                    logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=location_filter_shadow_30d_released rss_kb={_rel.get('rss_kb_after_trim')}")

            rotation_map,     rotation_by_wh     = _window_maps["30d"]
            rotation_map_90,  rotation_by_wh_90  = _window_maps["90d"]
            rotation_map_180, rotation_by_wh_180 = _window_maps["180d"]
            del _window_maps
            logger.info(f"Rotation 30/90/180d done (por etapas, {len(_pid_ranges)} tramos c/u). Stock: {_stock_rows_total} groups")

            if want_shadow_compare:
                # 2 llamadas extra SOLO para poder comparar en shadow — no reemplazan nada
                # de lo que se sirve en este modo.
                _check_mid_cycle_abort("rotation")
                _rot_mem_ckpt("today_shadow_before")
                with concurrent.futures.ThreadPoolExecutor(max_workers=2) as _rot_ex:
                    _fut_rot = _rot_ex.submit(_fetch_rotation_raw, today_start_str)
                    _fut_ret = _rot_ex.submit(_fetch_returns_raw, today_start_str)
                    today_rot_groups = _fut_rot.result()
                    today_ret_groups = _fut_ret.result()
                    del _fut_rot, _fut_ret  # ver comentario en today_window / el loop de ventanas
                logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=today_shadow_received rss_kb={_rss_kb()} rows_rot={len(today_rot_groups)} rows_ret={len(today_ret_groups)}")
                today_map, today_by_wh = _build_rotation_maps(today_rot_groups); del today_rot_groups
                ret_today_map, ret_today_by_wh = _build_rotation_maps(today_ret_groups, loc_key='location_dest_id'); del today_ret_groups
                _net_returns_raw(today_map, today_by_wh, ret_today_map, ret_today_by_wh)
                del ret_today_map, ret_today_by_wh
                shadow_map_30,  shadow_by_wh_30  = _combine_rotation_window(raw_30,  today_map, today_by_wh)
                shadow_map_90,  shadow_by_wh_90  = _combine_rotation_window(raw_90,  today_map, today_by_wh)
                shadow_map_180, shadow_by_wh_180 = _combine_rotation_window(raw_180, today_map, today_by_wh)
                _log_rotation_shadow_diff(_sync_cycle_id, "30d",  rotation_map,     rotation_by_wh,     shadow_map_30,  shadow_by_wh_30)
                _log_rotation_shadow_diff(_sync_cycle_id, "90d",  rotation_map_90,  rotation_by_wh_90,  shadow_map_90,  shadow_by_wh_90)
                _log_rotation_shadow_diff(_sync_cycle_id, "180d", rotation_map_180, rotation_by_wh_180, shadow_map_180, shadow_by_wh_180)
                _rot_mem_ckpt("today_shadow_released")

        # --- POS Value (Ventas $ + Margen) 30/90/180d: livianas (~10-20k grupos c/u,
        # agregadas solo por producto) — se mantienen concurrentes como antes, no son las
        # que causaron el pico de RAM (evidencia: 12911/17444/15212 grupos vs. las
        # 61754-108883 de rotación/devoluciones/stock).
        _check_mid_cycle_abort("rotation")
        _rot_mem_ckpt("pos_value_before")
        with concurrent.futures.ThreadPoolExecutor(max_workers=3) as _pos_ex:
            fut_pos_30 = _pos_ex.submit(_fetch_pos_value_raw, date_30_ago)
            fut_pos_90 = _pos_ex.submit(_fetch_pos_value_raw, date_90_ago)
            fut_pos_180 = _pos_ex.submit(_fetch_pos_value_raw, date_180_ago)
            pos_groups_30 = fut_pos_30.result()
            pos_groups_90 = fut_pos_90.result()
            pos_groups_180 = fut_pos_180.result()
            del fut_pos_30, fut_pos_90, fut_pos_180  # ver comentario en today_window: el Future retiene el RAW
        logger.info(f"[sync-memory] cycle={_sync_cycle_id} phase=rotation step=pos_value_received rss_kb={_rss_kb()} rows={len(pos_groups_30)+len(pos_groups_90)+len(pos_groups_180)}")
        # pos_groups_30/90/180 se dejan RAW a propósito: la sección "--- Procesar POS
        # Value ---" de más abajo ya los consume y libera tal cual lo hacía antes.

        gc.collect()

        # --- Procesar stock ---
        # stock_by_wh / products_with_internal_stock ya se construyeron arriba, tramo a
        # tramo, junto con el fetch chunked de stock.quant (mismo criterio EXISTENCIAS/
        # qty>0 de siempre) — acá solo se marca el cambio de fase y se loguea el total.
        _set_sync_phase("stock")
        logger.info(f"Stock done: {_stock_rows_total} groups, {len(products_with_internal_stock)} productos con stock interno (incl. no-existencias)")
        gc.collect()
        # P1: malloc_trim a mitad de ciclo — acá es donde el pico transitorio de la fase
        # rotation (~14GB) sigue completo en RSS aunque los objetos ya estén liberados en
        # Python (del+gc.collect no devuelve memoria al SO por sí solos, ver _try_release_memory).
        _mid_release_stock = _try_release_memory(_sync_cycle_id)
        logger.info(f"[memory-release][mid-cycle:stock] rss_before={_mid_release_stock.get('rss_kb_before')} rss_after_trim={_mid_release_stock.get('rss_kb_after_trim')}")

        # --- Procesar POS Value ---
        revenue_map, margin_map = _build_pos_value_maps(pos_groups_30); del pos_groups_30
        revenue_map_90, margin_map_90 = _build_pos_value_maps(pos_groups_90); del pos_groups_90
        revenue_map_180, margin_map_180 = _build_pos_value_maps(pos_groups_180); del pos_groups_180
        logger.info(f"POS Value done: 30d={len(revenue_map)} pids, 90d={len(revenue_map_90)}, 180d={len(revenue_map_180)}")
        gc.collect()

        # --- XYZ: variabilidad de CANTIDAD por buckets mensuales POR SALA (método Excel) ---
        # Réplica de la hoja `xyz` de 'nuba ventas pv-1.xlsx':
        #   - métrica = Suma de Cantidad (unidades), NO monto.
        #   - 12 buckets MENSUALES CALENDARIO (bucket[0] = último mes YA CERRADO, excluye el
        #     mes en curso). Meses sin venta = ausentes (no cero).
        #   - CV = STDEV.P (poblacional, ÷n) / AVERAGE, ambos sobre los meses CON venta.
        #   - X <= 0.25 · Y <= 0.6 · Z. Igual que =IF(cv<=0.25,"X",IF(cv<=0.6,"Y","Z")).
        # Se trae por sala y mes para poder recalcular el XYZ sobre el subconjunto de salas
        # que el frontend muestra. El XYZ global se deriva sumando todas las salas por mes.
        _set_sync_phase("xyz")
        XYZ_MONTHS = 12
        logger.info("Fetching XYZ monthly buckets (per warehouse, qty, 12 calendar months)...")
        _now = now_local()

        def _shift_month(year, month, delta):
            idx = month - 1 + delta
            return year + idx // 12, idx % 12 + 1

        _xyz_ranges = []  # (i, d_from, d_to)
        for i in range(XYZ_MONTHS):
            # i=0 -> mes calendario anterior al actual (último cerrado); i=11 -> 12 meses atrás.
            # El mes en curso (incompleto) queda siempre excluido.
            y, m = _shift_month(_now.year, _now.month, -(i + 1))
            d_from_dt = datetime(y, m, 1)
            y2, m2 = _shift_month(y, m, 1)
            d_to_dt = datetime(y2, m2, 1)
            _xyz_ranges.append((i, d_from_dt.strftime('%Y-%m-%d %H:%M:%S'), d_to_dt.strftime('%Y-%m-%d %H:%M:%S')))

        def _fetch_xyz_wh(i, d_from, d_to, wh_id):
            d = [('order_id.date_order', '>=', d_from), ('order_id.date_order', '<', d_to),
                 ('order_id.picking_type_id.warehouse_id', '=', wh_id)]
            try:
                grp = client.call_kw("pos.order.line", "read_group",
                    [d, ['product_id', 'qty:sum'], ['product_id']], {"lazy": False}) or []
            except Exception as e:
                logger.warning(f"XYZ wh {wh_id} bucket {i} failed: {e}")
                grp = []
            return i, wh_id, grp

        # ATI-SYNC-OPT-002: mes i=0 (recién cerrado) SIEMPRE en vivo cada ciclo (barato:
        # 1/12 del total, y evita cualquier asiento tardío del cierre más reciente).
        # i=1..11 se sirven del cache si XYZ_CACHE_MODE="on" y ya están guardados; si
        # falta alguno (arranque en frío / hueco) se trae en vivo igual y se cachea,
        # autosanando. En "shadow" TODO se trae en vivo como siempre (cero cambio en lo
        # servido) y además se compara contra lo que ya hubiera en cache, sin usarlo.
        month_key_by_i = {i: df[:7] for (i, df, dt) in _xyz_ranges}
        use_xyz_cache = XYZ_CACHE_MODE in ("shadow", "on")
        xyz_cache_data = (_load_xyz_monthly_cache() if use_xyz_cache else None) or {"months": {}}

        live_ranges = []
        served_from_cache = set()
        for (i, df, dt) in _xyz_ranges:
            if i > 0 and XYZ_CACHE_MODE == "on" and month_key_by_i[i] in xyz_cache_data["months"]:
                served_from_cache.add(i)
            else:
                live_ranges.append((i, df, dt))

        # xyz_wh_by_pid[pid][wh_id] = [m0..m11] (m0 = más reciente), en unidades
        xyz_wh_by_pid = {}
        month_wh_groups = {}  # {i: {wh_id: raw_groups}} — solo para los meses traídos en vivo
        with concurrent.futures.ThreadPoolExecutor(max_workers=20) as _xyz_ex:
            _xyz_futs = [_xyz_ex.submit(_fetch_xyz_wh, i, df, dt, wh)
                         for (i, df, dt) in live_ranges for wh in wh_map]
            for fut in concurrent.futures.as_completed(_xyz_futs):
                i, wh_id, grp = fut.result()
                if use_xyz_cache:
                    month_wh_groups.setdefault(i, {})[wh_id] = grp
                for g in grp:
                    if not g.get('product_id'):
                        continue
                    pid = g['product_id'][0]
                    qty = g.get('qty') or 0
                    if not qty:
                        continue
                    wh_arr = xyz_wh_by_pid.setdefault(pid, {})
                    arr = wh_arr.get(wh_id)
                    if arr is None:
                        arr = [0.0] * XYZ_MONTHS
                        wh_arr[wh_id] = arr
                    arr[i] = qty

        # Meses servidos 100% desde cache (solo XYZ_CACHE_MODE="on"): rellenar desde ahí.
        for i in served_from_cache:
            by_wh = xyz_cache_data["months"][month_key_by_i[i]].get("by_wh", {})
            for wh_str, pidmap in by_wh.items():
                wh_id = int(wh_str)
                for pid_str, qty in pidmap.items():
                    if not qty:
                        continue
                    pid = int(pid_str)
                    wh_arr = xyz_wh_by_pid.setdefault(pid, {})
                    arr = wh_arr.get(wh_id)
                    if arr is None:
                        arr = [0.0] * XYZ_MONTHS
                        wh_arr[wh_id] = arr
                    arr[i] = qty

        # Guardar en cache cualquier mes i>=1 recién traído en vivo (self-heal/backfill).
        # El mes i=0 nunca se guarda: siempre se recalcula en vivo el próximo ciclo.
        if use_xyz_cache and month_wh_groups:
            dirty = False
            for i, whgroups in month_wh_groups.items():
                if i == 0:
                    continue
                mk = month_key_by_i[i]
                by_wh_new = {}
                for wh_id, grp in whgroups.items():
                    pidmap = {}
                    for g in grp:
                        if not g.get('product_id'):
                            continue
                        pid = g['product_id'][0]
                        qty = g.get('qty') or 0
                        if qty:
                            pidmap[str(pid)] = qty
                    by_wh_new[str(wh_id)] = pidmap
                if XYZ_CACHE_MODE == "shadow" and mk in xyz_cache_data["months"]:
                    _log_xyz_shadow_diff(_sync_cycle_id, mk, xyz_cache_data["months"][mk].get("by_wh", {}), by_wh_new)
                xyz_cache_data["months"][mk] = {"computed_at": now_local().isoformat(), "by_wh": by_wh_new}
                dirty = True
            if dirty:
                for k in sorted(xyz_cache_data["months"].keys(), reverse=True)[14:]:
                    del xyz_cache_data["months"][k]
                _save_xyz_monthly_cache(xyz_cache_data)

        # XYZ global: suma todas las salas por mes (consistente con ABC, que también es por-sala)
        xyz_buckets = [dict() for _ in range(XYZ_MONTHS)]
        for pid, wh_arr in xyz_wh_by_pid.items():
            for arr in wh_arr.values():
                for i in range(XYZ_MONTHS):
                    if arr[i]:
                        xyz_buckets[i][pid] = xyz_buckets[i].get(pid, 0) + arr[i]
        logger.info(f"XYZ per-warehouse buckets done (cache={XYZ_CACHE_MODE}, "
                    f"meses en vivo={len(live_ranges)}, desde cache={len(served_from_cache)})")
        gc.collect()

        # _xyz_letter es función de módulo (junto a build_consolidated_abc_map) para poder
        # reusarla desde /api/purchase-suggestion (XYZ selectivo por scope).

        # --- POS Revenue Per-Warehouse (30/90/180d): parallel ---
        # Necesario para filtrar el monto en Bs por sala (usuarios con acceso restringido,
        # p.ej. Carlos con ANDYS_YY_SALAS_ONLY) igual que ya se hace con sales_by_wh.
        _set_sync_phase("pos_revenue_wh")
        def _fetch_revenue_wh(wh_id, date_from):
            d = [('order_id.date_order', '>=', date_from), ('order_id.picking_type_id.warehouse_id', '=', wh_id)]
            try:
                return wh_id, (client.call_kw("pos.order.line", "read_group",
                    [d, ['product_id', 'price_subtotal_incl:sum'], ['product_id']], {"lazy": False}) or [])
            except Exception as e:
                logger.warning(f"POS Revenue for WH {wh_id} failed: {e}. Skipping.")
                return wh_id, []

        revenue_by_wh, revenue_by_wh_90, revenue_by_wh_180 = {}, {}, {}
        _rev_targets = [(revenue_by_wh, date_30_ago), (revenue_by_wh_90, date_90_ago), (revenue_by_wh_180, date_180_ago)]
        with concurrent.futures.ThreadPoolExecutor(max_workers=20) as _rev_ex:
            _rev_futs = {}
            for target_map, d_from in _rev_targets:
                for wh_id in wh_map:
                    fut = _rev_ex.submit(_fetch_revenue_wh, wh_id, d_from)
                    _rev_futs[fut] = target_map
            for fut in concurrent.futures.as_completed(_rev_futs):
                target_map = _rev_futs[fut]
                wh_id, wh_res = fut.result()
                for g in wh_res:
                    if not g.get('product_id'): continue
                    pid, rev = g['product_id'][0], g.get('price_subtotal_incl') or 0
                    if pid not in target_map: target_map[pid] = {}
                    target_map[pid][wh_id] = rev
        gc.collect()
        logger.info("POS Revenue per-warehouse (30/90/180d) done")

        # sales_map / sales_by_wh = rotation (physical moves to customer)
        sales_map = dict(rotation_map)
        sales_by_wh = {pid: dict(wh_dict) for pid, wh_dict in rotation_by_wh.items()}
        sales_map_90 = dict(rotation_map_90)
        sales_by_wh_90 = {pid: dict(wh_dict) for pid, wh_dict in rotation_by_wh_90.items()}
        sales_map_180 = dict(rotation_map_180)
        sales_by_wh_180 = {pid: dict(wh_dict) for pid, wh_dict in rotation_by_wh_180.items()}

        # 3.5 Purchase Orders (Pending RFQs) - Optimized with read_group for totals
        # Corrected 2026-09-16: "Pedido en Tránsito" debe contar solo lo que todavía NO es
        # una Orden de Compra confirmada (state='purchase'), es decir Solicitud de
        # Cotización (draft/sent) y Validación (to approve). Una vez que pasa a 'purchase'
        # ya se recepcionó (deja de estar "en tránsito" para este cálculo).
        _set_sync_phase("pending_po")
        logger.info("Fetching pending purchase orders (Last 30 days)...")
        po_line_domain = [
            ('state', 'in', ['draft', 'sent', 'to approve']),
            ('order_id.create_date', '>=', date_30_ago)
        ]
        po_domain_filter = [
            ('state', 'in', ['draft', 'sent', 'to approve']),
            ('create_date', '>=', date_30_ago)
        ]
        
        with concurrent.futures.ThreadPoolExecutor(max_workers=10) as executor:
            fut_po_global = executor.submit(client.call_kw, "purchase.order.line", "read_group",
                                           [po_line_domain, ['product_id', 'product_qty:sum', 'qty_received:sum'], ['product_id']], {"lazy": False})

            # Per-Warehouse PO totals
            # 2026-09-02: el groupby con ruta punteada (order_id.picking_type_id.warehouse_id)
            # no es confiable en esta versión de Odoo (ver notas del proyecto) — por eso
            # históricamente esto se resolvía con UNA consulta por sucursal (hasta 48,
            # compitiendo por 10 threads), varios minutos de la fase pending_po.
            # PENDING_PO_WH_MODE=shadow (default): agrega también por order_id (groupby
            # seguro, sin ruta punteada) en UNA sola consulta, resuelve sucursal en Python
            # vía pt_to_wh (mismo mapeo ya usado para las tooltips más abajo) y compara
            # contra el resultado de las 48 consultas — pero sigue sirviendo el resultado
            # viejo hasta confirmar que coinciden en varios ciclos reales.
            # PENDING_PO_WH_MODE=on: usa el resultado nuevo y SALTEA las 48 consultas.
            PENDING_PO_WH_MODE = os.environ.get("PENDING_PO_WH_MODE", "shadow").strip().lower()
            if PENDING_PO_WH_MODE not in ("off", "shadow", "on"):
                PENDING_PO_WH_MODE = "shadow"

            wh_po_futs = {}
            if PENDING_PO_WH_MODE != "on":
                for wh_id in wh_map:
                    d = po_line_domain + [('order_id.picking_type_id.warehouse_id', '=', wh_id)]
                    wh_po_futs[wh_id] = executor.submit(client.call_kw, "purchase.order.line", "read_group",
                                                         [d, ['product_id', 'product_qty:sum', 'qty_received:sum'], ['product_id']], {"lazy": False})

            fut_po_by_order = None
            if PENDING_PO_WH_MODE != "off":
                fut_po_by_order = executor.submit(client.call_kw, "purchase.order.line", "read_group",
                                                   [po_line_domain, ['product_id', 'order_id', 'product_qty:sum', 'qty_received:sum'], ['product_id', 'order_id']], {"lazy": False})

            # Still fetch a subset of individual lines for tooltip display (capped)
            fut_po_lines = executor.submit(client.call_kw, "purchase.order.line", "search_read",
                                         [po_line_domain],
                                         {"fields": ["product_id", "product_qty", "qty_received", "order_id", "date_planned"], "limit": 15000})

            # Panel de Órdenes de Compra: ventana de 365d (antes 30d — el panel prometía
            # "todas las órdenes desde Odoo" pero descartaba silenciosamente todo lo más
            # viejo, lo que además sesgaba el promedio de lead time por falta de muestra).
            fut_po_orders = executor.submit(client.call_kw, "purchase.order", "search_read",
                                          [[('create_date', '>=', date_365_ago)]],
                                          {"fields": ["id", "picking_type_id", "name", "partner_id", "state", "date_order", "date_approve", "create_date", "company_id", "user_id", "invoice_status", "receipt_status", "amount_total"]})

            # Panel lines: all states, full fields, for purchase-orders panel (served from cache).
            # Paginado con offset — a 365d el total supera el límite viejo de 50000 y
            # search_read lo truncaba en silencio (siempre por "id desc", o sea perdiendo
            # justo las órdenes más antiguas de la ventana).
            def _fetch_po_panel_lines_paginated(domain, page_size=20000):
                _fields = ["id", "order_id", "product_id", "product_qty", "qty_received",
                           "qty_invoiced", "price_unit", "price_subtotal", "price_total",
                           "date_planned", "name", "state"]
                _all, _offset = [], 0
                while True:
                    _batch = client.call_kw(
                        "purchase.order.line", "search_read", [domain],
                        {"fields": _fields, "order": "id desc", "limit": page_size, "offset": _offset}
                    ) or []
                    _all.extend(_batch)
                    if len(_batch) < page_size:
                        break
                    _offset += page_size
                return _all

            fut_po_panel_lines = executor.submit(_fetch_po_panel_lines_paginated,
                                                  [('order_id.create_date', '>=', date_365_ago)])

            fut_orderpoints = executor.submit(client.call_kw, "stock.warehouse.orderpoint", "search_read",
                                              [[('active', '=', True)]],
                                              {"fields": ["product_id", "warehouse_id", "location_id", "product_min_qty", "product_max_qty", "qty_multiple", "group_id", "route_id"]})

            # Última nota/corrida automática por producto y sucursal. En el historial de Odoo
            # una regla se identifica porque la ubicación "Desde" pertenece a Physical Locations.
            fut_last_rule_runs = executor.submit(
                client.call_kw,
                "stock.move.line", "read_group",
                [[('state', '=', 'done'),
                  ('location_id.complete_name', 'ilike', 'Physical Locations'),
                  ('location_dest_id', 'in', internal_loc_ids)],
                 ['product_id', 'location_dest_id', 'date:max'],
                 ['product_id', 'location_dest_id']],
                {"lazy": False},
            )

            # Traspasos inter-sala EN TRÁNSITO (2 pasos vía ubicación de tránsito real, usage='transit').
            # Incoming = product_uom_qty completo (no recibido hasta 'done'); no restar 'quantity' (reservado).
            _transit_states = ['assigned', 'confirmed', 'waiting', 'partially_available']
            fut_transit_dest = executor.submit(client.call_kw, "stock.move", "search_read",
                [[('state', 'in', _transit_states),
                  ('location_dest_id', 'in', internal_loc_ids), ('location_id', 'in', transit_loc_ids)]],
                {"fields": ["product_id", "location_dest_id", "move_orig_ids", "product_uom_qty"], "limit": 50000})
            fut_transit_direct = executor.submit(client.call_kw, "stock.move", "search_read",
                [[('picking_type_id.code', '=', 'internal'), ('state', 'in', _transit_states),
                  ('location_id', 'in', internal_loc_ids), ('location_dest_id', 'in', internal_loc_ids)]],
                {"fields": ["product_id", "location_id", "location_dest_id", "product_uom_qty"], "limit": 50000})

            po_global_groups = fut_po_global.result() or []
            po_lines = fut_po_lines.result() or []
            orders = fut_po_orders.result() or []
            po_panel_lines = fut_po_panel_lines.result() or []
            orderpoints = fut_orderpoints.result() or []
            last_rule_run_groups = fut_last_rule_runs.result() or []
            transit_dest_moves = fut_transit_dest.result() or []
            transit_direct_moves = fut_transit_direct.result() or []
            po_by_order_groups = fut_po_by_order.result() if fut_po_by_order is not None else None

        # Resolver sala origen vía move_orig_ids (enlace directo a la pata anterior, robusto).
        def _mv_loc_id(val):
            return val[0] if isinstance(val, (list, tuple)) and val else None
        _orig_ids = list({oid for m in transit_dest_moves for oid in (m.get('move_orig_ids') or [])})
        src_move_loc = {}  # {src_move_id: location_id}
        if _orig_ids:
            try:
                for i in range(0, len(_orig_ids), 5000):
                    chunk = _orig_ids[i:i + 5000]
                    for sm in (client.call_kw("stock.move", "read", [chunk], {"fields": ["location_id"]}) or []):
                        src_move_loc[sm['id']] = _mv_loc_id(sm.get('location_id'))
            except Exception as _e:
                logger.warning(f"Transit src (move_orig_ids) query failed: {_e}")
        
        po_details = {o['id']: o for o in orders}
        del orders  # _order_map en cache_write reusa po_details (mismo mapa) en vez de reconstruirlo

        last_rule_run_by_product = {}  # {pid: {wh_id: "YYYY-MM-DD HH:mm:ss"}}
        for group in last_rule_run_groups:
            if not group.get('product_id') or not group.get('location_dest_id') or not group.get('date'):
                continue
            pid = group['product_id'][0]
            dest_wh = loc_to_wh.get(group['location_dest_id'][0])
            if dest_wh is None:
                continue
            last_rule_run_by_product.setdefault(pid, {})[dest_wh] = group['date']
        del last_rule_run_groups
        _set_sync_phase("last_rule_runs")
        logger.info(f"Últimas corridas de regla: {len(last_rule_run_by_product)} productos")
        
        # Handle orderpoints
        orderpoints_by_product = {}
        for op in orderpoints:
            if not op.get('product_id'): continue
            pid = op['product_id'][0]
            
            wh_id = None
            if op.get('warehouse_id'):
                wh_id = op['warehouse_id'][0]
            elif op.get('location_id'):
                wh_id = loc_to_wh.get(op['location_id'][0])
                
            if not wh_id: continue
            
            new_max = op.get('product_max_qty') or 0
            
            if pid not in orderpoints_by_product:
                orderpoints_by_product[pid] = {}
                
            if wh_id in orderpoints_by_product[pid]:
                if new_max <= orderpoints_by_product[pid][wh_id]['max']:
                    continue
                    
            orderpoints_by_product[pid][wh_id] = {
                "min": op.get('product_min_qty') or 0,
                "max": new_max,
                "multiple": op.get('qty_multiple'),
                "route": op['route_id'][1] if op.get('route_id') else '',
                "group": op['group_id'][1] if op.get('group_id') else '',
            }
        del orderpoints


        # Aggregate PO Totals from read_groups
        pending_by_product = {}  # {pid: {wh_id: qty}}
        for wh_id, fut in wh_po_futs.items():
            wh_res = fut.result() or []
            for g in wh_res:
                if not g.get('product_id'): continue
                pid = g['product_id'][0]
                qty = (g.get('product_qty') or 0) - (g.get('qty_received') or 0)
                if qty <= 0.05: continue
                if pid not in pending_by_product: pending_by_product[pid] = {}
                pending_by_product[pid][wh_id] = qty

        # PENDING_PO_WH_MODE (ver arriba): mismo resultado que el loop de 48 consultas de
        # arriba, pero resolviendo sucursal en Python (order_id -> picking_type_id ->
        # warehouse_id, vía pt_to_wh, el mismo mapeo que ya usan las tooltips más abajo)
        # a partir de UNA sola consulta agrupada por ['product_id', 'order_id'] (groupby
        # seguro, sin ruta punteada).
        pending_by_product_new = {}  # {pid: {wh_id: qty}}
        if po_by_order_groups is not None:
            for g in po_by_order_groups:
                if not g.get('product_id') or not g.get('order_id'): continue
                pid = g['product_id'][0]
                oid = g['order_id'][0]
                po = po_details.get(oid)
                if not po or not po.get('picking_type_id'): continue
                wh_id = pt_to_wh.get(po['picking_type_id'][0])
                if not wh_id: continue
                qty = (g.get('product_qty') or 0) - (g.get('qty_received') or 0)
                if qty <= 0.05: continue
                if pid not in pending_by_product_new: pending_by_product_new[pid] = {}
                pending_by_product_new[pid][wh_id] = pending_by_product_new[pid].get(wh_id, 0) + qty

            if PENDING_PO_WH_MODE == "shadow":
                _mismatches = 0
                _pids_checked = 0
                for pid, old_by_wh in pending_by_product.items():
                    _pids_checked += 1
                    new_by_wh = pending_by_product_new.get(pid, {})
                    for wh_id, old_qty in old_by_wh.items():
                        if abs(new_by_wh.get(wh_id, 0) - old_qty) > 0.05:
                            _mismatches += 1
                logger.info(
                    f"[pending-po-shadow] productos_viejo={len(pending_by_product)} "
                    f"productos_nuevo={len(pending_by_product_new)} "
                    f"mismatches={_mismatches}/{_pids_checked}"
                )
            elif PENDING_PO_WH_MODE == "on":
                pending_by_product = pending_by_product_new
        del pending_by_product_new

        # Aggregate individual orders for tooltip (using the subset of lines fetched)
        pending_orders_by_product = {}  # {pid: [{order_name, qty, date, supplier}]}
        for l in po_lines:
            if not l.get('product_id'): continue
            pid = l['product_id'][0]
            qty = (l.get('product_qty') or 0) - (l.get('qty_received') or 0)
            if qty <= 0.05: continue
            
            oid = l['order_id'][0]
            if oid not in po_details: continue
            po = po_details[oid]
            
            if pid not in pending_orders_by_product: pending_orders_by_product[pid] = []
            
            wh_id = None
            if po.get('picking_type_id'):
                wh_id = pt_to_wh.get(po['picking_type_id'][0])
            
            pending_orders_by_product[pid].append({
                "order_name": po.get('name', ''),
                "qty": qty,
                "date_planned": l.get('date_planned', ''),
                "supplier": po.get('partner_id', [None, 'N/A'])[1] if po.get('partner_id') else 'N/A',
                "state": po.get('state', 'draft'),
                "warehouse_id": wh_id,
                "company_name": "EXPANDIA" if po.get('company_id') and "Expandia" in str(po['company_id']) else ("ANDYS" if po.get('company_id') and "Andy" in str(po['company_id']) else (str(po.get('company_id', [None, 'N/A'])[1]).split(' ')[0].upper())),
                "date_order": po.get('date_approve') or po.get('create_date') or ''
            })
        
        logger.info(f"Pending POs: Aggregated totals from {len(po_global_groups)} groups and {len(po_lines)} line details.")
        del po_lines, po_global_groups

        # 3.6 Traspasos inter-sala EN TRÁNSITO (entrante por sala + detalle Desde/Hasta)
        def _src_wh_of(dest_move):
            for oid in (dest_move.get('move_orig_ids') or []):
                wh = loc_to_wh.get(src_move_loc.get(oid))
                if wh is not None:
                    return wh
            return None

        transit_in_by_product = {}        # {pid: {wh_id: qty}}
        transit_transfers_by_product = {} # {pid: [{desde, hasta, qty}]}

        def _add_transit(pid, src_wh, dest_wh, qty):
            if qty <= 0.05 or dest_wh is None:
                return
            if pid not in transit_in_by_product:
                transit_in_by_product[pid] = {}
            transit_in_by_product[pid][dest_wh] = transit_in_by_product[pid].get(dest_wh, 0.0) + qty
            transit_transfers_by_product.setdefault(pid, []).append({
                "desde": (wh_map.get(src_wh) or {}).get('name', '—') if src_wh is not None else '—',
                "hasta": (wh_map.get(dest_wh) or {}).get('name', '—'),
                "qty": round(qty, 2),
            })

        for m in transit_dest_moves:
            if not m.get('product_id'):
                continue
            pid = m['product_id'][0]
            dest_wh = loc_to_wh.get(_mv_loc_id(m.get('location_dest_id')))
            qty = float(m.get('product_uom_qty') or 0)
            _add_transit(pid, _src_wh_of(m), dest_wh, qty)

        for m in transit_direct_moves:
            if not m.get('product_id'):
                continue
            pid = m['product_id'][0]
            src_wh = loc_to_wh.get(_mv_loc_id(m.get('location_id')))
            dest_wh = loc_to_wh.get(_mv_loc_id(m.get('location_dest_id')))
            if src_wh == dest_wh:
                continue
            qty = float(m.get('product_uom_qty') or 0)
            _add_transit(pid, src_wh, dest_wh, qty)

        logger.info(f"Traspasos en tránsito: {len(transit_in_by_product)} productos (dest={len(transit_dest_moves)}, src_moves={len(src_move_loc)}, direct={len(transit_direct_moves)})")
        del transit_dest_moves, transit_direct_moves
        # P1: malloc_trim a mitad de ciclo — acá es donde quedaban retenidos (nunca antes
        # liberados) los ~3GB de listas crudas de pending_po/last_rule_runs/transit.
        _mid_release_po = _try_release_memory(_sync_cycle_id)
        logger.info(f"[memory-release][mid-cycle:pending_po] rss_before={_mid_release_po.get('rss_kb_before')} rss_after_trim={_mid_release_po.get('rss_kb_after_trim')}")

        # 4. Product Details Fetch
        # INCLUIR productos con seller_ids aunque no tengan rotación/revenue/stock/pedidos
        products_with_seller = set()
        try:
            all_products_with_seller = client.call_kw("product.product", "search_read", 
                [[("seller_ids", "!=", False)]], 
                {"fields": ["id"], "limit": 100000})
            products_with_seller = set(p['id'] for p in all_products_with_seller if p.get('id'))
            logger.info(f"Found {len(products_with_seller)} products with seller_ids configured")
        except Exception as e:
            logger.warning(f"Could not fetch products with sellers: {e}")
        
        active_pids = list(set(
            list(rotation_map.keys()) +
            list(rotation_map_90.keys()) +   # productos con venta solo en 90d
            list(rotation_map_180.keys()) +  # productos con venta solo en 180d
            list(revenue_map.keys()) +
            list(stock_by_wh.keys()) +
            list(pending_by_product.keys()) +
            list(transit_in_by_product.keys()) +  # productos con traspasos en tránsito
            list(products_with_seller) +  # Incluir todos los que tienen proveedor
            list(products_with_internal_stock)  # stock en Devol/Vencidos/etc → aparece con stock 0
        ))
        active_pids_set = set(active_pids)
        _set_sync_phase("product_details")
        logger.info(f"Fetching details for {len(active_pids)} unique products...")

        # 4.1 Pricelist items ("Precio Adicional") — mapped via explicit tariff rules first.
        # Fallback to fuzzy matching only if no explicit rule matched.
        price_by_wh_map = {}  # {product_id: {str(wh_id): price}}
        try:
            import re as _re

            # Strict normalizer for rule detection
            def _norm_key(s):
                if not s: return ""
                s = s.upper().strip()
                s = _re.sub(r"['\u2019\u0027]", '', s)
                return _re.sub(r"\s+", ' ', s).strip()

            # Loose normalizer for fuzzy fallback matching
            def _norm_loose(s):
                s = _norm_key(s)
                # Remove common filler words for better matching
                s = _re.sub(r"\b(BOB|SRL|PRECIOS|LISTA|DE|PARA|PREDETERMINADA)\b", ' ', s)
                return _re.sub(r"\s+", ' ', s).strip()

            # Pre-compute warehouse names/codes and groups used by tariff rules
            _wh_rows = []
            for wh in warehouses:
                _name = wh.get('name', '')
                _code = (wh.get('code') or '').upper().strip()
                if not _name: continue
                _wh_rows.append({
                    "id": wh["id"],
                    "name_raw": _name,
                    "name_key": _norm_key(_name),
                    "name_loose": _norm_loose(_name),
                    "code": _code,
                })

            def _is_yam_yam_wh(_wh):
                """Solo las 2 sucursales Yam Yam."""
                _name = _wh["name_key"]
                _code = _wh["code"]
                return "YAM YAM" in _name or _code in {"YYP", "YYS"}

            def _is_andys_wh(_wh):
                """Sucursales Andy's (no YamYam)."""
                _name = _wh["name_key"]
                _code = _wh["code"]
                return (("ANDYS" in _name) or _code in {"SM", "ACH", "OBR"}) and not _is_yam_yam_wh(_wh)

            def _is_prado_wh(_wh):
                """Solo Nuba Prado."""
                _name = _wh["name_key"]
                _code = _wh["code"]
                return "PRADO" in _name or _code == "NPRA"

            def _is_expandia_tariff_wh(_wh):
                """Tarifa Expandia: todo Santa Cruz = Megacenter, Cinebol, Multicine,
                Equipetrol, Beni, Ventura, Velarde SCZ, etc."""
                _name = _wh["name_key"]
                _code = _wh["code"]
                # Tokens que identifican una sucursal de Santa Cruz
                _scz_tokens = (
                    "MEGACENTER", "CINEBOL", "MULTICINE",
                    "SANTA CRUZ", "BENI", "EQUIPETROL",
                    "HAMACAS", "VENTURA", "VELARDE SCZ", " SCZ",
                )
                if any(tok in _name for tok in _scz_tokens):
                    return True
                # Códigos conocidos de sucursales SCZ
                _scz_codes = {
                    "SCZ", "SCVEN",
                    "NBEN", "NEQP", "NHAM", "NMC", "NCNB",
                    "ENMC", "ENCNB", "ENMUL", "ENBEN", "ENEQP",
                    "ENVEN", "ENVEL", "EALMV", "ENAME", "ENPM",
                    "ENCNS",
                }
                if _code in _scz_codes:
                    return True
                return False

            def _is_nuba_wh(_wh):
                """Sucursales Nuba (excluyendo Prado y Santa Cruz que se manejan aparte).
                NO usa startswith('N') genérico para evitar falsos positivos."""
                _name = _wh["name_key"]
                _code = _wh["code"]
                # Códigos explícitamente Nuba LPZ / CBBA
                _nuba_codes = {
                    "N21", "NAC", "NCENT", "NSOPO", "NCOM",
                    "NSHO", "NSUC", "N06",
                    "CBSMA",
                }
                # Aliases conocidos sin el prefijo "NUBA" en el nombre
                _nuba_name_aliases = ("SOPOCACHI", "ALMACEN CENTRAL")
                return (
                    ("NUBA" in _name)
                    or (_code in _nuba_codes)
                    or any(alias in _name for alias in _nuba_name_aliases)
                )

            _yam_yam_wh_ids    = {w["id"] for w in _wh_rows if _is_yam_yam_wh(w)}
            _andys_public_wh_ids = {w["id"] for w in _wh_rows if _is_andys_wh(w)}
            _prado_wh_ids      = {w["id"] for w in _wh_rows if _is_prado_wh(w)}
            _expandia_wh_ids   = {w["id"] for w in _wh_rows if _is_expandia_tariff_wh(w)}
            # Tarifa Nuba = Nuba LPZ/CBBA, excepto Prado y las de Santa Cruz (Expandia)
            _nuba_wh_ids = {
                w["id"] for w in _wh_rows
                if _is_nuba_wh(w)
                and w["id"] not in _prado_wh_ids
                and w["id"] not in _expandia_wh_ids
            }

            # ── Diagnostic logs: verificar mapeo de tarifas ──────────────────
            def _wh_names_for(ids):
                return sorted([w["name_raw"] for w in _wh_rows if w["id"] in ids])
            logger.info(f"[TARIFA] YAM YAM       ({len(_yam_yam_wh_ids)}): {_wh_names_for(_yam_yam_wh_ids)}")
            logger.info(f"[TARIFA] ANDYS PUBLICA  ({len(_andys_public_wh_ids)}): {_wh_names_for(_andys_public_wh_ids)}")
            logger.info(f"[TARIFA] NUBA PRADO     ({len(_prado_wh_ids)}): {_wh_names_for(_prado_wh_ids)}")
            logger.info(f"[TARIFA] EXPANDIA/SCZ   ({len(_expandia_wh_ids)}): {_wh_names_for(_expandia_wh_ids)}")
            logger.info(f"[TARIFA] NUBA (LPZ/CBBA)({len(_nuba_wh_ids)}): {_wh_names_for(_nuba_wh_ids)}")
            # Warehouses sin tarifa asignada (útil para detectar sucursales nuevas)
            _all_classified = _yam_yam_wh_ids | _andys_public_wh_ids | _prado_wh_ids | _expandia_wh_ids | _nuba_wh_ids
            _unclassified = [w["name_raw"] for w in _wh_rows if w["id"] not in _all_classified]
            if _unclassified:
                logger.warning(f"[TARIFA] SIN CLASIFICAR ({len(_unclassified)}): {sorted(_unclassified)}")

            # Pricelist-name rule mapping:
            # - YAM YAM      => las 2 sucursales Yam Yam
            # - Tarifa Publica => Andys
            # - Tarifa Prado  => solo Nuba Prado
            # - Tarifa Expandia => todo Santa Cruz (Megacenter, Cinebol, Multicine…)
            # - Tarifa Nuba   => todos los Nuba de LPZ/CBBA (excepto Prado y STC)
            def _target_wh_ids_from_tariff_name(_name_key):
                if not _name_key:
                    return set()

                # YAM YAM primero (antes que cualquier otra regla)
                if "YAM YAM" in _name_key:
                    return set(_yam_yam_wh_ids)

                if "TARIFA PUBLICA" in _name_key or ("PUBLICA" in _name_key and "NUBA" not in _name_key):
                    return set(_andys_public_wh_ids)

                # Prado antes de Nuba (para que "TARIFA PRADO" no sea capturada por NUBA)
                if "TARIFA PRADO" in _name_key or " PRADO" in f" {_name_key} ":
                    return set(_prado_wh_ids)

                if "TARIFA EXPANDIA" in _name_key or "EXPANDIA" in _name_key or any(token in _name_key for token in ["MEGACENTER", "CINEBOL", "MULTICINE", "SANTA CRUZ", "BENI", "EQUIPETROL", "HAMACAS", "VENTURA", "VELARDE SCZ"]):
                    return set(_expandia_wh_ids)

                if "TARIFA NUBA" in _name_key or (" NUBA" in f" {_name_key} "):
                    return set(_nuba_wh_ids)

                return set()

            # Pre-normalize all warehouse names (for fuzzy fallback only)
            _wh_norm = []
            for _wh in _wh_rows:
                _wh_norm.append((_wh["id"], _wh["name_loose"], _wh["name_raw"]))

            # Fetch POS configs
            _pos_configs = client.call_kw("pos.config", "search_read", [[]],
                {"fields": ["id", "name", "pricelist_id"]}) or []

            # Build pricelist_id → set(wh_id)
            _pl_to_wh_ids = {}
            for _pos in _pos_configs:
                _pl_data = _pos.get('pricelist_id')
                if not _pl_data:
                    continue
                _pl_id = _pl_data[0] if isinstance(_pl_data, list) else _pl_data
                _pl_name_key = _norm_key(_pl_data[1] if isinstance(_pl_data, list) else "")
                _pos_name_key = _norm_key(_pos['name'])

                # 1) Strict explicit tariff mapping based ONLY on Pricelist Name (User requested rules)
                _rule_wh_ids = _target_wh_ids_from_tariff_name(_pl_name_key)
                if _rule_wh_ids:
                    _pl_to_wh_ids.setdefault(_pl_id, set()).update(_rule_wh_ids)
                    continue

                # 2) If Pricelist name didn't match a rule, try POS name rule
                _pos_rule_wh_ids = _target_wh_ids_from_tariff_name(_pos_name_key)
                if _pos_rule_wh_ids:
                    _pl_to_wh_ids.setdefault(_pl_id, set()).update(_pos_rule_wh_ids)
                    continue

                # 3) Fuzzy fallback for legacy/unknown pricelist names
                _pl_name_norm = _norm_loose(_pl_data[1] if isinstance(_pl_data, list) else "")
                _pos_name_norm = _norm_loose(_pos['name'])

                for _wid, _wname_norm, _wname_orig in _wh_norm:
                    if not _wname_norm or len(_wname_norm) < 3: continue
                    # Match if Dashboard WH name is in POS name OR in Pricelist name
                    if _wname_norm in _pos_name_norm or _wname_norm in _pl_name_norm or \
                       _pos_name_norm in _wname_norm or _pl_name_norm in _wname_norm:
                        _pl_to_wh_ids.setdefault(_pl_id, set()).add(_wid)

            # Log mapping for transparency
            for _pl_id, _wh_ids in _pl_to_wh_ids.items():
                _wh_names = [w['name'] for w in warehouses if w['id'] in _wh_ids]
                logger.info(f"Pricelist mapping: PL {_pl_id} matches warehouses: {_wh_names}")

            # Fetch fixed-price pricelist items
            _pl_items = client.call_kw("product.pricelist.item", "search_read",
                [[('compute_price', '=', 'fixed')]],
                {"fields": ["pricelist_id", "product_id", "fixed_price"],
                 "order": "write_date desc",
                 "limit": 200000}) or []

            _seen = set()
            for _item in _pl_items:
                _pl_data = _item.get('pricelist_id')
                if not _pl_data: continue
                _pl_id = _pl_data[0] if isinstance(_pl_data, list) else _pl_data
                _wh_ids = _pl_to_wh_ids.get(_pl_id)
                if not _wh_ids: continue

                _prod_data = _item.get('product_id')
                if not _prod_data: continue
                _pid = _prod_data[0] if isinstance(_prod_data, list) else _prod_data
                if _pid not in active_pids_set: continue

                if (_pid, _pl_id) in _seen: continue
                _seen.add((_pid, _pl_id))

                _fixed = _item.get('fixed_price') or 0
                if _fixed <= 0: continue

                if _pid not in price_by_wh_map:
                    price_by_wh_map[_pid] = {}
                for _wid in _wh_ids:
                    # Only apply if not already set by a more recent/specific rule
                    if str(_wid) not in price_by_wh_map[_pid]:
                        price_by_wh_map[_pid][str(_wid)] = round(float(_fixed), 2)

            logger.info(f"Pricelist items loaded: {len(price_by_wh_map)} products with specific prices")
        except Exception as _e:
            logger.warning(f"Could not load pricelist items: {_e}")
            price_by_wh_map = {}
        
        # Track prices from product fields (lst_price)
        list_prices = {}       # {pid: current_list_price from lst_price}
        
        # We'll use lst_price from product directly
        # and price_by_wh for warehouse-specific prices
        for _pid in active_pids_set:
            list_prices[_pid] = 0
        
        detail_products = []
        costs_map = {}
        
        # Use a local client for thread safety in threads/executors
        # Note: xmlrpc.client.ServerProxy is thread-safe for making calls, 
        # but creating a new one ensures clean state.
        
        with concurrent.futures.ThreadPoolExecutor(max_workers=10) as executor:
            fields = ["id", "display_name", "barcode", "default_code", "product_tmpl_id", "uom_package", "seller_ids", "standard_price", "lst_price", "type", "categ_id", "brand_id", "additional_product_tag_ids", "product_tag_ids", "active", "restrinct_warehouse_ids"]
            
            # Helper to create client per thread if needed, but ServerProxy is usually fine. 
            # We will just use the global client but catch errors better.
            def fetch_batch(b): 
                try:
                    base_rows = client.call_kw("product.product", "read", [b], {"fields": fields}) or []
                    adaptia_price_by_id = {}
                    if adaptia_company_context:
                        adaptia_rows = client.call_kw(
                            "product.product",
                            "read",
                            [b],
                            {"fields": ["id", "standard_price"], "context": adaptia_company_context},
                        ) or []
                        adaptia_price_by_id = {
                            row["id"]: round(float(row.get("standard_price") or 0), 2)
                            for row in adaptia_rows
                        }
                    for row in base_rows:
                        row["adaptia_standard_price"] = adaptia_price_by_id.get(row["id"], 0.0)
                    return base_rows
                except Exception as e:
                    logger.error(f"Batch fetch error: {e}")
                    return []

            batches = [active_pids[i:i+500] for i in range(0, len(active_pids), 500)] # Reduced batch size
            
            for i, res in enumerate(executor.map(fetch_batch, batches)):
                if i % 5 == 0: logger.info(f"Processed batch {i+1}/{len(batches)}")
                for p in (res or []):
                    detail_products.append(p)
                    costs_map[p['id']] = p.get('standard_price') or 0

            # Supplier names
            sel_ids = list(set([sid for p in detail_products for sid in (p.get('seller_ids') or [])]))
            supplier_map = {}
            price_history_by_pid: dict = {}          # pid → {price, prev_price, date}
            price_history_by_tmpl: dict = {}         # tmpl_id → {price, prev_price, date}
            price_history_by_partner_pid: dict = {}  # (partner_id, pid) → {price, prev_price, date}
            price_history_by_partner_tmpl: dict = {} # (partner_id, tmpl_id) → {price, prev_price, date}
            if sel_ids:
                def fetch_s(b):
                    return client.call_kw(
                        "product.supplierinfo",
                        "read",
                        [b],
                        {"fields": ["id", "partner_id", "product_id", "product_tmpl_id", "price", "price_old", "date_start", "write_date"]},
                    )
                s_res = []
                for res in executor.map(fetch_s, [sel_ids[i:i+1000] for i in range(0, len(sel_ids), 1000)]): s_res.extend(res or [])
                p_ids = list(set([s['partner_id'][0] for s in s_res if s.get('partner_id')]))
                p_name_m = {}
                def fetch_p(b): return client.call_kw("res.partner", "read", [b], {"fields": ["id", "name"]})
                for res in executor.map(fetch_p, [p_ids[i:i+1000] for i in range(0, len(p_ids), 1000)]):
                    for part in (res or []): p_name_m[part['id']] = part['name']

                # Sort records newest-first so the first entry = current, second = previous
                def _si_date(s):
                    d = s.get('date_start') or s.get('write_date') or ''
                    return str(d)[:10] if d else ''

                s_res_sorted = sorted(s_res, key=_si_date, reverse=True)

                for s in s_res_sorted:
                    product_id   = s['product_id'][0]   if s.get('product_id')   else None
                    product_tmpl_id = s['product_tmpl_id'][0] if s.get('product_tmpl_id') else None
                    price_val    = float(s.get('price') or 0)
                    # price_old = "Precio Anterior" nativo de Odoo. Es la fuente principal;
                    # si está vacío, se cae al método de records sucesivos (elif de abajo).
                    price_old_val = float(s.get('price_old') or 0)
                    date_val     = _si_date(s)

                    supplier_map[s['id']] = {
                        'name':            p_name_m.get(s['partner_id'][0], 'N/A') if s.get('partner_id') else 'N/A',
                        'partner_id':      s['partner_id'][0] if s.get('partner_id') else None,
                        'product_id':      product_id,
                        'product_tmpl_id': product_tmpl_id,
                        'price':           price_val,
                    }

                    partner_id = s['partner_id'][0] if s.get('partner_id') else None

                    # Build price history per product_id (global fallback)
                    if product_id:
                        if product_id not in price_history_by_pid:
                            price_history_by_pid[product_id] = {'price': price_val, 'prev_price': price_old_val, 'date': date_val}
                        elif price_history_by_pid[product_id]['prev_price'] == 0.0 and price_val != price_history_by_pid[product_id]['price']:
                            price_history_by_pid[product_id]['prev_price'] = price_val

                    # Build price history per template (global fallback)
                    if product_tmpl_id:
                        if product_tmpl_id not in price_history_by_tmpl:
                            price_history_by_tmpl[product_tmpl_id] = {'price': price_val, 'prev_price': price_old_val, 'date': date_val}
                        elif price_history_by_tmpl[product_tmpl_id]['prev_price'] == 0.0 and price_val != price_history_by_tmpl[product_tmpl_id]['price']:
                            price_history_by_tmpl[product_tmpl_id]['prev_price'] = price_val

                    # Build price history per (partner, product) — used to get best-supplier's own price
                    if partner_id and product_id:
                        key = (partner_id, product_id)
                        if key not in price_history_by_partner_pid:
                            price_history_by_partner_pid[key] = {'price': price_val, 'prev_price': price_old_val, 'date': date_val}
                        elif price_history_by_partner_pid[key]['prev_price'] == 0.0 and price_val != price_history_by_partner_pid[key]['price']:
                            price_history_by_partner_pid[key]['prev_price'] = price_val
                    if partner_id and product_tmpl_id:
                        key = (partner_id, product_tmpl_id)
                        if key not in price_history_by_partner_tmpl:
                            price_history_by_partner_tmpl[key] = {'price': price_val, 'prev_price': price_old_val, 'date': date_val}
                        elif price_history_by_partner_tmpl[key]['prev_price'] == 0.0 and price_val != price_history_by_partner_tmpl[key]['price']:
                            price_history_by_partner_tmpl[key]['prev_price'] = price_val

        # 5. ABC Global y por Sucursal — MÉTODO EXCEL (hoja `abc` de nuba ventas pv-1.xlsx).
        # % acumulado = SUMIFS(valores >= el mío)/total positivo (empates iguales), 3 métricas:
        #   ROT = Suma de Cantidad (rotación) · VENT = Suma de Subtotal · MRG = Suma de Margen.
        # El ABC global mostrado = CONSOLIDADO = promedio de los 3 % acumulados -> letra.
        _set_sync_phase("abc")
        abc_rot_g = calculate_abc_excel(rotation_map)
        abc_rev_g = calculate_abc_excel(revenue_map, nonpositive_to_worst=True)
        abc_mrg_g = calculate_abc_excel(margin_map, nonpositive_to_worst=True)
        # Por ventana: cada métrica se ranquea con su propio mapa 90d/180d.
        abc_rot_g_90  = calculate_abc_excel(rotation_map_90)
        abc_rot_g_180 = calculate_abc_excel(rotation_map_180)
        abc_ventas_g     = abc_rev_g
        abc_ventas_g_90  = calculate_abc_excel(revenue_map_90, nonpositive_to_worst=True)
        abc_ventas_g_180 = calculate_abc_excel(revenue_map_180, nonpositive_to_worst=True)
        abc_margen_g     = abc_mrg_g
        abc_margen_g_90  = calculate_abc_excel(margin_map_90, nonpositive_to_worst=True)
        abc_margen_g_180 = calculate_abc_excel(margin_map_180, nonpositive_to_worst=True)
        # CONSOLIDADO por ventana (columna global `ABC`, col L del Excel):
        cons_g     = build_abc_consolidado(abc_rot_g, abc_rev_g, abc_mrg_g)
        cons_g_90  = build_abc_consolidado(abc_rot_g_90, abc_ventas_g_90, abc_margen_g_90)
        cons_g_180 = build_abc_consolidado(abc_rot_g_180, abc_ventas_g_180, abc_margen_g_180)
        abc_data = {}

        # Categoría global = CONSOLIDADO (Excel); rotation/revenue = columnas ROT/VENT.
        for pid in active_pids:
            abc_data[pid] = {
                "category": cons_g.get(pid, ''),   # '' para sin ventas; 'A'..'D' para activos
                "rotation": abc_rot_g.get(pid, {'cat': ''})['cat'],
                "revenue": abc_rev_g.get(pid, {'cat': ''})['cat'],
                "category_90d": cons_g_90.get(pid, ''),
                "category_180d": cons_g_180.get(pid, ''),
                "by_warehouse": {}
            }
        
        # Branch-specific best category
        all_wh_ids = set()
        for wh_stocks in stock_by_wh.values():
            for wh_id in wh_stocks: all_wh_ids.add(wh_id)
        for wh_dict in rotation_by_wh.values():
            for wh_id in wh_dict: all_wh_ids.add(wh_id)
        for wh_dict in rotation_by_wh_90.values():
            for wh_id in wh_dict: all_wh_ids.add(wh_id)
        for wh_dict in rotation_by_wh_180.values():
            for wh_id in wh_dict: all_wh_ids.add(wh_id)
        for wh_dict in revenue_by_wh.values():
            for wh_id in wh_dict: all_wh_ids.add(wh_id)

        cat_order = {'AA': 0, 'A': 1, 'B': 2, 'C': 3, 'D': 4, 'E': 5}
        # Pre-calculate products per warehouse to avoid O(N*M) loops
        pids_by_wh = {}
        for pid, whs in stock_by_wh.items():
            for wh_id in whs:
                if wh_id not in pids_by_wh: pids_by_wh[wh_id] = set()
                pids_by_wh[wh_id].add(pid)
        for pid, whv in rotation_by_wh.items():
            for wh_id in whv:
                if wh_id not in pids_by_wh: pids_by_wh[wh_id] = set()
                pids_by_wh[wh_id].add(pid)
        for pid, whv in rotation_by_wh_90.items():
            for wh_id in whv:
                if wh_id not in pids_by_wh: pids_by_wh[wh_id] = set()
                pids_by_wh[wh_id].add(pid)
        for pid, whv in rotation_by_wh_180.items():
            for wh_id in whv:
                if wh_id not in pids_by_wh: pids_by_wh[wh_id] = set()
                pids_by_wh[wh_id].add(pid)
        for pid, whv in revenue_by_wh.items():
            for wh_id in whv:
                if wh_id not in pids_by_wh: pids_by_wh[wh_id] = set()
                pids_by_wh[wh_id].add(pid)

        wh_processed = {}
        for wh_id in all_wh_ids:
            # Build dataset for this warehouse
            wh_pids = pids_by_wh.get(wh_id, set())

            # Solo incluir productos con ventas > 0 en el dataset para el cálculo ABC.
            # Productos con 0 ventas recibirán cat='' automáticamente desde calculate_abc_excel.
            rot_dat = {p: rotation_by_wh.get(p, {}).get(wh_id, 0) for p in wh_pids}
            rev_dat = {p: revenue_by_wh.get(p, {}).get(wh_id, 0) for p in wh_pids}
            rot_dat_90 = {p: rotation_by_wh_90.get(p, {}).get(wh_id, 0) for p in wh_pids}
            rot_dat_180 = {p: rotation_by_wh_180.get(p, {}).get(wh_id, 0) for p in wh_pids}

            s_rot = calculate_abc_excel(rot_dat)
            s_rev = calculate_abc_excel(rev_dat)
            s_rot_90 = calculate_abc_excel(rot_dat_90)
            s_rot_180 = calculate_abc_excel(rot_dat_180)

            c_aa, c_a = 0, 0
            for pid in wh_pids:
                if pid not in abc_data:
                    continue

                # Usar SOLO rotación (unidades) para ABC por sucursal
                cr = s_rot.get(pid, {'cat': ''})['cat']  # '' si no tiene ventas

                if cr == 'AA': c_aa += 1
                elif cr == 'A': c_a += 1

                # Solo guardamos los campos que consume el frontend (category / 90d / 180d).
                # rotation/revenue/val_rot/val_rev no se usan y inflaban el cache ~8MB.
                abc_data[pid]["by_warehouse"][str(wh_id)] = {
                    "category": cr,
                    "category_90d": s_rot_90.get(pid, {'cat': ''})['cat'],
                    "category_180d": s_rot_180.get(pid, {'cat': ''})['cat'],
                }
            logger.info(f"ABC Wh {wh_id}: Pids={len(wh_pids)}, AA={c_aa}, A={c_a}")
            wh_processed[wh_id] = {"AA": c_aa, "A": c_a}
        
        # Log global distribution summary
        total_aa = sum(v["AA"] for v in wh_processed.values())
        logger.info(f"ABC COMPLETE: Processed {len(all_wh_ids)} whs. Total AA in branches: {total_aa}")

        _set_sync_phase("final_assembly")
        provider_origins = load_provider_origins()
        provider_abc_map = load_provider_abc()
        final_products = []
        for p in detail_products:
            # NO descartar archivados acá: se mantienen en cache con "active": False y los
            # consumidores (endpoint /api/products, /api/purchase-suggestion) los excluyen
            # por defecto; el switch "Ver archivados" del frontend los revela bajo demanda.
            pid = p['id']
            sales_val = sales_map.get(pid, 0)
            rot_val = rotation_map.get(pid, 0)
            pending_val = float(sum(pending_by_product.get(pid, {}).values()))
            total_stock = float(sum(stock_by_wh.get(pid, {}).values()))
            sales_90d_val = float(sales_map_90.get(pid, 0))
            
            # Define activity: at least 1 sale in the last 30 days OR pending orders.
            # This results in the ~13.5k products expected by the user when switch is OFF.
            has_activity = sales_val > 0.001 or pending_val > 0.001
            
            clean_name = re.sub(r'\[.*?\]', '', p.get('display_name') or "").strip()
            provider, provider_id = "N/A", None
            sel = pick_best_supplier(p, supplier_map)
            supplier_price = None
            if sel:
                provider, provider_id = sel['name'], sel['partner_id']
                supplier_price = sel.get('price')

            origin = provider_origins.get(provider.strip().upper(), "N/A")
            provider_abc = provider_abc_map.get(provider.strip().upper(), "")

            # Fallback to Brand if provider is still internal or N/A
            # This helps when Odoo has no external supplier info but the brand is known (e.g. VV LOVE)
            if provider == "N/A" or is_internal_supplier_name(provider) or is_store_fallback_supplier(provider):
                brand_name = p['brand_id'][1] if isinstance(p.get('brand_id'), (list, tuple)) else None
                if brand_name and brand_name != "N/A" and not is_internal_supplier_name(brand_name):
                    provider = brand_name
                    # Try to get origin/ABC for the brand as well
                    origin = provider_origins.get(provider.strip().upper(), origin)
                    provider_abc = provider_abc_map.get(provider.strip().upper(), provider_abc)
            abc_item = abc_data.get(pid, {})
            
            adaptia_cost = round(float(p.get('adaptia_standard_price') or 0), 2)
            base_cost = round(float(p.get('standard_price') or 0), 2)
            if adaptia_cost > 0:
                cost_price = adaptia_cost
            elif base_cost > 0:
                cost_price = base_cost
            elif supplier_price is not None and float(supplier_price) > 0:
                cost_price = round(float(supplier_price), 2)
            else:
                cost_price = 0.0
                
            sale_price = round(float(p.get('lst_price') or 0), 2)

            # Price from best supplier first, then global fallback
            tmpl_id_val = (p.get('product_tmpl_id') or [0])[0] if isinstance(p.get('product_tmpl_id'), list) else (p.get('product_tmpl_id') or 0)
            ph = (
                (price_history_by_partner_pid.get((provider_id, pid)) if provider_id else None) or
                (price_history_by_partner_tmpl.get((provider_id, tmpl_id_val)) if provider_id else None) or
                price_history_by_pid.get(pid) or
                price_history_by_tmpl.get(tmpl_id_val) or
                {}
            )
            prev_list_price_val   = round(float(ph.get('prev_price', 0) or 0), 2)
            price_update_date_val = ph.get('date', '') or ''

            final_products.append({
                "id": pid, "barcode": p.get('barcode') or "", "name": clean_name, "provider": provider, "origen": origin, "provider_abc": provider_abc,
                "has_activity": has_activity,
                "total_stock": total_stock, "stock_by_wh": {str(k): float(v) for k, v in stock_by_wh.get(pid, {}).items()},
                "sales_30d": float(sales_val), "sales_30d_global": float(rotation_map.get(pid, 0)),
                "sales_by_wh": {str(wh): float(q) for wh, q in sales_by_wh.get(pid, {}).items() if q > 0.05},
                "sales_90d": float(sales_map_90.get(pid, 0)),
                "sales_by_wh_90d": {str(wh): float(q) for wh, q in sales_by_wh_90.get(pid, {}).items() if q > 0.05},
                "sales_180d": float(sales_map_180.get(pid, 0)),
                "sales_by_wh_180d": {str(wh): float(q) for wh, q in sales_by_wh_180.get(pid, {}).items() if q > 0.05},
                "total_pending": float(sum(pending_by_product.get(pid, {}).values())),
                "pending_by_wh": {str(wh): float(q) for wh, q in pending_by_product.get(pid, {}).items()},
                "pending_orders": pending_orders_by_product.get(pid, []),
                "transit_in_by_wh": {str(wh): float(q) for wh, q in transit_in_by_product.get(pid, {}).items()},
                "transit_transfers": transit_transfers_by_product.get(pid, []),
                "last_rule_run_by_wh": {str(wh): value for wh, value in last_rule_run_by_product.get(pid, {}).items()},
                # El análisis de reglas necesita todos los campos obligatorios de Odoo.
                "orderpoints_by_wh": {str(wh): {"min": val.get("min"), "max": val.get("max"), "multiple": val.get("multiple"), "route": val.get("route"), "group": val.get("group")} for wh, val in orderpoints_by_product.get(pid, {}).items()},
                "uom_package": p.get('uom_package') or 0,
                "default_code": p.get('default_code') or "",
                "product_tmpl_id": tmpl_id_val,
                # Sin categoría real (A/B/C/D) calculada -> ya no existe 'E' como clase.
                # Mismo criterio que el ABC-T en pantalla: D si tiene stock, '-' si no tiene nada.
                "abc_category": abc_item.get('category') or ('D' if total_stock > 0 else '-'),
                "abc_details": f"{abc_item.get('rotation') or '-'}/{abc_item.get('revenue') or '-'}",
                "abc_category_90d": abc_item.get('category_90d', ''), "abc_category_180d": abc_item.get('category_180d', ''),
                "abc_ventas": (abc_ventas_g.get(pid) or {}).get('cat', ''),
                "abc_ventas_90d": (abc_ventas_g_90.get(pid) or {}).get('cat', ''),
                "abc_ventas_180d": (abc_ventas_g_180.get(pid) or {}).get('cat', ''),
                "abc_margen": (abc_margen_g.get(pid) or {}).get('cat', ''),
                "abc_margen_90d": (abc_margen_g_90.get(pid) or {}).get('cat', ''),
                "abc_margen_180d": (abc_margen_g_180.get(pid) or {}).get('cat', ''),
                # Monto vendido en Bs (POS subtotal incl. impuestos), global por ventana.
                # Fuente = mismo revenue_map usado para el ABC Ventas $; sirve para totalizar
                # el monto en Bs al pie del Excel de exportación (fila "TOTAL").
                "revenue_30d": float(revenue_map.get(pid, 0)),
                "revenue_90d": float(revenue_map_90.get(pid, 0)),
                "revenue_180d": float(revenue_map_180.get(pid, 0)),
                # Igual, pero por sala: solo se usa para re-derivar el monto en Bs de usuarios
                # con acceso restringido (filter_cache_payload_for_access), p.ej. Carlos.
                "revenue_by_wh": {str(wh): float(v) for wh, v in revenue_by_wh.get(pid, {}).items()},
                "revenue_by_wh_90d": {str(wh): float(v) for wh, v in revenue_by_wh_90.get(pid, {}).items()},
                "revenue_by_wh_180d": {str(wh): float(v) for wh, v in revenue_by_wh_180.get(pid, {}).items()},
                "xyz_90d": _xyz_letter([xyz_buckets[i].get(pid, 0) for i in range(3)]),
                "xyz_180d": _xyz_letter([xyz_buckets[i].get(pid, 0) for i in range(6)]),
                # 12 meses = valor que iguala EXACTAMENTE la hoja `xyz` del Excel.
                "xyz_360d": _xyz_letter([xyz_buckets[i].get(pid, 0) for i in range(12)]),
                # Cantidad por sala y mes (12 buckets, m0=más reciente) para recalcular XYZ
                # sobre las salas mostradas en el frontend. Solo salas con venta (redondeado a int).
                "xyz_wh": {str(wh): [int(round(v)) for v in arr]
                           for wh, arr in xyz_wh_by_pid.get(pid, {}).items() if sum(arr) > 0.5},
                "abc_by_wh": abc_item.get("by_warehouse", {}), "type_name": p.get('type') or "consu",
                "category_name": p['categ_id'][1] if isinstance(p.get('categ_id'), (list, tuple)) else "N/A",
                "brand_name": p['brand_id'][1] if isinstance(p.get('brand_id'), (list, tuple)) else "N/A",
                "tags": [tag_map.get(tid) for tid in (list(set((p.get('additional_product_tag_ids') or []) + (p.get('product_tag_ids') or [])))) if tag_map.get(tid)],
                "cost_price": cost_price,
                "sale_price": sale_price,
                "list_price": round(float(ph.get('price', 0) or 0), 2),
                "prev_list_price": prev_list_price_val,
                "price_update_date": price_update_date_val,
                "sale_price_by_wh": {k: v for k, v in price_by_wh_map.get(pid, {}).items() if v != sale_price},
                "active": p.get('active', True),
                # "Restringir Almacenes" de Odoo (restrinct_warehouse_ids, product.product):
                # ids de almacén/sala donde este producto NO debería comprarse/reponerse.
                # Ver ati_purchase/models/stock_picking.py — action_replenish y
                # _get_orderpoint_domain excluyen justamente estos pares (producto, almacén).
                "restricted_warehouse_ids": p.get('restrinct_warehouse_ids') or [],
            })
            # If no tags, we could add 'Ninguno' here, but usually 'All' covers it. 
            # However, Odoo shows 'Ninguno', so let's add it if empty for better UX.
            if not final_products[-1]["tags"]:
                final_products[-1]["tags"] = ["Ninguno"]

        summary = {"rotation": {}, "revenue": {}}
        for i in abc_rot_g.values(): summary["rotation"][i['cat']] = summary["rotation"].get(i['cat'], 0) + 1
        for i in abc_rev_g.values(): summary["revenue"][i['cat']] = summary["revenue"].get(i['cat'], 0) + 1

        _next_sync_time = (now_local() + timedelta(minutes=30)).isoformat()
        cache_data = {
            "last_update": now_local().isoformat(), "products": final_products, "warehouses": warehouses,
            "abc_summary": summary,
            "global_stats": {
                "pending": len([p for p in final_products if p['total_pending'] > 0]),
                "out_of_stock": len([p for p in final_products if p['total_stock'] <= 0])
            },
            "next_sync": _next_sync_time
        }
        n_products = len(final_products)

        _set_sync_phase("cache_write")
        # Escribir sidecar de purchase_orders (pequeño, ~kb, para el panel de compras)
        try:
            def _leaf_categ(raw):
                """'All products / BEBIDAS / GASEOSAS' → 'GASEOSAS'"""
                if not raw:
                    return ''
                parts = [p.strip() for p in str(raw).split('/') if p.strip()]
                filtered = [p for p in parts if not p.lower().startswith('all product') and not p.lower().startswith('todos')]
                return filtered[-1] if filtered else (parts[-1] if parts else '')

            _barcode_map = {p['id']: (p.get('barcode') or '') for p in detail_products}
            _categ_map = {p['id']: _leaf_categ(p['categ_id'][1] if isinstance(p.get('categ_id'), (list, tuple)) else '') for p in detail_products}
            _order_map = po_details  # ya construido en pending_po (línea ~2069); 'orders' se liberó ahí
            _SL = {"draft": "Borrador", "sent": "Enviado", "to approve": "Por Aprobar",
                   "purchase": "OC", "done": "Hecho", "cancel": "Cancelado"}
            _DL = {"nothing": "Nada", "to invoice": "Por Facturar", "invoiced": "Facturado",
                   "full": "Recibido", "partial": "Parcial", "pending": "Pendiente"}

            def _parse_odoo_dt(s):
                if not s:
                    return None
                try:
                    return datetime.strptime(str(s)[:19], "%Y-%m-%d %H:%M:%S")
                except ValueError:
                    return None

            def _odoo_utc_to_local_str(s):
                """Los datetime que devuelve Odoo por JSON-RPC vienen en UTC (call_kw()
                nunca manda tz en el context) — sin esto, la hora mostrada en el panel de
                Órdenes de Compra salía 4h adelantada respecto a Bolivia (corrección
                2026-09-24)."""
                dt = _parse_odoo_dt(s)
                if dt is None:
                    return ''
                return dt.replace(tzinfo=ZoneInfo("UTC")).astimezone(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")

            def _lead_time_days(order_dt_str, approve_dt_str):
                """Días entre la solicitud de cotización (date_order) y su aprobación/bloqueo
                (date_approve) — solo tiene sentido para OC ya confirmadas."""
                order_dt = _parse_odoo_dt(order_dt_str)
                approve_dt = _parse_odoo_dt(approve_dt_str)
                if order_dt is None or approve_dt is None:
                    return None
                delta_days = (approve_dt - order_dt).total_seconds() / 86400
                return round(delta_days, 2) if delta_days >= 0 else None

            _po_panel = []
            for _l in po_panel_lines:
                _oid = _l['order_id'][0] if _l.get('order_id') else None
                _o = _order_map.get(_oid, {})
                _pid = _l['product_id'][0] if _l.get('product_id') else None
                _rs = _o.get('state', _l.get('state', 'draft'))
                _rd = _o.get('receipt_status') or _o.get('invoice_status') or ''
                _po_panel.append({
                    'line_id': _l['id'], 'order_ref': _o.get('name') or (_l['order_id'][1] if _l.get('order_id') else ''),
                    'barcode': _barcode_map.get(_pid, ''),
                    'description': _l.get('name') or (_l['product_id'][1] if _l.get('product_id') else ''),
                    'qty': float(_l.get('product_qty') or 0),
                    'qty_received': float(_l.get('qty_received') or 0),
                    'qty_invoiced': float(_l.get('qty_invoiced') or 0),
                    'date_planned': _odoo_utc_to_local_str(_l.get('date_planned')),
                    'date_order': _odoo_utc_to_local_str(_o.get('date_order')),
                    'date_approve': _odoo_utc_to_local_str(_o.get('date_approve')),
                    'lead_time_days': _lead_time_days(_o.get('date_order'), _o.get('date_approve')),
                    'price_unit': float(_l.get('price_unit') or 0),
                    'price_total': float(_l.get('price_total') or 0),
                    'price_subtotal': float(_l.get('price_subtotal') or 0),
                    'amount_total': float(_o.get('amount_total') or 0),
                    'entregar_a': _o.get('picking_type_id', [None, ''])[1] if _o.get('picking_type_id') else '',
                    'categ_name': _categ_map.get(_pid, 'N/A'),
                    'supplier': _o.get('partner_id', [None, ''])[1] if _o.get('partner_id') else '',
                    'state_raw': _rs, 'state_label': _SL.get(_rs, str(_rs).capitalize()),
                    'delivery_status': _DL.get(_rd, _rd),
                    'buyer': _o.get('user_id', [None, ''])[1] if _o.get('user_id') else '',
                    'order_id': _oid,
                })
            # purchase_orders_cache.json es un bind mount de ARCHIVO individual (no de
            # directorio, ver docker-compose.yml) -> no se puede usar _atomic_write_bytes()
            # (mkstemp+os.replace) acá, falla con EBUSY. Se escribe en el lugar, igual que
            # antes. El .gz es un archivo nuevo sin mount propio, sin ese problema.
            # A 365d/419k líneas (~250MB) el endpoint tardaba 25-30s por request porque
            # main.py releía y re-parseaba el JSON entero en cada GET y lo reserializaba
            # sin comprimir — acá se deja pre-comprimido para servirlo con FileResponse
            # directo (sin tocarlo en Python) en /api/purchase-orders.
            _po_sidecar = os.path.join(BASE_DIR, "purchase_orders_cache.json")
            _po_json_bytes = json.dumps({"lines": _po_panel, "last_update": now_local().isoformat()}, separators=(',', ':'), default=str).encode('utf-8')
            with open(_po_sidecar, "wb") as _pf:
                _pf.write(_po_json_bytes)
            with open(_po_sidecar + ".gz", "wb") as _pfz:
                _pfz.write(gzip.compress(_po_json_bytes, compresslevel=6))
            logger.info(f"purchase_orders_cache.json escrito: {len(_po_panel)} líneas ({len(_po_json_bytes)} bytes)")
            del _po_json_bytes

            # Sidecars pre-filtrados por perfil restringido (ANDYS_ONLY, ANDYS_YY_SALAS_ONLY).
            # Antes esos perfiles filtraban 419k líneas EN el request (json.load() del
            # archivo de 250MB solo, ~14s de CPU python puro) — con cpus=2.0 (ver
            # docker-compose.yml) ese trabajo síncrono alcanza para frenar también a
            # los demás usuarios (probado: un request /api/purchase-orders normal quedó
            # esperando ~29s detrás de uno de estos). Se precalcula acá, una vez por
            # ciclo de sync, igual que el archivo principal.
            for _mode in RESTRICTED_WAREHOUSE_ACCESS_MODES:
                try:
                    _allowed = {warehouse_name_upper(wh) for wh in warehouses if matches_warehouse_access(wh, _mode)}
                    _mode_lines = [
                        _l for _l in _po_panel
                        if any(_n in str(_l.get("entregar_a") or "").upper() for _n in _allowed)
                    ]
                    _mode_bytes = json.dumps({"lines": _mode_lines, "last_update": now_local().isoformat()}, separators=(',', ':'), default=str).encode('utf-8')
                    _mode_path = os.path.join(BASE_DIR, f"purchase_orders_cache.{_mode.lower()}.json")
                    with open(_mode_path, "wb") as _mf:
                        _mf.write(_mode_bytes)
                    with open(_mode_path + ".gz", "wb") as _mfz:
                        _mfz.write(gzip.compress(_mode_bytes, compresslevel=6))
                    logger.info(f"purchase_orders_cache.{_mode.lower()}.json escrito: {len(_mode_lines)} líneas")
                except Exception as _me:
                    logger.error(f"Error escribiendo sidecar de purchase orders para {_mode}: {_me}", exc_info=True)
        except Exception as _pe:
            logger.error(f"Error escribiendo purchase_orders_cache.json: {_pe}", exc_info=True)

        # Serializar UNA sola vez y escribir a ambos archivos — evita tener 2 copias de 25MB en RAM
        # separators compactos + ensure_ascii=False reducen el cache ~20% (menos bytes a parsear en el frontend)
        json_bytes = json.dumps(cache_data, ensure_ascii=False, separators=(',', ':')).encode('utf-8')

        # Liberar estructuras intermedias grandes antes de escribir a disco
        del cache_data, final_products, detail_products
        del rotation_map, rotation_by_wh
        del rotation_map_90, rotation_by_wh_90
        del rotation_map_180, rotation_by_wh_180
        del stock_by_wh, revenue_map, revenue_by_wh, revenue_by_wh_90, revenue_by_wh_180
        del abc_rot_g, abc_rev_g, abc_data
        gc.collect()

        compressed_json_bytes = gzip.compress(json_bytes, compresslevel=6)
        _atomic_write_bytes(CACHE_FILE, json_bytes)
        _atomic_write_bytes(CACHE_FILE + ".gz", compressed_json_bytes)

        del json_bytes
        del compressed_json_bytes
        gc.collect()

        logger.info(f"Cache saved: {n_products} products.")
        cycle_completed_ok = True
        return None
    except SyncAbortedForSafety as e:
        # Aborto deliberado (MID_CYCLE_ABORT_MODE=on), no un bug — se loguea aparte para
        # no confundirlo con un error real. El finally de abajo hace la misma limpieza
        # que cualquier otro fin de ciclo (libera el lock, corre _try_release_memory,
        # evalúa reciclado); el próximo ciclo, 30 min después, lo vuelve a intentar.
        logger.error(f"[sync-abort] Ciclo abortado por seguridad a mitad de camino: {e}")
        request_recycle_when_safe(f"mid_cycle_abort: {e}")
        return None
    except Exception as e:
        logger.error(f"Error Turbo Sync: {e}", exc_info=True)
        return None
    finally:
        # P0-1: el lock SIEMPRE se libera aquí, corra lo que corra arriba (éxito,
        # return temprano o excepción) — no existe ninguna ruta que lo deje tomado.
        _record_sync_summary()
        set_sync_state(False, "fin de fetch_active_products_data")
        finished_cycle_id = _sync_cycle_id
        _sync_phase = "idle"
        _sync_phase_started_at = None
        _sync_stalled = False
        _sync_lock.release()

        # FASE 2 (P0-1/P0-2): liberación de memoria + evaluación de reciclado —
        # SIEMPRE después de soltar el lock, nunca antes. Corre tanto si el ciclo
        # terminó bien como si terminó por excepción (estamos en el finally). Todo
        # esto es best-effort/observabilidad: un fallo acá no debe poder alterar el
        # resultado del ciclo que ya terminó ni la respuesta ya dada al llamador.
        try:
            _last_memory_release = _try_release_memory(finished_cycle_id)
            _idle_rss_kb_after_last_sync = _last_memory_release.get("rss_kb_after_trim")
            # FASE 2: solo cuenta como ciclo completado si de verdad llegó a escribir el
            # cache con éxito (cycle_completed_ok). Un rechazo del pre-sync gate, una
            # excepción a mitad de camino o un return temprano (ej. fallo de auth) NO
            # deben inflar completed_cycles_since_start.
            if cycle_completed_ok:
                _completed_cycles_count += 1

            if _recycle_pending:
                reason = f"solicitud_previa_diferida: {_recycle_reason_pending}"
            else:
                reason = _check_recycle_criteria(_idle_rss_kb_after_last_sync)

            if reason:
                _recycle_pending = False
                _recycle_reason_pending = None
                request_graceful_recycle(reason)
        except Exception as e:
            logger.error(f"[memory-release/recycle] error inesperado (no crítico): {e}", exc_info=True)

async def auto_sync_task():
    """Bucle interno para sincronizar. Espera 30 minutos DESPUÉS de terminar cada sincronización.

    P0-1: este loop YA NO usa asyncio.wait_for(timeout=...) para "abandonar" la espera de
    fetch_active_products_data(). Antes, al superar SYNC_TIMEOUT_SEC el loop fingía que el
    sync había terminado (set_sync_state(False, ...)) mientras el hilo real seguía corriendo
    en background — eso es lo que permitía que un segundo sync arrancara en paralelo. Ahora
    simplemente espera a que el hilo real termine de verdad. sync_watchdog_task() se encarga
    de solo *reportar* si se está tardando de más, sin tocar el lock ni la bandera.
    """
    global _next_sync_time
    logger.info("Iniciando tarea de sincronización automática (GAP de 30 min)")

    # Al arrancar: si el cache existe y es reciente (<25 min), esperar el tiempo restante
    interval_min = 30
    if os.path.exists(CACHE_FILE):
        try:
            cache_age_sec = time.time() - os.path.getmtime(CACHE_FILE)
            wait_sec = max(0, interval_min * 60 - cache_age_sec)
            if wait_sec > 10:
                _next_sync_time = (now_local() + timedelta(seconds=wait_sec)).isoformat()
                logger.info(f"Cache reciente ({int(cache_age_sec/60)} min). Próxima sync en {int(wait_sec/60)} min.")
                await asyncio.sleep(wait_sec)
        except Exception:
            pass

    while True:
        try:
            if _sync_lock.locked():
                # Ya hay un sync físicamente en curso (manual vía ?sync=true, o un ciclo
                # previo que todavía no terminó). NO arrancamos otro: esperamos a que el
                # lock se libere antes de reprogramar la próxima sincronización.
                logger.info("auto_sync_task: ya hay una sincronización en curso; esperando a que termine antes de reprogramar.")
                while _sync_lock.locked():
                    await asyncio.sleep(10)
            else:
                # 1. Iniciar Sincronización
                logger.info("Iniciando ciclo de sincronización...")
                _next_sync_time = None # Limpiar para indicar que está sucediendo ahora

                # Ejecutar en thread aparte para no bloquear el loop de FastAPI. Se espera
                # a que termine de verdad (sin timeout externo) — fetch_active_products_data()
                # es dueña de su propio lock y siempre lo libera en su finally.
                loop = asyncio.get_event_loop()
                await loop.run_in_executor(None, fetch_active_products_data)

            # 2. Calcular Próxima Sincronización (30 min desde AHORA, que ya terminó la anterior)
            interval_min = 30
            next_time = now_local() + timedelta(minutes=interval_min)
            _next_sync_time = next_time.isoformat()

            # 3. Persistir next_sync en archivo pequeño (evita cargar el cache de 25MB solo para esto)
            # OJO: usa BASE_DIR explícito, NO os.path.dirname(CACHE_FILE) — next_sync.json
            # no necesita escritura atómica y sigue montado individualmente en /app/
            # (fuera de runtime-cache/); derivarlo de CACHE_FILE lo habría redirigido
            # silenciosamente a runtime-cache/next_sync.json, un path sin bind mount real.
            try:
                next_sync_file = os.path.join(BASE_DIR, "next_sync.json")
                with open(next_sync_file, "w") as f:
                    json.dump({"next_sync": _next_sync_time}, f)
            except Exception as ce:
                logger.error(f"Error guardando next_sync: {ce}")

            logger.info(f"Sincronización completada. Próxima programada para: {_next_sync_time}")

            # 4. Esperar los 30 minutos de GAP
            await asyncio.sleep(interval_min * 60)

        except Exception as e:
            logger.error(f"Error en tarea automática: {e}")
            await asyncio.sleep(60) # Reintentar en 1 min si falla el bucle

async def sync_watchdog_task():
    """Monitorea si el sync se queda atascado más de SYNC_TIMEOUT_SEC.

    P0-1: este watchdog YA NO libera el lock ni resetea _is_syncing/_sync_start_time.
    El único responsable de liberar el lock es fetch_active_products_data(), en su
    propio finally, cuando el hilo real termina de verdad (con o sin excepción). El
    watchdog se limita a REPORTAR: marca _sync_stalled=True y loguea duración, fase
    actual y RSS, sin interferir con el ciclo que sigue corriendo.
    """
    global _sync_stalled, _sync_last_stall_log
    logger.info("Iniciando watchdog de sincronización (monitoreo cada 10s, solo observa — no libera el lock)")

    STALL_LOG_INTERVAL_SEC = 60  # no repetir el log STALLED más de 1 vez/min

    while True:
        try:
            if _is_syncing and _sync_start_time is not None:
                elapsed = time.time() - _sync_start_time
                if elapsed > SYNC_TIMEOUT_SEC:
                    _sync_stalled = True
                    now_ts = time.time()
                    if now_ts - _sync_last_stall_log >= STALL_LOG_INTERVAL_SEC:
                        _sync_last_stall_log = now_ts
                        logger.error(
                            "WATCHDOG STALLED: cycle=%s elapsed=%ds fase=%s rss=%sKB "
                            "(el lock sigue ocupado; NO se resetea ni se libera)",
                            _sync_cycle_id, int(elapsed), _sync_phase, _rss_kb(),
                        )
            await asyncio.sleep(10)
        except Exception as e:
            logger.error(f"Error en watchdog: {e}")
            await asyncio.sleep(10)

@app.on_event("startup")
async def startup_event():
    # Iniciar tarea de sincronización automática en background
    if SYNC_ENABLED:
        asyncio.create_task(auto_sync_task())
    else:
        logger.warning("startup_event: SYNC_ENABLED=false — auto_sync_task NO se inicia. Sirviendo cache existente sin sincronizar.")
    asyncio.create_task(sync_watchdog_task())
    asyncio.create_task(daily_sales_builder_task())

@app.get("/api/products")
async def get_products(request: Request, sync: bool = Query(False), background_tasks: BackgroundTasks = None):
    global _data_cache, _is_syncing

    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)

    warehouse_access = get_profile_warehouse_access(username, profile)

    if sync:
        if not SYNC_ENABLED:
            logger.info("GET /api/products?sync=true ignorado: SYNC_ENABLED=false. Sirviendo cache existente.")
        elif not _sync_lock.locked() and background_tasks is not None:
            # P0-1: se consulta el lock real, no solo la bandera _is_syncing.
            # Start sync in background only if not already running.
            # The worker itself is responsible for flipping _is_syncing.
            background_tasks.add_task(fetch_active_products_data)
        # Either way, fall through and serve the current cache so the
        # frontend can display data immediately while the sync runs in bg.
        # The frontend will detect is_syncing=true and keep polling.


    # 1. Pre-Compressed GZip Delivery (FASTEST)
    accept_encoding = (request.headers.get("accept-encoding") or "").lower()
    
    # Prepare dynamic headers
    base_headers = {
        "X-Next-Sync": _next_sync_time or "",
        "X-Is-Syncing": "true" if _is_syncing else "false",
        "X-Last-Update": str(os.path.getmtime(CACHE_FILE)) if os.path.exists(CACHE_FILE) else "",
        "Vary": "Accept-Encoding",
    }

    if warehouse_access == DEFAULT_WAREHOUSE_ACCESS and "gzip" in accept_encoding and os.path.exists(CACHE_FILE + ".gz"):
        # USAMOS FileResponse pero evitamos la doble compresión indicando que ya está codificado
        return FileResponse(
            CACHE_FILE + ".gz",
            media_type="application/json",
            headers={**base_headers, "Content-Encoding": "gzip"}
        )

    # 2. Raw JSON Delivery
    if os.path.exists(CACHE_FILE):
        if warehouse_access == DEFAULT_WAREHOUSE_ACCESS:
            return FileResponse(
                CACHE_FILE,
                media_type="application/json",
                headers=base_headers
            )

        mtime = os.path.getmtime(CACHE_FILE)
        cached = _filtered_payload_cache.get(warehouse_access)
        if cached and cached["mtime"] == mtime:
            body, gz_body = cached["body"], cached["gz_body"]
        else:
            # P0-3: reusa el dict ya parseado (compartido) en vez de json.load() por request.
            payload = get_cache_data()
            filtered_payload = filter_cache_payload_for_access(payload, warehouse_access)
            # OJO: cuando warehouse_access no está en RESTRICTED_WAREHOUSE_ACCESS_MODES,
            # filter_cache_payload_for_access devuelve el MISMO objeto payload (sin copiar).
            # Por eso acá ya NO se usa .pop() in-place (mutaría el dict compartido de
            # get_cache_data() para todos los requests futuros) — se arma un dict nuevo.
            if "_allowed_warehouse_names" in filtered_payload:
                filtered_payload = {k: v for k, v in filtered_payload.items() if k != "_allowed_warehouse_names"}
            body = json.dumps(filtered_payload).encode("utf-8")
            gz_body = gzip.compress(body, compresslevel=6)
            _filtered_payload_cache[warehouse_access] = {"mtime": mtime, "body": body, "gz_body": gz_body}

        if "gzip" in accept_encoding:
            return Response(content=gz_body, media_type="application/json",
                             headers={**base_headers, "Content-Encoding": "gzip"})
        return Response(content=body, media_type="application/json", headers=base_headers)

    # 3. Fallback to Background Sync (Never block the request thread for minutes)
    if not _sync_lock.locked() and background_tasks is not None:
        background_tasks.add_task(fetch_active_products_data)

    return JSONResponse(content={
        "status": "syncing", 
        "is_syncing": True,
        "message": "Caché no disponible. Iniciando sincronización inicial, por favor espere..."
    }, headers=base_headers)

@app.get("/api/sync/status")
async def get_sync_status(request: Request):
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)
    return JSONResponse({
        "is_syncing": _is_syncing,
        "sync_start_time": datetime.fromtimestamp(_sync_start_time, tz=LOCAL_TZ).replace(tzinfo=None).isoformat() if _sync_start_time else None,
        "last_update": get_cache_last_update_iso(),
        "cache_version": get_cache_version(),
        "next_sync": _next_sync_time,
        "sync_timeout_sec": SYNC_TIMEOUT_SEC,
        "cache_exists": os.path.exists(CACHE_FILE),
    })

@app.get("/api/sync/metrics")
async def get_sync_metrics(request: Request):
    """P1 — Solo lectura. NO inicia ninguna sincronización ni expone secretos.
    Da visibilidad de: estado idle/running/stalled, fase actual, duración/RSS por
    fase, resumen del último ciclo terminado y las últimas llamadas a Odoo
    instrumentadas (P0-2), para poder identificar en el próximo ciclo cuál llamada
    concreta se demora.

    OJO con las métricas de RSS — se exponen 3 cosas DISTINTAS, sin mezclarlas:
      - rss_kb_now: RSS actual del proceso, en este instante.
      - peak_rss_kb_process_lifetime: resource.getrusage().ru_maxrss — el pico de
        TODA la vida del proceso desde que arrancó. Monótono, nunca baja, y NO es
        el pico de un ciclo en particular (si ayer hubo un pico de 20GB, este número
        sigue mostrando ~20GB aunque el sync de hoy use mucho menos).
      - peak_rss_kb_increase_this_cycle_approx (dentro de last_completed_cycle):
        cuánto subió ru_maxrss ENTRE que arrancó y terminó el último ciclo — una
        aproximación de cuánto pico nuevo aportó ESE ciclo, no una medición aislada.
    """
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)

    lock_held = _sync_lock.locked()
    state = "stalled" if (lock_held and _sync_stalled) else ("running" if lock_held else "idle")
    elapsed = (time.time() - _sync_start_time) if (_sync_start_time and lock_held) else None

    now_ts = time.time()
    return JSONResponse({
        "state": state,
        "sync_enabled": SYNC_ENABLED,
        "lock_held": lock_held,
        "is_syncing": _is_syncing,
        "cycle_id": _sync_cycle_id if lock_held else None,
        "cycle_started_at": _sync_cycle_started_at if lock_held else None,
        "current_phase": _sync_phase if lock_held else None,
        "elapsed_sec": round(elapsed, 1) if elapsed is not None else None,
        "sync_timeout_sec": SYNC_TIMEOUT_SEC,
        "rss_kb_now": _rss_kb(),
        "peak_rss_kb_process_lifetime": _peak_rss_kb(),
        "peak_rss_kb_at_current_cycle_start": _sync_cycle_peak_rss_start_kb if lock_held else None,
        "last_completed_cycle": _sync_last_summary,
        "recent_phases": list(_sync_phase_log)[-30:],
        "recent_odoo_calls": list(_odoo_call_log)[-50:],
        # --- FASE 2: allocator / recycler (P0-1/P0-2/P1) ---
        "process_start_time": datetime.fromtimestamp(_process_start_time, tz=LOCAL_TZ).replace(tzinfo=None).isoformat(),
        "uptime_sec": round(now_ts - _process_start_time, 1),
        "completed_cycles_since_start": _completed_cycles_count,
        "idle_rss_kb_after_last_sync": _idle_rss_kb_after_last_sync,
        "memory_release_last_cycle": _last_memory_release,
        # Alias planos del último memory_release_last_cycle (mismos datos, nombres tal
        # cual se pidieron) — comodidad para no tener que desanidar en el consumidor.
        "rss_before_gc_kb": (_last_memory_release or {}).get("rss_kb_before"),
        "rss_after_gc_kb": (_last_memory_release or {}).get("rss_kb_after_gc"),
        "rss_after_malloc_trim_kb": (_last_memory_release or {}).get("rss_kb_after_trim"),
        "bytes_released_by_gc_approx_kb": (_last_memory_release or {}).get("bytes_released_by_gc_kb"),
        "bytes_released_by_malloc_trim_approx_kb": (_last_memory_release or {}).get("bytes_released_by_malloc_trim_kb"),
        "recycle_threshold": {
            "idle_rss_kb": RECYCLE_IDLE_RSS_KB_THRESHOLD,
            "max_cycles": RECYCLE_MAX_CYCLES,
            "max_uptime_sec": RECYCLE_MAX_UPTIME_SEC,
            "pre_sync_rss_limit_kb": PRE_SYNC_RSS_LIMIT_KB,
        },
        "recycle_reason_pending": _recycle_reason_pending if _recycle_pending else None,
        "last_recycle_reason": _last_recycle_reason,
        # --- ATI-SYNC-OPT-001: rotación vía sidecar diario (off|shadow|on) ---
        "rotation_sidecar_mode": ROTATION_SIDECAR_MODE,
        "rotation_shadow_log": list(_rotation_shadow_log)[-30:],
        # --- ATI-SYNC-OPT-002: cache de meses XYZ cerrados (off|shadow|on) ---
        "xyz_cache_mode": XYZ_CACHE_MODE,
        "xyz_shadow_log": list(_xyz_shadow_log)[-30:],
        # --- ATI-SYNC-OPT-003 (Fase 4 estabilidad): domain acotado a Existencias en
        # rotación/devoluciones (off|shadow|on) ---
        "rotation_location_filter_mode": ROTATION_LOCATION_FILTER_MODE,
        "location_filter_shadow_log": list(_location_filter_shadow_log)[-30:],
        # --- Estabilidad-2026-08-31: freno a mitad de ciclo (off|shadow|on) ---
        "mid_cycle_abort_mode": MID_CYCLE_ABORT_MODE,
        "mid_cycle_abort_rss_kb_threshold": MID_CYCLE_ABORT_RSS_KB_THRESHOLD,
        "mid_cycle_warn_rss_kb_threshold": MID_CYCLE_WARN_RSS_KB_THRESHOLD,
        "mid_cycle_abort_max_duration_sec": MID_CYCLE_ABORT_MAX_DURATION_SEC,
        "mid_cycle_abort_log": list(_mid_cycle_abort_shadow_log)[-30:],
    })

@app.post("/api/sync/reset")
async def reset_sync_status(request: Request):
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)
    was_syncing = _is_syncing
    previous_start_time = _sync_start_time

    # P0-1: si el lock real sigue tomado, fetch_active_products_data() todavía está
    # corriendo de verdad — no fingimos que terminó (eso reabriría el mismo bug que
    # tenía el watchdog). Solo el propio hilo, en su finally, puede limpiar el estado.
    lock_held = _sync_lock.locked()
    if not lock_held:
        set_sync_state(False, "reset manual via /api/sync/reset")

    return JSONResponse({
        "status": "success" if not lock_held else "noop",
        "message": (
            "Estado de sincronización reiniciado" if not lock_held
            else "Hay una sincronización físicamente en curso; no se puede reiniciar el estado hasta que termine."
        ),
        "was_syncing": was_syncing,
        "previous_sync_start_time": datetime.fromtimestamp(previous_start_time, tz=LOCAL_TZ).replace(tzinfo=None).isoformat() if previous_start_time else None,
        "is_syncing": _is_syncing,
        "lock_held": lock_held,
    })

@app.get("/api/movements/{product_id}")
async def get_movements(request: Request, product_id: int, warehouse_id: int = None):
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)
    logger.info(f"Fetching movements for product_id: {product_id}, warehouse_id: {warehouse_id}")
    client = OdooClient()
    if not client.authenticate(): 
        logger.error("Failed to authenticate for movements")
        return []
    
    domain = [('product_id', '=', product_id), ('state', '=', 'done')]
    
    if warehouse_id:
        # Get locations for this warehouse
        try:
            # We already have warehouse info from sync, but for this direct call let's fetch code
            wh = client.call_kw("stock.warehouse", "search_read", [[('id', '=', warehouse_id)]], {"fields": ["code"]})
            if wh:
                code = wh[0]['code']
                # Filter moves where either origin or destination starts with WH code
                domain.append('|')
                domain.append(('location_id.complete_name', 'ilike', f"{code}/"))
                domain.append(('location_dest_id.complete_name', 'ilike', f"{code}/"))
        except: pass

    try:
        # Use stock.move which is generally more reliable for historical overview
        moves = client.call_kw("stock.move", "search_read", 
                              [domain], 
                              {
                                  "fields": ["date", "reference", "product_uom_qty", "location_id", "location_dest_id"], 
                                  "limit": 100, 
                                  "order": "date desc"
                              })
        
        logger.info(f"Found {len(moves) if moves else 0} moves")
        
        if not moves:
            # Fallback to stock.move.line just in case
            moves = client.call_kw("stock.move.line", "search_read", 
                                  [domain], 
                                  {"fields": ["date", "reference", "qty_done", "location_id", "location_dest_id"], "limit": 100, "order": "date desc"})
            if moves:
                for m in moves:
                    m['product_uom_qty'] = m.pop('qty_done', 0)

        return [
            {
                "date": str(m['date']),
                "ref": m['reference'] or "Sin Ref",
                "qty": float(m.get('product_uom_qty') or m.get('qty_done') or 0),
                "from": m['location_id'][1] if isinstance(m['location_id'], (list, tuple)) else "N/A",
                "to": m['location_dest_id'][1] if isinstance(m['location_dest_id'], (list, tuple)) else "N/A"
            } for m in (moves or [])
        ]
    except Exception as e:
        logger.error(f"Error in get_movements: {e}")
        return []

# Corrección 2026-09-24: ATI le despacha insumos/mercadería a "Expandia Solutions SRL"
# (empresa hermana, dueña de las salas "Expandia ...") y la sala ALMACEN PISO 3 mueve
# stock de forma interna (no vende al consumidor final) — ninguno de los dos es una
# venta real, pero ambos pasan por una ubicación tipo 'customer' y TODOS los cálculos
# de venta del sistema (rotación/ABC/XYZ, min-max, sugerencia de compra, sugerencia de
# traspaso, sales_detail, sales_by_range) los contaban como "venta". Verificado con
# datos reales: en los últimos 180d, de ~39k movimientos "cliente" de CEN, solo ~6.2k
# quedan tras excluir Expandia — el resto eran despachos a esa empresa.
#
# CORREGIDO 2026-09-24 (segunda vuelta): las entregas a Expandia casi nunca usan el
# partner de tope "Expandia Solutions SRL" directo — usan un CONTACTO HIJO por sala
# (ej. "NUBA 06 - Sopocachi", "NUBA PLAZA 21 MALL", con parent_id=Expandia). Filtrar
# por picking_id.partner_id (=772528) solo agarraba una parte del despacho real; hubo
# que resolver por picking_id.partner_id.commercial_partner_id, que Odoo ya resuelve
# al padre comercial de cualquier contacto de la jerarquía (agarra la empresa Y todos
# sus contactos hijos, presentes y futuros, sin tener que listarlos a mano).
EXCLUDED_SALE_PARTNER_NAMES = ["Expandia Solutions SRL"]
EXCLUDED_SALE_WAREHOUSE_NAMES = {"ALMACEN PISO 3"}

_excluded_sale_partner_ids_cache: dict = {"ts": 0.0, "ids": None}


def _get_excluded_sale_partner_ids(client):
    """IDs de res.partner (empresas de tope, no contactos hijos) cuyos movimientos NO
    cuentan como venta real al ser el destino de un movimiento de salida (empresas
    hermanas, no consumidor final). Usar SIEMPRE contra
    picking_id.partner_id.commercial_partner_id en el domain — nunca contra
    picking_id.partner_id directo, que solo matchea el contacto exacto usado en esa
    entrega puntual, no toda la empresa. Cache de 1h — el partner solo cambiaría si se
    renombra la empresa en Odoo."""
    now = time.time()
    if _excluded_sale_partner_ids_cache["ids"] is not None and now - _excluded_sale_partner_ids_cache["ts"] < 3600:
        return _excluded_sale_partner_ids_cache["ids"]
    try:
        ids = client.call_kw("res.partner", "search", [[("name", "in", EXCLUDED_SALE_PARTNER_NAMES)]], {}) or []
    except Exception as e:
        logger.warning(f"No se pudo resolver partners excluidos de venta: {e}")
        ids = []
    _excluded_sale_partner_ids_cache.update({"ts": now, "ids": ids})
    return ids


def _drop_excluded_sale_warehouse_locations(loc_ids, loc_to_wh, wh_name_by_id):
    """Quita de loc_ids las ubicaciones que pertenecen a una sala excluida de 'venta
    real' (ver EXCLUDED_SALE_WAREHOUSE_NAMES) — p.ej. ALMACEN PISO 3."""
    excluded_wh_ids = {wid for wid, name in wh_name_by_id.items() if (name or '').upper() in EXCLUDED_SALE_WAREHOUSE_NAMES}
    if not excluded_wh_ids:
        return loc_ids
    return [lid for lid in loc_ids if loc_to_wh.get(lid) not in excluded_wh_ids]


# Cache de metadatos estáticos (ubicaciones/sucursales) + cliente Odoo reutilizable
# para que cada click en VTA no repita auth + 3 queries de descubrimiento.
_sales_meta_cache = {"ts": 0.0, "customer_loc_ids": None, "loc_to_wh": None, "wh_name_map": None}
_SALES_META_TTL = 3600  # 1h: ubicaciones/sucursales casi nunca cambian
_shared_sales_client = None

# Cache de /api/sales_by_range: key (from,to,product_scope,wh_scope) -> {ts, data}
_sales_range_cache: dict = {}
_SALES_RANGE_TTL = 600  # 10 min


def _get_sales_client():
    """Cliente Odoo compartido y autenticado (re-auth perezoso)."""
    global _shared_sales_client
    if _shared_sales_client is None:
        c = OdooClient()
        if not c.authenticate():
            return None
        _shared_sales_client = c
    return _shared_sales_client


def _get_sales_meta(client):
    """Devuelve (customer_loc_ids, loc_to_wh, wh_name_map) desde cache o Odoo."""
    now = time.time()
    if _sales_meta_cache["loc_to_wh"] is not None and (now - _sales_meta_cache["ts"]) < _SALES_META_TTL:
        return _sales_meta_cache["customer_loc_ids"], _sales_meta_cache["loc_to_wh"], _sales_meta_cache["wh_name_map"]

    with concurrent.futures.ThreadPoolExecutor(max_workers=3) as ex:
        fut_cust = ex.submit(client.call_kw, "stock.location", "search", [[('usage', '=', 'customer')]])
        fut_exist = ex.submit(client.call_kw, "stock.location", "search_read",
            [[('usage', '=', 'internal'), ('complete_name', 'ilike', 'EXISTENCIAS')]],
            {"fields": ["id", "warehouse_id", "complete_name"]})
        fut_wh = ex.submit(client.call_kw, "stock.warehouse", "search_read", [], {"fields": ["id", "name", "code"]})
        customer_loc_ids = fut_cust.result() or []
        exist_locs = fut_exist.result() or []
        warehouses = fut_wh.result() or []

    wh_keywords = {}
    for wh in warehouses:
        name = (wh.get('name') or '').upper()
        clean = name.replace("ANDYS", "").strip()
        if clean:
            wh_keywords[clean.split()[0]] = wh['id']
        if wh.get('code'):
            wh_keywords[wh['code'].upper()] = wh['id']

    loc_to_wh = {}
    for l in exist_locs:
        if l.get('warehouse_id'):
            loc_to_wh[l['id']] = l['warehouse_id'][0]
        else:
            l_name = (l.get('complete_name') or '').upper()
            for kw, wh_id in wh_keywords.items():
                if kw in l_name:
                    loc_to_wh[l['id']] = wh_id
                    break

    wh_name_map = {wh['id']: wh.get('name') for wh in warehouses}
    if loc_to_wh and customer_loc_ids:
        _sales_meta_cache.update({"ts": now, "customer_loc_ids": customer_loc_ids,
                                  "loc_to_wh": loc_to_wh, "wh_name_map": wh_name_map})
    else:
        # Sesión compartida devolvió vacío (probable sesión Odoo muerta) — forzar
        # re-autenticación en el próximo intento en vez de quedar atascado.
        global _shared_sales_client
        _shared_sales_client = None
    return customer_loc_ids, loc_to_wh, wh_name_map


@app.get("/api/sales_detail/{product_id}")
async def get_sales_detail(request: Request, product_id: int, warehouse_ids: str = "", days: int = 30):
    """Detalle de ventas reales (salidas a cliente desde EXISTENCIAS) de un producto en una o varias sucursales.
    Devuelve cada venta (fecha/hora + cantidad), el total y la última venta — para mostrar en un modal al clickar VTA."""
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)

    try:
        days = int(days)
    except Exception:
        days = 30
    if days not in (30, 90, 180):
        days = 30

    wanted_wh = set()
    for part in (warehouse_ids or "").split(","):
        part = part.strip()
        if part.isdigit():
            wanted_wh.add(int(part))

    global _shared_sales_client
    client = _get_sales_client()
    if not client:
        logger.error("Failed to authenticate for sales_detail")
        return JSONResponse({"error": "Odoo auth failed"}, status_code=502)

    date_ago = (now_local() - timedelta(days=days)).replace(hour=0, minute=0, second=0).strftime('%Y-%m-%d %H:%M:%S')

    def _run_query():
        customer_loc_ids, loc_to_wh, wh_name_map = _get_sales_meta(client)
        if wanted_wh:
            target_loc_ids = [lid for lid, wid in loc_to_wh.items() if wid in wanted_wh]
        else:
            target_loc_ids = list(loc_to_wh.keys())
        # Corrección 2026-09-24: ALMACEN PISO 3 no aporta a "venta" (ver
        # EXCLUDED_SALE_WAREHOUSE_NAMES) — aunque se pida explícitamente, no cuenta.
        target_loc_ids = _drop_excluded_sale_warehouse_locations(target_loc_ids, loc_to_wh, wh_name_map)
        if not target_loc_ids or not customer_loc_ids:
            return None, None, loc_to_wh, wh_name_map
        # Despachos a Expandia (empresa hermana) tampoco son venta real.
        _excluded_sale_partner_ids = _get_excluded_sale_partner_ids(client)
        _not_excluded_partner_clause = [('picking_id.partner_id.commercial_partner_id', 'not in', _excluded_sale_partner_ids)] if _excluded_sale_partner_ids else []
        domain = [('product_id', '=', product_id), ('state', '=', 'done'),
                  ('location_id', 'in', target_loc_ids), ('location_dest_id', 'in', customer_loc_ids),
                  ('date', '>=', date_ago)] + _not_excluded_partner_clause
        # Total exacto via read_group (sin límite, mismo campo que el sync)
        total_groups = client.call_kw("stock.move.line", "read_group",
            [domain, ['quantity:sum'], []],
            {"lazy": False}) or []
        exact_total = float((total_groups[0].get('quantity') or 0) if total_groups else 0)
        # Líneas para el listado (limitadas a 500 para display)
        lines = client.call_kw("stock.move.line", "search_read",
            [domain],
            {"fields": ["date", "quantity", "reference", "location_id"], "limit": 500, "order": "date desc"}) or []
        # Devoluciones (customer -> internal): se RESTAN del total y se listan en negativo,
        # igual que el sync. Sin esto un reembolso (p.ej. POS 4M uds devueltas) infla la venta.
        ret_domain = [('product_id', '=', product_id), ('state', '=', 'done'),
                      ('location_id', 'in', customer_loc_ids), ('location_dest_id', 'in', target_loc_ids),
                      ('date', '>=', date_ago)] + _not_excluded_partner_clause
        ret_groups = client.call_kw("stock.move.line", "read_group",
            [ret_domain, ['quantity:sum'], []], {"lazy": False}) or []
        ret_total = float((ret_groups[0].get('quantity') or 0) if ret_groups else 0)
        ret_lines = client.call_kw("stock.move.line", "search_read",
            [ret_domain],
            {"fields": ["date", "quantity", "reference", "location_dest_id"], "limit": 500, "order": "date desc"}) or []
        exact_total = max(0.0, exact_total - ret_total)
        return lines, ret_lines, exact_total, loc_to_wh, wh_name_map

    try:
        lines, ret_lines, exact_total, loc_to_wh, wh_name_map = _run_query()
    except Exception as e:
        # Sesión pudo expirar — reautenticar una vez e invalidar cache de meta
        logger.warning(f"sales_detail retry after error: {e}")
        _shared_sales_client = None
        _sales_meta_cache["loc_to_wh"] = None
        client = _get_sales_client()
        if not client:
            return JSONResponse({"error": "Odoo auth failed"}, status_code=502)
        try:
            lines, ret_lines, exact_total, loc_to_wh, wh_name_map = _run_query()
        except Exception as e2:
            logger.error(f"sales_detail query failed: {e2}")
            return JSONResponse({"error": "query failed"}, status_code=502)

    if lines is None:
        return {"days": days, "total": 0, "count": 0, "last_sold": None, "lines": []}

    out = []
    for m in lines:
        qty = float(m.get('quantity') or 0)
        if qty <= 0:
            continue
        lid = m['location_id'][0] if isinstance(m.get('location_id'), (list, tuple)) else None
        out.append({
            "date": str(m['date']),
            "qty": qty,
            "ref": m.get('reference') or "Sin Ref",
            "warehouse": wh_name_map.get(loc_to_wh.get(lid)) if lid else None,
        })
    # Devoluciones como líneas negativas (reconcilian con el total neto)
    for m in (ret_lines or []):
        qty = float(m.get('quantity') or 0)
        if qty <= 0:
            continue
        lid = m['location_dest_id'][0] if isinstance(m.get('location_dest_id'), (list, tuple)) else None
        out.append({
            "date": str(m['date']),
            "qty": -qty,
            "ref": (m.get('reference') or "Devolución"),
            "warehouse": wh_name_map.get(loc_to_wh.get(lid)) if lid else None,
        })
    out.sort(key=lambda r: r["date"], reverse=True)

    return {
        "days": days,
        "total": round(exact_total, 2),
        "count": len(out),
        "last_sold": out[0]["date"] if out else None,
        "lines": out,
    }


def build_daily_sales_cache():
    """Construye el sidecar de ventas DIARIAS netas (últimos DAILY_SALES_COVER_DAYS días)
    por producto y sala. Itera día por día (la fecha se conoce del loop → sin parsear
    formatos de Odoo) y agrupa por [product_id, location_id]. Corre en background."""
    global _daily_sales_building
    if _daily_sales_building:
        return
    _daily_sales_building = True
    t0 = time.time()
    try:
        # Sesión Odoo DEDICADA (no la compartida con las consultas en vivo del usuario),
        # para que el build de fondo nunca bloquee ni sea bloqueado por una consulta.
        client = OdooClient()
        if not client.authenticate():
            logger.warning("daily_sales_cache: auth Odoo falló")
            return
        customer_loc_ids, loc_to_wh, wh_name_map = _get_sales_meta(_get_sales_client() or client)
        if not loc_to_wh or not customer_loc_ids:
            logger.warning("daily_sales_cache: sin ubicaciones")
            return

        today = now_local().date()
        start = today - timedelta(days=DAILY_SALES_COVER_DAYS - 1)
        win = [("date", ">=", start.strftime('%Y-%m-%d') + " 00:00:00"),
               ("date", "<=", today.strftime('%Y-%m-%d') + " 23:59:59"),
               ("state", "=", "done")]

        # wh -> [locs] para colapsar sub-ubicaciones (CEN/Existencias/A01..) por sala.
        # Corrección 2026-09-24: ALMACEN PISO 3 no aporta a "venta" (ver
        # EXCLUDED_SALE_WAREHOUSE_NAMES) — no se pide su sidecar diario.
        loc_to_wh_sales = {lid: wid for lid, wid in loc_to_wh.items()
                            if (wh_name_map.get(wid) or '').upper() not in EXCLUDED_SALE_WAREHOUSE_NAMES}
        wh_to_locs: dict = {}
        for lid, wid in loc_to_wh_sales.items():
            wh_to_locs.setdefault(wid, []).append(lid)
        _excluded_sale_partner_ids = _get_excluded_sale_partner_ids(client)
        _not_excluded_partner_clause = [("picking_id.partner_id.commercial_partner_id", "not in", _excluded_sale_partner_ids)] if _excluded_sale_partner_ids else []

        def _iso_of(g):
            # Fecha del grupo date:day. Preferir __range (ISO, fiable); fallback al label.
            r = (g.get("__range") or {}).get("date:day") or {}
            if r.get("from"):
                return str(r["from"])[:10]
            lbl = g.get("date:day")
            for fmt in ("%Y-%m-%d", "%d %b %Y", "%d %B %Y", "%b %d, %Y"):
                try:
                    return datetime.strptime(str(lbl), fmt).strftime("%Y-%m-%d")
                except Exception:
                    pass
            return None

        # Una sala = 2 llamadas (ventas + devoluciones) sobre TODA la ventana, agrupando por
        # [product_id, date:day]. ~44 llamadas en total en vez de 240.
        def _q_wh(wid, locs):
            sales = client.call_kw("stock.move.line", "read_group",
                [win + [("location_id", "in", locs), ("location_dest_id", "in", customer_loc_ids)] + _not_excluded_partner_clause,
                 ["product_id", "quantity:sum"], ["product_id", "date:day"]], {"lazy": False}) or []
            rets = client.call_kw("stock.move.line", "read_group",
                [win + [("location_id", "in", customer_loc_ids), ("location_dest_id", "in", locs)] + _not_excluded_partner_clause,
                 ["product_id", "quantity:sum"], ["product_id", "date:day"]], {"lazy": False}) or []
            return wid, sales, rets

        daily: dict = {}  # pid -> wid -> {iso: net}

        def _accum(wid, groups, sign):
            for g in groups:
                pv = g.get("product_id"); pid = pv[0] if isinstance(pv, (list, tuple)) else pv
                if not pid:
                    continue
                iso = _iso_of(g)
                if not iso:
                    continue
                daily.setdefault(pid, {}).setdefault(wid, {})
                daily[pid][wid][iso] = daily[pid][wid].get(iso, 0.0) + sign * float(g.get("quantity") or 0)

        # Llamadas a Odoo en paralelo; acumulación en el hilo principal (sin races).
        with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
            futs = [ex.submit(_q_wh, wid, locs) for wid, locs in wh_to_locs.items()]
            for fut in concurrent.futures.as_completed(futs):
                wid, sales, rets = fut.result()
                _accum(wid, sales, 1.0)
                _accum(wid, rets, -1.0)

        out: dict = {}
        for pid, whm in daily.items():
            wout = {}
            for wid, dm in whm.items():
                dd = {iso: round(q, 2) for iso, q in dm.items() if abs(q) > 0.0001}
                if dd:
                    wout[str(wid)] = dd
            if wout:
                out[str(pid)] = wout

        payload = {"generated_at": now_local().isoformat(),
                   "date_from": start.strftime('%Y-%m-%d'),
                   "date_to": today.strftime('%Y-%m-%d'),
                   "daily": out}
        with open(DAILY_SALES_FILE, "w") as f:
            json.dump(payload, f)
        logger.info(f"daily_sales_cache OK: {len(out)} productos, {DAILY_SALES_COVER_DAYS}d, en {time.time()-t0:.1f}s")
    except Exception as e:
        logger.error(f"build_daily_sales_cache failed: {e}", exc_info=True)
    finally:
        _daily_sales_building = False


def _load_daily_sales():
    """Carga el sidecar a memoria (refresca si cambió el archivo)."""
    global _daily_sales_cache, _daily_sales_mtime
    try:
        m = os.path.getmtime(DAILY_SALES_FILE)
    except OSError:
        return None
    if _daily_sales_cache is None or m != _daily_sales_mtime:
        try:
            with open(DAILY_SALES_FILE) as f:
                _daily_sales_cache = json.load(f)
            _daily_sales_mtime = m
        except Exception as e:
            logger.warning(f"_load_daily_sales: {e}")
            return None
    return _daily_sales_cache


def _sales_from_daily_sidecar(date_from, date_to, product_ids, warehouse_ids, clamp: bool = True):
    """Suma ventas netas del sidecar para [date_from, date_to]. Devuelve None si el
    rango no está cubierto (cae a consulta en vivo).

    clamp=True (default, comportamiento histórico sin cambios): recorta cada (pid, wid)
    a >= 0 y descarta ceros — así quedan sin tocar los 2 usuarios actuales de esta función
    (/api/sales_by_range, /api/purchase-suggestion).
    clamp=False (ATI-SYNC-OPT-001): devuelve el neto CRUDO (puede ser negativo), sin
    recortar — para que el llamador pueda sumarle el "hoy" en vivo y recortar UNA sola
    vez al final (recortar dos veces sobrestima ventas de productos con devoluciones
    históricas grandes, ver _combine_rotation_window)."""
    data = _load_daily_sales()
    if not data:
        return None
    if not (data.get("date_from") and data.get("date_to")):
        return None
    if date_from < data["date_from"] or date_to > data["date_to"]:
        return None  # fuera de la ventana precalculada → en vivo
    pid_filter = set(str(x) for x in product_ids) if product_ids else None
    wid_filter = set(str(x) for x in warehouse_ids) if warehouse_ids else None
    sbw: dict = {}
    for pid, whm in data["daily"].items():
        if pid_filter and pid not in pid_filter:
            continue
        out_wh = {}
        for wid, dm in whm.items():
            if wid_filter and wid not in wid_filter:
                continue
            net = 0.0
            for iso, q in dm.items():
                if date_from <= iso <= date_to:
                    net += q
            if clamp:
                net = round(max(0.0, net), 2)
                if net > 0:
                    out_wh[wid] = net
            else:
                net = round(net, 2)
                if abs(net) > 0.0001:
                    out_wh[wid] = net
        if out_wh:
            sbw[pid] = out_wh
    return sbw


async def daily_sales_builder_task():
    """Reconstruye el sidecar en background: al arrancar y cada pocas horas / si quedó viejo."""
    await asyncio.sleep(25)
    loop = asyncio.get_event_loop()
    while True:
        try:
            need = True
            try:
                data = _load_daily_sales()
                age = time.time() - os.path.getmtime(DAILY_SALES_FILE)
                covers_today = bool(data) and data.get("date_to") == now_local().strftime('%Y-%m-%d')
                need = (age > DAILY_SALES_REBUILD_HOURS * 3600) or (not covers_today)
            except OSError:
                need = True
            if need and not _is_syncing and not _daily_sales_building:
                logger.info("daily_sales_cache: reconstruyendo en background…")
                await loop.run_in_executor(None, build_daily_sales_cache)
        except Exception as e:
            logger.warning(f"daily_sales_builder_task: {e}")
        await asyncio.sleep(1800)  # revisa cada 30 min


@app.post("/api/sales_by_range")
async def sales_by_range(request: Request):
    """Ventas reales netas (salidas a cliente desde EXISTENCIAS, menos devoluciones)
    por producto y por sucursal para un rango de fechas arbitrario [date_from, date_to].

    Body: { date_from: "YYYY-MM-DD", date_to: "YYYY-MM-DD",
            product_ids?: [int], all?: bool }
      - product_ids: limita la consulta a esos productos (vista en pantalla). Más rápido.
      - all=true (o product_ids vacío): consulta TODO el catálogo (para exportar).

    Respuesta: { days, sales_by_wh: { "<product_id>": { "<warehouse_id>": qty_neta } } }
    Las cantidades netas se truncan a >= 0 por (producto, sala).
    """
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)

    try:
        body = await request.json()
    except Exception:
        return JSONResponse({"error": "Invalid JSON body"}, status_code=400)

    date_from = (body.get("date_from") or "").strip()
    date_to   = (body.get("date_to")   or "").strip()
    if not date_from or not date_to:
        return JSONResponse({"error": "Se requieren date_from y date_to"}, status_code=400)
    try:
        from_dt = datetime.strptime(date_from, "%Y-%m-%d")
        to_dt   = datetime.strptime(date_to,   "%Y-%m-%d")
        days    = max(1, (to_dt - from_dt).days + 1)
    except ValueError:
        return JSONResponse({"error": "Formato de fecha inválido (YYYY-MM-DD)"}, status_code=400)
    if to_dt < from_dt:
        return JSONResponse({"error": "date_to no puede ser anterior a date_from"}, status_code=400)

    product_ids = [int(x) for x in (body.get("product_ids") or []) if str(x).strip().isdigit()]
    warehouse_ids = [int(x) for x in (body.get("warehouse_ids") or []) if str(x).strip().isdigit()]

    # Cache en memoria: misma combinación (rango + scope de productos + salas) = instantáneo.
    cache_key = (date_from, date_to,
                 tuple(sorted(product_ids)) or "all",
                 tuple(sorted(warehouse_ids)) or "allwh")
    _now = time.time()
    _cached = _sales_range_cache.get(cache_key)
    if _cached and (_now - _cached["ts"]) < _SALES_RANGE_TTL:
        logger.info(f"sales_by_range CACHE HIT: {date_from}..{date_to} ({days}d)")
        return {"days": days, "date_from": date_from, "date_to": date_to,
                "sales_by_wh": _cached["data"], "cached": True}

    # Sidecar de ventas diarias precalculadas: si el rango está dentro de la ventana,
    # se suma al instante sin tocar Odoo (la razón principal de este feature).
    _ts = time.time()
    _sidecar = _sales_from_daily_sidecar(date_from, date_to, product_ids, warehouse_ids)
    if _sidecar is not None:
        _sales_range_cache[cache_key] = {"ts": time.time(), "data": _sidecar}
        logger.info(f"sales_by_range SIDECAR: {date_from}..{date_to} ({days}d) "
                    f"→ {len(_sidecar)} con ventas en {time.time()-_ts:.2f}s")
        return {"days": days, "date_from": date_from, "date_to": date_to,
                "sales_by_wh": _sidecar, "source": "sidecar"}

    global _shared_sales_client
    client = _get_sales_client()
    if not client:
        logger.error("Failed to authenticate for sales_by_range")
        return JSONResponse({"error": "Odoo auth failed"}, status_code=502)

    dt_from = date_from + " 00:00:00"
    dt_to   = date_to   + " 23:59:59"

    def _run_query():
        customer_loc_ids, loc_to_wh, wh_name_map = _get_sales_meta(client)
        if not loc_to_wh or not customer_loc_ids:
            return {}, loc_to_wh
        # Acotar a las salas visibles en pantalla acelera mucho (menos move lines).
        if warehouse_ids:
            wh_set = set(warehouse_ids)
            loc_to_wh = {lid: wid for lid, wid in loc_to_wh.items() if wid in wh_set}
            if not loc_to_wh:
                return {}, loc_to_wh
        # Corrección 2026-09-24: ALMACEN PISO 3 no aporta a "venta" (ver
        # EXCLUDED_SALE_WAREHOUSE_NAMES) — aunque se pida explícitamente, no cuenta.
        loc_to_wh = {lid: wid for lid, wid in loc_to_wh.items()
                     if (wh_name_map.get(wid) or '').upper() not in EXCLUDED_SALE_WAREHOUSE_NAMES}
        if not loc_to_wh:
            return {}, loc_to_wh

        # Invertir loc->wh a wh->[locs]. Consultar cada sala por separado agrupando SOLO por
        # product_id colapsa las sub-ubicaciones (CEN/Existencias/A01..A08) en pocos grupos.
        # Agrupar por [product_id, location_id] en una sola query explota en grupos y es ~2.5x
        # más lento (medido: 17.6s vs 7.3s). Las salas corren en paralelo.
        wh_to_locs: dict[int, list[int]] = {}
        for lid, wid in loc_to_wh.items():
            wh_to_locs.setdefault(wid, []).append(lid)

        base_dom = [("date", ">=", dt_from), ("date", "<=", dt_to), ("state", "=", "done")]
        if product_ids:
            base_dom.append(("product_id", "in", product_ids))
        # Corrección 2026-09-24: despachos a Expandia (empresa hermana) tampoco son venta real.
        _excluded_sale_partner_ids = _get_excluded_sale_partner_ids(client)
        _not_excluded_partner_clause = [("picking_id.partner_id.commercial_partner_id", "not in", _excluded_sale_partner_ids)] if _excluded_sale_partner_ids else []

        def _q_wh(wid: int, locs: list[int]):
            sales = client.call_kw("stock.move.line", "read_group",
                [base_dom + [("location_id", "in", locs), ("location_dest_id", "in", customer_loc_ids)] + _not_excluded_partner_clause],
                {"fields": ["product_id", "quantity:sum"], "groupby": ["product_id"], "lazy": False}) or []
            rets = client.call_kw("stock.move.line", "read_group",
                [base_dom + [("location_id", "in", customer_loc_ids), ("location_dest_id", "in", locs)] + _not_excluded_partner_clause],
                {"fields": ["product_id", "quantity:sum"], "groupby": ["product_id"], "lazy": False}) or []
            return wid, sales, rets

        # pid -> wh_id -> qty
        acc: dict[int, dict[int, float]] = {}

        def _absorb(wid: int, groups, sign: float):
            for g in groups:
                prod_val = g.get("product_id")
                pid = prod_val[0] if isinstance(prod_val, (list, tuple)) else prod_val
                if not pid:
                    continue
                acc.setdefault(pid, {})
                acc[pid][wid] = acc[pid].get(wid, 0.0) + sign * float(g.get("quantity") or 0)

        with concurrent.futures.ThreadPoolExecutor(max_workers=10) as ex:
            futs = [ex.submit(_q_wh, wid, locs) for wid, locs in wh_to_locs.items()]
            for fut in concurrent.futures.as_completed(futs):
                wid, sales, rets = fut.result()
                _absorb(wid, sales, 1.0)
                _absorb(wid, rets, -1.0)

        return acc, loc_to_wh

    _t0 = time.time()
    try:
        acc, _ = _run_query()
    except Exception as e:
        logger.warning(f"sales_by_range retry after error: {e}")
        _shared_sales_client = None
        _sales_meta_cache["loc_to_wh"] = None
        client = _get_sales_client()
        if not client:
            return JSONResponse({"error": "Odoo auth failed"}, status_code=502)
        try:
            acc, _ = _run_query()
        except Exception as e2:
            logger.error(f"sales_by_range query failed: {e2}")
            return JSONResponse({"error": "query failed"}, status_code=502)

    # Serializar con claves string y netas truncadas a >= 0
    sales_by_wh: dict[str, dict[str, float]] = {}
    for pid, wh_map in acc.items():
        out_wh = {}
        for wh_id, qty in wh_map.items():
            net = round(max(0.0, qty), 2)
            if net > 0:
                out_wh[str(wh_id)] = net
        if out_wh:
            sales_by_wh[str(pid)] = out_wh

    _sales_range_cache[cache_key] = {"ts": time.time(), "data": sales_by_wh}
    # Poda simple para no crecer sin límite.
    if len(_sales_range_cache) > 64:
        for k in sorted(_sales_range_cache, key=lambda k: _sales_range_cache[k]["ts"])[:16]:
            _sales_range_cache.pop(k, None)

    logger.info(f"sales_by_range: {date_from}..{date_to} ({days}d) "
                f"{'todos' if not product_ids else str(len(product_ids))+' productos'} "
                f"{'todas salas' if not warehouse_ids else str(len(warehouse_ids))+' salas'} "
                f"→ {len(sales_by_wh)} con ventas en {time.time()-_t0:.1f}s")
    return {"days": days, "date_from": date_from, "date_to": date_to, "sales_by_wh": sales_by_wh}


@app.post("/api/analyze_product")
async def analyze_product(request: Request):
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)
    try:
        data = await request.json()
        product = data.get("product")
        warehouse_name = data.get("warehouse_name", "Vista Global")
        warehouse_id = data.get("warehouse_id")
        
        if not product:
            return {"analysis": "No se proporcionó información del producto."}

        # Extract relevant fields for the prompt
        name = product.get("name", "N/A")
        stock = product.get("currentStock", 0)
        sales = product.get("currentSales", 0)
        coverage = product.get("coverage", 0)
        # Ya no existe la clase 'E'. Mismo criterio que el ABC-T en pantalla: D si tiene stock, '-' si no.
        no_data_abc = 'D' if stock > 0 else '-'
        abc_global = product.get("abc_category") or no_data_abc

        # Branch specific ABC if available
        abc_branch = "N/A"
        if product.get("abc_by_wh") and warehouse_id:
            wh_id_str = str(warehouse_id)
            abc_branch = product["abc_by_wh"].get(wh_id_str, {}).get("category") or no_data_abc

        pending = product.get("currentPending", 0)
        pending_orders = product.get("pending_orders", [])
        pending_details = ""
        if pending_orders:
            details = []
            for o in pending_orders:
                qty = o.get('qty', 0)
                arrival = o.get('date_planned', 'Desconocida')
                details.append(f"- {qty} unidades llegando el {arrival}")
            pending_details = "\n".join(details)
        
        prompt = f"""
        Analiza este producto en el sistema de gestión de stock:
        Nombre: {name}
        Sucursal actual: {warehouse_name}
        Stock actual: {stock}
        Ventas (últimos 30 días): {sales}
        Cobertura: {coverage} días
        Categoría ABC Global: {abc_global}
        Categoría ABC en esta Sucursal: {abc_branch}
        Total pedidos pendientes (en tránsito): {pending}
        Detalles de pedidos:
        {pending_details if pending_details else "No hay pedidos pendientes."}

        Instrucciones: Proporciona una conclusión estratégica muy breve (máximo 3 frases) en tono profesional pero directo.
        Considera que si hay pedidos por llegar pronto, quizás no sea necesario pedir más aunque el stock sea bajo.
        Enfócate en la relación entre el stock, la venta y si debe pedir más o transferir.
        """

        response = openai_client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "Eres un experto en logística y gestión de inventarios para una cadena de retail. Responde siempre en español."},
                {"role": "user", "content": prompt}
            ],
            max_tokens=150,
            temperature=0.7
        )
        analysis = response.choices[0].message.content.strip()
        return {"analysis": analysis}
    except Exception as e:
        logger.error(f"OpenAI error: {e}")
        return {"analysis": "Error al generar el análisis. Inténtelo más tarde."}

@app.post("/api/analyze_transfers")
async def analyze_transfers(request: Request):
    """
    🧠 NUEVA LÓGICA DE IA MEJORADA
    Primero decide SI vale la pena hacer el traspaso (no cuánto)
    Basado en criterios comerciales claros y scoring inteligente
    """
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)
    try:
        data = await request.json()
        products_list = data.get("products", [])
        source_wh_name = data.get("source_warehouse_name", "Origen")
        target_wh_name = data.get("target_warehouse_name", "Destino")
        source_wh_id = str(data.get("source_warehouse_id"))
        target_wh_id = str(data.get("target_warehouse_id"))

        if not products_list:
            return {"analysis": "No hay productos para analizar.", "suggestions": []}

        # 🎯 CONFIGURACIÓN DE COBERTURAS OBJETIVO POR ABC
        # 🎯 CONFIGURACIÓN DE COBERTURAS OBJETIVO Y RESERVAS
        COBERTURA_OBJETIVO = {
            'AA': 15, 'A': 15, 'B': 15, 'C': 15, 'D': 15, 'E': 15
        }
        
        PROTECCION_ORIGEN = {
            'AA': 7, 'A': 7, 'B': 7, 'C': 7, 'D': 7, 'E': 7
        }

        # 📦 UMBRALES DE MICRO-TRASPASO POR ABC DESTINO
        UMBRAL_MICRO = {
            'AA': 3, 'A': 3, 'B': 6, 'C': 6, 'D': 6, 'E': 6
        }

        suggestions = []
        opportunities = []  # Para micro-traspasos (Vale la pena pero no solo)
        rejected_products = []
        
        for product in products_list:
            pid = product.get('id')
            name = product.get('name', 'N/A')
            
            # 📦 0. DATOS BÁSICOS
            stock_origen = float(product.get('stock_by_wh', {}).get(source_wh_id, 0))
            stock_destino = float(product.get('stock_by_wh', {}).get(target_wh_id, 0))
            ventas_30d_destino = float(product.get('sales_by_wh', {}).get(target_wh_id, 0))
            ventas_30d_origen = float(product.get('sales_by_wh', {}).get(source_wh_id, 0))
            pendiente_destino = float(product.get('pending_by_wh', {}).get(target_wh_id, 0))
            
            # 1) ABC EFECTIVO POR ALMACÉN. Ya no existe la clase 'E': mismo criterio que
            # el ABC-T en pantalla, D si el almacén tiene stock, '-' si no tiene nada.
            abc_eff_destino = product.get('abc_by_wh', {}).get(target_wh_id, {}).get('category')
            if not abc_eff_destino:
                abc_eff_destino = product.get('abc_category') or ('D' if stock_destino > 0 else '-')

            abc_eff_origen = product.get('abc_by_wh', {}).get(source_wh_id, {}).get('category')
            if not abc_eff_origen:
                abc_eff_origen = product.get('abc_category') or ('D' if stock_origen > 0 else '-')

            # 2) FILTROS DUROS (Paso 2)
            # 2.1 Producto muerto
            if ventas_30d_destino == 0:
                rejected_products.append({"name": name, "reason": "Producto muerto (sin ventas)"})
                continue
            
            # 2.2 Origen sin stock real
            if stock_origen <= 0:
                rejected_products.append({"name": name, "reason": "Origen sin stock"})
                continue

            vd_destino = ventas_30d_destino / 30.0
            if vd_destino <= 0:
                rejected_products.append({"name": name, "reason": "Venta diaria es 0"})
                continue

            # 3) NECESIDAD EN DESTINO (Paso 3 - Con Redondeo Ceil)
            cob_obj = COBERTURA_OBJETIVO.get(abc_eff_destino, 15)

            # 🚛 REGLA ESPECIAL: Leches (Volumen alto) -> Máximo 3 días
            # Buscamos "LECHE" en nombre o categoría, excluyendo polvo. Aplica a AA y A.
            p_name_upper = name.upper()
            cat_name_upper = (product.get('category_name') or "").upper()
            
            is_leche = "LECHE" in p_name_upper or "LECHE" in cat_name_upper
            is_polvo = "POLVO" in p_name_upper or "POLVO" in cat_name_upper
            is_high_rot = abc_eff_destino in ['AA', 'A']

            if is_leche and not is_polvo and is_high_rot:
                cob_obj = 3

            cobertura_actual = stock_destino / vd_destino if vd_destino > 0 else 0
            
            necesidad_raw = (vd_destino * cob_obj) - stock_destino - pendiente_destino
            necesidad = max(0, necesidad_raw)
            necesidad_u = math.ceil(necesidad)  # Redondeo preventivo
            
            if necesidad_u <= 0:
                rejected_products.append({"name": name, "reason": "Vistas cubiertas (sin necesidad neta)"})
                continue

            # 4) PROTECCIÓN DEL ORIGEN (Paso 4)
            vd_origen = ventas_30d_origen / 30.0
            es_almacen_distribucion = any(x in source_wh_name.upper() for x in ['ALMACEN', 'CENTRAL', 'PISO 3', 'DISTRIBUCION'])
            
            sales_by_wh = product.get('sales_by_wh', {})
            ventas_otras_sucursales_sin_destino = 0
            ventas_totales_empresa = 0
            sucursales_con_venta = 0
            for wh_id, v in sales_by_wh.items():
                v_num = float(v or 0)
                if v_num > 0.001: sucursales_con_venta += 1
                ventas_totales_empresa += v_num
                if wh_id != source_wh_id and wh_id != target_wh_id:
                    ventas_otras_sucursales_sin_destino += v_num

            # 🛡️ PROTECCIÓN: Solo protegemos para el Origen y OTRAS sucursales (no para la que pide)
            vd_proteger = vd_origen + (ventas_otras_sucursales_sin_destino / 30.0 if es_almacen_distribucion else 0)
            vd_proteger = max(vd_proteger, 0.01)
            
            dias_prot = PROTECCION_ORIGEN.get(abc_eff_origen, 7)
            stock_min_cuidar = vd_proteger * dias_prot
            
            disponible_origen = max(0.0, stock_origen - stock_min_cuidar)
            
            if disponible_origen <= 0:
                rejected_products.append({
                    "name": name, 
                    "reason": f"Protección de origen ({math.ceil(stock_min_cuidar)} un. reservadas)"
                })
                continue

            # 5) MICRO-TRASPASO (Paso 5 - Clasificación)
            umbral_micro = UMBRAL_MICRO.get(abc_eff_destino, 6)
            is_low_priority = necesidad_u < umbral_micro

            # 6) CANTIDAD FINAL (Paso 6)
            cantidad_final = min(necesidad_u, math.floor(disponible_origen))
            if cantidad_final <= 0:
                rejected_products.append({"name": name, "reason": "Sin cantidad posible tras protección"})
                continue

            # 🧠 7) SCORING (Paso 7)
            score_details = []
            
            # 7.1 Participación de Mercado (Nuevo: 0-20 pts)
            # Premia si el destino es el punto de venta principal de este producto
            market_share = ventas_30d_destino / ventas_totales_empresa if ventas_totales_empresa > 0 else 0
            share_pts = market_share * 20.0
            score_details.append(f"Participación: {share_pts:.1f}/20")

            # 7.2 Urgencia con Clamp (0-40 pts)
            ratio = cobertura_actual / cob_obj if cob_obj > 0 else 1
            ratio_clamp = min(max(ratio, 0.0), 1.0)
            urgencia_pts = (1.0 - ratio_clamp) * 40.0
            score_details.append(f"Urgencia: {urgencia_pts:.1f}/40")
            
            # 7.3 ABC pts (0-30 pts)
            abc_pts_map = {'AA': 30, 'A': 25, 'B': 18, 'C': 10, 'D': 0, 'E': 0}
            abc_pts = abc_pts_map.get(abc_eff_destino, 0)
            score_details.append(f"ABC: {abc_pts}/30")
            
            # 7.4 Ventas pts (0-20 pts)
            if ventas_30d_destino >= 30: venta_pts = 20
            elif ventas_30d_destino >= 15: venta_pts = 12
            elif ventas_30d_destino >= 5: venta_pts = 6
            else: venta_pts = 0
            score_details.append(f"Ventas: {venta_pts}/20")
            
            # 7.5 Pendientes pts (0-10 pts)
            if pendiente_destino >= necesidad_u: pendiente_pts = 0
            elif pendiente_destino > 0: pendiente_pts = 5
            else: pendiente_pts = 10
            score_details.append(f"Pendientes: {pendiente_pts}/10")
            
            # 7.6 Bonus Multi-venta (Capped at 5)
            bonus_mv = 0.5 * max(0, sucursales_con_venta - 1)
            bonus_mv = min(bonus_mv, 5.0)
            if bonus_mv > 0: score_details.append(f"Bonus MV: +{bonus_mv:.1f}")
            
            total_score = urgencia_pts + abc_pts + venta_pts + pendiente_pts + bonus_mv
            
            # 🎯 CLASIFICACIÓN FINAL
            item_data = {
                "id": pid,
                "name": name,
                "qty": cantidad_final,
                "score": round(total_score, 1),
                "details": {
                    "abc_destino": abc_eff_destino,
                    "score_breakdown": " | ".join(score_details)
                }
            }

            if is_low_priority:
                # 🟡 VALE LA PENA PERO NO SOLO (Micro-traspaso)
                item_data["reason"] = f"Micro-traspaso: {necesidad_u} < {umbral_micro} (ABC destino={abc_eff_destino})"
                item_data["priority"] = "low"
                opportunities.append(item_data)
            else:
                # 🎯 Evaluación normal por score
                if total_score < 40:
                    rejected_products.append({"name": name, "reason": f"Score bajo ({total_score:.1f}/100)", "score": round(total_score, 1)})
                elif total_score < 60 and disponible_origen < necesidad_u * 1.5:
                    rejected_products.append({"name": name, "reason": f"Score medio ({total_score:.1f}/100) y origen ajustado", "score": round(total_score, 1)})
                else:
                    item_data["reason"] = f"Score: {total_score:.0f}/100 - {abc_eff_destino}"
                    item_data["priority"] = "high"
                    suggestions.append(item_data)

        # Dashboard de salida
        suggestions.sort(key=lambda x: x['score'], reverse=True)
        opportunities.sort(key=lambda x: x['score'], reverse=True)
        
        analysis_lines = [
            f"🧠 ANÁLISIS ESTRATÉGICO DE TRASPASOS v2.0",
            f"",
            f"✅ PRIORITARIOS: {len(suggestions)}",
            f"🟡 OPORTUNIDADES (Micro): {len(opportunities)}",
            f"❌ RECHAZADOS: {len(rejected_products)}",
            f"",
        ]
        
        if suggestions:
            analysis_lines.append(f"🎯 SUGERENCIAS PRINCIPALES:")
            for sug in suggestions[:5]:
                analysis_lines.append(f"• {sug['name'][:40]}: {sug['qty']} un. (Score: {sug['score']})")
            if len(suggestions) > 5: analysis_lines.append(f"... y {len(suggestions)-5} más.")
            analysis_lines.append("")

        if opportunities:
            analysis_lines.append(f"🟡 OPORTUNIDADES (Llenar camión):")
            for opp in opportunities[:3]:
                analysis_lines.append(f"• {opp['name'][:40]}: {opp['qty']} un. ({opp['reason']})")
            if len(opportunities) > 3: analysis_lines.append(f"... y {len(opportunities)-3} más.")
            analysis_lines.append("")
        
        if rejected_products:
            analysis_lines.append(f"❌ EJEMPLOS DE RECHAZADOS:")
            for rej in rejected_products[:3]:
                analysis_lines.append(f"• {rej['name'][:40]}: {rej['reason']}")
        
        return {
            "analysis": "\n".join(analysis_lines),
            "suggestions": suggestions,
            "opportunities": opportunities,
            "stats": {
                "total_aprobados": len(suggestions),
                "total_oportunidades": len(opportunities),
                "total_rechazados": len(rejected_products)
            }
        }

    except Exception as e:
        logger.error(f"Error in analyze_transfers: {e}", exc_info=True)
        return {"analysis": f"Error: {str(e)}", "suggestions": [], "opportunities": []}

def _transfer_tracking_text(value) -> str:
    """Normalización tolerante para nombres de salas, sin tocar el barcode."""
    import unicodedata
    text = unicodedata.normalize("NFKD", str(value or "")).encode("ASCII", "ignore").decode("ASCII")
    return re.sub(r"[^A-Z0-9]+", " ", text.upper()).strip()


def _transfer_tracking_m2o_id(value):
    return value[0] if isinstance(value, (list, tuple)) and value else value


def _transfer_tracking_date(value, with_time=False):
    if not value:
        return "-"
    raw = str(value).replace("T", " ")
    return raw[:19] if with_time else raw[:10]


def _transfer_tracking_warehouse_ids(warehouse_text, warehouses):
    """Encuentra sala(s) por nombre o código. Si el nombre es ambiguo (ej. CINEBOL, MEGACENTER)
    devuelve TODAS las salas que calzan, agregando su tráfico como una sola sala lógica."""
    query = _transfer_tracking_text(warehouse_text)
    if not query:
        return []
    # Alias manual: en los Excel de solicitud "NUBA 06" siempre se refiere operativamente a la
    # sala de Expandia (código EN06), no a la sala legal de ATI del mismo nombre (código N06) —
    # sin esto, el match "exacto" por nombre cae en la sala de ATI y el traspaso queda mal asignado.
    alias_code = {"NUBA 06": "EN06"}.get(query)
    if alias_code:
        aliased = [w for w in warehouses if _transfer_tracking_text(w.get("code")) == alias_code]
        if aliased:
            return [w["id"] for w in aliased]
    exact = [w for w in warehouses if query in {_transfer_tracking_text(w.get("name")), _transfer_tracking_text(w.get("code"))}]
    if exact:
        return [w["id"] for w in exact]
    contains = [w for w in warehouses if query in _transfer_tracking_text(w.get("name")) or _transfer_tracking_text(w.get("name")) in query]
    if contains:
        return [w["id"] for w in contains]
    query_words = set(query.split())
    scored = []
    for w in warehouses:
        name_words = set(_transfer_tracking_text(w.get("name")).split())
        if not name_words or not query_words:
            continue
        overlap = len(query_words & name_words)
        if overlap and overlap >= min(len(query_words), len(name_words)) - 1:
            scored.append((overlap / max(len(query_words), len(name_words)), w["id"]))
    if not scored:
        return []
    best = max(score for score, _ in scored)
    return [wid for score, wid in scored if score == best]


def _transfer_tracking_region(filename: str, fallback="Solicitud de traspasos") -> str:
    stem = re.sub(r"\.xlsx?$", "", filename or "", flags=re.I)
    normalized = _transfer_tracking_text(stem)
    if all(word in normalized for word in ("ANDYS", "USHAS", "SALDOS")):
        return "Andys-Ushas-Saldos"
    stem = re.sub(r"^\s*\d{1,2}[-_]\d{1,2}(?:[-_]\d{2,4})?\s*", "", stem)
    stem = re.sub(r"\s*\(\d+\)\s*$", "", stem)
    stem = re.sub(r"\bTRASPASOS?\s+SALAS?\b", "", stem, flags=re.I)
    return re.sub(r"\s+", " ", stem).strip(" -_") or fallback


def _build_transfer_tracking_workbook(lotes, request_dates, sku_rows, note_rows):
    """Genera el entregable con la misma estructura visual del seguimiento de referencia.
    lotes: lista ordenada (sin duplicados) de los lotes/archivos incluidos.
    request_dates: lista ordenada (sin duplicados) de fechas ISO de solicitud involucradas."""
    thin = Side(style="thin", color="FFB7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="FF305496")
    total_fill = PatternFill("solid", fgColor="FFD9D9D9")
    green_fill = PatternFill("solid", fgColor="FFC6EFCE")
    blue_fill = PatternFill("solid", fgColor="FFBDD7EE")
    yellow_fill = PatternFill("solid", fgColor="FFFFEB9C")
    red_fill = PatternFill("solid", fgColor="FFFFC7CE")
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFFFF")
    regular_font = Font(name="Arial", size=10)

    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen"
    notes_ws = wb.create_sheet("Seguimiento_Notas")
    sku_ws = wb.create_sheet("Conciliacion_SKU")
    today_display = now_local().strftime("%d-%m-%Y")
    parsed_dates = sorted(datetime.strptime(d, "%Y-%m-%d") for d in request_dates)
    request_display = parsed_dates[0].strftime("%d-%m-%Y")

    # Resumen por ruta (agrega todos los lotes que comparten la misma ruta ORIGEN->DESTINO).
    routes = {}
    for row in sku_rows:
        key = (row["origen"], row["destino"])
        routes.setdefault(key, []).append(row)
    summary_headers = ["ORIGEN", "DESTINO", "LOTE(S)", "LINEAS SOLICITADAS", "UNIDADES SOLICITADAS", "UNIDADES MOVIDAS", "FALTANTE", "% CUMPLIMIENTO", "SWT (muestra)", "FECHA SWT", "ESTADO RUTA"]
    ws.merge_cells("A1:K1")
    ws.merge_cells("A2:K2")
    if len(lotes) <= 1:
        suffix = re.sub(r"^\d{2}-\d{2}\s+", "", lotes[0]) if lotes else "Solicitud"
        ws["A1"] = f"SEGUIMIENTO DE CUMPLIMIENTO DE TRASPASOS - SOLICITUD {request_display} ({suffix.upper()})"
        ws["A2"] = f"Ventana de reconciliacion: {request_display} 00:00 hasta hoy ({today_display}) (hora Odoo, La Paz UTC-4). Cruce por codigo de barras exacto."
    else:
        if len({(d.year, d.month) for d in parsed_dates}) == 1:
            days_label = "/".join(f"{d.day:02d}" for d in parsed_dates)
            date_range_label = f"{days_label}-{parsed_dates[0].month:02d}-{parsed_dates[0].year}"
        else:
            date_range_label = ", ".join(d.strftime("%d-%m-%Y") for d in parsed_dates)
        ws["A1"] = f"SEGUIMIENTO DE CUMPLIMIENTO DE TRASPASOS - LOTE CONSOLIDADO {date_range_label}"
        ws["A2"] = f"Incluye: {', '.join(lotes)}. Ventana hasta hoy ({today_display}) (hora Odoo, La Paz UTC-4). Cruce por codigo de barras exacto."
    ws["A1"].font = Font(name="Arial", size=14, bold=True)
    ws["A2"].font = Font(name="Arial", size=9)
    for column, header in enumerate(summary_headers, 1):
        cell = ws.cell(4, column, header)
        cell.font, cell.fill, cell.border = header_font, header_fill, border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    summary_row = 5
    for (origin, destination), lines in sorted(routes.items(), key=lambda item: item[0]):
        requested = sum(x["requested"] for x in lines)
        moved = sum(x["moved"] for x in lines)
        missing = max(0, requested - moved)
        swts = sorted({s for x in lines for s in x["swts"]})
        dates = sorted({d for x in lines for d in x["swt_dates"] if d and d != "-"})
        route_lotes = list(dict.fromkeys(x["lote"] for x in lines))
        has_transit = any(x["has_transit"] for x in lines)
        if moved <= 0:
            route_status = "NO EJECUTADA"
        elif missing <= 0 and not has_transit:
            route_status = "RECIBIDO 100%"
        elif missing <= 0 and has_transit:
            route_status = "EN TRANSITO"
        else:
            route_status = "PARCIAL"
        values = [origin, destination, ", ".join(route_lotes), len(lines), requested, moved, missing, moved / requested if requested else 0, ", ".join(swts) or "sin SWT", dates[0] if dates else "-", route_status]
        for column, value in enumerate(values, 1):
            cell = ws.cell(summary_row, column, value)
            cell.font, cell.border = regular_font, border
            cell.alignment = Alignment(vertical="center", wrap_text=column in (1, 2, 3, 9, 11))
        ws.cell(summary_row, 8).number_format = "0%"
        status_cell = ws.cell(summary_row, 11)
        status_cell.fill = green_fill if route_status == "RECIBIDO 100%" else blue_fill if route_status == "EN TRANSITO" else yellow_fill if route_status == "PARCIAL" else red_fill
        summary_row += 1
    total_row = summary_row
    ws.cell(total_row, 1, "TOTAL")
    for col in range(1, 12):
        cell = ws.cell(total_row, col)
        cell.font, cell.fill, cell.border = Font(name="Arial", size=10, bold=True), total_fill, border
    for col in (4, 5, 6, 7):
        ws.cell(total_row, col, f"=SUM({get_column_letter(col)}5:{get_column_letter(col)}{total_row - 1})")
    ws.cell(total_row, 8, f"=F{total_row}/E{total_row}" if total_row > 5 else 0)
    ws.cell(total_row, 8).number_format = "0%"
    legend = [("RECIBIDO 100%", "Todas las lineas de la ruta llegaron a destino (entrada confirmada)", green_fill), ("EN TRANSITO", "Salida procesada, entrada aun no confirmada en destino", blue_fill), ("PARCIAL", "Ruta con mezcla de lineas cumplidas, en transito, parciales y/o faltantes", yellow_fill), ("NO EJECUTADA", "Ningun SKU solicitado fue movido en esta ruta durante la ventana", red_fill)]
    ws.cell(total_row + 2, 1, "LEYENDA:").font = Font(name="Arial", size=10, bold=True)
    for index, (label, description, fill) in enumerate(legend, total_row + 3):
        ws.cell(index, 1, label).fill = fill
        ws.cell(index, 1).font = regular_font
        ws.cell(index, 2, description).font = regular_font
    route_statuses = []
    for route_lines in routes.values():
        requested = sum(x["requested"] for x in route_lines)
        moved = sum(x["moved"] for x in route_lines)
        missing = max(0, requested - moved)
        has_transit = any(x["has_transit"] for x in route_lines)
        route_statuses.append("NO EJECUTADA" if moved <= 0 else "RECIBIDO" if missing <= 0 and not has_transit else "EN TRANSITO" if missing <= 0 else "PARCIAL")
    total_requested = sum(x["requested"] for x in sku_rows)
    total_moved = sum(x["moved"] for x in sku_rows)
    findings_row = total_row + 8
    ws.cell(findings_row, 1, "HALLAZGOS PRINCIPALES:").font = Font(name="Arial", size=10, bold=True)
    ws.merge_cells(start_row=findings_row + 1, start_column=1, end_row=findings_row + 1, end_column=11)
    ws.cell(findings_row + 1, 1, f"Cumplimiento global: {(total_moved / total_requested) if total_requested else 0:.0%} | Rutas no ejecutadas: {route_statuses.count('NO EJECUTADA')} | En tránsito: {route_statuses.count('EN TRANSITO')} | Parciales: {route_statuses.count('PARCIAL')}.").font = regular_font
    ws.freeze_panes = "A5"
    for col, width in {"A": 16, "B": 18, "C": 16, "D": 10, "E": 14, "F": 13, "G": 11, "H": 15, "I": 26, "J": 20, "K": 16}.items():
        ws.column_dimensions[col].width = width

    note_headers = ["LOTE", "ORIGEN", "DESTINO", "SWT", "FECHA SWT", "ESTADO SWT", "NOTA SALIDA", "ESTADO SALIDA", "FECHA SALIDA", "NOTA ENTRADA", "ESTADO ENTRADA", "FECHA ENTRADA", "OBSERVACION"]
    notes_ws.append(note_headers)
    for cell in notes_ws[1]:
        cell.font, cell.fill, cell.border = header_font, header_fill, border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in note_rows:
        notes_ws.append([row.get(key, "") for key in ("lote", "origen", "destino", "swt", "fecha_swt", "estado_swt", "nota_salida", "estado_salida", "fecha_salida", "nota_entrada", "estado_entrada", "fecha_entrada", "observacion")])
    for row in notes_ws.iter_rows(min_row=2):
        for cell in row:
            cell.font, cell.border = regular_font, border
            cell.alignment = Alignment(vertical="center", wrap_text=cell.column in (1, 2, 3, 13))
    notes_ws.auto_filter.ref = f"A1:M{max(1, notes_ws.max_row)}"
    notes_ws.freeze_panes = "A2"
    for col, width in {"A": 16, "B": 18, "C": 16, "D": 12, "E": 14, "F": 11, "G": 16, "H": 12, "I": 19, "J": 16, "K": 12, "L": 19, "M": 34}.items(): notes_ws.column_dimensions[col].width = width

    sku_headers = ["LOTE", "ORIGEN", "DESTINO", "COD. BARRAS", "DESCRIPCION", "CANT. SOLICITADA", "CANT. MOVIDA", "FALTANTE", "SWT", "FECHA SWT", "ESTADO LINEA", "OBSERVACION"]
    sku_ws.append(sku_headers)
    for cell in sku_ws[1]:
        cell.font, cell.fill, cell.border = header_font, header_fill, border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for data in sku_rows:
        sku_ws.append([data["lote"], data["origen"], data["destino"], data["barcode"], data["description"], data["requested"], data["moved"], data["missing"], ", ".join(data["swts"]) or "-", data["swt_dates"][0] if data["swt_dates"] else "-", data["status"], data["observation"] or None])
    for row in sku_ws.iter_rows(min_row=2):
        for cell in row:
            cell.font, cell.border = regular_font, border
            cell.alignment = Alignment(vertical="center", wrap_text=cell.column in (1, 2, 3, 5, 12))
        row[3].number_format = "@"  # El barcode debe permanecer como texto, incluidos ceros iniciales.
        status = row[10].value
        row[10].fill = green_fill if status == "RECIBIDO" else blue_fill if status == "EN TRANSITO" else yellow_fill if status == "PARCIAL" else red_fill
    sku_ws.auto_filter.ref = f"A1:L{max(1, sku_ws.max_row)}"
    sku_ws.freeze_panes = "A2"
    for col, width in {"A": 16, "B": 18, "C": 16, "D": 20, "E": 42, "F": 16, "G": 14, "H": 11, "I": 22, "J": 16, "K": 16, "L": 36}.items(): sku_ws.column_dimensions[col].width = width

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


@app.post("/api/transfer-tracking/export")
async def export_transfer_tracking(request: Request):
    """Conciliación de solicitudes XLSX con SWT/pickings de Odoo, SKU por SKU."""
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)
    try:
        payload = await request.json()
        raw_lines = payload.get("lines") or []
        default_request_date = str(payload.get("request_date") or "")[:10]
        default_lote = str(payload.get("lote") or payload.get("region") or "").strip() or _transfer_tracking_region(str(payload.get("filename") or ""))
        lines = []
        for item in raw_lines:
            barcode = str(item.get("barcode") or "").strip()
            origin, destination = str(item.get("origin") or "").strip(), str(item.get("destination") or "").strip()
            line_date = str(item.get("request_date") or "")[:10] or default_request_date
            line_lote = str(item.get("lote") or item.get("region") or "").strip() or default_lote
            try:
                quantity = float(item.get("quantity") or 0)
            except (ValueError, TypeError):
                quantity = 0
            if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", line_date):
                return JSONResponse({"error": "Cada Excel debe incluir una celda FECHA válida."}, status_code=400)
            if barcode and origin and destination and quantity > 0:
                lines.append({"origin": origin, "destination": destination, "barcode": barcode, "description": str(item.get("description") or "").strip(), "quantity": quantity, "observation": str(item.get("observation") or "").strip(), "request_date": line_date, "lote": line_lote})
        if not lines:
            return JSONResponse({"error": "No se encontraron líneas válidas con ORIGEN, DESTINO, COD. BARRAS y CANT."}, status_code=400)
        earliest_request_date = min(line["request_date"] for line in lines)
        unique_request_dates = list(dict.fromkeys(line["request_date"] for line in lines))
        lotes_ordered = list(dict.fromkeys(line["lote"] for line in lines))

        client = OdooClient()
        if not client.authenticate():
            return JSONResponse({"error": "No fue posible conectar con Odoo para realizar el seguimiento."}, status_code=503)
        warehouses = client.call_kw("stock.warehouse", "search_read", [[]], {"fields": ["id", "name", "code"]}) or []
        unresolved = sorted({name for line in lines for name in (line["origin"], line["destination"]) if not _transfer_tracking_warehouse_ids(name, warehouses)})
        if unresolved:
            return JSONResponse({"error": f"No se pudo identificar en Odoo: {', '.join(unresolved)}."}, status_code=400)

        routes = {}
        for line in lines:
            # En esta instancia los campos llevan el nombre técnico invertido: O->D = dest->source.
            # Nombres ambiguos (ej. CINEBOL, MEGACENTER) agregan todas las salas que calzan como una sola sala lógica.
            origin_ids = tuple(sorted(_transfer_tracking_warehouse_ids(line["origin"], warehouses)))
            destination_ids = tuple(sorted(_transfer_tracking_warehouse_ids(line["destination"], warehouses)))
            routes.setdefault((origin_ids, destination_ids, line["origin"], line["destination"], line["request_date"]), []).append(line)
        # swt_route_entries guarda una entrada POR CADA combinación (SWT, lote) — un mismo SWT puede
        # satisfacer la misma ruta pedida en varios lotes/archivos (ventanas de fecha distintas que se
        # solapan). route_by_swt (para matching por barcode) ignora el lote a propósito: el cruce de
        # movimiento real en Odoo es por ruta física, no por archivo de origen.
        swt_route_entries = []
        route_by_swt = {}
        swt_by_id = {}
        for (origin_ids, destination_ids, origin_name, destination_name, route_date), route_lines in routes.items():
            domain = [("dest_warehouse_id", "in", list(origin_ids)), ("source_warehouse_id", "in", list(destination_ids)), ("create_date", ">=", f"{route_date} 00:00:00")]
            route_swts = client.call_kw("stock.warehouse.transfer", "search_read", [domain], {"fields": ["id", "name", "state", "create_date", "dest_warehouse_id", "source_warehouse_id"], "order": "create_date asc"}) or []
            route_lote = route_lines[0]["lote"]
            for swt in route_swts:
                swt_by_id[swt["id"]] = swt
                swt_route_entries.append((swt, origin_name, destination_name, route_lote))
                route_by_swt.setdefault(swt["id"], (origin_name, destination_name))
        swt_ids = list(swt_by_id.keys())
        pickings = client.call_kw("stock.picking", "search_read", [[("transfer_id", "in", swt_ids)]], {"fields": ["id", "name", "transfer_id", "state", "create_date", "date_done", "scheduled_date", "location_id", "location_dest_id"]}) if swt_ids else []
        pickings = pickings or []
        location_ids = list({location_id for pick in pickings for location_id in (_transfer_tracking_m2o_id(pick.get("location_id")), _transfer_tracking_m2o_id(pick.get("location_dest_id"))) if location_id})
        locations = client.call_kw("stock.location", "read", [location_ids], {"fields": ["id", "usage", "complete_name"]}) if location_ids else []
        location_map = {loc["id"]: loc for loc in (locations or [])}
        exit_pickings, picks_by_swt = [], {}
        for pick in pickings:
            swt_id = _transfer_tracking_m2o_id(pick.get("transfer_id"))
            picks_by_swt.setdefault(swt_id, []).append(pick)
            dest_loc = location_map.get(_transfer_tracking_m2o_id(pick.get("location_dest_id")), {})
            if dest_loc.get("usage") == "transit":
                exit_pickings.append(pick)
        exit_ids = [pick["id"] for pick in exit_pickings if pick.get("state") == "done"]
        moves = client.call_kw("stock.move", "search_read", [[("picking_id", "in", exit_ids), ("state", "=", "done")]], {"fields": ["picking_id", "product_id", "quantity", "product_uom_qty"]}) if exit_ids else []
        moves = moves or []
        requested_barcodes = list({line["barcode"] for line in lines})
        products = client.call_kw("product.product", "search_read", [[("barcode", "in", requested_barcodes)]], {"fields": ["id", "barcode"]}) or []
        barcode_by_product = {_transfer_tracking_m2o_id(product.get("id")): str(product.get("barcode") or "") for product in products}
        swt_by_exit_picking = {pick["id"]: _transfer_tracking_m2o_id(pick.get("transfer_id")) for pick in exit_pickings}
        moved_by_route_barcode = {}
        for move in moves:
            swt_id = swt_by_exit_picking.get(_transfer_tracking_m2o_id(move.get("picking_id")))
            barcode = barcode_by_product.get(_transfer_tracking_m2o_id(move.get("product_id")))
            if not swt_id or not barcode or swt_id not in route_by_swt:
                continue
            qty = move.get("quantity")
            if qty is None:
                qty = move.get("quantity_done")
            if qty is None:
                qty = move.get("product_uom_qty")
            key = (*route_by_swt[swt_id], barcode)
            aggregate = moved_by_route_barcode.setdefault(key, {"qty": 0.0, "swts": set()})
            aggregate["qty"] += float(qty or 0)
            aggregate["swts"].add(swt_id)

        sku_rows = []
        for line in lines:
            data = moved_by_route_barcode.get((line["origin"], line["destination"], line["barcode"]), {"qty": 0, "swts": set()})
            moved = min(line["quantity"], data["qty"])
            used_swts = sorted(data["swts"], key=lambda sid: str(swt_by_id[sid].get("create_date") or ""))
            swt_states = [swt_by_id[sid].get("state") for sid in used_swts]
            has_transit = any(state == "picking" for state in swt_states)
            missing = max(0, line["quantity"] - moved)
            if moved <= 0:
                status, observation = "NO MOVIDO", "Sin salida procesada para este SKU en la ruta y ventana solicitadas"
            elif missing <= 0 and not has_transit:
                status, observation = "RECIBIDO", ""
            elif missing <= 0:
                status, observation = "EN TRANSITO", "Salida procesada; la recepción aún está pendiente"
            else:
                status, observation = "PARCIAL", "Incluye cantidades en tránsito" if has_transit else "Cantidad movida menor a la solicitada"
            sku_rows.append({"lote": line["lote"], "origen": line["origin"], "destino": line["destination"], "barcode": line["barcode"], "description": line["description"], "requested": line["quantity"], "moved": moved, "missing": missing, "swts": [swt_by_id[sid].get("name") for sid in used_swts], "swt_dates": [_transfer_tracking_date(swt_by_id[sid].get("create_date")) for sid in used_swts], "status": status, "observation": observation or line["observation"], "has_transit": has_transit})

        note_rows = []
        for swt, origin, destination, note_lote in swt_route_entries:
            swt_picks = picks_by_swt.get(swt["id"], [])
            exit_pick = next((pick for pick in swt_picks if location_map.get(_transfer_tracking_m2o_id(pick.get("location_dest_id")), {}).get("usage") == "transit"), None)
            entry_pick = next((pick for pick in swt_picks if location_map.get(_transfer_tracking_m2o_id(pick.get("location_id")), {}).get("usage") == "transit"), None)
            observation = "SWT en borrador, sin notas generadas" if swt.get("state") == "draft" else "Salida procesada; recepción pendiente" if swt.get("state") == "picking" else ""
            note_rows.append({"lote": note_lote, "origen": origin, "destino": destination, "swt": swt.get("name"), "fecha_swt": _transfer_tracking_date(swt.get("create_date")), "estado_swt": swt.get("state") or "-", "nota_salida": exit_pick.get("name") if exit_pick else "-", "estado_salida": exit_pick.get("state") if exit_pick else "-", "fecha_salida": _transfer_tracking_date((exit_pick or {}).get("date_done") or (exit_pick or {}).get("create_date"), True) if exit_pick else "-", "nota_entrada": entry_pick.get("name") if entry_pick else "-", "estado_entrada": entry_pick.get("state") if entry_pick else "-", "fecha_entrada": _transfer_tracking_date((entry_pick or {}).get("date_done") or (entry_pick or {}).get("create_date"), True) if entry_pick else "-", "observacion": observation or None})

        content = _build_transfer_tracking_workbook(lotes_ordered, unique_request_dates, sku_rows, note_rows)
        if len(lotes_ordered) <= 1:
            safe_lote = re.sub(r"[^A-Za-z0-9_-]+", "-", re.sub(r"^\d{2}-\d{2}\s+", "", lotes_ordered[0]) if lotes_ordered else default_lote).strip("-") or "Solicitud"
            filename = f"Seguimiento_Traspasos_{datetime.strptime(earliest_request_date, '%Y-%m-%d').strftime('%d-%m-%Y')}_{safe_lote}.xlsx"
        else:
            parsed = sorted(datetime.strptime(d, "%Y-%m-%d") for d in unique_request_dates)
            if len({(d.year, d.month) for d in parsed}) == 1:
                compact = f"{parsed[0].day:02d}-{parsed[-1].day:02d}-{parsed[0].month:02d}-{parsed[0].year}"
            else:
                compact = f"{parsed[0].strftime('%d%m%Y')}_a_{parsed[-1].strftime('%d%m%Y')}"
            filename = f"Seguimiento_Traspasos_Consolidado_{compact}.xlsx"
        return Response(content=content, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": f'attachment; filename="{filename}"'})
    except Exception as exc:
        logger.error("Error generando seguimiento de traspasos: %s", exc, exc_info=True)
        return JSONResponse({"error": "No se pudo generar el seguimiento de traspasos."}, status_code=500)


@app.post("/api/analyze_all_transfers")
async def analyze_all_transfers(request: Request):
    """
    🧠 ANÁLISIS GLOBAL IA V2.2
    """
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)
    try:
        import importlib
        import global_analysis_v2
        importlib.reload(global_analysis_v2)
        from global_analysis_v2 import analyze_global_to_my_warehouse
        
        data = await request.json()
        products_list = data.get("products", [])
        warehouses = data.get("warehouses", [])
        dest_warehouse_id = data.get("destination_warehouse_id")

        if not products_list or not warehouses:
            return {"analysis": "No hay datos suficientes.", "products": []}

        if not dest_warehouse_id:
            dest_warehouse_id = next((w['id'] for w in warehouses if w.get('id') is not None), None)

        result = analyze_global_to_my_warehouse(products_list, warehouses, dest_warehouse_id)
        return result

    except Exception as e:
        logger.error(f"Error in analyze_all_transfers V2.2: {e}", exc_info=True)
        return {"analysis": f"Error: {str(e)}", "products": []}


# --- New authentication endpoints ---
@app.post("/api/login")
async def login(body: LoginRequest):
    profiles = load_user_data()
    profile = profiles.get(body.username)
    if profile and verify_password(profile.get("password", ""), body.password):
        profile = ensure_profile_defaults(body.username, profile)
        return {
            "status": "success",
            "token": create_token(body.username),
            "user": body.username,
            "avatar": profile.get("avatar"),
            **public_user_permissions(body.username, profile),
        }
    return Response(content=json.dumps({"status": "error", "message": "Credenciales inválidas"}), status_code=401, media_type="application/json")

@app.post("/api/verify_token")
async def verify_token(request: Request):
    data = await request.json()
    token = data.get("token")

    if not token:
        return Response(content=json.dumps({"status": "error"}), status_code=401, media_type="application/json")

    username = decode_token(token)
    if not username:
        return Response(content=json.dumps({"status": "error"}), status_code=401, media_type="application/json")

    profiles = load_user_data()
    if username not in profiles:
        return Response(content=json.dumps({"status": "error"}), status_code=401, media_type="application/json")

    profile = ensure_profile_defaults(username, profiles.get(username, {}))
    return {
        "status": "success",
        "user": username,
        "avatar": profile.get("avatar"),
        **public_user_permissions(username, profile),
    }

@app.post("/api/profile/update")
async def update_profile(request: Request):
    data = await request.json()
    token = data.get("token")

    username = decode_token(token) if token else None
    if not username:
        return Response(status_code=401)
        
    profiles = load_user_data()
    if username not in profiles:
        return Response(status_code=404)

    profiles[username] = ensure_profile_defaults(username, profiles[username])
        
    # Update fields
    updated_any = False
    new_user_id = username
    
    # 1. Username Change
    if "new_username" in data and data["new_username"] and data["new_username"] != username:
        new_name = data["new_username"]
        if new_name in profiles:
            return {"status": "error", "message": "Ese nombre de usuario ya está en uso"}
        
        # Move data
        profiles[new_name] = profiles.pop(username)
        profiles[new_name]["username"] = new_name
        new_user_id = new_name
        updated_any = True

    # 2. Password Change (Note: use new_user_id as index)
    if "new_password" in data and data["new_password"]:
        # Verify old password
        current_pw = data.get("current_password")
        if current_pw and verify_password(profiles[new_user_id].get("password", ""), current_pw):
            profiles[new_user_id]["password"] = generate_password_hash(data["new_password"])
            updated_any = True
        else:
            return {"status": "error", "message": "Contraseña actual incorrecta"}
            
    # 3. Avatar Change
    if "avatar" in data:
        profiles[new_user_id]["avatar"] = data["avatar"]
        updated_any = True
        
    if updated_any:
        save_user_data(profiles)
        
    # Return new user and token if username changed
    return {
        "status": "success",
        "user": new_user_id,
        "token": create_token(new_user_id) if new_user_id != username else None,
        "avatar": profiles[new_user_id].get("avatar"),
        **public_user_permissions(new_user_id, profiles[new_user_id]),
    }


@app.get("/api/admin/users/permissions")
async def list_user_permissions(request: Request):
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)
    if not can_manage_permissions(username, profile):
        return JSONResponse({"error": "Forbidden"}, status_code=403)

    profiles = load_user_data()
    users = [
        public_user_permissions(user_key, user_profile)
        for user_key, user_profile in sorted(profiles.items(), key=lambda item: item[0].lower())
    ]
    return {
        "users": users,
        "access_modes": sorted(WAREHOUSE_ACCESS_MODES),
        "flag_fields": list(PERMISSION_FLAG_FIELDS),
    }


@app.patch("/api/admin/users/permissions/{target_username}")
async def update_user_permissions(target_username: str, request: Request):
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)
    if not can_manage_permissions(username, profile):
        return JSONResponse({"error": "Forbidden"}, status_code=403)

    data = await request.json()
    profiles = load_user_data()
    matched_key = next((key for key in profiles if key.lower() == target_username.lower()), None)
    if not matched_key:
        return JSONResponse({"error": "Usuario no encontrado"}, status_code=404)

    profiles[matched_key] = ensure_profile_defaults(matched_key, profiles[matched_key])

    if "warehouse_access" in data:
        next_access = str(data.get("warehouse_access") or "").strip().upper()
        if next_access not in WAREHOUSE_ACCESS_MODES:
            return JSONResponse({"error": "warehouse_access inválido"}, status_code=400)
        profiles[matched_key]["warehouse_access"] = next_access

    for field in PERMISSION_FLAG_FIELDS:
        if field in data:
            if not isinstance(data[field], bool):
                return JSONResponse({"error": f"{field} debe ser boolean"}, status_code=400)
            profiles[matched_key][field] = data[field]

    save_user_data(profiles)

    return {
        "status": "success",
        "user": public_user_permissions(matched_key, profiles[matched_key]),
    }


@app.get("/api/purchase-orders")
async def get_purchase_orders(request: Request):
    """
    Returns purchase order lines from sync cache (refreshed every 30 min).
    Last 365 days, all states.

    Corrected 2026-09-23: a 365d/~420k líneas (~250MB) este endpoint tardaba 25-30s
    SIEMPRE porque re-leía y re-parseaba el JSON completo con json.load() y lo
    reserializaba sin comprimir en cada request. Ahora sirve un archivo pre-comprimido
    directo del disco con FileResponse — sin tocarlo en Python — para todos los
    warehouse_access: uno sin filtrar (default) y uno pre-filtrado por cada modo
    restringido, todos calculados una sola vez por ciclo de sync (ver cache_write en
    fetch_active_products_data). El filtrado en caliente (get_po_cache_data +
    _po_filtered_payload_cache) queda solo como fallback para el rato entre deployar
    este cambio y el siguiente sync, cuando el sidecar de un modo todavía no existe.
    """
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)

    warehouse_access = get_profile_warehouse_access(username, profile)

    po_sidecar = os.path.join(BASE_DIR, "purchase_orders_cache.json")

    if not os.path.exists(po_sidecar):
        return JSONResponse({"error": "Cache no disponible, espera la próxima sincronización"}, status_code=503)

    accept_encoding = (request.headers.get("accept-encoding") or "").lower()
    base_headers = {
        "X-Next-Sync": _next_sync_time or "",
        "X-Last-Update": str(os.path.getmtime(po_sidecar)),
    }

    try:
        if warehouse_access == DEFAULT_WAREHOUSE_ACCESS:
            if "gzip" in accept_encoding and os.path.exists(po_sidecar + ".gz"):
                return FileResponse(
                    po_sidecar + ".gz",
                    media_type="application/json",
                    headers={**base_headers, "Content-Encoding": "gzip"},
                )
            return FileResponse(po_sidecar, media_type="application/json", headers=base_headers)

        # Perfil restringido: preferir el sidecar pre-filtrado por warehouse_access,
        # calculado una vez por ciclo de sync (ver cache_write en fetch_active_products_data).
        # Evita repetir en cada request el json.load()+filtro de las 419k líneas del
        # archivo completo (~14s de CPU python puro, que con cpus=2.0 alcanza para
        # frenar también a otros usuarios mientras corre).
        # st_size > 0 (no solo exists()): el mount de docker-compose necesita el archivo
        # creado de antemano en el host, así que arranca como placeholder vacío hasta el
        # primer sync que corra con este código — un FileResponse de un JSON vacío
        # rompería el panel para estos perfiles en ese lapso.
        _mode_sidecar = os.path.join(BASE_DIR, f"purchase_orders_cache.{warehouse_access.lower()}.json")
        if os.path.exists(_mode_sidecar) and os.path.getsize(_mode_sidecar) > 0:
            if "gzip" in accept_encoding and os.path.exists(_mode_sidecar + ".gz") and os.path.getsize(_mode_sidecar + ".gz") > 0:
                return FileResponse(
                    _mode_sidecar + ".gz",
                    media_type="application/json",
                    headers={**base_headers, "Content-Encoding": "gzip"},
                )
            return FileResponse(_mode_sidecar, media_type="application/json", headers=base_headers)

        # Fallback (sidecar de este modo todavía no existe, p.ej. justo tras deployar
        # este cambio antes del próximo sync): filtra al vuelo, en un thread aparte
        # para no bloquear a otros requests mientras corre, y memoiza el resultado.
        mtime = os.path.getmtime(po_sidecar)
        cached = _po_filtered_payload_cache.get(warehouse_access)
        if cached and cached["mtime"] == mtime:
            body, gz_body = cached["body"], cached["gz_body"]
        else:
            def _build_filtered_po_payload():
                payload = get_po_cache_data(po_sidecar)  # dict compartido — no mutar in-place
                lines = payload.get("lines", [])
                allowed_names = []
                if os.path.exists(CACHE_FILE):
                    cache_payload = get_cache_data()
                    filtered_cache = filter_cache_payload_for_access(cache_payload, warehouse_access)
                    allowed_names = filtered_cache.get("_allowed_warehouse_names", [])
                lines = [
                    line for line in lines
                    if any(name in str(line.get("entregar_a") or "").upper() for name in allowed_names)
                ]
                logger.info(f"/api/purchase-orders (cache): returned {len(lines)} lines")
                _body = json.dumps({"lines": lines, "total": len(lines)}).encode("utf-8")
                _gz_body = gzip.compress(_body, compresslevel=6)
                return _body, _gz_body

            # El json.load() del sidecar completo (~250MB, ~14s de CPU) es síncrono y
            # bloquearía el único worker de uvicorn para TODOS los requests (incluida la
            # vía rápida por FileResponse de arriba) mientras corre — se corre en un
            # thread para no frenar al resto mientras se arma este payload filtrado.
            body, gz_body = await asyncio.get_event_loop().run_in_executor(None, _build_filtered_po_payload)
            _po_filtered_payload_cache[warehouse_access] = {"mtime": mtime, "body": body, "gz_body": gz_body}

        if "gzip" in accept_encoding:
            return Response(content=gz_body, media_type="application/json",
                             headers={**base_headers, "Content-Encoding": "gzip"})
        return Response(content=body, media_type="application/json", headers=base_headers)

    except Exception as e:
        logger.error(f"Error in /api/purchase-orders: {e}", exc_info=True)
        return JSONResponse({"error": str(e)}, status_code=500)


_suppliers_cache: dict = {"names": [], "ts": 0}
SUPPLIERS_CACHE_TTL = 6 * 3600  # 6h


@app.get("/api/suppliers")
async def get_suppliers(request: Request):
    """
    Lista completa de proveedores desde Odoo (res.partner, supplier_rank>0),
    no solo los que tuvieron OC en los últimos 30 días (a diferencia de
    purchase_orders_cache.json). Cacheada en memoria por SUPPLIERS_CACHE_TTL
    para no golpear Odoo en cada apertura del modal de Análisis de Compras.
    """
    username, profile = get_request_profile(request)
    if not username or not profile:
        return JSONResponse({"error": "Unauthorized"}, status_code=401)

    now = time.time()
    if _suppliers_cache["names"] and (now - _suppliers_cache["ts"]) < SUPPLIERS_CACHE_TTL:
        return {"suppliers": _suppliers_cache["names"]}

    try:
        client = OdooClient()
        if not client.authenticate():
            return JSONResponse({"error": "No se pudo autenticar con Odoo"}, status_code=503)
        partners = client.call_kw("res.partner", "search_read",
            [[("supplier_rank", ">", 0)]], {"fields": ["name"], "limit": 20000}) or []
        # Dedup tolerante a espacios/mayúsculas: distintos partner_id pueden compartir
        # el mismo nombre visible (ej. "ELITE BRANDS S.R.L." con espacio final duplicado).
        seen_names: dict[str, str] = {}
        for p in partners:
            raw = p.get("name")
            if not raw:
                continue
            norm = re.sub(r"\s+", " ", raw).strip()
            if not norm:
                continue
            seen_names.setdefault(norm.upper(), norm)
        names = sorted(seen_names.values())
        _suppliers_cache["names"] = names
        _suppliers_cache["ts"] = now
        return {"suppliers": names}
    except Exception as e:
        logger.error(f"Error in /api/suppliers: {e}", exc_info=True)
        if _suppliers_cache["names"]:
            return {"suppliers": _suppliers_cache["names"]}
        return JSONResponse({"error": str(e)}, status_code=500)


@app.post("/api/purchase-suggestion")
async def purchase_suggestion(request: Request):
    """
    Genera el pedido sugerido por sala combinando cache (stock/tránsito) con
    ventas POS en tiempo real desde Odoo para el rango de fechas seleccionado.
    """
    token = request.headers.get("X-Token") or request.query_params.get("token", "")
    if not decode_token(token):
        return JSONResponse({"error": "Unauthorized"}, status_code=401)

    try:
        body = await request.json()
    except Exception:
        return JSONResponse({"error": "Invalid JSON body"}, status_code=400)

    date_from = (body.get("date_from") or "").strip()
    date_to   = (body.get("date_to")   or "").strip()
    wh_names       = body.get("warehouse_names", [])   # ["ALMACEN CENTRAL", ...]
    category_names  = body.get("category_names",  [])
    supplier_names  = body.get("supplier_names",  [])
    product_barcodes = body.get("product_barcodes", [])  # [] = sin filtro (de OC seleccionada)
    abc_coverage    = body.get("abc_coverage",    {})   # {"A": 21, "B": 14, ...} — objetivo de TRASPASO (días)
    purchase_factor = body.get("purchase_factor", {})   # {"A": 2, "B": 1.5, ...} — factor de COMPRA (× máximo calculado)
    include_archived = bool(body.get("include_archived", False))  # switch "Ver archivados" del frontend
    include_transfers = bool(body.get("include_transfers", True))  # "Con traspaso" (default) vs "Sin traspaso": sala calcula sola, sin asignar traspasos

    if not date_from or not date_to:
        return JSONResponse({"error": "Se requieren date_from y date_to"}, status_code=400)

    try:
        from_dt = datetime.strptime(date_from, "%Y-%m-%d")
        to_dt   = datetime.strptime(date_to,   "%Y-%m-%d")
        days    = max(1, (to_dt - from_dt).days + 1)
    except ValueError:
        return JSONResponse({"error": "Formato de fecha inválido (YYYY-MM-DD)"}, status_code=400)

    # 1. Leer cache
    if not os.path.exists(CACHE_FILE):
        return JSONResponse({"error": "Cache no disponible"}, status_code=503)
    try:
        # P0-3: reusa el dict ya parseado (compartido) en vez de json.load() por request.
        # Este handler solo LEE de `cache`/`products_cache` (confirmado por revisión de
        # código) — no lo muta, así que es seguro compartirlo entre requests concurrentes.
        cache = get_cache_data()
    except Exception as e:
        return JSONResponse({"error": f"Error leyendo cache: {e}"}, status_code=500)

    products_cache    = cache.get("products", [])
    warehouses_cache  = cache.get("warehouses", [])

    # 2. Mapear warehouse_names → objetos de warehouse del cache
    selected_whs = [wh for wh in warehouses_cache if wh.get("name") in wh_names]
    if not selected_whs:
        # Fallback: coincidencia parcial
        selected_whs = [wh for wh in warehouses_cache
                        if any(wh.get("name", "") in n for n in wh_names)]
    if not selected_whs:
        return JSONResponse({"error": "No se encontraron almacenes seleccionados en el cache"}, status_code=400)

    # 3. Filtrar productos por proveedor+fechas (desde PO cache) o barcodes explícitos
    products_list = products_cache if include_archived else [p for p in products_cache if p.get("active", True)]

    # Si hay suppliers, derivar los barcodes del proveedor desde purchase_orders_cache.json.
    # IMPORTANTE: la fecha solo afecta las VENTAS (sales_by_wh). Los productos siempre se
    # incluyen usando TODO el historial del proveedor (sin filtro de fecha) para no perder
    # productos activos que no tuvieron PO exactamente en ese período.
    effective_barcodes: set = set()
    barcode_to_supplier: dict[str, str] = {}
    if supplier_names:
        po_cache_path = os.path.join(BASE_DIR, "purchase_orders_cache.json")
        try:
            with open(po_cache_path) as _f:
                po_data = json.load(_f)
            sup_set = set(s.strip() for s in supplier_names)
            date_filtered_barcodes: set = set()
            for _l in po_data.get("lines", []):
                if _l.get("supplier") in sup_set:
                    bc = _l.get("barcode") or ""
                    if bc:
                        effective_barcodes.add(bc)   # siempre acumula TODO el historial
                        barcode_to_supplier.setdefault(bc, _l.get("supplier"))
                        d = (_l.get("date_order") or "")[:10]
                        if date_from <= d <= date_to:
                            date_filtered_barcodes.add(bc)
            logger.info(f"Barcodes proveedor: {len(date_filtered_barcodes)} en rango, {len(effective_barcodes)} total histórico")
        except Exception as _e:
            logger.warning(f"No se pudo leer PO cache para filtro de proveedor: {_e}")

    # Precios de proveedor y obtener todos los productos del proveedor
    supplier_price_by_pid: dict[int, dict] = {}
    supplier_price_by_tmpl: dict[int, dict] = {}
    
    # 4. Conectar a Odoo
    client = OdooClient()
    if not client.authenticate():
        return JSONResponse({"error": "No se pudo autenticar con Odoo"}, status_code=503)

    if supplier_names:
        try:
            # Usar ilike por cada nombre para tolerar espacios/variantes
            partner_ids_set: set = set()
            for sn in supplier_names:
                _ids = client.call_kw("res.partner", "search",
                    [[("name", "ilike", sn.strip())]], {}) or []
                partner_ids_set.update(_ids)
            partner_ids = list(partner_ids_set)
            if partner_ids:
                sup_info = client.call_kw(
                    "product.supplierinfo", "search_read",
                    [[("partner_id", "in", partner_ids)]],
                    {"fields": ["product_id", "product_tmpl_id", "product_code", "price", "price_old", "date_start", "date_price_update", "write_date", "partner_id"], "order": "write_date desc", "limit": 50000}
                ) or []
                # Agrupar por product_id (variante) y product_tmpl_id (template)
                for si in sup_info:
                    price_val = float(si.get("price") or 0)
                    # price_old = "Precio Anterior" (campo nativo Odoo); fallback al precio actual si no hay histórico
                    prev_val  = float(si.get("price_old") or 0)
                    if prev_val <= 0:
                        prev_val = price_val
                    # Vendor product code (CODIGO PROD del proveedor)
                    vendor_code = si.get("product_code") or ""
                    if vendor_code is False:
                        vendor_code = ""
                    # Fecha: priorizar date_price_update > date_start > write_date
                    date_val = str(si.get("date_price_update") or si.get("date_start") or si.get("write_date") or "")
                    if "T" in date_val:
                        date_val = date_val[:10]
                    elif " " in date_val:
                        date_val = date_val[:10]
                    # Nombre del proveedor (partner_id many2one → [id, display_name])
                    supplier_name = (si.get("partner_id") or [None, ""])[1]
                    # Por variante
                    if si.get("product_id"):
                        _pid = si["product_id"][0]
                        if _pid not in supplier_price_by_pid:
                            supplier_price_by_pid[_pid] = {"price": price_val, "prev_price": prev_val, "date": date_val, "vendor_code": vendor_code, "supplier_name": supplier_name}
                    # Por template (fallback cuando product_id es False)
                    if si.get("product_tmpl_id"):
                        _tmpl = si["product_tmpl_id"][0]
                        if _tmpl not in supplier_price_by_tmpl:
                            supplier_price_by_tmpl[_tmpl] = {"price": price_val, "prev_price": prev_val, "date": date_val, "vendor_code": vendor_code, "supplier_name": supplier_name}
        except Exception as e:
            logger.warning(f"Error fetching supplier prices: {e}")

    # Filtrar products_list para incluir todos los productos del proveedor
    if supplier_names:
        n_before = len(products_list)
        products_list = [
            p for p in products_list 
            if (p.get("barcode") in effective_barcodes) or 
               (p.get("id") in supplier_price_by_pid) or 
               (p.get("product_tmpl_id") in supplier_price_by_tmpl)
        ]
        logger.info(f"Filtro proveedor: {n_before} → {len(products_list)} productos (barcodes={len(effective_barcodes)}, odoo_pid={len(supplier_price_by_pid)}, odoo_tmpl={len(supplier_price_by_tmpl)})")
    elif product_barcodes:
        bc_set = set(product_barcodes)
        products_list = [p for p in products_list if p.get("barcode") in bc_set]

    if category_names:
        n_before_cat = len(products_list)
        products_list = [p for p in products_list if p.get("category_name") in category_names]
        logger.info(f"Filtro categoría: {n_before_cat} → {len(products_list)} productos")

    # Índice product_id → producto del cache
    pid_to_product = {p["id"]: p for p in products_list if p.get("id")}

    # Lookup default_code desde product.template para productos sin código en cache
    live_tmpl_code_map: dict = {}
    tmpl_ids_no_code = list(set(
        p.get("product_tmpl_id") or 0
        for p in products_list if not p.get("default_code")
    ))
    tmpl_ids_no_code = [t for t in tmpl_ids_no_code if t]
    if tmpl_ids_no_code:
        try:
            for batch in [tmpl_ids_no_code[i:i+400] for i in range(0, len(tmpl_ids_no_code), 400)]:
                rows = client.call_kw("product.template", "read", [batch], {"fields": ["id", "default_code"]}) or []
                for row in rows:
                    code = row.get("default_code")
                    if code and code is not False:
                        live_tmpl_code_map[row["id"]] = code
        except Exception as e:
            logger.warning(f"Error fetching template codes in purchase_suggestion: {e}")

    # 5-6. Ventas NETAS del rango por sala. Fuente PRIMARIA = sidecar del sync
    # (daily_sales_cache.json): ventas EXISTENCIAS→cliente MENOS devoluciones, MISMA metodología
    # que el sync que alimenta el grid. NO toca Odoo en vivo. Así cobertura y ABC del pedido
    # coinciden exactamente con lo que se ve en pantalla. Si el rango cae fuera de la ventana
    # precalculada (~120d), se usa una consulta en vivo de respaldo (también EXISTENCIAS + neta).
    wh_ids = [wh["id"] for wh in selected_whs]
    sales_by_wh: dict[int, dict[int, float]] = {wh_id: {} for wh_id in wh_ids}

    _sidecar_sales = _sales_from_daily_sidecar(date_from, date_to, None, wh_ids)
    if _sidecar_sales is not None:
        for pid_str, wh_map in _sidecar_sales.items():
            try:
                pid_i = int(pid_str)
            except (TypeError, ValueError):
                continue
            for wid_str, qty in wh_map.items():
                try:
                    wid_i = int(wid_str)
                except (TypeError, ValueError):
                    continue
                if wid_i in sales_by_wh:
                    sales_by_wh[wid_i][pid_i] = sales_by_wh[wid_i].get(pid_i, 0.0) + float(qty or 0)
        logger.info(f"purchase-suggestion ventas via SIDECAR (sync, sin Odoo en vivo): "
                    f"{date_from}..{date_to}, {sum(len(v) for v in sales_by_wh.values())} pares (pid,sala)")
    else:
        # Respaldo: rango fuera del sidecar → consulta en vivo, misma metodología que el sync
        # (EXISTENCIAS→cliente menos cliente→EXISTENCIAS, clamp >=0) para no descuadrar el grid.
        logger.info(f"purchase-suggestion: rango {date_from}..{date_to} fuera del sidecar → consulta en vivo")
        try:
            customer_loc_ids, loc_to_wh, wh_name_map = _get_sales_meta(client)
            if not loc_to_wh or not customer_loc_ids:
                raise RuntimeError("sin ubicaciones EXISTENCIAS/cliente")
            wh_set = set(wh_ids)
            existencias_loc_ids = [lid for lid, wid in loc_to_wh.items() if wid in wh_set]
            # Corrección 2026-09-24: ALMACEN PISO 3 no aporta a "venta" (ver
            # EXCLUDED_SALE_WAREHOUSE_NAMES) — aunque se pida explícitamente como origen, no cuenta.
            existencias_loc_ids = _drop_excluded_sale_warehouse_locations(existencias_loc_ids, loc_to_wh, wh_name_map)
            # Despachos a Expandia (empresa hermana) tampoco son venta real.
            _excluded_sale_partner_ids = _get_excluded_sale_partner_ids(client)
            _not_excluded_partner_clause = [("picking_id.partner_id.commercial_partner_id", "not in", _excluded_sale_partner_ids)] if _excluded_sale_partner_ids else []
            dt_from = date_from + " 00:00:00"
            dt_to   = date_to   + " 23:59:59"
            base_dom = [("date", ">=", dt_from), ("date", "<=", dt_to), ("state", "=", "done")]

            def _absorb(groups, loc_key, sign):
                for g in groups:
                    lid_val = g.get(loc_key)
                    lid = lid_val[0] if isinstance(lid_val, (list, tuple)) else lid_val
                    wh_id = loc_to_wh.get(lid)
                    if wh_id not in wh_set:
                        continue
                    prod_val = g.get("product_id")
                    pid_val = prod_val[0] if isinstance(prod_val, (list, tuple)) else prod_val
                    if not pid_val:
                        continue
                    sales_by_wh[wh_id][pid_val] = sales_by_wh[wh_id].get(pid_val, 0.0) + sign * float(g.get("quantity") or 0)

            sales_groups = client.call_kw("stock.move.line", "read_group",
                [base_dom + [("location_id", "in", existencias_loc_ids), ("location_dest_id", "in", customer_loc_ids)] + _not_excluded_partner_clause],
                {"fields": ["product_id", "quantity:sum", "location_id"], "groupby": ["location_id", "product_id"], "lazy": False}) or []
            _absorb(sales_groups, "location_id", 1.0)
            ret_groups = client.call_kw("stock.move.line", "read_group",
                [base_dom + [("location_id", "in", customer_loc_ids), ("location_dest_id", "in", existencias_loc_ids)] + _not_excluded_partner_clause],
                {"fields": ["product_id", "quantity:sum", "location_dest_id"], "groupby": ["location_dest_id", "product_id"], "lazy": False}) or []
            _absorb(ret_groups, "location_dest_id", -1.0)
            # Netear: clamp cada (sala,producto) a >= 0
            for _wid, _pm in sales_by_wh.items():
                for _pid in list(_pm.keys()):
                    if _pm[_pid] <= 0:
                        del _pm[_pid]
                    else:
                        _pm[_pid] = round(_pm[_pid], 2)
            logger.info(f"purchase-suggestion ventas via consulta EN VIVO (respaldo): "
                        f"{sum(len(v) for v in sales_by_wh.values())} pares (pid,sala)")
        except Exception as e:
            logger.error(f"Error obteniendo ventas (respaldo en vivo): {e}")
            return JSONResponse({"error": "No se pudieron obtener las ventas del rango"}, status_code=500)

    # ABC consolidado por SCOPE: mismo criterio que la columna "ABC T" del frontend.
    # Ranquea Pareto sobre las ventas reales (ventana = rango de fechas) sumadas SOLO
    # de las salas seleccionadas, no el ABC global de toda la empresa (p.abc_category).
    consolidated_abc_map = build_consolidated_abc_map(sales_by_wh, wh_ids)
    logger.info(f"ABC consolidado (scope): {len(consolidated_abc_map)} productos con categoría")

    # XYZ consolidado por el mismo SCOPE (salas seleccionadas) — doc procedimiento 10.1,
    # columna "XYZ (selectivo)" junto a "ABC (selectivo)".
    consolidated_xyz_map = build_consolidated_xyz_map(products_list, wh_ids)

    # Coherencia de ventana: el motor de traspasos (global_analysis_v2) calcula la venta
    # diaria como product['sales_by_wh'] / days. En el cache ese campo es la ventana FIJA de
    # 30d, pero aquí days = el rango elegido → daría una venta diaria y cobertura que NO
    # coinciden con lo mostrado (ej. dimensiona un traspaso para X días pero en pantalla sale
    # otra cobertura). Reemplazamos sales_by_wh de cada producto por las ventas del RANGO
    # (mismo sidecar del sync, TODAS las salas), para que traspaso, compra y grid usen la
    # misma venta. Solo cuando el rango cae dentro del sidecar (si no, se deja el cache).
    if _sidecar_sales is not None:
        _range_all = _sales_from_daily_sidecar(
            date_from, date_to,
            [p["id"] for p in products_list if p.get("id")],
            None,  # TODAS las salas (donantes incluidos), no solo las seleccionadas
        )
        if _range_all is not None:
            # P0-3 / verificación: products_list puede ser la MISMA lista de dicts que
            # get_cache_data() comparte entre requests. Mutar _p["sales_by_wh"] in-place
            # (como hacía este bloque antes de la cache compartida) corrompería esos
            # productos para TODOS los usuarios futuros hasta el próximo sync. Se arma una
            # lista nueva de copias superficiales — el resto de esta request (incluido
            # allocate_transfers_coordinated más abajo) recibe exactamente el mismo valor
            # de sales_by_wh que antes, solo que en objetos propios de esta request.
            products_list = [
                {**_p, "sales_by_wh": dict(_range_all.get(str(_p.get("id"))) or {})}
                for _p in products_list
            ]

    # (Precios de proveedor ya calculados arriba)

    # 7. Construir filas de respuesta
    def strip_code_prefix(s: str) -> str:
        return re.sub(r"^\[[^\]]*\]\s*", "", s or "")

    # Pre-compute Piso 3 warehouse for SM consolidation
    piso3_wh_for_sm = next(
        (wh for wh in warehouses_cache if "PISO" in (wh.get("name") or "").upper()),
        None
    )
    piso3_selected_ids = {
        wh["id"] for wh in selected_whs if "PISO" in (wh.get("name") or "").upper()
    }

    # 7b. Asignación COORDINADA de traspasos entre salas (motor global_analysis_v2).
    #     Primero traspasos, luego la compra cubre solo el residual. Consolida Piso3 en SM.
    sm_wh = next((wh for wh in selected_whs if "MIGUEL" in (wh.get("name") or "").upper()), None)
    merge_locations = {}
    if sm_wh and piso3_selected_ids:
        for _pid3 in piso3_selected_ids:
            merge_locations[str(_pid3)] = str(sm_wh["id"])
    if not include_transfers:
        # Modo "Sin traspaso": no se analiza ni asigna traspaso alguno entre salas,
        # cada sala calcula su compra sugerida sobre su propio stock (stock_eff más abajo
        # no recibe incoming_sug/pedido_transit del motor coordinado).
        transfer_alloc = {}
    else:
        try:
            import importlib
            import global_analysis_v2
            importlib.reload(global_analysis_v2)
            from global_analysis_v2 import allocate_transfers_coordinated
            dest_ids = [str(wh["id"]) for wh in selected_whs]
            transfer_alloc = allocate_transfers_coordinated(
                products_list, selected_whs, dest_ids, merge_locations=merge_locations,
                abc_coverage=abc_coverage, days=days, abc_map=consolidated_abc_map
            )
        except Exception as _e:
            logger.warning(f"Asignación de traspasos falló, compra sin traspasos: {_e}")
            transfer_alloc = {}

    wh_name_by_id = {str(wh["id"]): wh["name"] for wh in selected_whs}
    selected_name_set = set(wh_name_by_id.values())

    rows = []
    for p in products_list:
        pid       = p.get("id")
        if not pid:
            continue

        # ABC consolidado por scope (salas seleccionadas) en vez del global de la empresa.
        # Sin ventas en el scope -> fallback al global del cache (30d -> 90d -> 180d).
        # Ya no existe la clase 'E': mismo criterio que el ABC-T en pantalla, D si tiene
        # stock en las salas seleccionadas, '-' si no tiene nada.
        scope_stock = sum(float(p.get("stock_by_wh", {}).get(str(wh["id"]), 0.0)) for wh in selected_whs)
        abc       = (
            consolidated_abc_map.get(pid)
            or p.get("abc_category")
            or p.get("abc_category_90d")
            or p.get("abc_category_180d")
            or ('D' if scope_stock > 0 else '-')
        ).upper()
        xyz = consolidated_xyz_map.get(pid, "")

        # Exclusión dura del PEDIDO SUGERIDO (no del reporte): sigue mostrando stock/venta/
        # cobertura normales, pero no se le calcula ni sugiere cantidad de pedido.
        # Nota: Clase D YA NO se excluye (actualización de la regla del procedimiento
        # ATI-PA-INV-003 10.1) — ahora recibe un sugerido conservador, ver rounding a la
        # baja (floor) más abajo en el loop por almacén.
        excluded_from_suggestion = (
            bool(set(p.get("tags") or []) & EXCLUDED_SUGGESTION_TAGS)
            or str(p.get("barcode") or "").startswith(EXCLUDED_SUGGESTION_BARCODE_PREFIXES)
        )
        product_tags = set(p.get("tags") or [])
        is_nuevo = "NUEVO" in product_tags

        purchase_factor_val = float(purchase_factor.get(abc) or 0)
        uom_pack_raw = float(p.get("uom_package") or 0)
        xyz_wh_map = p.get("xyz_wh") or {}
        default_code_for_round = str(p.get("default_code") or "")
        # Vida útil operativa (días) del producto, por barcode o código, para topar el
        # sugerido más abajo (vida_util.json, ver update_vida_util.py).
        vida_util_dias = _VIDA_UTIL_MAP.get(str(p.get("barcode") or "")) or _VIDA_UTIL_MAP.get(default_code_for_round)

        per_wh     = {}
        total_sales = 0.0
        total_stock = 0.0
        total_sug   = 0.0
        has_activity = False

        alloc_p = transfer_alloc.get(str(pid), {})
        incoming_by_dest = alloc_p.get("incoming_by_dest", {})
        pending_capped_by_dest = alloc_p.get("pending_capped_by_dest", {})
        transit_in = p.get("transit_in_by_wh", {}) or {}

        for wh in selected_whs:
            wh_id     = wh["id"]
            wh_id_str = str(wh_id)
            wh_name_upper = (wh.get("name") or "").upper()
            is_piso3  = wh_id in piso3_selected_ids
            sales_qty = float(sales_by_wh.get(wh_id, {}).get(pid, 0.0))
            stock     = float(p.get("stock_by_wh", {}).get(wh_id_str, 0.0))

            # Entrante: traspaso nuevo sugerido + OC pendiente (ventana) + traspaso inter-sala en camino
            incoming_sug   = float(incoming_by_dest.get(wh_id_str, 0.0))
            pedido_transit = float(pending_capped_by_dest.get(wh_id_str, 0.0))
            trasp_transit  = float(transit_in.get(wh_id_str, 0.0))

            # SM: consolidate Piso 3 stock y tránsito into San Miguel column
            if "MIGUEL" in wh_name_upper and piso3_wh_for_sm:
                piso3_key = str(piso3_wh_for_sm["id"])
                stock += float(p.get("stock_by_wh", {}).get(piso3_key, 0.0))
                trasp_transit += float(transit_in.get(piso3_key, 0.0))

            stock_eff      = stock + incoming_sug + pedido_transit + trasp_transit
            venta_diaria   = sales_qty / days if days > 0 else 0.0
            cob_actual     = (stock_eff / venta_diaria) if venta_diaria > 0 else 999.0

            # ABC específico por almacén si existe, sino global (se necesita antes: alimenta
            # el nivel de servicio del motor Min/Max de esta sala)
            abc_info = p.get("abc_by_wh", {}).get(wh_id_str)
            if isinstance(abc_info, dict):
                wh_abc = (abc_info.get('cat') or abc).upper()
            else:
                wh_abc = (str(abc_info) if abc_info else abc).upper()

            # Etiqueta NUEVO: sin historial de venta confiable todavía, se calcula el
            # sugerido como si fuera Clase A - X (prioridad alta, demanda estable) en vez
            # de dejarlo sin clasificar. wh_abc/xyz de VISUALIZACIÓN (reporte) no cambian,
            # solo lo que alimenta el motor y el tope de sobrepaso.
            wh_abc_calc = "A" if is_nuevo else wh_abc

            # Necesidad = (máximo calculado por la sala × factor ABC del modal) − stock efectivo.
            # stock_eff YA incluye traspaso entrante + pedido + tránsito → traspaso primero,
            # la compra cubre solo el residual hacia el objetivo.
            if excluded_from_suggestion:
                sugerido = 0.0
            else:
                sala_sales = [float(v) for v in (xyz_wh_map.get(wh_id_str) or [])][:12]
                sala_sales += [0.0] * (12 - len(sala_sales))
                sala_xyz = _xyz_letter(sala_sales) or 'X'
                sala_xyz_calc = "X" if is_nuevo else sala_xyz
                engine_out = minmax_engine.calculate_min_max(sala_sales, wh_abc_calc, sala_xyz_calc, default_code_for_round)
                maximo_calc = float(engine_out['reference']['max']) if engine_out.get('reference') else 0.0
                objetivo = maximo_calc * purchase_factor_val

                necesidad = max(0.0, objetivo - stock_eff)
                # Redondeo a múltiplo de UxC; si UxC no está definido (0), a múltiplos de 3.
                pack_step = uom_pack_raw if uom_pack_raw > 0 else 3.0

                if wh_abc_calc == "D":
                    # Clase D (rotación pésima): redondeo a la BAJA, nunca por encima del
                    # objetivo. Puede quedar corto hasta ~un paquete (o directamente en 0
                    # si la necesidad real no llega a un paquete completo) — a propósito,
                    # no se fuerza un mínimo de 1 paquete como en A/B/C: para D es preferible
                    # quedarse corto a sobre-comprar inventario que ya rota mal.
                    sugerido = math.floor(necesidad / pack_step) * pack_step if necesidad > 0 else 0.0
                else:
                    sugerido = math.ceil(necesidad / pack_step) * pack_step if necesidad > 0 else 0.0

                    # Guardia de sobrepaso sobre el objetivo (máximo × factor), tolerancia
                    # por clase ABC (COVERAGE_OVERSHOOT_TOL_BY_ABC: A +20%, B +15%, C +10%):
                    # si redondear hacia arriba al paquete dispara el stock por encima del
                    # tope, se baja de a un paquete hasta el mayor múltiplo que sí entra.
                    # `sugerido > 0` aquí implica objetivo > stock_eff (necesidad =
                    # objetivo - stock_eff > 0), o sea stock_eff siempre queda por debajo
                    # de max_target (>= objetivo) — nunca hay un caso legítimo de "ya está
                    # cubierto" en esta guardia, solo redondeo de paquete.
                    # Corrected 2026-09-17: antes se paraba en 1 paquete (nunca en 0) —
                    # una auditoría había encontrado ~6.600 combinaciones producto/sala con
                    # stock_eff=0 que quedaban permanentemente en sugerido=0 solo por ese
                    # piso. Decisión explícita: en salas chicas con paquete (UxC) más
                    # grande que el tope, si ni 1 paquete entra, el sugerido baja a 0 — se
                    # acepta que esa sala quede sin reposición ese ciclo antes que
                    # sobre-comprar por encima del tope ABC.
                    if sugerido > 0 and objetivo > 0:
                        tol = COVERAGE_OVERSHOOT_TOL_BY_ABC.get(wh_abc_calc, COVERAGE_OVERSHOOT_TOL)
                        max_target = objetivo * (1 + tol)
                        while sugerido > 0 and (stock_eff + sugerido) > max_target:
                            sugerido -= pack_step

                # Guardia de vida útil: el sugerido de esta sala no debe empujar la
                # cobertura por encima de los días de vida útil operativa del producto
                # (vida_util.json, por barcode/código). Si el stock actual ya cubre más
                # días que la vida útil, no se sugiere compra alguna para esta sala.
                # venta_diaria (rango de fechas elegido en el modal) puede salir en 0 con
                # un rango corto/sin ventas puntuales aunque el producto sí tenga demanda
                # (p.ej. quiebre de stock esos días) — en ese caso la guardia quedaba
                # completamente desactivada y se sugería sin tope de vida útil. Si no hay
                # venta en el rango, se cae al promedio diario de los últimos 12 meses
                # (mismo `sala_sales` del motor Min/Max) para no perder la guardia.
                venta_diaria_vu = venta_diaria if venta_diaria > 0 else (sum(sala_sales) / 360.0)
                if sugerido > 0 and vida_util_dias and venta_diaria_vu > 0:
                    max_stock_vida_util = venta_diaria_vu * vida_util_dias
                    if stock_eff >= max_stock_vida_util:
                        # El stock YA cubre más días que la vida útil sin sumar nada
                        # nuevo: no se sugiere compra alguna para esta sala.
                        sugerido = 0.0
                    else:
                        # Hay necesidad real (stock actual por debajo del tope), pero si
                        # ni 1 paquete (UxC) entra dentro del tope de vida útil, el
                        # sugerido baja a 0 en vez de forzar un mínimo de 1 paquete de
                        # sobrepaso. Corrected 2026-09-17: decisión explícita — antes se
                        # paraba en 1 paquete (nunca en 0) por el mismo hallazgo de
                        # auditoría de la guardia de sobrepaso ABC (arriba); ahora se
                        # acepta que una sala chica con paquete grande se quede sin
                        # reposición ese ciclo antes que sobre-comprar por encima de la
                        # vida útil del producto.
                        while sugerido > 0 and (stock_eff + sugerido) > max_stock_vida_util:
                            sugerido -= pack_step

            stock_con_sugerido = stock_eff + sugerido
            cob_con_sugerido = (stock_con_sugerido / venta_diaria) if venta_diaria > 0 else 999.0
            per_wh[wh["name"]] = {
                "abc":       wh_abc,
                "sales":     round(sales_qty, 4),
                "stock":     round(stock, 2),
                "sugerido":  int(sugerido),
                "cob_actual": round(cob_actual, 1) if cob_actual < 999 else 999,
                "cob_con_sugerido": round(cob_con_sugerido, 1) if cob_con_sugerido < 999 else 999,
            }
            total_sales += sales_qty
            # Piso 3 excluded from total_stock (already consolidated into SM)
            if not is_piso3:
                total_stock += stock
            total_sug   += sugerido
            if sales_qty > 0 or stock > 0:
                has_activity = True

        # No saltar productos sin actividad, exportar todos los productos
        # if not has_activity and not effective_barcodes and not product_barcodes:
        #     continue

        stock_transito = sum(
            float(p.get("pending_by_wh", {}).get(str(wh["id"]), 0))
            for wh in selected_whs
        )

        # Detalle de pedidos (OC pendiente) por destino: a qué sala/almacén llegan.
        pedido_transito_detail = [
            {"destino": wh["name"], "qty": round(float(p.get("pending_by_wh", {}).get(str(wh["id"]), 0)), 2)}
            for wh in selected_whs
            if float(p.get("pending_by_wh", {}).get(str(wh["id"]), 0)) > 0.05
        ]

        # Traspasos inter-sala EN TRÁNSITO (desde el sync), total y detalle Desde/Hasta
        traspaso_transito = sum(
            float(transit_in.get(str(wh["id"]), 0))
            for wh in selected_whs
        )
        transit_transfers = [
            t for t in (p.get("transit_transfers", []) or [])
            if t.get("hasta") in selected_name_set
        ]

        # Traspasos NUEVOS sugeridos (motor coordinado) → nombres de sala
        sug_transfers = [
            {"source": t["source_name"], "destination": t["dest_name"], "qty": t["qty"]}
            for t in alloc_p.get("transfers", [])
        ]

        tmpl_id    = p.get("product_tmpl_id") or 0
        price_info = supplier_price_by_pid.get(pid) or supplier_price_by_tmpl.get(tmpl_id) or {}
        precio_lista = float(price_info.get("price", 0))
        prev_price   = float(price_info.get("prev_price") or price_info.get("price") or 0)
        fecha_act    = price_info.get("date", "")
        total_sug_int = int(total_sug)
        sub_total    = round(precio_lista * total_sug_int, 2)

        barcode      = p.get("barcode") or ""
        full_name    = p.get("name") or ""
        clean_name   = strip_code_prefix(full_name)
        # Prioridad: vendor_code (product.supplierinfo.product_code) > default_code variante > default_code template
        vendor_code  = price_info.get("vendor_code") or ""
        default_code = vendor_code or p.get("default_code") or live_tmpl_code_map.get(tmpl_id) or ""

        tags = [t for t in (p.get("tags") or []) if t and t != "Ninguno"]
        rows.append({
            "barcode":          barcode,
            "default_code":     default_code,
            "name":             clean_name,
            "full_name":        full_name,
            "tags":             tags,
            "uom_package":      int(uom_pack_raw),
            "abc":              abc,
            "xyz":              xyz,
            "suggestion_excluded": excluded_from_suggestion,
            "per_wh":           per_wh,
            "stock_transito":   round(stock_transito, 2),
            "pedido_transito":  round(stock_transito, 2),
            "pedido_transito_detail": pedido_transito_detail,
            "traspaso_transito": round(traspaso_transito, 2),
            "transit_transfers": transit_transfers,
            "transfers":        sug_transfers,
            "all_sales":        round(total_sales, 4),
            "all_stock":        round(total_stock, 2),
            "sugerido_total":   total_sug_int,
            "precio_lista":     precio_lista,
            "prev_price":       prev_price,
            "fecha_actualizada": fecha_act,
            "sub_total":        sub_total,
            "provider":         price_info.get("supplier_name") or barcode_to_supplier.get(barcode, ""),
            "buyer":            _COMPRADORES_MAP.get(barcode) or _COMPRADORES_MAP.get(default_code) or "",
        })

    logger.info(f"/api/purchase-suggestion: {len(rows)} productos, {len(selected_whs)} salas, {days} días")
    # Mapa nombre→company_id (Odoo): el frontend lo usa para subrayar en amarillo
    # solo los traspasos ENTRE empresas distintas (ATI≠Expandia≠Adaptia).
    warehouse_companies = {
        wh["name"]: (wh.get("company_id") or [None])[0]
        for wh in selected_whs
    }
    return JSONResponse({
        "rows":       rows,
        "warehouses": [wh["name"] for wh in selected_whs],
        "warehouse_companies": warehouse_companies,
        "days":       days,
    })


# ---------------------------------------------------------------------------
# Export enriquecido con datos de compras de Odoo (modal para Annett/Pedro/DiegoU)
# ---------------------------------------------------------------------------

# Mapa código(barcode/default_code) -> comprador. Generado desde el Excel maestro.
_COMPRADORES_FILE = os.path.join(BASE_DIR, "compradores.json")
try:
    with open(_COMPRADORES_FILE, "r", encoding="utf-8") as _cf:
        _COMPRADORES_MAP = {str(k).strip(): str(v).strip() for k, v in json.load(_cf).items()}
    logger.info(f"compradores.json cargado: {len(_COMPRADORES_MAP)} códigos")
except Exception as _ce:
    _COMPRADORES_MAP = {}
    logger.warning(f"No se pudo cargar compradores.json: {_ce}")

# Mapa código(barcode/default_code) -> vida útil operativa en días. Generado desde
# "vita util prod ati 17.09.26.xlsx" (ver update_vida_util.py). Topa el Sugerido de
# compra para que no genere más cobertura que la vida útil del producto.
_VIDA_UTIL_FILE = os.path.join(BASE_DIR, "vida_util.json")
try:
    with open(_VIDA_UTIL_FILE, "r", encoding="utf-8") as _vf:
        _VIDA_UTIL_MAP = {str(k).strip(): float(v) for k, v in json.load(_vf).items()}
    logger.info(f"vida_util.json cargado: {len(_VIDA_UTIL_MAP)} códigos")
except Exception as _ve:
    _VIDA_UTIL_MAP = {}
    logger.warning(f"No se pudo cargar vida_util.json: {_ve}")


@app.post("/api/odoo/purchase-export-data")
async def odoo_purchase_export_data(request: Request):
    """
    Devuelve, por código de producto, los datos de compras de Odoo dentro de un
    rango de fechas, para el export enriquecido de Coberturas.

    ordered_qty/invoiced_qty = OC CONFIRMADAS (purchase.order state purchase+done).
    transit_ordered_qty/transit_invoiced_qty = OC SIN confirmar (state draft+to approve,
    "Solicitud de Cotización" + "A validar") — lo que aún no se vuelve orden de compra.
    Si se pasa selected_warehouses, ambas consultas se filtran a esos almacenes.

    Body: { date_from, date_to, product_codes?: [...], selected_warehouses?: [...] }
    Respuesta: { data: { <codigo>: {ordered_qty, invoiced_qty, transit_ordered_qty,
                 transit_invoiced_qty, fill_rate, supplier_break, buyer} },
                 requested, matched }
    """
    token = request.headers.get("X-Token") or request.query_params.get("token", "")
    if not decode_token(token):
        return JSONResponse({"error": "Unauthorized"}, status_code=401)

    try:
        body = await request.json()
    except Exception:
        return JSONResponse({"error": "Invalid JSON body"}, status_code=400)

    date_from = (body.get("date_from") or "").strip()
    date_to = (body.get("date_to") or "").strip()
    # Rango de fechas independiente para las columnas de tránsito (cae al de pedidos si no viene).
    transit_date_from = (body.get("transit_date_from") or date_from).strip()
    transit_date_to = (body.get("transit_date_to") or date_to).strip()
    product_codes = [str(c).strip() for c in (body.get("product_codes") or []) if str(c).strip()]
    selected_warehouses = [str(w).strip() for w in (body.get("selected_warehouses") or []) if str(w).strip()]

    if not date_from or not date_to:
        return JSONResponse({"error": "Se requieren date_from y date_to"}, status_code=400)
    try:
        from_dt = datetime.strptime(date_from, "%Y-%m-%d")
        to_dt = datetime.strptime(date_to, "%Y-%m-%d")
        transit_from_dt = datetime.strptime(transit_date_from, "%Y-%m-%d")
        transit_to_dt = datetime.strptime(transit_date_to, "%Y-%m-%d")
    except ValueError:
        return JSONResponse({"error": "Formato de fecha inválido (YYYY-MM-DD)"}, status_code=400)
    if from_dt > to_dt:
        return JSONResponse({"error": "date_from no puede ser mayor a date_to"}, status_code=400)
    if transit_from_dt > transit_to_dt:
        return JSONResponse({"error": "transit_date_from no puede ser mayor a transit_date_to"}, status_code=400)

    code_set = set(product_codes)

    client = OdooClient()
    if not client.authenticate():
        return JSONResponse({"error": "No se pudo conectar a Odoo"}, status_code=502)

    try:
        # Multi-compañía: sin allowed_company_ids, las reglas de registro de Odoo ocultan
        # los pedidos de compañías ajenas a la del usuario API (p.ej. Expandía). Forzamos
        # el contexto a TODAS las compañías para que el export incluya Expandía central/Velarde.
        all_company_ids = [
            c["id"] for c in (
                client.call_kw("res.company", "search_read", [[]], {"fields": ["id"]}) or []
            )
        ]
        po_context = {"allowed_company_ids": all_company_ids} if all_company_ids else {}

        # Cant. Pedida/Facturada = OC ya CONFIRMADAS (Orden de Compra + Bloqueado).
        # Cant. Pedida/Facturada Tránsito = todavía SIN confirmar (Solicitud de Cotización +
        # A validar) — lo que está "en camino a confirmarse", no lo ya recibido físicamente.
        PO_STATES_CONFIRMED = ["purchase", "done"]
        PO_STATES_TRANSIT = ["draft", "to approve"]

        # Las solicitudes generadas por integraciones usan OdooBot como comprador. El
        # informe de Compras de Odoo usado para la conciliacion las excluye; incluirlas
        # aqui era la causa principal de que Cant. Pedida quedara por encima del amarillo.
        def _fetch_po_lines(d_from, d_to, states):
            """Líneas de compra en `states` cuyo pedido cae en el rango, agrupadas por product_id."""
            domain = [
                ("order_id.date_order", ">=", f"{d_from} 00:00:00"),
                ("order_id.date_order", "<=", f"{d_to} 23:59:59"),
                ("state", "in", states),
            ]
            # res.users.search_read oculta al usuario tecnico por reglas de registro,
            # pero el dominio relacional sobre la orden si puede filtrarlo.
            domain.append(("order_id.user_id.name", "!=", "OdooBot"))
            if selected_warehouses:
                domain.append(("order_id.picking_type_id.warehouse_id.name", "in", selected_warehouses))
            groups = client.call_kw(
                "purchase.order.line", "read_group",
                [domain, ["product_id", "product_qty:sum", "qty_received:sum", "qty_invoiced:sum"], ["product_id"]],
                {"lazy": False, "context": po_context},
            ) or []
            acc_by_pid = {}
            for g in groups:
                pid_field = g.get("product_id")
                if not pid_field:
                    continue
                pid = pid_field[0] if isinstance(pid_field, (list, tuple)) else pid_field
                acc = acc_by_pid.setdefault(pid, {"ordered": 0.0, "received": 0.0, "invoiced": 0.0})
                acc["ordered"] += float(g.get("product_qty") or 0)
                acc["received"] += float(g.get("qty_received") or 0)
                acc["invoiced"] += float(g.get("qty_invoiced") or 0)
            return acc_by_pid

        # Pedidos confirmados en su rango; tránsito (sin confirmar) en su propio rango.
        # Estados distintos siempre -> nunca se puede reutilizar la misma consulta.
        by_pid = _fetch_po_lines(date_from, date_to, PO_STATES_CONFIRMED)
        transit_by_pid = _fetch_po_lines(transit_date_from, transit_date_to, PO_STATES_TRANSIT)

        # Resolver códigos (barcode / default_code) de cada product_id (de ambos rangos)
        pids = list({*by_pid.keys(), *transit_by_pid.keys()})
        code_by_pid = {}
        for i in range(0, len(pids), 500):
            chunk = pids[i:i + 500]
            recs = client.call_kw(
                "product.product", "read",
                [chunk, ["barcode", "default_code"]],
                {"context": po_context},
            ) or []
            for r in recs:
                code_by_pid[r["id"]] = (
                    (r.get("barcode") or "").strip(),
                    (r.get("default_code") or "").strip(),
                )

        # Respaldo de comprador desde la OC mas reciente del mismo rango. El maestro
        # compradores.json sigue teniendo prioridad, pero no cubre productos nuevos.
        buyer_by_pid = {}
        missing_buyer_pids = [
            pid for pid in pids
            if not any(_COMPRADORES_MAP.get(code) for code in code_by_pid.get(pid, ()))
        ]
        for i in range(0, len(missing_buyer_pids), 500):
            chunk = missing_buyer_pids[i:i + 500]
            line_domain = [
                ("product_id", "in", chunk),
                ("order_id.date_order", ">=", f"{date_from} 00:00:00"),
                ("order_id.date_order", "<=", f"{date_to} 23:59:59"),
                ("state", "in", PO_STATES_CONFIRMED),
            ]
            line_domain.append(("order_id.user_id.name", "!=", "OdooBot"))
            if selected_warehouses:
                line_domain.append(("order_id.picking_type_id.warehouse_id.name", "in", selected_warehouses))
            lines = client.call_kw(
                "purchase.order.line", "search_read", [line_domain],
                {"fields": ["product_id", "order_id"], "order": "order_id desc", "limit": 50000, "context": po_context},
            ) or []
            order_ids = list({line["order_id"][0] for line in lines if line.get("order_id")})
            order_buyer = {}
            for j in range(0, len(order_ids), 500):
                for order in client.call_kw(
                    "purchase.order", "read", [order_ids[j:j + 500], ["user_id"]], {"context": po_context},
                ) or []:
                    order_buyer[order["id"]] = order.get("user_id", [None, ""])[1] if order.get("user_id") else ""
            for line in lines:
                pid_field, order_field = line.get("product_id"), line.get("order_id")
                if not pid_field or not order_field:
                    continue
                pid = pid_field[0]
                if pid not in buyer_by_pid:
                    buyer_by_pid[pid] = order_buyer.get(order_field[0], "")

        # Construir respuesta indexada por barcode Y default_code (unión de ambos rangos)
        data = {}
        matched = 0
        for pid in pids:
            acc = by_pid.get(pid, {"ordered": 0.0, "received": 0.0, "invoiced": 0.0})
            t_acc = transit_by_pid.get(pid, {"ordered": 0.0, "received": 0.0, "invoiced": 0.0})
            ordered = acc["ordered"]
            invoiced = acc["invoiced"]
            fill_rate = (invoiced / ordered) if ordered > 0 else 0.0
            entry = {
                "ordered_qty": round(ordered, 2),
                "invoiced_qty": round(invoiced, 2),
                "transit_ordered_qty": round(max(t_acc["ordered"] - t_acc["received"], 0.0), 2),
                "transit_invoiced_qty": round(max(t_acc["invoiced"] - t_acc["received"], 0.0), 2),
                "fill_rate": round(fill_rate, 4),
                "supplier_break": "Sí" if (ordered > 0 and invoiced <= 0) else "",
            }
            barcode, default_code = code_by_pid.get(pid, ("", ""))
            buyer = _COMPRADORES_MAP.get(barcode) or _COMPRADORES_MAP.get(default_code) or buyer_by_pid.get(pid, "")
            entry["buyer"] = buyer
            for code in (barcode, default_code):
                if not code:
                    continue
                if code_set and code not in code_set:
                    continue
                data[code] = entry
                matched += 1

        # Comprador: viene de compradores.json (por código), NO depende de tener líneas de
        # compra en el rango/estado consultado. Sin esto, un producto sin OC en el rango se
        # queda sin comprador aunque compradores.json sí lo tenga.
        for code in code_set:
            if code in data:
                continue
            buyer = _COMPRADORES_MAP.get(code) or ""
            if not buyer:
                continue
            data[code] = {
                "ordered_qty": 0.0, "invoiced_qty": 0.0,
                "transit_ordered_qty": 0.0, "transit_invoiced_qty": 0.0,
                "fill_rate": 0.0, "supplier_break": "", "buyer": buyer,
            }
            matched += 1

        logger.info(
            f"/api/odoo/purchase-export-data: {len(product_codes)} solicitados, "
            f"{len(by_pid)} productos con compras, {len(data)} códigos con match"
        )
        return JSONResponse({"data": data, "requested": len(product_codes), "matched": len(data)})
    except Exception as e:
        logger.error(f"Error en /api/odoo/purchase-export-data: {e}", exc_info=True)
        return JSONResponse({"error": f"Error consultando Odoo: {e}"}, status_code=500)


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=5176)
