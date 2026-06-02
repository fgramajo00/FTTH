"""
Pipeline TAU v3 — delta diario + rescate de DESCONOCIDO/UNKNOW.

Cambios vs v2:
  - Delta diario: solo OTs nuevas van a fase LOCALIZAR (cache JSON).
  - Fix matching grid: dual-key (ontId hex + serial original).
  - Fase RESCATE: DESCONOCIDO/UNKNOW con SN válido → gpon/values directo.
  - UNKNOW contabilizado en resumen (antes se perdía).
  - Delays 1s + backoff exponencial en 429/5xx.
  - Sub-clasificación de DESCONOCIDO: SN_INVALIDO, SIN_OLT, TAU_TIMEOUT,
    NO_EN_GRID, UNKNOW_TAU.

Flujo:
  1. Token desde Edge (reusa tau_token.txt).
  2. FASE LOCALIZAR: solo OTs nuevas (delta) → LastMetricsByOnt.
     Las ya conocidas cargan OLT/slot/port desde cache.
  3. FASE ESTADO: agrupar por puerto, metricsGrid → estado_servicio.
     Matching dual-key para evitar falsos DESCONOCIDO.
  4. FILTRADO: DEGRADED + INTERRUPTED → fases RXONT + DETALLE.
  5. FASE RESCATE: DESCONOCIDO + UNKNOW con SN válido → gpon/values directo.
     Si rxOnt malo → detalle completo. Si bueno → loguear estado real.
  6. FASE RXONT: gpon/values/{SN} → tau_rxOnt.
  7. FASE DETALLE: InfoByOnt + metricsCards + historicdown.

Requisitos:
    pip install pandas openpyxl requests selenium

Uso:
    python tau_problematicas_v3.py
"""

import base64
import json
import logging
import os
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from time import sleep

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC


# ========= CONFIG =========
# El script vive en C:\...\Tesis\ pero lee/escribe los datos en la carpeta
# oficial donde los otros scripts del pipeline (descargar_insumos,
# procesar_unificado, completar_seriales_sf) generan final.xlsx.
SCRIPT_DIR = Path(__file__).resolve().parent
DATOS_DIR = Path(r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos")
ARCHIVO_ENTRADA = DATOS_DIR / "final.xlsx"

# El token y los logs quedan al lado del script (no en la carpeta de datos).
TRASH_DIR = SCRIPT_DIR / "trash"
TOKEN_FILE = SCRIPT_DIR / "tau_token.txt"


HOJA_TOTAL = "Total"
HOJA_FILTRADA = "Sin_Senal_ONT"
HOJA_DETALLE = "TAU_Detalle"

# Endpoints TAU
BASE_GPON = "https://tau-bff.telecom.com.ar/api/services/gpon/values"
BASE_ONT = "https://tau-bff.telecom.com.ar/api/services/ont"
EP_LASTMETRICS = f"{BASE_ONT}/LastMetricsByOnt"
EP_INFO = f"{BASE_ONT}/InfoByOnt"
EP_METRICS = f"{BASE_ONT}/metricsCards"
EP_HISTORIC = f"{BASE_ONT}/historicdown"
EP_PORT_GRID = "https://tau-bff.telecom.com.ar/api/services/port/metricsGrid"
REQUEST_TIMEOUT = 20

# Batch / pausas  (v3.1: ajustados post-prueba, sin 429 en 3500+ requests)
BATCH_SIZE = 50
DELAY = 0.3           # v3: 1.0 → v3.1: 0.3 (igual que v2, sin 429)
DELAY_LOTE = 3        # v3: 5   → v3.1: 3 (igual que v2)
MAX_REINTENTOS = 3
DELAY_REINTENTO = 5   # base para backoff exponencial
PAUSA_ENTRE_ONTS = 0.5  # v3: 1.0 → v3.1: 0.5 (v2 era 0.05, esto es 10x más seguro)

# Rescate: timeout agresivo, las que no responden en 5s están muertas
RESCATE_TIMEOUT = 5
RESCATE_MAX_REINTENTOS = 1
RESCATE_CACHE_DIAS = 7   # no reintentar ONTs inalcanzables por 7 días

# Token
TOKEN_MARGIN_SECS = 120
EDGE_DRIVER = ""  # vacío → Selenium Manager descarga el driver correcto
LOGIN_WAIT_SECS = 300

# Filtro de rxOnt
VALORES_FILTRO = {"error", "nan", "sin ont", "--", "no-data"}

# Columnas de salida para la hoja Total
COLUMNAS_SALIDA = [
    "Periodo", "Base_Red", "supervisor", "tecnico", "fecha_cierre",
    "codcaso", "id_ot", "Appointmentnumber", "tipo_trabajo",
    "numero_identificacion", "Telef_Contacto", "Calle", "Localidad",
    "Serial Number", "estado_servicio", "pod2d", "pod1d", "tau_rxOnt",
]

# Estados imputables (= los que pasan a fase rxOnt + detalle)
ESTADOS_IMPUTABLES = {"DEGRADED", "INTERRUPTED"}

# Estados que disparan la fase RESCATE (gpon/values directo)
ESTADOS_RESCATE = {"DESCONOCIDO", "UNKNOW"}

# Cache de localización (OLT/slot/port no cambia, la ONT no se mueve de puerto)
CACHE_LOC_FILE = SCRIPT_DIR / "tau_cache_loc.json"
CACHE_DELTA_FILE = SCRIPT_DIR / "tau_ultima_corrida.json"
CACHE_INALCANZABLES_FILE = SCRIPT_DIR / "tau_inalcanzables.json"

HEADERS_BASE = {
    "accept": "application/json, text/plain, */*",
    "accept-language": "es,es-ES;q=0.9,en;q=0.8,en-GB;q=0.7,en-US;q=0.6,es-AR;q=0.5",
    "referer": "https://tau.telecom.com.ar/",
    "sec-ch-ua": '"Chromium";v="148", "Not-A.Brand";v="24", "Microsoft Edge";v="148"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-site",
}


# ========= LOGGING =========
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"tau_pipeline_v2_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)
logging.getLogger("selenium").setLevel(logging.WARNING)
logging.getLogger("urllib3").setLevel(logging.WARNING)


# ========= TOKEN =========
def _jwt_payload(token: str):
    try:
        parts = token.split(".")
        if len(parts) != 3:
            return None
        b64 = parts[1] + "=" * (-len(parts[1]) % 4)
        return json.loads(base64.urlsafe_b64decode(b64))
    except Exception:
        return None


def token_valido(token: str) -> bool:
    if not token:
        return False
    p = _jwt_payload(token)
    if not p:
        return False
    return p.get("exp", 0) > time.time() + TOKEN_MARGIN_SECS


def token_info(token: str) -> str:
    p = _jwt_payload(token) or {}
    exp = p.get("exp")
    if not exp:
        return "sin exp"
    restantes = exp - time.time()
    return f"expira en {restantes/3600:.1f}h  (legajo={p.get('legajo','?')})"


def cargar_token_cache() -> str | None:
    if not TOKEN_FILE.exists():
        return None
    t = TOKEN_FILE.read_text(encoding="utf-8").strip()
    if t.lower().startswith("bearer "):
        t = t[7:].strip()
    return t if token_valido(t) else None


def _extraer_jwt_de_texto(texto: str) -> str | None:
    """Busca un JWT válido dentro de un string arbitrario."""
    if not texto:
        return None
    for parte in texto.replace('"', ' ').replace("'", " ").split():
        if parte.startswith("eyJ") and parte.count(".") == 2:
            limpio = parte.rstrip(",;)]}").lstrip("([{")
            if token_valido(limpio):
                return limpio
    return None


def capturar_token_desde_edge() -> str:
    log.info("Abriendo Edge para capturar token...")

    options = webdriver.EdgeOptions()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--log-level=3")
    options.add_argument("--disable-logging")
    options.add_argument("--silent")
    options.add_argument("--disable-dev-shm-usage")
    options.add_experimental_option("excludeSwitches",
                                    ["enable-automation", "enable-logging"])
    options.add_experimental_option("useAutomationExtension", False)

    # Intentar ambas capabilities — la que el browser no reconozca la ignora
    options.set_capability("goog:loggingPrefs", {"performance": "ALL"})
    options.set_capability("ms:loggingPrefs", {"performance": "ALL"})

    if EDGE_DRIVER and Path(EDGE_DRIVER).exists():
        service = Service(executable_path=EDGE_DRIVER)
    else:
        service = Service()
    service.log_path = os.devnull
    if os.name == "nt":
        service.creation_flags = subprocess.CREATE_NO_WINDOW

    driver = webdriver.Edge(service=service, options=options)

    try:
        driver.get("https://tau.telecom.com.ar")

        print("\n" + "=" * 55)
        print(" Escaneá el QR para loguearte a TAU")
        print(f"  Esperando que termines el login (máx {LOGIN_WAIT_SECS}s)...")
        print("=" * 55)

        wait = WebDriverWait(driver, LOGIN_WAIT_SECS)
        try:
            wait.until(EC.url_contains("tau.telecom.com.ar"))
            wait.until_not(EC.url_contains("doblefactor"))
            wait.until_not(EC.url_contains("personal.com.ar"))
            log.info("Login detectado")
        except Exception:
            raise RuntimeError("Tiempo de espera agotado en el login")

        # Esperar a que la app cargue y el token esté disponible
        sleep(5)

        token = None

        # ── ESTRATEGIA 1: Interceptar via CDP (Chrome DevTools Protocol) ──
        # Registramos un listener CDP y disparamos un fetch para capturar
        # el header Authorization en vuelo.
        log.info("Estrategia 1: captura via CDP Network...")
        try:
            # Habilitar dominio Network via CDP
            driver.execute_cdp_cmd("Network.enable", {})
            sleep(1)

            # Disparar request que fuerza el header Authorization
            driver.execute_script("""
                fetch('https://tau-bff.telecom.com.ar/api/services/gpon/values/TEST', {
                    credentials: 'include'
                });
            """)
            sleep(3)

            # Leer performance logs
            try:
                logs = driver.get_log("performance")
            except Exception:
                logs = []

            for entry in logs:
                try:
                    msg = json.loads(entry["message"])["message"]
                    method = msg.get("method", "")
                    if method not in ("Network.requestWillBeSent",
                                      "Network.requestWillBeSentExtraInfo"):
                        continue
                    # requestWillBeSent tiene params.request.headers
                    hdrs = (msg.get("params", {}).get("headers", {}) or
                            msg.get("params", {}).get("request", {}).get("headers", {}))
                    auth = hdrs.get("authorization") or hdrs.get("Authorization") or ""
                    if auth.startswith("Bearer "):
                        candidato = auth[7:].strip()
                        if token_valido(candidato):
                            token = candidato
                            log.info("Token capturado via CDP Network logs")
                            break
                except Exception:
                    continue
        except Exception as e:
            log.warning(f"Estrategia 1 falló: {e}")

        # ── ESTRATEGIA 2: Interceptar via JS — XMLHttpRequest monkey-patch ──
        if not token:
            log.info("Estrategia 2: interceptar via JS monkey-patch...")
            try:
                driver.execute_script("""
                    window.__capturedAuthToken = null;
                    (function() {
                        var origOpen = XMLHttpRequest.prototype.open;
                        var origSetHeader = XMLHttpRequest.prototype.setRequestHeader;
                        XMLHttpRequest.prototype.setRequestHeader = function(name, value) {
                            if (name.toLowerCase() === 'authorization' && value.startsWith('Bearer ')) {
                                window.__capturedAuthToken = value.substring(7);
                            }
                            return origSetHeader.apply(this, arguments);
                        };
                        var origFetch = window.fetch;
                        window.fetch = function() {
                            var args = arguments;
                            if (args[1] && args[1].headers) {
                                var h = args[1].headers;
                                var auth = h['authorization'] || h['Authorization'] || '';
                                if (auth.startsWith('Bearer ')) {
                                    window.__capturedAuthToken = auth.substring(7);
                                }
                            }
                            return origFetch.apply(this, args);
                        };
                    })();
                """)
                # Navegar a una página que dispare requests con auth
                driver.execute_script("""
                    fetch('https://tau-bff.telecom.com.ar/api/services/gpon/values/TEST', {
                        credentials: 'include'
                    });
                """)
                sleep(3)
                captured = driver.execute_script("return window.__capturedAuthToken;")
                if captured and token_valido(captured):
                    token = captured
                    log.info("Token capturado via JS monkey-patch")
            except Exception as e:
                log.warning(f"Estrategia 2 falló: {e}")

        # ── ESTRATEGIA 3: Buscar en localStorage / sessionStorage ──
        if not token:
            log.info("Estrategia 3: buscando en storage del browser...")
            for store in ("localStorage", "sessionStorage"):
                try:
                    keys = driver.execute_script(
                        f"return Object.keys(window.{store});")
                    for k in (keys or []):
                        val = driver.execute_script(
                            f"return window.{store}.getItem(arguments[0]);", k)
                        found = _extraer_jwt_de_texto(val)
                        if found:
                            token = found
                            log.info(f"Token extraído de {store}['{k}']")
                            break
                except Exception:
                    continue
                if token:
                    break

        # ── ESTRATEGIA 4: Buscar en cookies ──
        if not token:
            log.info("Estrategia 4: buscando en cookies...")
            try:
                cookies = driver.get_cookies()
                for c in cookies:
                    found = _extraer_jwt_de_texto(c.get("value", ""))
                    if found:
                        token = found
                        log.info(f"Token extraído de cookie '{c['name']}'")
                        break
            except Exception as e:
                log.warning(f"Estrategia 4 falló: {e}")

        # ── ESTRATEGIA 5: Evaluar si hay un objeto global con el token ──
        if not token:
            log.info("Estrategia 5: buscando en objetos JS globales...")
            try:
                # Muchas SPAs guardan el token en un store accesible
                scripts = [
                    # Angular / interceptors
                    "return document.cookie;",
                    # Buscar en todos los keys de sessionStorage con JSON
                    """
                    var t = null;
                    for (var i = 0; i < sessionStorage.length; i++) {
                        var k = sessionStorage.key(i);
                        var v = sessionStorage.getItem(k);
                        try { v = JSON.stringify(JSON.parse(v)); } catch(e) {}
                        if (v && v.indexOf('eyJ') >= 0) { t = v; break; }
                    }
                    return t;
                    """,
                ]
                for script in scripts:
                    try:
                        result = driver.execute_script(script)
                        found = _extraer_jwt_de_texto(str(result))
                        if found:
                            token = found
                            log.info("Token encontrado en JS global")
                            break
                    except Exception:
                        continue
            except Exception as e:
                log.warning(f"Estrategia 5 falló: {e}")

        if not token:
            raise RuntimeError(
                "No se pudo capturar el token con ninguna estrategia. "
                "Verificá que el login haya completado correctamente "
                "y que TAU haya cargado la página principal."
            )

        log.info(f"Token capturado ({len(token)} chars, {token_info(token)})")
        TOKEN_FILE.write_text(token, encoding="utf-8")
        log.info(f"Token cacheado en {TOKEN_FILE}")
        return token
    finally:
        try:
            driver.quit()
        except Exception:
            pass


def obtener_token(forzar: bool = False) -> str:
    if not forzar:
        cached = cargar_token_cache()
        if cached:
            log.info(f"Token en cache: {token_info(cached)}")
            return cached
        log.info("Sin token válido en cache — relogueando...")
    return capturar_token_desde_edge()


def construir_headers(token: str) -> dict:
    return {**HEADERS_BASE, "authorization": f"Bearer {token}"}


# ========= CACHE DE LOCALIZACIÓN =========
def cargar_cache_loc() -> dict:
    """Carga cache de localización {serial_lower: {olt, slot, port, ontId, ts}}."""
    if not CACHE_LOC_FILE.exists():
        return {}
    try:
        data = json.loads(CACHE_LOC_FILE.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return data
    except Exception as e:
        log.warning(f"Cache loc corrupto, ignorando: {e}")
    return {}


def guardar_cache_loc(cache: dict):
    CACHE_LOC_FILE.write_text(
        json.dumps(cache, ensure_ascii=False, indent=1),
        encoding="utf-8"
    )


def cargar_delta_info() -> dict:
    """Carga info de última corrida {ultima_fecha, seriales_procesados}."""
    if not CACHE_DELTA_FILE.exists():
        return {}
    try:
        return json.loads(CACHE_DELTA_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def guardar_delta_info(info: dict):
    CACHE_DELTA_FILE.write_text(
        json.dumps(info, ensure_ascii=False, indent=1),
        encoding="utf-8"
    )


def cargar_inalcanzables() -> dict:
    """Carga cache de ONTs inalcanzables {serial_lower: timestamp_iso}."""
    if not CACHE_INALCANZABLES_FILE.exists():
        return {}
    try:
        data = json.loads(CACHE_INALCANZABLES_FILE.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            return {}
        # Purgar entradas viejas (> RESCATE_CACHE_DIAS)
        from datetime import timedelta
        ahora = datetime.now()
        vigentes = {}
        for sn, ts in data.items():
            try:
                fecha = datetime.fromisoformat(ts)
                if (ahora - fecha).days < RESCATE_CACHE_DIAS:
                    vigentes[sn] = ts
            except Exception:
                pass
        return vigentes
    except Exception:
        return {}


def guardar_inalcanzables(cache: dict):
    CACHE_INALCANZABLES_FILE.write_text(
        json.dumps(cache, ensure_ascii=False, indent=1),
        encoding="utf-8"
    )


def calcular_delta(df: pd.DataFrame, cache_loc: dict) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Separa OTs en nuevas (sin cache) y cacheadas (con localización)."""
    seriales = df["Serial Number"].astype(str).str.strip().str.lower()
    mask_en_cache = seriales.isin(cache_loc.keys())
    df_nuevas = df[~mask_en_cache].copy()
    df_cacheadas = df[mask_en_cache].copy()
    log.info(f"Delta: {len(df_nuevas)} nuevas + {len(df_cacheadas)} en cache "
             f"= {len(df)} total")
    return df_nuevas, df_cacheadas


def aplicar_cache_loc(df: pd.DataFrame, cache_loc: dict) -> pd.DataFrame:
    """Aplica la localización cacheada a las OTs conocidas."""
    for i, row in df.iterrows():
        sn = str(row.get("Serial Number", "")).strip().lower()
        cached = cache_loc.get(sn)
        if cached:
            df.at[i, "olt"] = cached.get("olt")
            df.at[i, "slot"] = cached.get("slot")
            df.at[i, "port"] = cached.get("port")
            df.at[i, "ontId"] = cached.get("ontId")
            df.at[i, "_consulta_loc"] = "CACHE"
    return df


# ========= BACKOFF =========
def backoff_delay(intento: int, base: float = None):
    """Delay exponencial: base * 2^intento."""
    if base is None:
        base = DELAY_REINTENTO
    delay = base * (2 ** (intento - 1))
    delay = min(delay, 60)  # cap en 60s
    log.info(f"  Backoff: esperando {delay:.0f}s (intento {intento})")
    sleep(delay)


# ========= HELPERS HTTP =========
def serial_to_ont_id(sn):
    if pd.isna(sn):
        return None
    sn = str(sn).strip()
    if len(sn) == 16:
        return sn.lower()
    if len(sn) == 12:
        return (sn[:4].encode("ascii").hex() + sn[4:]).lower()
    return None


def post_ont(session, url, body, _intento=1):
    try:
        r = session.post(url, json=body, timeout=REQUEST_TIMEOUT)
        if r.status_code == 401:
            raise RuntimeError("TOKEN_EXPIRADO")
        if r.status_code == 429:
            if _intento <= MAX_REINTENTOS:
                backoff_delay(_intento)
                return post_ont(session, url, body, _intento + 1)
            return {"_error": "HTTP_429_RATE_LIMIT"}
        if r.status_code == 204 or not r.content:
            return None
        if r.status_code >= 500:
            if _intento <= MAX_REINTENTOS:
                backoff_delay(_intento)
                return post_ont(session, url, body, _intento + 1)
            return {"_error": f"HTTP_{r.status_code}"}
        if r.status_code >= 400:
            return {"_error": f"HTTP_{r.status_code}"}
        return r.json()
    except requests.exceptions.RequestException as e:
        if _intento <= MAX_REINTENTOS:
            backoff_delay(_intento)
            return post_ont(session, url, body, _intento + 1)
        return {"_error": f"REQ_{type(e).__name__}"}
    except ValueError:
        return {"_error": "JSON_INVALID"}


def _mapear_estado_tau(estado_grid) -> str:
    if not estado_grid:
        return "DESCONOCIDO"
    e = str(estado_grid).strip().upper()
    if e == "GOOD":
        return "OK"
    return e


def _parse_port_grid(data: dict) -> dict:
    """Parsea metricsGrid con dual-key: almacena por serial original Y por ontId hex."""
    if not isinstance(data, dict):
        return {}
    schema = data.get("dataSchema") or {}
    cols = schema.get("columnNames") or []
    rows = data.get("rows") or []
    out = {}
    for r in rows:
        if len(r) != len(cols):
            continue
        d = dict(zip(cols, r))
        serial_raw = str(d.get("Serial", "")).strip()
        if not serial_raw:
            continue
        serial_lower = serial_raw.lower()
        # Key 1: serial tal cual lo devuelve TAU (lowered)
        out[serial_lower] = d
        # Key 2: si el serial es de 12 chars, generar también el ontId hex
        #         para que matchee con serial_to_ont_id()
        if len(serial_raw) == 12:
            try:
                ont_id = (serial_raw[:4].encode("ascii").hex()
                          + serial_raw[4:]).lower()
                out[ont_id] = d
            except Exception:
                pass
        # Key 3: si es de 16 chars hex, generar también el formato 12 chars
        elif len(serial_raw) == 16:
            try:
                vendor = bytes.fromhex(serial_raw[:8]).decode("ascii")
                serial_12 = (vendor + serial_raw[8:]).lower()
                out[serial_12] = d
            except Exception:
                pass
    return out


def fetch_port_grid(session, entity_id: str) -> dict:
    r = post_ont(session, EP_PORT_GRID, {"entityId": entity_id})
    if isinstance(r, dict) and not r.get("_error"):
        return _parse_port_grid(r)
    return {}


# ========= FASE 1: LOCALIZAR =========
def fetch_localizar(session, ont_id) -> dict:
    last = post_ont(session, EP_LASTMETRICS, {"ontId": ont_id})
    if not last or (isinstance(last, dict) and last.get("_error")):
        err = last.get("_error") if isinstance(last, dict) else "SIN_DATOS"
        return {"olt": None, "slot": None, "port": None, "_consulta_loc": err}
    olt = last.get("olt")
    return {
        "olt": olt,
        "slot": last.get("slot"),
        "port": last.get("port"),
        "_consulta_loc": "OK" if olt else "SIN_OLT",
    }


def fase_localizar(df: pd.DataFrame, token: str) -> tuple[pd.DataFrame, str]:
    session = requests.Session()
    session.headers.update({
        "accept": "application/json, text/plain, */*",
        "authorization": f"Bearer {token}",
        "content-type": "application/json",
        "referer": "https://tau.telecom.com.ar/",
    })

    total = len(df)
    log.info(f"Fase LOCALIZAR: {total} ONTs (LastMetricsByOnt)")
    resultados = []
    renovado = False
    inicio = time.time()
    idx = 0

    while idx < total:
        sn = df["Serial Number"].iloc[idx]
        i_1based = idx + 1
        ont_id = serial_to_ont_id(sn)

        if not ont_id:
            resultados.append({
                "ontId": None, "olt": None, "slot": None, "port": None,
                "_consulta_loc": "SN_INVALIDO",
            })
            idx += 1
            continue

        try:
            data = fetch_localizar(session, ont_id)
        except RuntimeError as e:
            if str(e) == "TOKEN_EXPIRADO" and not renovado:
                log.warning("Token expirado en fase LOCALIZAR — renovando...")
                token = obtener_token(forzar=True)
                session.headers["authorization"] = f"Bearer {token}"
                renovado = True
                continue
            raise

        data["ontId"] = ont_id
        resultados.append(data)

        if i_1based % BATCH_SIZE == 0:
            elapsed = time.time() - inicio
            rate = i_1based / elapsed if elapsed else 0
            eta = (total - i_1based) / rate if rate else 0
            log.info(f"  [{i_1based}/{total}]  elapsed:{elapsed:.0f}s  eta:{eta:.0f}s")
            sleep(DELAY_LOTE)
        else:
            sleep(PAUSA_ENTRE_ONTS)
        idx += 1

    df_loc = pd.DataFrame(resultados)
    for col in df_loc.columns:
        df[col] = df_loc[col].values

    ok = (df["_consulta_loc"] == "OK").sum()
    log.info(f"Fase LOCALIZAR: {ok}/{total} localizadas con OLT")
    return df, token


# ========= FASE 2: ESTADO OFICIAL =========
def fase_estado_oficial(df: pd.DataFrame, token: str) -> tuple[pd.DataFrame, str]:
    session = requests.Session()
    session.headers.update({
        "accept": "application/json, text/plain, */*",
        "authorization": f"Bearer {token}",
        "content-type": "application/json",
        "referer": "https://tau.telecom.com.ar/",
    })

    df["estado_tau"] = None
    df["estado_servicio"] = "DESCONOCIDO"

    puertos = {}
    for i, row in df.iterrows():
        olt = row.get("olt")
        slot = row.get("slot")
        port = row.get("port")
        if not olt or pd.isna(slot) or pd.isna(port):
            continue
        try:
            slot_i = int(float(slot))
            port_i = int(float(port))
        except (TypeError, ValueError):
            continue
        entity_id = f"{olt}/{slot_i}/{port_i}"
        puertos.setdefault(entity_id, []).append(i)

    log.info(f"Fase ESTADO: consultando metricsGrid en {len(puertos)} puerto(s)...")
    renovado = False
    procesados = 0
    for entity_id, idxs in puertos.items():
        try:
            grid = fetch_port_grid(session, entity_id)
        except RuntimeError as e:
            if str(e) == "TOKEN_EXPIRADO" and not renovado:
                log.warning("Token expirado en fase ESTADO — renovando...")
                token = obtener_token(forzar=True)
                session.headers["authorization"] = f"Bearer {token}"
                renovado = True
                grid = fetch_port_grid(session, entity_id)
            else:
                raise

        if not grid:
            log.warning(f"metricsGrid vacío para {entity_id}")
            procesados += 1
            continue

        for i in idxs:
            ont_id = str(df.at[i, "ontId"] or "").strip().lower()
            sn_orig = str(df.at[i, "Serial Number"] or "").strip().lower()
            # Dual-key: intentar con ontId (hex) y con serial original
            g = grid.get(ont_id) or grid.get(sn_orig)
            if not g:
                continue
            df.at[i, "estado_tau"] = g.get("Estado")
            df.at[i, "estado_servicio"] = _mapear_estado_tau(g.get("Estado"))

        procesados += 1
        if procesados % 20 == 0:
            log.info(f"  [{procesados}/{len(puertos)}] puertos consultados")
        time.sleep(PAUSA_ENTRE_ONTS)

    desglose = df["estado_servicio"].value_counts(dropna=False)
    log.info("Fase ESTADO completada. Distribución:")
    for k, v in desglose.items():
        log.info(f"    {k}: {v}")

    return df, token


# ========= FASE 3: RXONT =========
def consultar_gpon_values(session, headers, ont,
                          timeout=30, max_reintentos=None) -> dict:
    if max_reintentos is None:
        max_reintentos = MAX_REINTENTOS
    url = f"{BASE_GPON}/{ont}"
    for intento in range(1, max_reintentos + 1):
        try:
            r = session.get(url, headers=headers, timeout=timeout)
            if r.status_code == 401:
                raise RuntimeError("TOKEN_EXPIRADO")
            if r.status_code == 429:
                if intento < max_reintentos:
                    backoff_delay(intento)
                    continue
                return {"serialNumber": "Error", "rxOnt": "Rate-Limited"}
            r.raise_for_status()
            if not r.text.strip():
                raise ValueError("Respuesta vacía")
            data = r.json()
            if data.get("error") and "Timeout" in str(data.get("message", "")):
                raise ValueError(f"TAU timeout interno: {data.get('message')}")
            if intento > 1:
                log.info(f"ONT {ont} OK en reintento {intento}")
            d = data.get("data", {}) or {}
            return {
                "serialNumber": d.get("serialNumber", "No-data"),
                "rxOnt": d.get("rxOnt", "No-data"),
                "estado_gpon": d.get("statusService", ""),
            }
        except RuntimeError:
            raise
        except Exception as e:
            if intento < max_reintentos:
                log.warning(f"ONT {ont} — fallo {intento}/{max_reintentos}: {e}")
                backoff_delay(intento)
            else:
                log.error(f"ONT {ont} — falló {max_reintentos} veces: {e}")
                return {"serialNumber": "Error", "rxOnt": "Error"}


def fase_rxont(df_filtrada: pd.DataFrame, token: str) -> tuple[pd.DataFrame, str]:
    session = requests.Session()
    headers = construir_headers(token)
    total = len(df_filtrada)
    log.info(f"Fase RXONT: {total} ONTs (gpon/values)")
    resultados = []
    renovado = False
    idx = 0

    while idx < total:
        ont = df_filtrada["Serial Number"].iloc[idx]
        i_1based = idx + 1

        if pd.isna(ont) or str(ont).strip() == "":
            resultados.append({"serialNumber": "Sin ONT", "rxOnt": "Sin ONT"})
            idx += 1
            continue

        try:
            resultados.append(consultar_gpon_values(session, headers, str(ont).strip()))
        except RuntimeError as e:
            if str(e) == "TOKEN_EXPIRADO" and not renovado:
                log.warning("Token expirado en fase RXONT — renovando...")
                token = obtener_token(forzar=True)
                headers = construir_headers(token)
                renovado = True
                continue
            raise

        if i_1based % BATCH_SIZE == 0:
            log.info(f"  [{i_1based}/{total}] — pausa entre lotes")
            sleep(DELAY_LOTE)
        else:
            sleep(DELAY)
        idx += 1

    df_tau = pd.DataFrame(resultados)
    df_filtrada = df_filtrada.copy()
    for col in df_tau.columns:
        df_filtrada[f"tau_{col}"] = df_tau[col].values

    return df_filtrada, token


# ========= FASE 4: DETALLE =========
def fetch_detalle_resto(session, ont_id, olt) -> dict:
    out = {}
    body2 = {"ontId": ont_id, "oltId": olt}

    info = post_ont(session, EP_INFO, body2)
    if isinstance(info, dict) and not info.get("_error"):
        out["lastUpTime"] = info.get("lastUpTime")
        out["lastDnTime"] = info.get("lastDnTime")
        out["downCause"] = info.get("downCause")
        out["distance"] = info.get("distance")
        out["equipmentType"] = info.get("equipmentType")

    metrics = post_ont(session, EP_METRICS, body2)
    if isinstance(metrics, list):
        for card in metrics:
            t = str(card.get("title", "")).strip().replace(" ", "_")
            if not t:
                continue
            out[f"{t}_actual"] = card.get("actual")
            out[f"{t}_max"] = card.get("max")
            out[f"{t}_avg"] = card.get("avg")
            out[f"{t}_min"] = card.get("min")

    hist = post_ont(session, EP_HISTORIC, body2)
    if isinstance(hist, dict) and "statusDown" in hist:
        eventos = hist.get("statusDown") or []
        out["caidas_total"] = len(eventos)
        if eventos:
            ult = eventos[-1]
            out["ultima_caida_inicio"] = ult.get("date")
            out["ultima_caida_fin"] = ult.get("dateEnd")
            out["ultima_caida_duracion"] = ult.get("duration")
            out["historico_json"] = json.dumps(eventos, ensure_ascii=False)

    out["_consulta_tau"] = "OK"
    return out


def fase_detalle(df_filtrada: pd.DataFrame, token: str) -> tuple[list, str]:
    session = requests.Session()
    session.headers.update({
        "accept": "application/json, text/plain, */*",
        "authorization": f"Bearer {token}",
        "content-type": "application/json",
        "referer": "https://tau.telecom.com.ar/",
    })

    total = len(df_filtrada)
    log.info(f"Fase DETALLE: {total} ONTs (Info + metrics + historic)")
    resultados = []
    errores = 0
    inicio = time.time()
    renovado = False
    idx = 0

    registros = df_filtrada.to_dict("records")
    while idx < total:
        base = registros[idx]
        i_1based = idx + 1
        ont_id = base.get("ontId")
        olt = base.get("olt")

        if not ont_id or not olt:
            base = {**base, "_consulta_tau": "SIN_LOC"}
            resultados.append(base)
            errores += 1
            idx += 1
            continue

        try:
            data = fetch_detalle_resto(session, ont_id, olt)
        except RuntimeError as e:
            if str(e) == "TOKEN_EXPIRADO" and not renovado:
                log.warning("Token expirado en fase DETALLE — renovando...")
                token = obtener_token(forzar=True)
                session.headers["authorization"] = f"Bearer {token}"
                renovado = True
                continue
            raise

        resultados.append({**base, **data})

        if i_1based % 10 == 0 or i_1based == total:
            elapsed = time.time() - inicio
            rate = i_1based / elapsed if elapsed else 0
            eta = (total - i_1based) / rate if rate else 0
            log.info(f"  [{i_1based}/{total}]  OK:{i_1based-errores}  err:{errores}  "
                     f"elapsed:{elapsed:.0f}s  eta:{eta:.0f}s")

        time.sleep(PAUSA_ENTRE_ONTS)
        idx += 1

    return resultados, token


def es_rxont_problema(v) -> bool:
    if pd.isna(v):
        return True
    return str(v).strip().lower() in VALORES_FILTRO


# ========= FASE RESCATE: DESCONOCIDO/UNKNOW → gpon/values directo =========
def fase_rescate(df: pd.DataFrame, token: str) -> tuple[pd.DataFrame, list, str]:
    """
    Para ONTs en DESCONOCIDO/UNKNOW con SN válido:
    1. Filtra las que están en cache de inalcanzables (no reintentar por 7 días).
    2. Consulta gpon/values/{SN} con timeout agresivo (5s, 1 reintento).
    3. Si responde → actualiza estado_servicio con el real de TAU.
    4. Si no responde → guarda en cache de inalcanzables.
    Retorna: df actualizado, lista de detalles rescatados, token.
    """
    # Cargar cache de inalcanzables
    inalcanzables = cargar_inalcanzables()

    mask_rescate = (
        df["estado_servicio"].astype(str).str.upper().isin(ESTADOS_RESCATE) &
        df["Serial Number"].notna() &
        (df["Serial Number"].astype(str).str.strip() != "") &
        (df["Serial Number"].astype(str).str.len().isin([12, 16]))
    )
    df_candidatas = df[mask_rescate]

    # Filtrar las inalcanzables conocidas
    idx_list = []
    skipped = 0
    for i in df_candidatas.index:
        sn = str(df.at[i, "Serial Number"]).strip().lower()
        if sn in inalcanzables:
            df.at[i, "_razon_desconocido"] = "INALCANZABLE_CACHE"
            skipped += 1
        else:
            idx_list.append(i)

    total = len(idx_list)

    if total == 0 and skipped == 0:
        log.info("Fase RESCATE: 0 candidatas — nada que rescatar")
        return df, [], token

    if skipped > 0:
        log.info(f"Fase RESCATE: {skipped} ONTs en cache de inalcanzables (skip)")

    if total == 0:
        return df, [], token

    log.info(f"Fase RESCATE: {total} ONTs → gpon/values "
             f"(timeout={RESCATE_TIMEOUT}s, max_retry={RESCATE_MAX_REINTENTOS})")

    session = requests.Session()
    headers = construir_headers(token)
    renovado = False
    rescatadas = 0
    nuevas_inalcanzables = 0
    resultados_cache = {}  # {sn_lower: resultado} para no repetir queries
    pos = 0

    while pos < total:
        i = idx_list[pos]
        sn = str(df.at[i, "Serial Number"]).strip()
        pos_1based = pos + 1

        # Skip si ya falló en esta misma corrida (mismo serial en otra OT)
        if sn.lower() in inalcanzables:
            df.at[i, "_razon_desconocido"] = "INALCANZABLE_CACHE"
            pos += 1
            continue

        # Reusar resultado si ya se consultó este serial en esta corrida
        if sn.lower() in resultados_cache:
            resultado = resultados_cache[sn.lower()]
        else:
            try:
                resultado = consultar_gpon_values(
                    session, headers, sn,
                    timeout=RESCATE_TIMEOUT,
                    max_reintentos=RESCATE_MAX_REINTENTOS
                )
            except RuntimeError as e:
                if str(e) == "TOKEN_EXPIRADO" and not renovado:
                    log.warning("Token expirado en fase RESCATE — renovando...")
                    token = obtener_token(forzar=True)
                    headers = construir_headers(token)
                    renovado = True
                    continue
                raise
            resultados_cache[sn.lower()] = resultado

        rxont = resultado.get("rxOnt", "No-data")
        estado_gpon = resultado.get("estado_gpon", "")

        # ¿Timeout/Error? → marcar como inalcanzable
        if rxont in ("Error", "Rate-Limited"):
            inalcanzables[sn.lower()] = datetime.now().isoformat()
            nuevas_inalcanzables += 1
            df.at[i, "_razon_desconocido"] = "TAU_NO_RESPONDE"
            pos += 1
            sleep(DELAY)
            continue

        # Actualizar estado real si gpon/values devolvió algo
        if estado_gpon and str(estado_gpon).strip():
            estado_real = _mapear_estado_tau(estado_gpon)
            estado_anterior = df.at[i, "estado_servicio"]
            df.at[i, "estado_servicio"] = estado_real
            df.at[i, "estado_tau"] = estado_gpon
            if estado_real != estado_anterior:
                rescatadas += 1

        # Guardar rxOnt
        df.at[i, "tau_rxOnt"] = rxont

        # DESCONOCIDO/UNKNOW → reclasificar por rx_ont (OLTs Nokia no reportan estado).
        # Umbrales oficiales TAU: >= -24.5 OK | -24.5 a -30 REDUCED_ROBUSTNESS | < -30 INTERRUPTED
        if df.at[i, "estado_servicio"] in ESTADOS_RESCATE:
            try:
                rx_val = float(rxont)
                estado_anterior = df.at[i, "estado_servicio"]
                if rx_val >= -24.5:
                    df.at[i, "estado_servicio"] = "OK"
                    df.at[i, "_razon_desconocido"] = "RESCATADO_RXONT_OK"
                    rescatadas += 1
                    log.info(f"  ✅ {sn}: {estado_anterior} → OK (rxOnt={rx_val:.1f} dBm)")
                elif rx_val >= -30:
                    df.at[i, "estado_servicio"] = "REDUCED_ROBUSTNESS"
                    df.at[i, "_razon_desconocido"] = "RESCATADO_RXONT_DEGRADADO"
                    rescatadas += 1
                    log.info(f"  ⚠ {sn}: {estado_anterior} → REDUCED_ROBUSTNESS (rxOnt={rx_val:.1f} dBm)")
                else:
                    df.at[i, "estado_servicio"] = "INTERRUPTED"
                    df.at[i, "_razon_desconocido"] = "RESCATADO_SIN_POTENCIA"
                    rescatadas += 1
                    log.info(f"  ❌ {sn}: {estado_anterior} → INTERRUPTED (rxOnt={rx_val:.1f} dBm)")
            except (TypeError, ValueError):
                pass

        # Clasificar sub-razón si sigue sin estado
        if df.at[i, "estado_servicio"] in ESTADOS_RESCATE:
            if rxont in ("No-data", ""):
                df.at[i, "_razon_desconocido"] = "TAU_NO_RESPONDE"
            else:
                df.at[i, "_razon_desconocido"] = "ESTADO_NO_RESUELTO"

        if pos_1based % BATCH_SIZE == 0:
            log.info(f"  [{pos_1based}/{total}] rescatadas:{rescatadas}")
            sleep(DELAY_LOTE)
        else:
            sleep(DELAY)
        pos += 1

    # Guardar inalcanzables actualizadas
    guardar_inalcanzables(inalcanzables)
    if nuevas_inalcanzables > 0:
        log.info(f"  {nuevas_inalcanzables} ONTs agregadas a cache de inalcanzables "
                 f"(no se reintentarán por {RESCATE_CACHE_DIAS} días)")

    # Detalle completo para las rescatadas que resultaron DEGRADED/INTERRUPTED
    mask_nuevas_imp = (
        df.index.isin(idx_list) &
        df["estado_servicio"].astype(str).str.upper().isin(ESTADOS_IMPUTABLES)
    )
    df_nuevas_imp = df[mask_nuevas_imp]
    detalles_rescate = []

    if len(df_nuevas_imp) > 0:
        log.info(f"Fase RESCATE-DETALLE: {len(df_nuevas_imp)} rescatadas son "
                 f"DEGRADED/INTERRUPTED → consultando detalle...")
        detalles_rescate, token = fase_detalle(df_nuevas_imp, token)

    # Log resumen
    nuevo_desglose = df.loc[idx_list, "estado_servicio"].value_counts()
    log.info(f"Fase RESCATE completada: {rescatadas} reclasificadas de {total}")
    for k, v in nuevo_desglose.items():
        log.info(f"  {k}: {v}")

    return df, detalles_rescate, token


# ========= ESCRITURA EXCEL =========
def _escribir_hoja(ws, df, colorear_estado=False):
    headers = list(df.columns)
    ws.append(headers)
    for row in df.itertuples(index=False, name=None):
        ws.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in row])

    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", start_color="305496")
    header_align = Alignment(horizontal="center", vertical="center")
    body_font = Font(name="Arial")

    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row,
                            min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.font = body_font

    for c, name in enumerate(headers, start=1):
        max_len = len(str(name))
        for r in range(2, ws.max_row + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                max_len = max(max_len, min(len(str(v)), 60))
        ws.column_dimensions[get_column_letter(c)].width = min(max_len + 2, 40)

    if colorear_estado and "estado_servicio" in headers:
        col_idx = headers.index("estado_servicio") + 1
        colores = {
            "OK":                  PatternFill("solid", start_color="C6EFCE"),
            "REDUCED_ROBUSTNESS":  PatternFill("solid", start_color="FFF2CC"),
            "DEGRADED":            PatternFill("solid", start_color="FFD966"),
            "INTERRUPTED":         PatternFill("solid", start_color="FFC7CE"),
            "SWITCHED_OFF":        PatternFill("solid", start_color="BDD7EE"),
            "UNKNOW":             PatternFill("solid", start_color="E2BFEE"),
            "DESCONOCIDO":         PatternFill("solid", start_color="D9D9D9"),
        }
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(row=r, column=col_idx)
            v = str(cell.value or "").upper()
            cell.fill = colores.get(v, colores["DESCONOCIDO"])

    ws.freeze_panes = "A2"


def resumen_por_tecnico(df_total: pd.DataFrame,
                         df_detalle: pd.DataFrame | None) -> pd.DataFrame:
    if df_total is None or len(df_total) == 0:
        return pd.DataFrame()

    group_cols = [c for c in ("supervisor", "tecnico") if c in df_total.columns]
    if not group_cols:
        log.warning("df_total no tiene 'supervisor' ni 'tecnico' — resumen vacío")
        return pd.DataFrame()

    grp = df_total.groupby(group_cols, dropna=False).agg(
        ot_totales=("Serial Number", "count"),
    ).reset_index()

    mask_sin_sn = (df_total["Serial Number"].isna() |
                   (df_total["Serial Number"].astype(str).str.strip() == ""))
    sin_sn = df_total[mask_sin_sn].groupby(group_cols, dropna=False).size().to_dict()
    grp["ot_revision_manual"] = grp.apply(
        lambda r: sin_sn.get(tuple(r[c] for c in group_cols), 0)
        if len(group_cols) > 1 else sin_sn.get(r[group_cols[0]], 0),
        axis=1
    ).astype(int)

    estados_map = {
        "ot_ok": "OK",
        "ot_reduced_robustness": "REDUCED_ROBUSTNESS",
        "ot_degraded": "DEGRADED",
        "ot_interrumpidas": "INTERRUPTED",
        "ot_switched_off": "SWITCHED_OFF",
        "ot_desconocidas": "DESCONOCIDO",
        "ot_unknow": "UNKNOW",
    }
    if "estado_servicio" in df_total.columns:
        for col_nombre, estado in estados_map.items():
            m = df_total["estado_servicio"].astype(str).str.upper() == estado
            conteo = df_total[m].groupby(group_cols, dropna=False).size().to_dict()
            grp[col_nombre] = grp.apply(
                lambda r: conteo.get(tuple(r[c] for c in group_cols), 0)
                if len(group_cols) > 1 else conteo.get(r[group_cols[0]], 0),
                axis=1
            ).astype(int)
    else:
        for col_nombre in estados_map:
            grp[col_nombre] = 0

    if df_detalle is not None and len(df_detalle) > 0 and \
            "tau_rxOnt" in df_detalle.columns:
        mask_prob = df_detalle["tau_rxOnt"].apply(es_rxont_problema)
        prob = df_detalle[mask_prob].groupby(group_cols, dropna=False).size().to_dict()
        grp["ot_rxont_validado"] = grp.apply(
            lambda r: prob.get(tuple(r[c] for c in group_cols), 0)
            if len(group_cols) > 1 else prob.get(r[group_cols[0]], 0),
            axis=1
        ).astype(int)
    else:
        grp["ot_rxont_validado"] = 0

    if "estado_servicio" in df_total.columns and "Serial Number" in df_total.columns:
        mask_imp = df_total["estado_servicio"].astype(str).str.upper().isin(ESTADOS_IMPUTABLES)
        df_imp = df_total[mask_imp]
        seriales = (df_imp.groupby(group_cols, dropna=False)["Serial Number"]
                         .apply(lambda s: ", ".join(sorted(set(s.dropna().astype(str)))))
                         .to_dict())
        grp["seriales_a_verificar"] = grp.apply(
            lambda r: seriales.get(tuple(r[c] for c in group_cols), "")
            if len(group_cols) > 1 else seriales.get(r[group_cols[0]], ""),
            axis=1
        )
    else:
        grp["seriales_a_verificar"] = ""

    grp = grp.sort_values(
        ["ot_degraded", "ot_interrumpidas", "ot_unknow", "ot_desconocidas"],
        ascending=False
    ).reset_index(drop=True)
    return grp


def ots_imputables_por_tecnico(df_total: pd.DataFrame,
                                 df_detalle: pd.DataFrame | None) -> pd.DataFrame:
    if df_detalle is None or len(df_detalle) == 0 or \
            "estado_servicio" not in df_detalle.columns:
        if df_total is not None and "estado_servicio" in df_total.columns:
            mask = df_total["estado_servicio"].astype(str).str.upper().isin(ESTADOS_IMPUTABLES)
            df = df_total[mask].copy()
        else:
            return pd.DataFrame()
    else:
        mask = df_detalle["estado_servicio"].astype(str).str.upper().isin(ESTADOS_IMPUTABLES)
        df = df_detalle[mask].copy()

    cols_cliente = ["Calle", "Localidad", "Telef_Contacto", "codcaso",
                     "fecha_cierre", "numero_identificacion"]
    cols_faltantes = [c for c in cols_cliente if c not in df.columns and c in df_total.columns]
    if cols_faltantes and "Serial Number" in df.columns and \
            "Serial Number" in df_total.columns:
        df = df.merge(
            df_total[["Serial Number"] + cols_faltantes].drop_duplicates("Serial Number"),
            on="Serial Number", how="left"
        )

    cols_preferidas = [
        "supervisor", "tecnico", "Serial Number", "estado_servicio",
        "tau_rxOnt", "codcaso", "fecha_cierre", "Calle", "Localidad",
        "Telef_Contacto", "numero_identificacion",
    ]
    cols_finales = [c for c in cols_preferidas if c in df.columns]
    cols_finales += [c for c in df.columns if c not in cols_finales]
    return df[cols_finales].sort_values(
        ["supervisor", "tecnico", "estado_servicio"], na_position="last"
    ).reset_index(drop=True)


def _sanitizar_nombre_archivo(s: str) -> str:
    if not s or pd.isna(s):
        return "SIN_SUPERVISOR"
    s = str(s).strip().upper()
    for ch in r'\/:*?"<>|':
        s = s.replace(ch, "_")
    s = s.replace(" ", "_").replace(",", "_")
    while "__" in s:
        s = s.replace("__", "_")
    return s[:100].strip("_") or "SIN_SUPERVISOR"


def generar_excels_por_supervisor(carpeta_out: Path,
                                    df_total: pd.DataFrame,
                                    df_detalle: pd.DataFrame | None,
                                    df_resumen: pd.DataFrame) -> list[Path]:
    carpeta_out.mkdir(parents=True, exist_ok=True)

    if "supervisor" not in df_total.columns:
        log.warning("df_total sin columna 'supervisor' — no se generan Excels por supervisor")
        return []

    supervisores = df_total["supervisor"].fillna("SIN_SUPERVISOR").unique()
    df_imputables_global = ots_imputables_por_tecnico(df_total, df_detalle)

    archivos = []
    for sup in sorted(supervisores):
        df_t_sup = df_total[df_total["supervisor"].fillna("SIN_SUPERVISOR") == sup]
        if len(df_t_sup) == 0:
            continue

        df_res_sup = df_resumen[df_resumen["supervisor"].fillna("SIN_SUPERVISOR") == sup] \
            if "supervisor" in df_resumen.columns else pd.DataFrame()

        df_imp_sup = df_imputables_global[
            df_imputables_global["supervisor"].fillna("SIN_SUPERVISOR") == sup
        ] if "supervisor" in df_imputables_global.columns else pd.DataFrame()

        df_det_sup = pd.DataFrame()
        if df_detalle is not None and len(df_detalle) > 0 and \
                "supervisor" in df_detalle.columns:
            df_det_sup = df_detalle[
                df_detalle["supervisor"].fillna("SIN_SUPERVISOR") == sup
            ]

        nombre_archivo = f"analisis_{_sanitizar_nombre_archivo(sup)}.xlsx"
        ruta = carpeta_out / nombre_archivo

        from openpyxl import Workbook
        wb = Workbook()
        wb.remove(wb.active)

        _escribir_hoja(wb.create_sheet("Resumen_Tecnicos"), df_res_sup)
        if len(df_imp_sup) > 0:
            _escribir_hoja(wb.create_sheet("OTs_a_Verificar"), df_imp_sup,
                           colorear_estado=True)
        if len(df_det_sup) > 0:
            _escribir_hoja(wb.create_sheet("TAU_Detalle"), df_det_sup,
                           colorear_estado=True)

        wb.save(ruta)
        archivos.append(ruta)
        log.info(f"  → {ruta.name}  "
                 f"({len(df_res_sup)} técnicos, {len(df_imp_sup)} a verificar)")

    return archivos


def generar_informe_ejecutivo(carpeta_out: Path,
                               df_resumen: pd.DataFrame,
                               df_ots_verificar: pd.DataFrame,
                               df_detalle: pd.DataFrame | None,
                               supervisor: str) -> Path:
    """Genera el informe ejecutivo con Dashboard + Ranking + Casos + Detalle."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    AZUL_OSCURO   = "1F3864"
    AZUL_MEDIO    = "2F5496"
    GRIS_CLARO    = "F2F2F2"
    VERDE         = "1E8449"
    VERDE_CLARO   = "D5F5E3"
    ROJO          = "C0392B"
    ROJO_CLARO    = "FADBD8"
    NARANJA       = "CA6F1E"
    NARANJA_CLARO = "FDEBD0"
    BLANCO        = "FFFFFF"

    def _fill(c): return PatternFill("solid", fgColor=c)
    def _font(bold=False, color="000000", size=10):
        return Font(name="Calibri", bold=bold, color=color, size=size)
    def _border():
        s = Side(style="thin", color="CCCCCC")
        return Border(left=s, right=s, top=s, bottom=s)
    def _center(): return Alignment(horizontal="center", vertical="center", wrap_text=True)
    def _left():   return Alignment(horizontal="left",   vertical="center", wrap_text=True)

    def hc(ws, row, col, val, bg=AZUL_OSCURO, fg=BLANCO, bold=True, size=10):
        c = ws.cell(row=row, column=col, value=val)
        c.fill = _fill(bg); c.font = _font(bold, fg, size)
        c.alignment = _center(); c.border = _border(); return c

    def dc(ws, row, col, val, bg=BLANCO, fg="000000", bold=False, align="left"):
        c = ws.cell(row=row, column=col, value=val)
        c.fill = _fill(bg); c.font = _font(bold, fg)
        c.alignment = _center() if align == "center" else _left()
        c.border = _border(); return c

    def col_w(ws, col, w):
        ws.column_dimensions[get_column_letter(col)].width = w

    # Preparar datos
    import numpy as np
    df = df_resumen.copy()
    df["pct_prob"] = (
        (df.get("ot_reduced_robustness", 0) + df.get("ot_interrumpidas", 0)) /
        df["ot_totales"].replace(0, np.nan)
    ).fillna(0)

    def urgencia(r):
        if r.get("ot_interrumpidas", 0) > 0:   return "🔴 VERIFICAR"
        if r.get("ot_reduced_robustness", 0) > 0: return "🟡 MONITOREAR"
        return "🟢 OK"

    df["urgencia"] = df.apply(urgencia, axis=1)
    df = df.sort_values(
        ["ot_interrumpidas", "ot_reduced_robustness"], ascending=False
    ).reset_index(drop=True)

    fecha_str = datetime.now().strftime("%d/%m/%Y")
    wb = Workbook()
    wb.remove(wb.active)

    # ── HOJA 1: DASHBOARD ──────────────────────────────────────────────────────
    ws1 = wb.create_sheet("📊 Dashboard")
    ws1.sheet_view.showGridLines = False
    ws1.sheet_properties.tabColor = AZUL_OSCURO

    ws1.merge_cells("A1:J1")
    ws1["A1"].value = f"ANÁLISIS CALIDAD TÉCNICA FTTH — {supervisor}"
    ws1["A1"].font  = _font(True, BLANCO, 16)
    ws1["A1"].fill  = _fill(AZUL_OSCURO)
    ws1["A1"].alignment = _center()
    ws1.row_dimensions[1].height = 36

    ws1.merge_cells("A2:J2")
    ws1["A2"].value = f"Período: {fecha_str}   |   Fuente: TAU + SOP"
    ws1["A2"].font  = Font(name="Calibri", size=9, color="CCCCCC", italic=True)
    ws1["A2"].fill  = _fill(AZUL_OSCURO)
    ws1["A2"].alignment = _center()
    ws1.row_dimensions[2].height = 16
    ws1.row_dimensions[3].height = 8
    ws1.row_dimensions[4].height = 50
    ws1.row_dimensions[5].height = 26
    ws1.row_dimensions[6].height = 8

    n_casos = int(df.get("ot_interrumpidas", pd.Series([0])).sum() +
                  df.get("ot_reduced_robustness", pd.Series([0])).sum())
    color_casos = ROJO if n_casos > 0 else VERDE

    kpis = [
        # (col_inicio, col_fin, titulo, valor, color)
        (1, 3,  "TÉCNICOS ANALIZADOS", str(len(df)),                       AZUL_MEDIO),
        (4, 6,  "OTs TOTALES",          str(int(df["ot_totales"].sum())),   AZUL_MEDIO),
        (7, 10, "CASOS A VERIFICAR",    str(n_casos),                       color_casos),
    ]

    for col_ini, col_fin, titulo, valor, color in kpis:
        # Fila 4 — título del KPI
        ws1.merge_cells(start_row=4, start_column=col_ini,
                        end_row=4, end_column=col_fin)
        c_t = ws1.cell(row=4, column=col_ini)
        c_t.value     = titulo
        c_t.font      = _font(True, BLANCO, 9)
        c_t.fill      = _fill(color)
        c_t.alignment = _center()

        # Fila 5 — valor grande del KPI
        ws1.merge_cells(start_row=5, start_column=col_ini,
                        end_row=5, end_column=col_fin)
        c_v = ws1.cell(row=5, column=col_ini)
        c_v.value     = valor
        c_v.font      = Font(name="Calibri", bold=True, size=24, color=color)
        c_v.fill      = _fill(BLANCO)
        c_v.alignment = _center()

    fila_h = 8
    ws1.row_dimensions[7].height = 8
    ws1.row_dimensions[fila_h].height = 30

    hdrs1 = ["URGENCIA","TÉCNICO","TOTAL OTs","OK","Rob. Reducida",
             "Interrumpidas","Apagadas","Unknow","Desconocidas","Rev. Manual","% Problemas"]
    widths1 = [12, 30, 9, 8, 13, 12, 11, 10, 12, 11, 11]
    for i, (h, w) in enumerate(zip(hdrs1, widths1), 1):
        col_w(ws1, i, w)
        hc(ws1, fila_h, i, h, bg=AZUL_MEDIO)

    for i, (_, row) in enumerate(df.iterrows()):
        fila = fila_h + 1 + i
        ws1.row_dimensions[fila].height = 20
        bg = ROJO_CLARO if "VERIFICAR" in row["urgencia"] else \
             NARANJA_CLARO if "MONITOREAR" in row["urgencia"] else \
             (GRIS_CLARO if i % 2 == 0 else BLANCO)

        vals = [
            (row["urgencia"],                      "center", True),
            (row["tecnico"],                        "left",   False),
            (row["ot_totales"],                     "center", False),
            (row.get("ot_ok", 0),                   "center", False),
            (row.get("ot_reduced_robustness", 0),   "center", False),
            (row.get("ot_interrumpidas", 0),        "center", False),
            (row.get("ot_switched_off", 0),         "center", False),
            (row.get("ot_unknow", 0),               "center", False),
            (row.get("ot_desconocidas", 0),         "center", False),
            (row.get("ot_revision_manual", 0),      "center", False),
            (row["pct_prob"],                       "center", False),
        ]
        for ci, (val, align, bold) in enumerate(vals, 1):
            c = dc(ws1, fila, ci, val, bg=bg, bold=bold, align=align)
            if ci == 11: c.number_format = "0.0%"
            if ci == 6 and val > 0:
                c.fill = _fill(ROJO_CLARO)
                c.font = _font(True, ROJO)
            if ci == 5 and val > 0:
                c.fill = _fill(NARANJA_CLARO)
                c.font = _font(False, NARANJA)

    fr = fila_h + len(df) + 2
    for txt, color in [
        ("🔴 VERIFICAR: ONT interrumpida — acción inmediata", ROJO),
        ("🟡 MONITOREAR: Señal con robustez reducida — seguimiento", NARANJA),
        ("🟢 OK: Sin problemas de señal detectados", VERDE),
    ]:
        ws1.merge_cells(f"A{fr}:E{fr}")
        ws1[f"A{fr}"].value = txt
        ws1[f"A{fr}"].font = Font(name="Calibri", size=9, color=color)
        fr += 1

    # ── HOJA 2: RANKING ────────────────────────────────────────────────────────
    ws2 = wb.create_sheet("🏆 Ranking Técnicos")
    ws2.sheet_view.showGridLines = False
    ws2.sheet_properties.tabColor = AZUL_MEDIO

    ws2.merge_cells("A1:K1")
    ws2["A1"].value = f"RANKING DE TÉCNICOS — {supervisor} — {fecha_str}"
    ws2["A1"].font  = _font(True, BLANCO, 14)
    ws2["A1"].fill  = _fill(AZUL_OSCURO)
    ws2["A1"].alignment = _center()
    ws2.row_dimensions[1].height = 30

    ws2.merge_cells("A2:K2")
    ws2["A2"].value = "Peor → Mejor. Score = interrumpidas×3 + robustez_reducida"
    ws2["A2"].font  = Font(name="Calibri", size=9, color="555555", italic=True)
    ws2["A2"].fill  = _fill(GRIS_CLARO)
    ws2["A2"].alignment = _center()
    ws2.row_dimensions[2].height = 14

    df_rank = df.copy()
    df_rank["_score"] = (df_rank.get("ot_interrumpidas", 0) * 3 +
                          df_rank.get("ot_reduced_robustness", 0))
    df_rank = df_rank.sort_values("_score", ascending=False).reset_index(drop=True)

    hdrs2 = ["#","TÉCNICO","TOTAL OTs","OK","Rob. Reducida",
             "Interrumpidas","Apagadas","Unknow","Desconocidas","Rev. Manual","% Problemas","ESTADO"]
    widths2 = [4, 30, 9, 8, 13, 12, 11, 10, 12, 11, 11, 14]
    for i, (h, w) in enumerate(zip(hdrs2, widths2), 1):
        col_w(ws2, i, w)
        hc(ws2, 4, i, h, bg=AZUL_OSCURO)
    ws2.row_dimensions[4].height = 28

    for i, (_, row) in enumerate(df_rank.iterrows()):
        fila = 5 + i
        ws2.row_dimensions[fila].height = 20
        bg = ROJO_CLARO if "VERIFICAR" in row["urgencia"] else \
             NARANJA_CLARO if "MONITOREAR" in row["urgencia"] else \
             (GRIS_CLARO if i % 2 == 0 else BLANCO)
        for ci, val in enumerate([
            i+1, row["tecnico"], row["ot_totales"],
            row.get("ot_ok",0), row.get("ot_reduced_robustness",0),
            row.get("ot_interrumpidas",0), row.get("ot_switched_off",0),
            row.get("ot_unknow",0), row.get("ot_desconocidas",0),
            row.get("ot_revision_manual",0),
            row["pct_prob"], row["urgencia"]
        ], 1):
            align = "center" if ci != 2 else "left"
            bold  = ci in (1, 12)
            c = dc(ws2, fila, ci, val, bg=bg, bold=bold, align=align)
            if ci == 11: c.number_format = "0.0%"

    # Fila totales
    ft = 5 + len(df_rank)
    ws2.row_dimensions[ft].height = 22
    dc(ws2, ft, 1, "", bg=AZUL_OSCURO)
    dc(ws2, ft, 2, "TOTALES", bg=AZUL_OSCURO, fg=BLANCO, bold=True, align="left")
    for ci, val in enumerate([
        int(df_rank["ot_totales"].sum()),
        int(df_rank.get("ot_ok", pd.Series([0])).sum()),
        int(df_rank.get("ot_reduced_robustness", pd.Series([0])).sum()),
        int(df_rank.get("ot_interrumpidas", pd.Series([0])).sum()),
        int(df_rank.get("ot_switched_off", pd.Series([0])).sum()),
        int(df_rank.get("ot_unknow", pd.Series([0])).sum()),
        int(df_rank.get("ot_desconocidas", pd.Series([0])).sum()),
        int(df_rank.get("ot_revision_manual", pd.Series([0])).sum()),
    ], 3):
        dc(ws2, ft, ci, val, bg=AZUL_OSCURO, fg=BLANCO, bold=True, align="center")
    for ci in [11, 12]:
        dc(ws2, ft, ci, "", bg=AZUL_OSCURO)

    # ── HOJA 3: CASOS A VERIFICAR ─────────────────────────────────────────────
    ws3 = wb.create_sheet("🔴 Casos a Verificar")
    ws3.sheet_view.showGridLines = False
    ws3.sheet_properties.tabColor = ROJO

    ws3.merge_cells("A1:M1")
    ws3["A1"].value = f"CASOS QUE REQUIEREN VERIFICACIÓN — {fecha_str}"
    ws3["A1"].font  = _font(True, BLANCO, 14)
    ws3["A1"].fill  = _fill(ROJO)
    ws3["A1"].alignment = _center()
    ws3.row_dimensions[1].height = 30

    # Combinar OTs_a_Verificar + TAU_Detalle sin duplicar
    frames = [f for f in [df_ots_verificar, df_detalle]
              if f is not None and len(f) > 0]
    if frames:
        df_casos = pd.concat(frames, ignore_index=True)
        if "id_ot" in df_casos.columns:
            df_casos = df_casos.drop_duplicates(subset=["id_ot"])
    else:
        df_casos = pd.DataFrame()

    if len(df_casos) == 0:
        ws3.merge_cells("A3:M3")
        ws3["A3"].value = "✅ No hay casos a verificar en este período."
        ws3["A3"].font  = _font(True, VERDE, 12)
        ws3["A3"].fill  = _fill(VERDE_CLARO)
        ws3["A3"].alignment = _center()
    else:
        n_int = (df_casos.get("estado_servicio","") == "INTERRUPTED").sum()
        n_rob = (df_casos.get("estado_servicio","") == "REDUCED_ROBUSTNESS").sum()
        ws3.merge_cells("A2:M2")
        ws3["A2"].value = (f"Total: {len(df_casos)} caso(s)  |  "
                           f"Interrumpidas: {n_int}  |  Robustez reducida: {n_rob}")
        ws3["A2"].font  = _font(True, BLANCO, 10)
        ws3["A2"].fill  = _fill(NARANJA)
        ws3["A2"].alignment = _center()
        ws3.row_dimensions[2].height = 16
        ws3.row_dimensions[3].height = 6

        cols_v = [
            ("PRIORIDAD",         "urgencia_caso",       14),
            ("TÉCNICO",           "tecnico",             28),
            ("CASO",              "codcaso",             14),
            ("FECHA CIERRE",      "fecha_cierre",        16),
            ("DNI CLIENTE",       "numero_identificacion",13),
            ("TELÉFONO",          "Telef_Contacto",      16),
            ("DIRECCIÓN",         "Calle",               28),
            ("LOCALIDAD",         "Localidad",           15),
            ("SERIAL",            "Serial Number",       18),
            ("OLT",               "olt",                 10),
            ("SLOT/PORT",         "_slot_port",           9),
            ("ONT Rx (dBm)",      "ONT_Rx_actual",       13),
            ("CAUSA CAÍDA",       "downCause",           20),
        ]

        # Columna calculada urgencia_caso
        def _urg_caso(r):
            est = str(r.get("estado_servicio","")).upper()
            if est == "INTERRUPTED":   return "🔴 URGENTE"
            if est == "REDUCED_ROBUSTNESS": return "🟡 SEGUIMIENTO"
            return "⚪"

        df_casos["urgencia_caso"] = df_casos.apply(_urg_caso, axis=1)
        df_casos["_slot_port"] = (
            df_casos.get("slot","").astype(str) + "/" +
            df_casos.get("port","").astype(str)
        )
        df_casos = df_casos.sort_values(
            "urgencia_caso", ascending=True  # 🔴 primero
        ).reset_index(drop=True)

        for ci, (label, _, width) in enumerate(cols_v, 1):
            col_w(ws3, ci, width)
            bg_h = ROJO if label == "PRIORIDAD" else AZUL_OSCURO
            hc(ws3, 4, ci, label, bg=bg_h)
        ws3.row_dimensions[4].height = 28

        for i, (_, row) in enumerate(df_casos.iterrows()):
            fila = 5 + i
            ws3.row_dimensions[fila].height = 22
            es_int = "URGENTE" in str(row.get("urgencia_caso",""))
            bg = ROJO_CLARO if es_int else NARANJA_CLARO

            for ci, (_, campo, _) in enumerate(cols_v, 1):
                val = row.get(campo, "")
                if pd.isna(val): val = "—"
                if campo == "fecha_cierre" and hasattr(val, "strftime"):
                    val = val.strftime("%d/%m/%Y %H:%M")
                if campo == "ONT_Rx_actual":
                    try:
                        v = float(val)
                        val = f"{v:.2f}" if v not in (0.0,) else "Sin señal"
                    except: val = "Sin señal"

                align = "center" if ci in (1, 3, 4, 5, 10, 11, 12) else "left"
                bold  = ci == 1
                c = dc(ws3, fila, ci, val, bg=bg, bold=bold, align=align)
                if ci == 1:
                    c.font = _font(True, ROJO if es_int else NARANJA)

    # ── HOJA 4: DETALLE TÉCNICO ───────────────────────────────────────────────
    ws4 = wb.create_sheet("📋 Detalle Completo")
    ws4.sheet_view.showGridLines = False
    ws4.sheet_properties.tabColor = AZUL_MEDIO

    cols_det = [c for c in [
        "tecnico","ot_totales","ot_ok","ot_reduced_robustness",
        "ot_interrumpidas","ot_switched_off","ot_unknow","ot_desconocidas",
        "ot_revision_manual","ot_rxont_validado","seriales_a_verificar"
    ] if c in df_resumen.columns]

    ws4.row_dimensions[1].height = 28
    for ci, col in enumerate(cols_det, 1):
        col_w(ws4, ci, max(14, len(col) + 4))
        hc(ws4, 1, ci, col.replace("_"," ").upper(), bg=AZUL_MEDIO)

    for i, (_, row) in enumerate(df_resumen[cols_det].iterrows()):
        fila = 2 + i
        bg = GRIS_CLARO if i % 2 == 0 else BLANCO
        for ci, col in enumerate(cols_det, 1):
            val = row[col]
            if pd.isna(val): val = ""
            dc(ws4, fila, ci, val, bg=bg, align="center")

    # Guardar
    carpeta_out.mkdir(parents=True, exist_ok=True)
    nombre = f"informe_{_sanitizar_nombre_archivo(supervisor)}.xlsx"
    ruta = carpeta_out / nombre
    wb.save(ruta)
    return ruta


def guardar_excel(ruta: Path, df_total, df_filtrada, df_detalle,
                   df_resumen=None):
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)

    ws1 = wb.create_sheet(HOJA_TOTAL)
    _escribir_hoja(ws1, df_total, colorear_estado=True)

    if df_filtrada is not None and len(df_filtrada) > 0:
        ws2 = wb.create_sheet(HOJA_FILTRADA)
        _escribir_hoja(ws2, df_filtrada, colorear_estado=True)

    if df_detalle is not None and len(df_detalle) > 0:
        ws3 = wb.create_sheet(HOJA_DETALLE)
        _escribir_hoja(ws3, df_detalle, colorear_estado=True)

    if df_resumen is not None and len(df_resumen) > 0:
        ws4 = wb.create_sheet("Resumen_Global")
        _escribir_hoja(ws4, df_resumen)

    wb.save(ruta)


def seleccionar_columnas_totales(df: pd.DataFrame) -> pd.DataFrame:
    faltantes = [c for c in COLUMNAS_SALIDA if c not in df.columns]
    if faltantes:
        log.warning(f"Columnas faltantes (omitidas): {faltantes}")
    presentes = [c for c in COLUMNAS_SALIDA if c in df.columns]
    return df[presentes].copy()


# ========= MAIN =========
def main():
    log.info("=" * 55)
    log.info("Pipeline TAU v3 — delta + rescate + backoff")
    log.info("=" * 55)
    log.info(f"Script dir: {SCRIPT_DIR}")
    log.info(f"Datos dir:  {DATOS_DIR}")
    log.info(f"Buscando entrada: {ARCHIVO_ENTRADA}")

    if not ARCHIVO_ENTRADA.exists():
        log.error(f"No se encontró: {ARCHIVO_ENTRADA}")
        if DATOS_DIR.exists():
            contenido = [p.name for p in DATOS_DIR.iterdir()]
            log.error(f"Contenido de {DATOS_DIR}: {contenido}")
        else:
            log.error(f"La carpeta {DATOS_DIR} NO EXISTE")
        sys.exit(1)

    log.info(f"Leyendo {ARCHIVO_ENTRADA}...")
    df = pd.read_excel(ARCHIVO_ENTRADA, dtype=str)
    if "Serial Number" not in df.columns:
        log.error("El Excel no tiene columna 'Serial Number'")
        sys.exit(1)

    log.info(f"Total filas: {len(df)}")

    # ── FILTRO MVP (si está activo, procesar solo un supervisor) ─────────────
    try:
        from pipeline_config import mvp_filtrar, log_config_resumen, get_db_path
        log_config_resumen()
        df = mvp_filtrar(df, col="supervisor", log_prefix="TAU")
    except ImportError:
        get_db_path = None

    # ── FILTRO ONTs EXCLUIDAS ─────────────────────────────────────────────────
    try:
        import sqlite3 as _sqlite3
        _db_path = None
        try:
            from pipeline_config import get_db_path as _get_db
            _db_path = str(_get_db())
        except ImportError:
            _db_path = str(Path(r"C:\Dx_db\pipeline.db"))

        _conn = _sqlite3.connect(_db_path, timeout=10)
        excluidas = [
            r[0].strip().upper()
            for r in _conn.execute(
                "SELECT serial_number FROM ont_excluidas"
            ).fetchall()
            if r[0]
        ]
        _conn.close()

        if excluidas:
            antes = len(df)
            mask_excluida = df["Serial Number"].astype(str).str.strip().str.upper().isin(excluidas)
            df = df[~mask_excluida].copy().reset_index(drop=True)
            log.info(f"ONTs excluidas: {antes - len(df)} filtradas "
                     f"({len(excluidas)} en lista) — quedan {len(df)}")
        else:
            log.info("ONTs excluidas: lista vacía")
    except Exception as _e:
        log.warning(f"No se pudo aplicar filtro de excluidas: {_e}")

    # ── DELTA: cargar cache de localización ──────────────────────────────────
    cache_loc = cargar_cache_loc()
    log.info(f"Cache de localización: {len(cache_loc)} ONTs conocidas")

    df_nuevas, df_cacheadas = calcular_delta(df, cache_loc)

    token = obtener_token()

    # ── FASE 1: LOCALIZAR (solo OTs nuevas) ──────────────────────────────────
    if len(df_nuevas) > 0:
        df_nuevas, token = fase_localizar(df_nuevas, token)
        # Actualizar cache con las nuevas localizaciones
        for _, row in df_nuevas.iterrows():
            sn = str(row.get("Serial Number", "")).strip().lower()
            if sn and row.get("_consulta_loc") == "OK":
                cache_loc[sn] = {
                    "olt": row.get("olt"),
                    "slot": row.get("slot"),
                    "port": row.get("port"),
                    "ontId": row.get("ontId"),
                    "ts": datetime.now().isoformat(),
                }
        guardar_cache_loc(cache_loc)
        log.info(f"Cache actualizado: {len(cache_loc)} ONTs")
    else:
        log.info("Fase LOCALIZAR: 0 nuevas — todas en cache")

    # Aplicar cache a las cacheadas
    if len(df_cacheadas) > 0:
        df_cacheadas = aplicar_cache_loc(df_cacheadas, cache_loc)

    # Reunificar
    df = pd.concat([df_nuevas, df_cacheadas], ignore_index=True)

    # ── FASE 2: ESTADO OFICIAL (todas, siempre fresco) ───────────────────────
    df, token = fase_estado_oficial(df, token)

    df["tau_rxOnt"] = None

    # ── FASE RESCATE: DESCONOCIDO/UNKNOW → gpon/values directo ───────────────
    df, detalles_rescate, token = fase_rescate(df, token)

    # ── FILTRADO: DEGRADED + INTERRUPTED ─────────────────────────────────────
    mask_imp = df["estado_servicio"].astype(str).str.upper().isin(ESTADOS_IMPUTABLES)
    df_filtrada = df[mask_imp].copy().reset_index(drop=True)
    log.info(f"Filtradas (DEGRADED + INTERRUPTED): {len(df_filtrada)} de {len(df)}")

    # ── FASE 3: RXONT ────────────────────────────────────────────────────────
    df_detalle = None
    if len(df_filtrada) > 0:
        df_filtrada, token = fase_rxont(df_filtrada, token)

        if "tau_rxOnt" in df_filtrada.columns and "Serial Number" in df_filtrada.columns:
            map_rxont = dict(zip(
                df_filtrada["Serial Number"].astype(str),
                df_filtrada["tau_rxOnt"]
            ))
            # Solo actualizar los que no tienen rxOnt de la fase rescate
            for idx_row in df.index:
                sn = str(df.at[idx_row, "Serial Number"])
                if sn in map_rxont and pd.isna(df.at[idx_row, "tau_rxOnt"]):
                    df.at[idx_row, "tau_rxOnt"] = map_rxont[sn]

        # ── FASE 4: DETALLE ──────────────────────────────────────────────────
        resultados, token = fase_detalle(df_filtrada, token)
        if resultados:
            df_detalle = pd.DataFrame(resultados)
            if "estado_servicio" in df_detalle.columns:
                cols = list(df_detalle.columns)
                cols.remove("estado_servicio")
                pos = cols.index("Serial Number") + 1 if "Serial Number" in cols else 0
                cols.insert(pos, "estado_servicio")
                df_detalle = df_detalle[cols]

    # Agregar detalles de las rescatadas DEGRADED/INTERRUPTED
    if detalles_rescate:
        df_det_rescate = pd.DataFrame(detalles_rescate)
        if df_detalle is not None:
            df_detalle = pd.concat([df_detalle, df_det_rescate], ignore_index=True)
        else:
            df_detalle = df_det_rescate

    df_total = seleccionar_columnas_totales(df)

    df_filtrada_out = pd.DataFrame()
    if len(df_filtrada) > 0:
        cols_filt = [c for c in COLUMNAS_SALIDA if c in df_filtrada.columns]
        df_filtrada_out = df_filtrada[cols_filt].copy()

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    salida = DATOS_DIR / f"final_con_tau_v3_{ts}.xlsx"

    log.info("Generando Resumen_por_Tecnico...")
    df_resumen = resumen_por_tecnico(df_total, df_detalle)
    log.info(f"  Técnicos en resumen: {len(df_resumen)}")

    guardar_excel(salida, df_total, df_filtrada_out, df_detalle, df_resumen)

    if "supervisor" in df_total.columns:
        log.info("Generando Excels por supervisor...")
        carpeta_sup = DATOS_DIR / "por_supervisor" / f"analisis_v3_{ts}"
        archivos_sup = generar_excels_por_supervisor(
            carpeta_sup, df_total, df_detalle, df_resumen
        )
        log.info(f"  {len(archivos_sup)} archivos generados en: {carpeta_sup}")

        # ── Informes ejecutivos (carpeta separada) ────────────────────────────
        carpeta_inf = DATOS_DIR / "informes" / f"informe_{ts}"
        carpeta_inf.mkdir(parents=True, exist_ok=True)
        supervisores = df_total["supervisor"].fillna("SIN_SUPERVISOR").unique() \
            if "supervisor" in df_total.columns else []
        df_imputables_global = ots_imputables_por_tecnico(df_total, df_detalle)

        archivos_inf = []
        for sup in sorted(supervisores):
            df_res_sup = df_resumen[
                df_resumen["supervisor"].fillna("SIN_SUPERVISOR") == sup
            ] if "supervisor" in df_resumen.columns else pd.DataFrame()
            if len(df_res_sup) == 0:
                continue

            df_imp_sup = df_imputables_global[
                df_imputables_global["supervisor"].fillna("SIN_SUPERVISOR") == sup
            ] if "supervisor" in df_imputables_global.columns else pd.DataFrame()

            df_det_sup = pd.DataFrame()
            if df_detalle is not None and "supervisor" in df_detalle.columns:
                df_det_sup = df_detalle[
                    df_detalle["supervisor"].fillna("SIN_SUPERVISOR") == sup
                ]

            ruta_inf = generar_informe_ejecutivo(
                carpeta_inf, df_res_sup, df_imp_sup, df_det_sup, sup
            )
            archivos_inf.append(ruta_inf)
            log.info(f"  → informe_{_sanitizar_nombre_archivo(sup)}.xlsx")

        log.info(f"  {len(archivos_inf)} informes ejecutivos en: {carpeta_inf}")
    else:
        log.warning("final.xlsx no tiene columna 'supervisor' — "
                     "no se generan Excels por supervisor")

    # ── Guardar info de delta para próxima corrida ────────────────────────────
    guardar_delta_info({
        "ultima_corrida": datetime.now().isoformat(),
        "total_ots": len(df),
        "nuevas_localizadas": len(df_nuevas) if 'df_nuevas' in dir() else 0,
        "desde_cache": len(df_cacheadas) if 'df_cacheadas' in dir() else 0,
    })

    log.info("=" * 55)
    log.info(f"Archivo principal: {salida}")
    log.info(f"  Total:          {len(df_total)} filas")
    if "estado_servicio" in df_total.columns:
        log.info("  Estado del servicio (TODAS las OTs):")
        est = df_total["estado_servicio"].astype(str).str.upper()
        for estado in ["OK", "REDUCED_ROBUSTNESS", "DEGRADED",
                        "INTERRUPTED", "SWITCHED_OFF", "UNKNOW", "DESCONOCIDO"]:
            n = (est == estado).sum()
            if n > 0:
                log.info(f"    {estado}: {n}")
    log.info(f"  Sin_Senal_ONT (DEGRADED+INTERRUPTED): {len(df_filtrada_out)} filas")
    if df_detalle is not None:
        log.info(f"  TAU_Detalle:    {len(df_detalle)} filas")
    log.info(f"  Cache loc:      {len(cache_loc)} ONTs")
    log.info("Proceso finalizado v3")


if __name__ == "__main__":
    main()