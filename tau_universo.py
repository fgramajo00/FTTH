"""
tau_universo.py — Consulta TAU para TODAS las OTs del final.xlsx.

USO:
  Este pipeline alimenta al MODELO ML con la potencia (rxOnt) actual de TODOS
  los clientes activos. Es la fuente de la feature `red_rx_ont` del modelo.

DIFERENCIA con tau_problematicas.py (v2):
  - tau_universo.py        → consulta rxOnt para TODAS las OTs (ML + perfilador)
                             Activo desde 31/05/2026: TAU expone rxOnt para ONTs
                             en estado OK. Habilita detección de degradación
                             silenciosa antes del cambio de estado.
                             Solo corre la FASE MASIVA (gpon/values).
                             Tiempo: ~25-40 min para 5000 OTs.
  - tau_problematicas.py   → consulta solo las DEGRADED+INTERRUPTED (operativo)
                             Corre fase masiva + fase de detalle completa.
                             Genera el resumen por técnico para el supervisor.

Flujo:
  1. Captura UN token desde Edge (reusa tau_token.txt si está vigente).
  2. FASE MASIVA: /api/services/gpon/values/{SN} para CADA ONT del final.xlsx
     → agrega columnas tau_serialNumber, tau_rxOnt para todas.
     (La fase de detalle está desactivada — no es necesaria para el ML)
  3. Filtra los ONTs problemáticos (solo para el log y la hoja Sin_Senal_ONT).
  4. Genera datos/final_con_tau_universo_<ts>.xlsx con hojas:
       - Total            (todas las OTs con tau_rxOnt — esto es lo que usa ML)
       - Sin_Senal_ONT    (las filtradas, sin detalle de OLT/estado)
       - Resumen_Global   (fila por técnico con conteos básicos)
  5. Genera carpeta datos/por_supervisor/universo_<ts>/
     con un Excel por supervisor.

DURACIÓN: ~25-40 minutos para 5000 OTs (1 request por OT, con pausas).

Requisitos:
    pip install pandas openpyxl requests selenium

Uso:
    python tau_universo.py
"""

import base64
import json
import logging
import os
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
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
# Paths del proyecto:
#   - SCRIPT_DIR: donde vive este script (Tesis/) — para tau_token.txt y trash
#   - DATOS_DIR: donde están los excels procesados (Dx/datos/) — fuente de
#     final.xlsx y destino del output final_con_tau_universo_*.xlsx
SCRIPT_DIR = Path(__file__).resolve().parent
DATOS_DIR = Path(
    r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos"
)
ARCHIVO_ENTRADA = DATOS_DIR / "final.xlsx"
TRASH_DIR = SCRIPT_DIR / "trash"


HOJA_TOTAL = "Total"
HOJA_FILTRADA = "Sin_Senal_ONT"
HOJA_DETALLE = "TAU_Detalle"

# Fase masiva (gpon/values)
BASE_GPON = "https://tau-bff.telecom.com.ar/api/services/gpon/values"
BATCH_SIZE = 50
DELAY = 0.3
DELAY_LOTE = 3
MAX_REINTENTOS = 3
DELAY_REINTENTO = 5       # era 2, subido a 5 para match con v3

# Fase detalle (ont/*)
BASE_ONT = "https://tau-bff.telecom.com.ar/api/services/ont"
EP_LASTMETRICS = f"{BASE_ONT}/LastMetricsByOnt"
EP_INFO = f"{BASE_ONT}/InfoByOnt"
EP_METRICS = f"{BASE_ONT}/metricsCards"
EP_HISTORIC = f"{BASE_ONT}/historicdown"
EP_PORT_GRID = "https://tau-bff.telecom.com.ar/api/services/port/metricsGrid"
REQUEST_TIMEOUT = 20
PAUSA_ENTRE_ONTS = 0.3    # era 0.05, subido a 0.3 para evitar 429 (igual que v3)

# Token
TOKEN_FILE = SCRIPT_DIR / "tau_token.txt"
TOKEN_MARGIN_SECS = 120  # considerar inválido si le quedan < 2 min
EDGE_DRIVER = ""  # vacío → Selenium Manager descarga el driver correcto
LOGIN_WAIT_SECS = 300

# Filtro
VALORES_FILTRO = {"error", "nan", "sin ont", "--", "no-data"}

# Columnas de salida para la hoja Total
COLUMNAS_SALIDA = [
    "Periodo", "Base_Red", "supervisor", "tecnico", "fecha_cierre",
    "codcaso", "id_ot", "Appointmentnumber", "tipo_trabajo",
    "numero_identificacion", "Telef_Contacto", "Calle", "Localidad",
    "Serial Number", "pod2d", "pod1d", "tau_rxOnt",
]

# Estados de TAU que son imputables al técnico (= los que debe ir a verificar)
ESTADOS_IMPUTABLES = {"DEGRADED", "INTERRUPTED"}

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
            TRASH_DIR / f"tau_universo_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)
# Silenciar loggers ruidosos de selenium/urllib3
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
    """Abre Edge, espera login del operador, y captura el Bearer token
    usando múltiples estrategias (CDP, JS monkey-patch, storage, cookies)."""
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

    # Usar el driver local si existe; si no, que lo resuelva Selenium Manager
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
        log.info("Estrategia 1: captura via CDP Network...")
        try:
            driver.execute_cdp_cmd("Network.enable", {})
            sleep(1)

            driver.execute_script("""
                fetch('https://tau-bff.telecom.com.ar/api/services/gpon/values/TEST', {
                    credentials: 'include'
                });
            """)
            sleep(3)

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

        # ── ESTRATEGIA 2: Interceptar via JS — monkey-patch fetch/XHR ──
        if not token:
            log.info("Estrategia 2: interceptar via JS monkey-patch...")
            try:
                driver.execute_script("""
                    window.__capturedAuthToken = null;
                    (function() {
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

        # ── ESTRATEGIA 5: Buscar en objetos JS globales ──
        if not token:
            log.info("Estrategia 5: buscando en objetos JS globales...")
            try:
                scripts = [
                    "return document.cookie;",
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


# ========= FASE 1: CONSULTA MASIVA =========
def consultar_rxont_cached(session, headers, sn: str) -> dict:
    """Lee el ONT Rx del caché de TAU sin disparar prueba OnDemand.

    Secuencia:
      1. LastMetricsByOnt  → obtiene olt (rapido)
      2. metricsCards      → devuelve ONT Rx actual

    Valores invalidos que se descartan:
      - 0.0    → ONT sin datos de potencia
      - >=0    → nunca deberia ocurrir en fibra optica
    """
    ont_id = serial_to_ont_id(sn)
    if not ont_id:
        return {"serialNumber": sn, "rxOnt": "Sin ONT"}

    try:
        # 1. LastMetricsByOnt → olt
        last = post_ont(session, EP_LASTMETRICS, {"ontId": ont_id}, headers)
        if not last or (isinstance(last, dict) and last.get("_error")):
            return {"serialNumber": sn, "rxOnt": "No-data"}

        olt = last.get("olt")
        if not olt:
            return {"serialNumber": sn, "rxOnt": "No-data"}

        # 2. metricsCards → ONT Rx actual (string "-20.81" → float)
        body = {"ontId": ont_id, "oltId": olt}
        metrics = post_ont(session, EP_METRICS, body, headers)

        if not isinstance(metrics, list):
            return {"serialNumber": sn, "rxOnt": "No-data"}

        rx_ont = None
        for card in metrics:
            if str(card.get("title", "")).strip() == "ONT Rx":
                raw = card.get("actual")
                try:
                    val = float(raw)
                    if val < -0.5:   # 0.0 y positivos son invalidos
                        rx_ont = val
                except (TypeError, ValueError):
                    pass
                break

        return {
            "serialNumber": sn,
            "rxOnt": rx_ont if rx_ont is not None else "No-data"
        }

    except RuntimeError:
        raise
    except Exception as e:
        log.warning(f"Error consultando {sn}: {e}")
        return {"serialNumber": sn, "rxOnt": "Error"}


def consultar_gpon_values(session, headers, ont) -> dict:
    """LEGADO — dispara prueba OnDemand (lento). Mantenido por compatibilidad.
    En tau_universo.py se usa consultar_rxont_cached en su lugar."""
    url = f"{BASE_GPON}/{ont}"
    for intento in range(1, MAX_REINTENTOS + 1):
        try:
            r = session.get(url, headers=headers, timeout=30)
            if r.status_code == 401:
                raise RuntimeError("TOKEN_EXPIRADO")
            r.raise_for_status()
            if not r.text.strip():
                raise ValueError("Respuesta vacía")
            data = r.json()
            # DEBUG — borrar después de confirmar
            log.info(f"DEBUG gpon {ont}: status={r.status_code}, keys={list(data.keys()) if isinstance(data, dict) else type(data).__name__}")
            d = data.get("data", {}) or {}
            log.info(f"DEBUG gpon {ont}: data_keys={list(d.keys()) if isinstance(d, dict) else type(d).__name__}, rxOnt={d.get('rxOnt')!r}")
            if data.get("error") and "Timeout" in str(data.get("message", "")):
                raise ValueError(f"TAU timeout interno: {data.get('message')}")
            if intento > 1:
                log.info(f"ONT {ont} OK en reintento {intento}")
            d = data.get("data", {}) or {}
            return {
                "serialNumber": d.get("serialNumber", "No-data"),
                "rxOnt": d.get("rxOnt", "No-data"),
            }
        except RuntimeError:
            raise
        except Exception as e:
            if intento < MAX_REINTENTOS:
                log.warning(f"ONT {ont} — fallo {intento}/{MAX_REINTENTOS}: {e}")
                sleep(DELAY_REINTENTO)
            else:
                log.error(f"ONT {ont} — falló {MAX_REINTENTOS} veces: {e}")
                return {"serialNumber": "Error", "rxOnt": "Error"}


def fase_masiva(df: pd.DataFrame, token: str) -> tuple[pd.DataFrame, str]:
    """Agrega tau_serialNumber y tau_rxOnt usando gpon/values (OnDemand).

    metricsCards dejó de devolver datos (HTTP 206 / timeout) desde ~mayo 2026.
    Se usa gpon/values que dispara medición real — más lento pero confiable.
    3 workers para no saturar TAU con OnDemand concurrentes.
    """
    WORKERS = 3   # reducido de 5 porque gpon/values es OnDemand (más pesado)

    headers = construir_headers(token)
    total = len(df)
    serial_numbers = df["Serial Number"].tolist()

    log.info(f"Fase masiva con {WORKERS} workers paralelos (gpon/values OnDemand)...")

    # Guardamos resultados en orden con un dict {idx: resultado}
    resultados_dict = {}

    def consultar_uno(idx, sn):
        """Función que corre en cada thread."""
        if pd.isna(sn) or str(sn).strip() == "":
            return idx, {"serialNumber": "Sin ONT", "rxOnt": "Sin ONT"}
        # Cada thread tiene su propia session
        session = requests.Session()
        try:
            return idx, consultar_gpon_values(session, headers, str(sn).strip())
        except RuntimeError as e:
            if "TOKEN_EXPIRADO" in str(e):
                return idx, {"serialNumber": str(sn), "rxOnt": "TOKEN_EXPIRADO"}
            return idx, {"serialNumber": str(sn), "rxOnt": "Error"}
        except Exception as e:
            return idx, {"serialNumber": str(sn), "rxOnt": "Error"}
        finally:
            session.close()

    renovado = False
    con_error_token = []

    with ThreadPoolExecutor(max_workers=WORKERS) as executor:
        futures = {
            executor.submit(consultar_uno, i, sn): i
            for i, sn in enumerate(serial_numbers)
        }
        completados = 0
        for future in as_completed(futures):
            idx, resultado = future.result()
            resultados_dict[idx] = resultado
            completados += 1
            if completados % 50 == 0 or completados == total:
                ok = sum(1 for r in resultados_dict.values()
                         if str(r.get("rxOnt", "")).replace("-", "").replace(".", "").isdigit())
                log.info(f"  Progreso: {completados}/{total} | ok: {ok}")
            if resultado.get("rxOnt") == "TOKEN_EXPIRADO":
                con_error_token.append(idx)

    # Si hubo errores de token, renovar y reintentar esos
    if con_error_token and not renovado:
        log.warning(f"Token expirado en {len(con_error_token)} ONTs — renovando...")
        token = obtener_token(forzar=True)
        headers = construir_headers(token)
        renovado = True
        with ThreadPoolExecutor(max_workers=WORKERS) as executor:
            futures = {
                executor.submit(consultar_uno, i, serial_numbers[i]): i
                for i in con_error_token
            }
            for future in as_completed(futures):
                idx, resultado = future.result()
                resultados_dict[idx] = resultado

    # Reconstruir lista en orden original
    resultados = [resultados_dict[i] for i in range(total)]

    df_tau = pd.DataFrame(resultados)
    for col in df_tau.columns:
        df[f"tau_{col}"] = df_tau[col].values

    ok = sum(1 for r in resultados if isinstance(r.get("rxOnt"), float))
    err = sum(1 for r in resultados if r.get("rxOnt") == "Error")
    no_data = sum(1 for r in resultados if r.get("rxOnt") == "No-data")
    sin_ont = sum(1 for r in resultados if r.get("rxOnt") == "Sin ONT")
    log.info(f"Fase masiva: {ok} ok | {no_data} no-data | {err} error | {sin_ont} sin-ONT | total {total}")
    return df, token


# ========= FASE 2: CONSULTA DETALLE =========
def serial_to_ont_id(sn):
    if pd.isna(sn):
        return None
    sn = str(sn).strip()
    if len(sn) == 16:
        return sn.lower()
    if len(sn) == 12:
        return (sn[:4].encode("ascii").hex() + sn[4:]).lower()
    return None


def post_ont(session, url, body, headers=None):
    try:
        r = session.post(url, json=body, headers=headers, timeout=REQUEST_TIMEOUT)
        if r.status_code == 401:
            raise RuntimeError("TOKEN_EXPIRADO")
        if r.status_code == 204 or not r.content:
            return None
        if r.status_code >= 400:
            return {"_error": f"HTTP_{r.status_code}"}
        return r.json()
    except requests.exceptions.RequestException as e:
        return {"_error": f"REQ_{type(e).__name__}"}
    except ValueError:
        return {"_error": "JSON_INVALID"}


def _mapear_estado_tau(estado_grid) -> str:
    """
    Mapea el 'Estado' oficial que devuelve metricsGrid al vocabulario interno.
    TAU: GOOD / REDUCED_ROBUSTNESS / DEGRADED / INTERRUPTED / SWITCHED_OFF.
    """
    if not estado_grid:
        return "DESCONOCIDO"
    e = str(estado_grid).strip().upper()
    if e == "GOOD":
        return "OK"
    return e


def _parse_port_grid(data: dict) -> dict:
    """Convierte la response de metricsGrid en dict {serial_lower: {campo: valor}}."""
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
        serial = str(d.get("Serial", "")).strip().lower()
        if not serial:
            continue
        out[serial] = d
    return out


def fetch_port_grid(session, entity_id: str) -> dict:
    """Consulta metricsGrid para un puerto (entityId = 'OLT/slot/port')."""
    r = post_ont(session, EP_PORT_GRID, {"entityId": entity_id})
    if isinstance(r, dict) and not r.get("_error"):
        return _parse_port_grid(r)
    return {}


def fetch_ont_detalle(session, ont_id) -> dict:
    out = {"ontId": ont_id}

    last = post_ont(session, EP_LASTMETRICS, {"ontId": ont_id})
    if not last or (isinstance(last, dict) and last.get("_error")):
        out["_consulta_tau"] = (
            last.get("_error") if isinstance(last, dict) else "SIN_DATOS"
        )
        return out

    olt = last.get("olt")
    out["olt"] = olt
    out["slot"] = last.get("slot")
    out["port"] = last.get("port")
    if not olt:
        out["_consulta_tau"] = "SIN_OLT"
        return out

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


def es_rxont_problema(v) -> bool:
    if pd.isna(v):
        return True
    return str(v).strip().lower() in VALORES_FILTRO


def fase_detalle(df_filtrada: pd.DataFrame, token: str) -> tuple[list, str]:
    """Recorre los ONTs filtrados y los consulta en detalle."""
    session = requests.Session()
    session.headers.update({
        "accept": "application/json, text/plain, */*",
        "authorization": f"Bearer {token}",
        "content-type": "application/json",
        "referer": "https://tau.telecom.com.ar/",
    })

    total = len(df_filtrada)
    log.info(f"Fase detalle: {total} ONTs a consultar")
    resultados = []
    errores = 0
    inicio = time.time()
    renovado = False
    idx = 0

    registros = df_filtrada.to_dict("records")
    while idx < total:
        base = registros[idx]
        i_1based = idx + 1
        ont_id = serial_to_ont_id(base.get("Serial Number"))

        if not ont_id:
            base = {**base, "ontId": None,
                    "_consulta_tau": "SN_INVALIDO",
                    "estado_servicio": "DESCONOCIDO"}
            resultados.append(base)
            errores += 1
            idx += 1
            continue

        try:
            data = fetch_ont_detalle(session, ont_id)
        except RuntimeError as e:
            if str(e) == "TOKEN_EXPIRADO" and not renovado:
                log.warning("Token expirado en fase detalle — renovando...")
                token = obtener_token(forzar=True)
                session.headers["authorization"] = f"Bearer {token}"
                renovado = True
                continue
            raise

        if data.get("_consulta_tau") != "OK":
            data.setdefault("estado_servicio", "DESCONOCIDO")
            errores += 1

        resultados.append({**base, **data})

        if i_1based % 10 == 0 or i_1based == total:
            elapsed = time.time() - inicio
            rate = i_1based / elapsed if elapsed else 0
            eta = (total - i_1based) / rate if rate else 0
            log.info(f"  [{i_1based}/{total}]  OK:{i_1based-errores}  err:{errores}  "
                     f"elapsed:{elapsed:.0f}s  eta:{eta:.0f}s")

        time.sleep(PAUSA_ENTRE_ONTS)
        idx += 1

    # === Enriquecimiento con metricsGrid (por puerto, agrupado) ===
    resultados, token = _enriquecer_con_grid(resultados, session, token)

    return resultados, token


def _enriquecer_con_grid(resultados: list, session, token: str) -> tuple[list, str]:
    """Agrupa los ONTs por puerto (OLT/slot/port) y hace UNA consulta metricsGrid
    por cada puerto distinto. Luego mergea el estado oficial a cada ONT."""
    puertos = {}
    for i, r in enumerate(resultados):
        olt = r.get("olt")
        slot = r.get("slot")
        port = r.get("port")
        if not olt or slot is None or port is None:
            continue
        try:
            slot_i = int(float(slot))
            port_i = int(float(port))
        except (TypeError, ValueError):
            continue
        entity_id = f"{olt}/{slot_i}/{port_i}"
        puertos.setdefault(entity_id, []).append(i)

    log.info(f"Consultando metricsGrid en {len(puertos)} puerto(s) distinto(s)...")
    renovado = False
    for entity_id, idxs in puertos.items():
        try:
            grid = fetch_port_grid(session, entity_id)
        except RuntimeError as e:
            if str(e) == "TOKEN_EXPIRADO" and not renovado:
                log.warning("Token expirado en metricsGrid — renovando...")
                token = obtener_token(forzar=True)
                session.headers["authorization"] = f"Bearer {token}"
                renovado = True
                grid = fetch_port_grid(session, entity_id)
            else:
                raise

        if not grid:
            log.warning(f"metricsGrid vacío para {entity_id}")
            for i in idxs:
                resultados[i].setdefault("estado_servicio", "DESCONOCIDO")
            continue

        for i in idxs:
            ont_id = str(resultados[i].get("ontId", "")).strip().lower()
            g = grid.get(ont_id)
            if not g:
                resultados[i].setdefault("estado_servicio", "DESCONOCIDO")
                continue
            resultados[i]["estado_tau"] = g.get("Estado")
            resultados[i]["estado_servicio"] = _mapear_estado_tau(g.get("Estado"))

        time.sleep(PAUSA_ENTRE_ONTS)

    return resultados, token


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
            "OK":                  PatternFill("solid", start_color="C6EFCE"),  # verde
            "REDUCED_ROBUSTNESS":  PatternFill("solid", start_color="FFF2CC"),  # amarillo claro
            "DEGRADED":            PatternFill("solid", start_color="FFD966"),  # naranja
            "INTERRUPTED":         PatternFill("solid", start_color="FFC7CE"),  # rojo
            "SWITCHED_OFF":        PatternFill("solid", start_color="BDD7EE"),  # celeste
            "DESCONOCIDO":         PatternFill("solid", start_color="D9D9D9"),  # gris
        }
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(row=r, column=col_idx)
            v = str(cell.value or "").upper()
            cell.fill = colores.get(v, colores["DESCONOCIDO"])

    ws.freeze_panes = "A2"


def resumen_por_tecnico(df_total: pd.DataFrame,
                         df_detalle: pd.DataFrame | None) -> pd.DataFrame:
    """Genera una fila por técnico con conteos agregados.

    Columnas:
        supervisor, tecnico, ot_totales, ot_revision_manual,
        ot_con_problema, ot_ok, ot_reduced_robustness, ot_degraded,
        ot_interrumpidas, ot_switched_off, ot_desconocidas,
        seriales_a_verificar  (DEGRADED + INTERRUPTED, separados por coma)
    """
    if df_total is None or len(df_total) == 0:
        return pd.DataFrame()

    # Agrupar por supervisor + tecnico
    group_cols = [c for c in ("supervisor", "tecnico") if c in df_total.columns]
    if not group_cols:
        log.warning("df_total no tiene 'supervisor' ni 'tecnico' — resumen vacío")
        return pd.DataFrame()

    grp = df_total.groupby(group_cols, dropna=False).agg(
        ot_totales=("Serial Number", "count"),
    ).reset_index()

    # OT sin Serial Number (= revisión manual)
    mask_sin_sn = (df_total["Serial Number"].isna() |
                   (df_total["Serial Number"].astype(str).str.strip() == ""))
    sin_sn = df_total[mask_sin_sn].groupby(group_cols, dropna=False).size().to_dict()
    grp["ot_revision_manual"] = grp.apply(
        lambda r: sin_sn.get(tuple(r[c] for c in group_cols), 0)
        if len(group_cols) > 1 else sin_sn.get(r[group_cols[0]], 0),
        axis=1
    ).astype(int)

    # OT con problema de señal (entre los que tenían SN)
    df_con_sn = df_total[~mask_sin_sn]
    if "tau_rxOnt" in df_con_sn.columns:
        mask_prob = df_con_sn["tau_rxOnt"].apply(es_rxont_problema)
        prob = df_con_sn[mask_prob].groupby(group_cols, dropna=False).size().to_dict()
        grp["ot_con_problema"] = grp.apply(
            lambda r: prob.get(tuple(r[c] for c in group_cols), 0)
            if len(group_cols) > 1 else prob.get(r[group_cols[0]], 0),
            axis=1
        ).astype(int)
    else:
        grp["ot_con_problema"] = 0

    # Conteos por estado oficial (desde df_detalle)
    # Excluir SN_INVALIDO (ya contados en revision_manual)
    estados_map = {
        "ot_ok": "OK",
        "ot_reduced_robustness": "REDUCED_ROBUSTNESS",
        "ot_degraded": "DEGRADED",
        "ot_interrumpidas": "INTERRUPTED",
        "ot_switched_off": "SWITCHED_OFF",
        "ot_desconocidas": "DESCONOCIDO",
    }

    df_d = None
    if df_detalle is not None and len(df_detalle) > 0 and \
            "estado_servicio" in df_detalle.columns:
        if "_consulta_tau" in df_detalle.columns:
            df_d = df_detalle[
                df_detalle["_consulta_tau"].astype(str) != "SN_INVALIDO"
            ]
        else:
            df_d = df_detalle

    for col_nombre, estado in estados_map.items():
        if df_d is not None and len(df_d) > 0:
            m = df_d["estado_servicio"].astype(str).str.upper() == estado
            conteo = df_d[m].groupby(group_cols, dropna=False).size().to_dict()
            grp[col_nombre] = grp.apply(
                lambda r: conteo.get(tuple(r[c] for c in group_cols), 0)
                if len(group_cols) > 1 else conteo.get(r[group_cols[0]], 0),
                axis=1
            ).astype(int)
        else:
            grp[col_nombre] = 0

    # Seriales a verificar (DEGRADED + INTERRUPTED)
    if df_d is not None and len(df_d) > 0 and "Serial Number" in df_d.columns:
        mask_imp = df_d["estado_servicio"].astype(str).str.upper().isin(ESTADOS_IMPUTABLES)
        df_imp = df_d[mask_imp]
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

    # Ordenar por cantidad de imputables desc, luego por problemas desc
    grp = grp.sort_values(
        ["ot_degraded", "ot_interrumpidas", "ot_con_problema"],
        ascending=False
    ).reset_index(drop=True)
    return grp


def ots_imputables_por_tecnico(df_total: pd.DataFrame,
                                 df_detalle: pd.DataFrame | None) -> pd.DataFrame:
    """Devuelve las OT con estado DEGRADED o INTERRUPTED para inspección.

    Incluye: supervisor, tecnico, Serial Number, estado_servicio, Calle,
    Localidad, Telef_Contacto, codcaso, fecha_cierre, tau_rxOnt.
    """
    if df_detalle is None or len(df_detalle) == 0 or \
            "estado_servicio" not in df_detalle.columns:
        return pd.DataFrame()

    mask = df_detalle["estado_servicio"].astype(str).str.upper().isin(ESTADOS_IMPUTABLES)
    df = df_detalle[mask].copy()

    # Enriquecer con datos de cliente desde df_total si no están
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
    """Convierte un nombre de supervisor en nombre de archivo válido."""
    if not s or pd.isna(s):
        return "SIN_SUPERVISOR"
    s = str(s).strip().upper()
    # Reemplazar caracteres inválidos en nombres de archivo Windows
    for ch in r'\/:*?"<>|':
        s = s.replace(ch, "_")
    s = s.replace(" ", "_").replace(",", "_")
    # Colapsar underscores repetidos
    while "__" in s:
        s = s.replace("__", "_")
    return s[:100].strip("_") or "SIN_SUPERVISOR"


def generar_excels_por_supervisor(carpeta_out: Path,
                                    df_total: pd.DataFrame,
                                    df_detalle: pd.DataFrame | None,
                                    df_resumen: pd.DataFrame) -> list[Path]:
    """Genera un Excel por supervisor en carpeta_out/.

    Cada Excel tiene 3 hojas:
        - Resumen_Tecnicos     (sus técnicos con conteos)
        - OTs_a_Verificar      (DEGRADED + INTERRUPTED, imputables)
        - TAU_Detalle          (detalle completo de sus OT problemáticas)
    """
    carpeta_out.mkdir(parents=True, exist_ok=True)

    if "supervisor" not in df_total.columns:
        log.warning("df_total sin columna 'supervisor' — no se generan Excels por supervisor")
        return []

    # Obtener lista única de supervisores (incluye NaN como 'SIN_SUPERVISOR')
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


def guardar_excel(ruta: Path, df_total, df_filtrada, df_detalle,
                   df_resumen=None):
    from openpyxl import Workbook
    wb = Workbook()
    wb.remove(wb.active)

    ws1 = wb.create_sheet(HOJA_TOTAL)
    _escribir_hoja(ws1, df_total)

    if df_filtrada is not None and len(df_filtrada) > 0:
        ws2 = wb.create_sheet(HOJA_FILTRADA)
        _escribir_hoja(ws2, df_filtrada)

    if df_detalle is not None and len(df_detalle) > 0:
        ws3 = wb.create_sheet(HOJA_DETALLE)
        _escribir_hoja(ws3, df_detalle, colorear_estado=True)

    if df_resumen is not None and len(df_resumen) > 0:
        ws4 = wb.create_sheet("Resumen_Global")
        _escribir_hoja(ws4, df_resumen)

    wb.save(ruta)


# ========= MAIN =========
def seleccionar_columnas_totales(df: pd.DataFrame) -> pd.DataFrame:
    faltantes = [c for c in COLUMNAS_SALIDA if c not in df.columns]
    if faltantes:
        log.warning(f"Columnas faltantes (omitidas): {faltantes}")
    presentes = [c for c in COLUMNAS_SALIDA if c in df.columns]
    return df[presentes].copy()


def main():
    import argparse
    parser = argparse.ArgumentParser(description="TAU Universo — rxOnt de todas las ONTs")
    parser.add_argument("--test", type=int, default=None,
                        help="Limitar a N ONTs para pruebas (ej: --test 20)")
    args = parser.parse_args()

    # Diagnóstico inicial — útil para detectar problemas de cwd / paths
    log.info(f"Script dir: {SCRIPT_DIR}")
    log.info(f"CWD actual: {Path.cwd()}")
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

    log.info(f"Total filas: {len(df)} | Lotes de {BATCH_SIZE}")

    # ── FILTRO MVP (si está activo, procesar solo un supervisor) ─────────────
    try:
        from pipeline_config import mvp_filtrar, log_config_resumen, get_db_path
        log_config_resumen()
        df = mvp_filtrar(df, col="supervisor", log_prefix="TAU_UNIVERSO")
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

    # ── MODO TEST (limitar ONTs para pruebas) ───────────────────────────────
    if args.test:
        df = df.head(args.test).copy().reset_index(drop=True)
        log.info(f"⚠ MODO TEST: limitado a {len(df)} ONTs")

    # === Token único para todo el pipeline ===
    token = obtener_token()

    # === Fase 1: consulta masiva ===
    df, token = fase_masiva(df, token)
    df_total = seleccionar_columnas_totales(df)

    # === Filtrado (informativo — para el log y la hoja Sin_Senal_ONT) ===
    mask = df_total["tau_rxOnt"].apply(es_rxont_problema)
    df_filtrada = df_total[mask].reset_index(drop=True)
    log.info(f"Filtrados (tau_rxOnt problemático): {len(df_filtrada)}")
    if len(df_filtrada) > 0:
        desglose = df_filtrada["tau_rxOnt"].astype(str).value_counts(dropna=False)
        for k, v in desglose.items():
            log.info(f"    {k}: {v}")

    # === Fase 2: detalle — DESACTIVADA en tau_universo ===
    # tau_universo solo necesita tau_rxOnt de la fase masiva para alimentar
    # el modelo ML. La fase de detalle (metricsGrid, historicdown, etc.)
    # la hace tau_problematicas.py (v2) que es el pipeline operativo del
    # supervisor. Ejecutar la fase_detalle acá multiplica el tiempo por 4-5x
    # sin aportar nada al ML.
    df_detalle = None

    # === Guardar Excel principal ===
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    salida = DATOS_DIR / f"final_con_tau_universo_{ts}.xlsx"

    # === Resumen por técnico (Global) ===
    log.info("Generando Resumen_por_Tecnico...")
    df_resumen = resumen_por_tecnico(df_total, df_detalle)
    log.info(f"  Técnicos en resumen: {len(df_resumen)}")

    guardar_excel(salida, df_total, df_filtrada, df_detalle, df_resumen)

    # === Excels por supervisor ===
    if "supervisor" in df_total.columns:
        log.info("Generando Excels por supervisor...")
        carpeta_sup = DATOS_DIR / "por_supervisor" / f"universo_{ts}"
        archivos_sup = generar_excels_por_supervisor(
            carpeta_sup, df_total, df_detalle, df_resumen
        )
        log.info(f"  {len(archivos_sup)} archivos generados en: {carpeta_sup}")
    else:
        log.warning("final.xlsx no tiene columna 'supervisor' — "
                     "no se generan Excels por supervisor")

    # === Resumen ===
    log.info("=" * 50)
    log.info(f"Archivo principal: {salida}")
    log.info(f"  Total:          {len(df_total)} filas")
    log.info(f"  Sin_Senal_ONT:  {len(df_filtrada)} filas (sin detalle — ver tau_problematicas.py)")
    log.info(f"  Resumen:        {len(df_resumen)} técnicos")
    log.info("NOTA: Para detalle de estado ONT (DEGRADED/INTERRUPTED) corré tau_problematicas.py")
    log.info("Proceso finalizado")


if __name__ == "__main__":
    main()