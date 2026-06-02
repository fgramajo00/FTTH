"""
Completa los 'Serial Number' faltantes en final.xlsx consultando la página
Visualforce 'InformacionCita' de Salesforce.

FLUJO:

  1. Lee datos/final.xlsx → filas sin Serial Number con codcaso presente.
  2. Para cada codcaso: CaseNumber → CaseId via búsqueda global de Lightning
     (navegación + regex sobre HTML de resultados).
  3. GET a Visualforce InformacionCita?id=<CaseId> → parsea JSON →
     extrae equipment.serialNumber donde type == 'ONT'.
  4. Actualiza final.xlsx IN-PLACE de forma segura:
       - Guarda backup en datos/final.xlsx.bak (se pisa cada corrida).
       - Escribe a datos/final.xlsx.tmp.
       - Rename atómico (os.replace) → final.xlsx.
     Si algo falla a mitad de camino, final.xlsx queda intacto.
  5. Genera datos/seriales_sin_resolver_YYYYMMDD_HHMMSS.xlsx con los
     casos que no pudo completar (para auditoría manual).

UBICACIÓN EN EL PIPELINE:

    descargar_insumos.py
          ↓
    procesar_unificado.py           (genera final.xlsx inicial)
          ↓
    completar_seriales_sf.py  ←← ESTE SCRIPT
          ↓  (actualiza final.xlsx in-place con SN completados)
    tau_pipeline.py                  (consume el final.xlsx completado)

REQUISITOS:
    pip install pandas openpyxl requests beautifulsoup4 selenium

    Edge abierto en modo debug, logueado a Salesforce:
      msedge.exe --remote-debugging-port=9222
                 --user-data-dir="C:\\temp\\edge_selenium_profile"

USO:
    python completar_seriales_sf.py

REVERSIÓN:
    Si después de correr quisieras volver al estado previo:
      copy datos\\final.xlsx.bak datos\\final.xlsx
"""

from __future__ import annotations

import html
import json
import logging
import os
import re
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Optional
from urllib.parse import quote

import pandas as pd
import requests
from bs4 import BeautifulSoup

from selenium import webdriver
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException


# ========= CONFIG =========
# Path absoluto a datos/ — igual que procesar_unificado.py y tau_pipeline.py.
# Así el script puede correr desde cualquier carpeta y siempre trabaja sobre
# el MISMO final.xlsx que el resto del pipeline.
DATOS_DIR = Path(
    r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos"
)
ARCHIVO_ENTRADA = DATOS_DIR / "final.xlsx"

LIGHTNING_BASE = "https://telecomcrm.lightning.force.com"
VF_URL = "https://telecomcrm--c.vf.force.com/apex/InformacionCita"

EDGE_DEBUGGER_ADDRESS = "127.0.0.1:9222"

REQUEST_TIMEOUT = 30
PAUSA_ENTRE_CASOS = 0.5
MAX_REINTENTOS = 2
DELAY_REINTENTO = 3
SEARCH_WAIT_SECS = 12  # Lightning tarda ~3s en redirigir, damos margen

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/147.0.0.0 Safari/537.36 Edg/147.0.0.0"
)


# ========= LOGGING =========
# trash/ junto a datos/, en la raíz de Dx (absoluto).
TRASH_DIR = DATOS_DIR.parent / "trash"
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"completar_seriales_sf_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8",
        ),
    ],
)
log = logging.getLogger(__name__)
logging.getLogger("selenium").setLevel(logging.WARNING)
logging.getLogger("urllib3").setLevel(logging.WARNING)


# =========================
# SELENIUM: attach a Edge existente
# =========================
def attach_edge() -> webdriver.Edge:
    """Se conecta al Edge en modo debug (ya logueado por el usuario)
    y pone el foco en la pestaña de Salesforce.

    Selenium attach toma la primera pestaña reportada por el debug port,
    que puede ser cualquiera (ej: localhost:9222/json, una pestaña vacía,
    etc.). Por eso después del attach iteramos sobre todas las ventanas
    y nos paramos en la que esté en Salesforce. Si no hay ninguna,
    abrimos una pestaña nueva y navegamos a Lightning.
    """
    log.info(f"Conectando al Edge existente en {EDGE_DEBUGGER_ADDRESS}...")
    try:
        options = EdgeOptions()
        options.add_experimental_option(
            "debuggerAddress", EDGE_DEBUGGER_ADDRESS
        )
        driver = webdriver.Edge(options=options)
    except Exception as e:
        log.error(
            f"No se pudo conectar al Edge en {EDGE_DEBUGGER_ADDRESS}: {e}\n\n"
            "Pasos para arreglar:\n"
            "  1. Cerrá TODAS las ventanas de Edge.\n"
            "  2. Administrador de Tareas → matá procesos msedge.exe.\n"
            "  3. Abrí Edge con el debug port activo.\n"
            "  4. Logueate a Salesforce en ese Edge.\n"
            "  5. Volvé a correr el script.\n\n"
            "AVISO: Se continúa sin completar seriales desde Salesforce."
        )
        raise SystemExit(0)  # Sale con 0 para no romper el bat

    # Poner el foco en una pestaña de Salesforce.
    # Busca en todas las ventanas (handles) una que esté en force.com.
    ventana_sf = None
    handles = driver.window_handles
    log.info(f"   Pestañas abiertas en el Edge: {len(handles)}")

    for h in handles:
        try:
            driver.switch_to.window(h)
            url_actual = driver.current_url
            log.info(f"   - pestaña: {url_actual[:100]}")
            if "force.com" in url_actual or "salesforce.com" in url_actual:
                ventana_sf = h
                break
        except Exception as e:
            log.debug(f"   skip pestaña {h}: {e}")
            continue

    if ventana_sf is None:
        # No hay pestaña de SF. Abrimos una nueva.
        log.info("   No encontré pestaña de Salesforce, abriendo una nueva...")
        driver.switch_to.new_window("tab")
        driver.get(f"{LIGHTNING_BASE}/one/one.app")
        time.sleep(4)
        ventana_sf = driver.current_window_handle

    driver.switch_to.window(ventana_sf)
    log.info(f"   ✓ Foco en pestaña SF: {driver.current_url[:100]}")

    return driver


def capturar_cookies(driver: webdriver.Edge) -> dict:
    """Con el driver ya conectado, extrae cookies de Lightning y VF."""
    driver.get(f"{LIGHTNING_BASE}/one/one.app")
    time.sleep(3)

    if "login" in driver.current_url.lower():
        log.error(
            "El Edge no está logueado a Salesforce. Logueate y reintentá.\n"
            "AVISO: Se continúa sin completar seriales desde Salesforce."
        )
        raise SystemExit(0)  # Sale con 0 para no romper el bat

    lightning_cookies = driver.get_cookies()

    log.info("Estableciendo sesión en dominio Visualforce...")
    driver.get(f"{VF_URL}?id=TEST")
    time.sleep(2)
    vf_cookies = driver.get_cookies()

    all_cookies: dict[str, str] = {}
    for c in lightning_cookies + vf_cookies:
        all_cookies[c["name"]] = c["value"]

    if "sid" not in all_cookies:
        log.error(
            "No se capturó cookie 'sid' — sesión inválida.\n"
            "AVISO: Se continúa sin completar seriales desde Salesforce."
        )
        raise SystemExit(0)  # Sale con 0 para no romper el bat

    log.info(f"Sesión capturada ({len(all_cookies)} cookies)")
    return all_cookies


# =========================
# CASENUMBER → CASE.ID  via Lightning search page
# =========================
_CASEID_CACHE: dict[str, Optional[str]] = {}

# Regex múltiples para encontrar el Case.Id en los distintos formatos
# de HTML que devuelve Salesforce según cómo se resuelva la búsqueda:
#
# Formato A (Lightning dialog/preview, data-recordid):
#   <a data-recordid="500gG00000LpSWUQA3" ...>
#
# Formato B (Aloha/Classic search results, data-seclki):
#   <a href="/500gG00000LciXp?..." data-seclki="500gG00000LciXp" ...>
#
# Formato C (href con ruta Lightning):
#   <a href="/lightning/r/Case/500xxx/view" ...>
#
# Formato D (href pelado con slash + caseId):
#   <a href="/500gG00000LciXp?srPos=0&srKp=500" ...>
_RECORDID_RE = re.compile(
    r'data-recordid="(500[A-Za-z0-9]{11,15})"'
)
_SECLKI_RE = re.compile(
    r'data-seclki="(500[A-Za-z0-9]{11,15})"'
)
_HREF_CASEID_RE = re.compile(
    r'href="[^"]*/lightning/r/(?:Case/)?(500[A-Za-z0-9]{11,15})/view'
)
_HREF_BARE_RE = re.compile(
    r'href="/(500[A-Za-z0-9]{11,15})(?:[/?]|")'
)


def resolver_caseid(
    driver: webdriver.Edge, casenumber: str
) -> Optional[str]:
    """Navega a una URL de búsqueda/redirección y espera que Lightning
    redirija al Case.

    Flujo observado (testeado manualmente):
      - URL A: /_ui/search/ui/UnifiedSearchResults?...&str=444748878
      - URL B: /apex/CaseRedirectPage?cnum=444748878
      Cualquiera de las dos abre una página intermedia, y tras ~3s
      Salesforce redirige a /lightning/r/Case/<CaseId>/view

    Estrategia: navegamos y hacemos polling cada 0.5s hasta
    SEARCH_WAIT_SECS segundos buscando la URL final con el CaseId.
    """
    casenumber = str(casenumber).strip()
    if casenumber in _CASEID_CACHE:
        return _CASEID_CACHE[casenumber]

    urls_candidatas = [
        # URL A: buscador legacy que Lightning sabe redirigir cuando match único
        f"{LIGHTNING_BASE}/_ui/search/ui/UnifiedSearchResults"
        f"?searchType=2&sen=500&str={quote(casenumber)}",
        # URL B: Visualforce dedicada a redirigir por CaseNumber
        f"{LIGHTNING_BASE}/apex/CaseRedirectPage?cnum={quote(casenumber)}",
    ]

    for url in urls_candidatas:
        try:
            log.info(f"   [SEARCH] navegando: {url[:100]}")
            driver.get(url)

            # Polling de URL y HTML hasta encontrar el CaseId o timeout.
            for _ in range(SEARCH_WAIT_SECS * 2):
                time.sleep(0.5)
                cur = driver.current_url

                # 1) La redirección puso el CaseId en la URL
                m = re.search(r"/Case/(500[A-Za-z0-9]{11,15})/", cur)
                if m:
                    cid = m.group(1)
                    log.info(f"   [SEARCH] ✓ redirect URL → {cid}")
                    _CASEID_CACHE[casenumber] = cid
                    return cid

                # 2) URL Lightning genérica
                m = re.search(
                    r"/lightning/r/(500[A-Za-z0-9]{11,15})/view", cur
                )
                if m:
                    cid = m.group(1)
                    log.info(f"   [SEARCH] ✓ redirect URL → {cid}")
                    _CASEID_CACHE[casenumber] = cid
                    return cid

                # 3) Buscar CaseId en el HTML. Probamos todos los formatos.
                page = driver.page_source

                # 3a) data-seclki (Aloha/Classic search results)
                m = _SECLKI_RE.search(page)
                if m:
                    cid = m.group(1)
                    log.info(f"   [SEARCH] ✓ data-seclki → {cid}")
                    _CASEID_CACHE[casenumber] = cid
                    return cid

                # 3b) data-recordid (Lightning preview)
                m = _RECORDID_RE.search(page)
                if m:
                    cid = m.group(1)
                    log.info(f"   [SEARCH] ✓ data-recordid → {cid}")
                    _CASEID_CACHE[casenumber] = cid
                    return cid

                # 3c) href /lightning/r/Case/500xxx/view
                m = _HREF_CASEID_RE.search(page)
                if m:
                    cid = m.group(1)
                    log.info(f"   [SEARCH] ✓ href Lightning → {cid}")
                    _CASEID_CACHE[casenumber] = cid
                    return cid

                # 3d) href pelado /500xxx?...
                m = _HREF_BARE_RE.search(page)
                if m:
                    cid = m.group(1)
                    log.info(f"   [SEARCH] ✓ href pelado → {cid}")
                    _CASEID_CACHE[casenumber] = cid
                    return cid

            log.info("   [SEARCH] no redirigió en el tiempo esperado, probando siguiente URL")
        except Exception as e:
            log.warning(f"   [SEARCH] excepción en {url[:80]}: {e}")
            continue

    log.warning(f"   [SEARCH] ❌ no se pudo resolver {casenumber}")
    _CASEID_CACHE[casenumber] = None
    return None


# =========================
# VF InformacionCita → JSON → serial
# =========================
_SPAN_JSON_RE = re.compile(
    r'Informacion\s*Cita.*?<span[^>]*>(.*?)</span>',
    re.IGNORECASE | re.DOTALL,
)


def _extraer_json_del_html(html_text: str) -> Optional[dict]:
    try:
        soup = BeautifulSoup(html_text, "html.parser")
        for th in soup.find_all("th"):
            if th.get_text(strip=True).lower() == "informacion cita":
                td = th.find_next_sibling("td")
                if td:
                    span = td.find("span")
                    raw = (span.get_text() if span else td.get_text()).strip()
                    if raw:
                        try:
                            return json.loads(raw)
                        except json.JSONDecodeError:
                            return json.loads(html.unescape(raw))
    except Exception as e:
        log.debug(f"bs4 falló: {e}")

    m = _SPAN_JSON_RE.search(html_text)
    if not m:
        return None
    raw = html.unescape(m.group(1)).strip()
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        return None


def extraer_serial_ont(data: dict) -> Optional[str]:
    for item in data.get("productOrderItem", []) or []:
        equipo = item.get("equipment") or {}
        if (equipo.get("type") or "").upper() == "ONT":
            sn = equipo.get("serialNumber")
            if sn and str(sn).strip():
                return str(sn).strip()
    return None


def consultar_serial(
    session: requests.Session, case_id: str
) -> tuple[Optional[str], str]:
    for intento in range(1, MAX_REINTENTOS + 1):
        try:
            r = session.get(
                VF_URL,
                params={"id": case_id},
                timeout=REQUEST_TIMEOUT,
                allow_redirects=True,
            )
            if r.status_code != 200:
                if intento < MAX_REINTENTOS:
                    time.sleep(DELAY_REINTENTO)
                    continue
                return None, f"http_{r.status_code}"

            if (
                "login" in r.url.lower()
                or "Password" in r.text[:2000]
                or len(r.text) < 500
            ):
                return None, "sesion_expirada"

            data = _extraer_json_del_html(r.text)
            if data is None:
                return None, "parse_error"

            sn = extraer_serial_ont(data)
            if sn:
                return sn, "ok"
            return None, "sin_ont"
        except requests.RequestException as e:
            if intento < MAX_REINTENTOS:
                time.sleep(DELAY_REINTENTO)
                continue
            return None, f"exception:{type(e).__name__}"

    return None, "exception:retry_exhausted"


# =========================
# MAIN
# =========================
def main():
    if not ARCHIVO_ENTRADA.exists():
        log.error(f"No se encontró {ARCHIVO_ENTRADA}")
        sys.exit(1)

    log.info(f"Leyendo {ARCHIVO_ENTRADA}...")
    df = pd.read_excel(ARCHIVO_ENTRADA, dtype=str)

    for col in ("codcaso", "Serial Number"):
        if col not in df.columns:
            log.error(f"final.xlsx no tiene la columna '{col}'")
            sys.exit(1)

    mask_vacio = (
        df["Serial Number"].isna()
        | (df["Serial Number"].astype(str).str.strip() == "")
    )
    mask_con_codcaso = df["codcaso"].notna() & (
        df["codcaso"].astype(str).str.strip() != ""
    )
    mask_target = mask_vacio & mask_con_codcaso

    pendientes = df[mask_target]
    log.info(
        f"Filas totales: {len(df)} | "
        f"Sin Serial Number: {int(mask_vacio.sum())} | "
        f"A consultar: {len(pendientes)}"
    )

    if len(pendientes) == 0:
        log.info("Nada que completar. Saliendo.")
        return

    codcasos_unicos = (
        pendientes["codcaso"].astype(str).str.strip().unique().tolist()
    )
    log.info(f"Codcasos únicos: {len(codcasos_unicos)}")

    # === Attach a Edge existente + cookies ===
    driver = attach_edge()
    cookies = capturar_cookies(driver)

    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": USER_AGENT,
            "Accept": "text/html,application/json,*/*",
            "Accept-Language": "es-419,es-ES;q=0.9,es;q=0.8",
        }
    )
    for name, value in cookies.items():
        session.cookies.set(name, value)

    # === Smoke test: resolver el primer codcaso ===
    log.info("Verificando resolución CaseNumber → CaseId con el primero...")
    primer_cid = resolver_caseid(driver, codcasos_unicos[0])
    if not primer_cid:
        log.error(
            f"No pude resolver el primer caso ({codcasos_unicos[0]}).\n"
            "   Probá buscarlo manualmente en SF para verificar que existe.\n"
            "AVISO: Se continúa sin completar seriales desde Salesforce."
        )
        raise SystemExit(0)  # Sale con 0 para no romper el bat
    log.info(f"✅ Resolución OK: {codcasos_unicos[0]} → {primer_cid}")

    # === Iterar ===
    resultados: dict[str, dict] = {}
    for i, codcaso in enumerate(codcasos_unicos, start=1):
        log.info(f"[{i}/{len(codcasos_unicos)}] codcaso={codcaso}")

        case_id = resolver_caseid(driver, codcaso)
        if not case_id:
            resultados[codcaso] = {
                "case_id": None,
                "serial": None,
                "estado": "caseid_no_resuelto",
            }
            time.sleep(PAUSA_ENTRE_CASOS)
            continue

        sn, estado = consultar_serial(session, case_id)
        resultados[codcaso] = {
            "case_id": case_id,
            "serial": sn,
            "estado": estado,
        }

        if estado == "ok":
            log.info(f"   ✅ SN={sn}")
        elif estado == "sesion_expirada":
            log.error(
                "   ❌ Sesión expirada en el dominio Visualforce — cortando. "
                "Logueá de nuevo y reiniciá."
            )
            break
        else:
            log.warning(f"   ⚠️ {estado}")

        time.sleep(PAUSA_ENTRE_CASOS)

    # === Aplicar al DF ===
    cambios = 0
    for idx in df.index[mask_target]:
        codcaso = str(df.at[idx, "codcaso"]).strip()
        res = resultados.get(codcaso)
        if res and res.get("serial"):
            df.at[idx, "Serial Number"] = res["serial"]
            cambios += 1

    # === Guardar: backup + escritura atómica sobre final.xlsx ===
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")

    backup_path = DATOS_DIR / "final.xlsx.bak"
    tmp_path = DATOS_DIR / "final.xlsx.tmp"

    if cambios > 0:
        try:
            # 1) Backup del original (se pisa si ya había de una corrida previa).
            shutil.copy2(ARCHIVO_ENTRADA, backup_path)
            log.info(f"Backup: {backup_path.name}")

            # 2) Escribir la versión completada al .tmp.
            df.to_excel(tmp_path, index=False, sheet_name="Total")

            # 3) Rename atómico .tmp → final.xlsx.
            #    os.replace() en Windows/Linux sobrescribe el destino atómicamente.
            os.replace(tmp_path, ARCHIVO_ENTRADA)

            log.info(
                f"✅ {ARCHIVO_ENTRADA.name} actualizado in-place "
                f"({cambios} filas con SN nuevo). Original respaldado en "
                f"{backup_path.name}"
            )
        except Exception as e:
            # Si algo falló, asegurarse de no dejar el tmp dando vueltas.
            try:
                if tmp_path.exists():
                    tmp_path.unlink()
            except Exception:
                pass
            log.error(
                f"❌ No se pudo actualizar {ARCHIVO_ENTRADA.name}: {e}\n"
                f"   El original sigue intacto. Backup disponible en "
                f"{backup_path.name} por si hiciera falta."
            )
            sys.exit(1)
    else:
        log.info(
            f"No se completó ningún serial nuevo — "
            f"{ARCHIVO_ENTRADA.name} queda sin cambios."
        )

    # Log de no resueltos (para auditoría manual).
    no_resueltos = [
        {
            "codcaso": k,
            "case_id": v.get("case_id") or "",
            "estado": v.get("estado") or "",
        }
        for k, v in resultados.items()
        if not v.get("serial")
    ]
    if no_resueltos:
        log_path = DATOS_DIR / f"seriales_sin_resolver_{ts}.xlsx"
        pd.DataFrame(no_resueltos).to_excel(log_path, index=False)
        log.info(f"Sin resolver: {len(no_resueltos)} → {log_path.name}")

    total = len(resultados)
    ok = sum(1 for r in resultados.values() if r.get("serial"))
    log.info("=" * 60)
    log.info(f"Casos consultados:   {total}")
    log.info(f"Seriales obtenidos:  {ok}")
    log.info(f"Sin resolver:        {total - ok}")
    log.info(f"Filas actualizadas:  {cambios}")


if __name__ == "__main__":
    main()
