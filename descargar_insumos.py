# """
# Descarga automatizada de insumos para el pipeline:

#   1) Cumplimiento OT Domiciliarias y BH.xlsx   -> reporte SOP CUMOTD2020
#   2) Calidad_Tecnica.xlsx                       -> reporte SOP CALTECRPGR
#   3) ExpParque.csv                              -> POST query + polling spooler
#                                                    (fallback para DNI que no
#                                                     esten en PAF)

# Pendiente (manual por ahora):
#   - PAF_-_Salud_de_Red_FTTH_Parque_Activo_FTTH_Tabla.csv  (Power BI)
#     Fuente primaria del cruce (clientes activos).

# Uso:
#     python descargar_insumos.py
# """

# import re
# import sys
# import time
# import logging
# from datetime import datetime
# from pathlib import Path
# from urllib.parse import urljoin

# import requests
# from selenium import webdriver
# from selenium.webdriver.chrome.service import Service


# # ========= CONFIG =========
# CHROME_DRIVER = r"C:\Users\u178516\.cache\selenium\chromedriver\win64\143.0.7499.192\chromedriver.exe"
# DESCARGA_DIR = Path(r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\descargas_sop")
# DESCARGA_DIR.mkdir(parents=True, exist_ok=True)

# REPORTES_SOP = {
#     "Cumplimiento OT Domiciliarias y BH": {
#         "codigo": "CUMOTD2020",
#         "extensiones": [".xlsx", ".xls"],
#     },
#     "Calidad_Tecnica": {
#         "codigo": "CALTECRPGR",
#         "extensiones": [".xlsx", ".xls"],
#     },
# }

# # ExpParque (fallback)
# LEGAJO = "u178516"
# EMAIL = "fgramajo@teco.com.ar"
# EXPPARQUE_URL = "http://red/sitios/ExploradorParque/index.asp?seccion=filtros_avanzados&generar_detalle=1"
# SPOOLER_URL_BASE = "http://sop/spooler/"
# EXPPARQUE_SQL = (
#     "SELECT * FROM PARQUE.ParqueUnificado_Actual AS P "
#     "WHERE 1=1 "
#     "AND NOT P.Region IS NULL "
#     "AND P.Region <> 'URUGUAY' "
#     "AND P.TipoRed='FTTH' "
#     "AND P.Provincia='TUCUMAN'"
# )
# EXPPARQUE_TIMEOUT_SECS = 180
# EXPPARQUE_POLL_SECS = 10

# DESCARGA_TIMEOUT_SECS = 180


# # ========= LOGGING =========
# logging.basicConfig(
#     level=logging.INFO,
#     format="%(asctime)s [%(levelname)s] %(message)s",
# )
# log = logging.getLogger(__name__)
# logging.getLogger("selenium").setLevel(logging.WARNING)
# logging.getLogger("urllib3").setLevel(logging.WARNING)


# # ========= UTILIDADES =========
# def _build_driver() -> webdriver.Chrome:
#     options = webdriver.ChromeOptions()
#     options.add_argument("--window-position=-32000,-32000")
#     options.add_argument("--auth-server-whitelist=sop,red")
#     options.add_argument("--auth-negotiate-delegate-whitelist=sop,red")
#     options.add_argument("--ignore-certificate-errors")
#     options.add_experimental_option("excludeSwitches",
#                                     ["enable-automation", "enable-logging"])
#     options.add_experimental_option("useAutomationExtension", False)
#     options.add_experimental_option("prefs", {
#         "download.default_directory": str(DESCARGA_DIR),
#         "download.prompt_for_download": False,
#         "download.directory_upgrade": True,
#         "safebrowsing.enabled": False,
#     })

#     service = Service(executable_path=CHROME_DRIVER)
#     service.log_path = "NUL"
#     return webdriver.Chrome(service=service, options=options)


# def _esperar_descarga(dir_descarga: Path,
#                        extensiones: list[str],
#                        archivos_antes: set[str],
#                        timeout: int = DESCARGA_TIMEOUT_SECS) -> Path | None:
#     for i in range(timeout):
#         nuevos = [f for f in dir_descarga.glob("*")
#                   if f.suffix.lower() in extensiones
#                   and f.name not in archivos_antes]
#         en_curso = [f for f in dir_descarga.glob("*.crdownload")]

#         if nuevos:
#             time.sleep(3)
#             nuevos = [f for f in dir_descarga.glob("*")
#                       if f.suffix.lower() in extensiones
#                       and f.name not in archivos_antes]
#             if nuevos:
#                 return max(nuevos, key=lambda f: f.stat().st_mtime)
#         elif en_curso:
#             if i % 5 == 0:
#                 log.info(f"   descargando... {len(en_curso)} en progreso")
#         else:
#             if i % 10 == 0:
#                 log.info(f"   esperando... {i+1}s")

#         time.sleep(1)
#     return None


# def descargar_reporte_sop(driver,
#                            nombre: str,
#                            codigo: str,
#                            extensiones: list[str]) -> Path:
#     log.info(f"Descargando '{nombre}' ({codigo}) desde SOP...")
#     archivos_antes = {f.name for f in DESCARGA_DIR.iterdir() if f.is_file()}

#     driver.get("https://sop")
#     time.sleep(2)
#     driver.execute_script(
#         f"window.location.href = 'https://sop/api/reportes/{codigo}'"
#     )

#     archivo = _esperar_descarga(DESCARGA_DIR, extensiones, archivos_antes)
#     if not archivo:
#         raise RuntimeError(f"No se descargó '{nombre}' en {DESCARGA_TIMEOUT_SECS}s")

#     log.info(f"   OK: {archivo.name} ({archivo.stat().st_size:,} bytes)")
#     return archivo


# # ========= EXPPARQUE =========
# def _cookies_selenium_a_requests(driver) -> dict:
#     return {c["name"]: c["value"] for c in driver.get_cookies()}


# def _listar_csv_spooler(session: requests.Session,
#                          patron: re.Pattern) -> list[str]:
#     try:
#         r = session.get(SPOOLER_URL_BASE, timeout=30, verify=False)
#         if r.status_code != 200:
#             return []
#         encontrados = re.findall(r'href="([^"]+\.csv)"', r.text, re.IGNORECASE)
#         return [nombre for nombre in encontrados if patron.search(nombre)]
#     except Exception as e:
#         log.warning(f"   Error listando spooler: {e}")
#         return []


# def _descargar_csv_spooler(session: requests.Session,
#                             nombre_archivo: str) -> Path:
#     url = urljoin(SPOOLER_URL_BASE, nombre_archivo)
#     log.info(f"   Bajando: {url}")

#     r = session.get(url, timeout=120, stream=True, verify=False)
#     if r.status_code != 200:
#         raise RuntimeError(f"GET spooler: HTTP {r.status_code}")

#     destino = DESCARGA_DIR / "ExpParque.csv"
#     if destino.exists():
#         ts = datetime.now().strftime("%Y%m%d_%H%M%S")
#         backup = DESCARGA_DIR / f"ExpParque_{ts}.csv"
#         destino.rename(backup)
#         log.info(f"   Respaldo anterior: {backup.name}")

#     with destino.open("wb") as f:
#         for chunk in r.iter_content(chunk_size=65536):
#             if chunk:
#                 f.write(chunk)

#     log.info(f"   OK: {destino.name} ({destino.stat().st_size:,} bytes)")
#     return destino


# def descargar_expparque(driver) -> Path:
#     log.info("Disparando generación de ExpParque...")

#     # Establecer sesión ASP navegando al sitio
#     driver.get("http://red/sitios/ExploradorParque/index.asp?seccion=filtros_avanzados")
#     time.sleep(2)

#     cookies = _cookies_selenium_a_requests(driver)
#     user_agent = driver.execute_script("return navigator.userAgent")

#     session = requests.Session()
#     session.cookies.update(cookies)
#     session.headers.update({
#         "User-Agent": user_agent,
#         "Content-Type": "application/x-www-form-urlencoded",
#         "Origin": "http://red",
#         "Referer": "http://red/sitios/ExploradorParque/index.asp?seccion=filtros_avanzados",
#     })

#     payload = {"email": EMAIL, "sql": EXPPARQUE_SQL}
#     t0 = datetime.now()

#     try:
#         r = session.post(EXPPARQUE_URL, data=payload,
#                          timeout=60, verify=False)
#         if r.status_code not in (200, 302):
#             raise RuntimeError(f"POST ExpParque: HTTP {r.status_code}")
#     except requests.exceptions.RequestException as e:
#         raise RuntimeError(f"Error disparando ExpParque: {e}")

#     log.info("   Query encolada, esperando archivo en spooler...")

#     patron_archivo = re.compile(
#         rf"ExpParque_{re.escape(LEGAJO)}_(\d{{14}})\.csv",
#         re.IGNORECASE,
#     )

#     elapsed = 0
#     while elapsed < EXPPARQUE_TIMEOUT_SECS:
#         matches = _listar_csv_spooler(session, patron_archivo)
#         if matches:
#             def ts_del_nombre(nombre):
#                 m = patron_archivo.search(nombre)
#                 return m.group(1) if m else "0"

#             nombre_mas_reciente = max(matches, key=ts_del_nombre)
#             ts_archivo = ts_del_nombre(nombre_mas_reciente)
#             ts_inicio = t0.strftime("%Y%m%d%H%M%S")

#             if ts_archivo >= ts_inicio:
#                 log.info(f"   Archivo listo: {nombre_mas_reciente}")
#                 return _descargar_csv_spooler(session, nombre_mas_reciente)

#         time.sleep(EXPPARQUE_POLL_SECS)
#         elapsed += EXPPARQUE_POLL_SECS
#         log.info(f"   esperando... {elapsed}s")

#     raise RuntimeError(f"ExpParque: no apareció archivo en "
#                         f"{EXPPARQUE_TIMEOUT_SECS}s")


# # ========= MAIN =========
# def main():
#     try:
#         import urllib3
#         urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
#     except Exception:
#         pass

#     log.info(f"Carpeta de descargas: {DESCARGA_DIR}")
#     driver = _build_driver()

#     resultados = {}
#     errores = {}

#     try:
#         # 1) Reportes SOP directos
#         for nombre, cfg in REPORTES_SOP.items():
#             try:
#                 p = descargar_reporte_sop(
#                     driver, nombre=nombre,
#                     codigo=cfg["codigo"], extensiones=cfg["extensiones"],
#                 )
#                 resultados[nombre] = p
#             except Exception as e:
#                 log.error(f"   FALLÓ {nombre}: {e}")
#                 errores[nombre] = str(e)

#         # 2) ExpParque (fallback)
#         try:
#             p = descargar_expparque(driver)
#             resultados["ExpParque"] = p
#         except Exception as e:
#             log.error(f"   FALLÓ ExpParque: {e}")
#             errores["ExpParque"] = str(e)
#     finally:
#         try:
#             driver.quit()
#         except Exception:
#             pass

#     log.info("=" * 55)
#     log.info("Resumen de descargas:")
#     for nombre, path in resultados.items():
#         log.info(f"  OK   {nombre}: {path.name}")
#     for nombre, err in errores.items():
#         log.info(f"  FAIL {nombre}: {err}")

#     # Verificar PAF (manual por ahora - Power BI)
#     log.info("-" * 55)
#     paf_patrones = ["PAF*Parque*Activo*.csv", "PAF*Parque*Activo*.xlsx"]
#     matches = []
#     for pat in paf_patrones:
#         matches.extend(DESCARGA_DIR.glob(pat))
#     if matches:
#         paf = max(matches, key=lambda f: f.stat().st_mtime)
#         mtime = datetime.fromtimestamp(paf.stat().st_mtime)
#         antig = datetime.now() - mtime
#         log.info(f"PAF encontrado: {paf.name} (modif. hace {antig})")
#     else:
#         presentes = list(DESCARGA_DIR.glob("*PAF*"))
#         log.warning("PAF NO encontrado")
#         log.warning(f"  -> Bajalo manualmente desde Power BI a: {DESCARGA_DIR}")
#         log.warning(f"  -> Patrones esperados: {paf_patrones}")
#         if presentes:
#             log.warning(f"  -> Archivos con 'PAF' en la carpeta: "
#                          f"{[p.name for p in presentes]}")

#     # Categorizar errores: qué rompe el pipeline y qué es solo warning.
#     # Cumplimiento y Calidad_Tecnica son CRÍTICOS (pipeline no corre sin ellos).
#     # ExpParque es OPCIONAL — con Salesforce completando seriales, no es
#     # imprescindible. Si falla, seguimos y emitimos solo un warning.
#     CRITICOS = {"Cumplimiento OT Domiciliarias y BH", "Calidad_Tecnica"}
#     errores_criticos = {k: v for k, v in errores.items() if k in CRITICOS}
#     errores_opcionales = {k: v for k, v in errores.items() if k not in CRITICOS}

#     if errores_opcionales:
#         log.warning(
#             f"Descargas opcionales fallidas (no rompe pipeline): "
#             f"{list(errores_opcionales.keys())}"
#         )

#     if errores_criticos:
#         log.error(
#             f"Hubo {len(errores_criticos)} descargas CRÍTICAS fallidas: "
#             f"{list(errores_criticos.keys())}"
#         )
#         sys.exit(1)

#     log.info("Descargas completadas.")


# if __name__ == "__main__":
#     main()

"""
Descarga automatizada de insumos para el pipeline:

  1) Cumplimiento OT Domiciliarias y BH.xlsx   -> reporte SOP CUMOTD2020
  2) Calidad_Tecnica.xlsx                       -> reporte SOP CALTECRPGR
  3) ExpParque.csv                              -> POST query + polling spooler
                                                   (fallback para DNI que no
                                                    esten en PAF)

Pendiente (manual por ahora):
  - PAF_-_Salud_de_Red_FTTH_Parque_Activo_FTTH_Tabla.csv  (Power BI)
    Fuente primaria del cruce (clientes activos).

Uso:
    python descargar_insumos.py
"""

import re
import sys
import time
import logging
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin

import requests
from selenium import webdriver
from selenium.webdriver.chrome.service import Service


# ========= CONFIG =========
DESCARGA_DIR = Path(r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\descargas_sop")
DESCARGA_DIR.mkdir(parents=True, exist_ok=True)

REPORTES_SOP = {
    "Cumplimiento OT Domiciliarias y BH": {
        "codigo": "CUMOTD2020",
        "extensiones": [".xlsx", ".xls"],
    },
    "Calidad_Tecnica": {
        "codigo": "CALTECRPGR",
        "extensiones": [".xlsx", ".xls"],
    },
}

# ExpParque (fallback)
LEGAJO = "u178516"
EMAIL = "fgramajo@teco.com.ar"
EXPPARQUE_URL = "http://red/sitios/ExploradorParque/index.asp?seccion=filtros_avanzados&generar_detalle=1"
SPOOLER_URL_BASE = "http://sop/spooler/"
EXPPARQUE_SQL = (
    "SELECT * FROM PARQUE.ParqueUnificado_Actual AS P "
    "WHERE 1=1 "
    "AND NOT P.Region IS NULL "
    "AND P.Region <> 'URUGUAY' "
    "AND P.TipoRed='FTTH' "
    "AND P.Provincia='TUCUMAN'"
)
EXPPARQUE_TIMEOUT_SECS = 180
EXPPARQUE_POLL_SECS = 10

DESCARGA_TIMEOUT_SECS = 180


# ========= LOGGING =========
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
log = logging.getLogger(__name__)
logging.getLogger("selenium").setLevel(logging.WARNING)
logging.getLogger("urllib3").setLevel(logging.WARNING)


# ========= UTILIDADES =========
def _build_driver() -> webdriver.Chrome:
    options = webdriver.ChromeOptions()
    options.add_argument("--window-position=-32000,-32000")
    options.add_argument("--auth-server-whitelist=sop,red")
    options.add_argument("--auth-negotiate-delegate-whitelist=sop,red")
    options.add_argument("--ignore-certificate-errors")
    options.add_experimental_option("excludeSwitches",
                                    ["enable-automation", "enable-logging"])
    options.add_experimental_option("prefs", {
        "download.default_directory": str(DESCARGA_DIR),
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": False,
    })

    # Selenium Manager (Selenium 4.6+) descarga automáticamente el driver
    # correcto para la versión de Chrome instalada — sin path hardcodeado.
    service = Service(log_output="NUL")
    return webdriver.Chrome(service=service, options=options)


def _esperar_descarga(dir_descarga: Path,
                       extensiones: list[str],
                       archivos_antes: set[str],
                       timeout: int = DESCARGA_TIMEOUT_SECS) -> Path | None:
    for i in range(timeout):
        nuevos = [f for f in dir_descarga.glob("*")
                  if f.suffix.lower() in extensiones
                  and f.name not in archivos_antes]
        en_curso = [f for f in dir_descarga.glob("*.crdownload")]

        if nuevos:
            time.sleep(3)
            nuevos = [f for f in dir_descarga.glob("*")
                      if f.suffix.lower() in extensiones
                      and f.name not in archivos_antes]
            if nuevos:
                return max(nuevos, key=lambda f: f.stat().st_mtime)
        elif en_curso:
            if i % 5 == 0:
                log.info(f"   descargando... {len(en_curso)} en progreso")
        else:
            if i % 10 == 0:
                log.info(f"   esperando... {i+1}s")

        time.sleep(1)
    return None


def descargar_reporte_sop(driver,
                           nombre: str,
                           codigo: str,
                           extensiones: list[str]) -> Path:
    log.info(f"Descargando '{nombre}' ({codigo}) desde SOP...")
    archivos_antes = {f.name for f in DESCARGA_DIR.iterdir() if f.is_file()}

    driver.get("https://sop")
    time.sleep(2)
    driver.execute_script(
        f"window.location.href = 'https://sop/api/reportes/{codigo}'"
    )

    archivo = _esperar_descarga(DESCARGA_DIR, extensiones, archivos_antes)
    if not archivo:
        raise RuntimeError(f"No se descargó '{nombre}' en {DESCARGA_TIMEOUT_SECS}s")

    log.info(f"   OK: {archivo.name} ({archivo.stat().st_size:,} bytes)")
    return archivo


# ========= EXPPARQUE =========
def _cookies_selenium_a_requests(driver) -> dict:
    return {c["name"]: c["value"] for c in driver.get_cookies()}


def _listar_csv_spooler(session: requests.Session,
                         patron: re.Pattern) -> list[str]:
    try:
        r = session.get(SPOOLER_URL_BASE, timeout=30, verify=False)
        if r.status_code != 200:
            return []
        encontrados = re.findall(r'href="([^"]+\.csv)"', r.text, re.IGNORECASE)
        return [nombre for nombre in encontrados if patron.search(nombre)]
    except Exception as e:
        log.warning(f"   Error listando spooler: {e}")
        return []


def _descargar_csv_spooler(session: requests.Session,
                            nombre_archivo: str) -> Path:
    url = urljoin(SPOOLER_URL_BASE, nombre_archivo)
    log.info(f"   Bajando: {url}")

    r = session.get(url, timeout=120, stream=True, verify=False)
    if r.status_code != 200:
        raise RuntimeError(f"GET spooler: HTTP {r.status_code}")

    destino = DESCARGA_DIR / "ExpParque.csv"
    if destino.exists():
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup = DESCARGA_DIR / f"ExpParque_{ts}.csv"
        destino.rename(backup)
        log.info(f"   Respaldo anterior: {backup.name}")

    with destino.open("wb") as f:
        for chunk in r.iter_content(chunk_size=65536):
            if chunk:
                f.write(chunk)

    log.info(f"   OK: {destino.name} ({destino.stat().st_size:,} bytes)")
    return destino


def descargar_expparque(driver) -> Path:
    log.info("Disparando generación de ExpParque...")

    # Establecer sesión ASP navegando al sitio
    driver.get("http://red/sitios/ExploradorParque/index.asp?seccion=filtros_avanzados")
    time.sleep(2)

    cookies = _cookies_selenium_a_requests(driver)
    user_agent = driver.execute_script("return navigator.userAgent")

    session = requests.Session()
    session.cookies.update(cookies)
    session.headers.update({
        "User-Agent": user_agent,
        "Content-Type": "application/x-www-form-urlencoded",
        "Origin": "http://red",
        "Referer": "http://red/sitios/ExploradorParque/index.asp?seccion=filtros_avanzados",
    })

    payload = {"email": EMAIL, "sql": EXPPARQUE_SQL}
    t0 = datetime.now()

    try:
        r = session.post(EXPPARQUE_URL, data=payload,
                         timeout=60, verify=False)
        if r.status_code not in (200, 302):
            raise RuntimeError(f"POST ExpParque: HTTP {r.status_code}")
    except requests.exceptions.RequestException as e:
        raise RuntimeError(f"Error disparando ExpParque: {e}")

    log.info("   Query encolada, esperando archivo en spooler...")

    patron_archivo = re.compile(
        rf"ExpParque_{re.escape(LEGAJO)}_(\d{{14}})\.csv",
        re.IGNORECASE,
    )

    elapsed = 0
    while elapsed < EXPPARQUE_TIMEOUT_SECS:
        matches = _listar_csv_spooler(session, patron_archivo)
        if matches:
            def ts_del_nombre(nombre):
                m = patron_archivo.search(nombre)
                return m.group(1) if m else "0"

            nombre_mas_reciente = max(matches, key=ts_del_nombre)
            ts_archivo = ts_del_nombre(nombre_mas_reciente)
            ts_inicio = t0.strftime("%Y%m%d%H%M%S")

            if ts_archivo >= ts_inicio:
                log.info(f"   Archivo listo: {nombre_mas_reciente}")
                return _descargar_csv_spooler(session, nombre_mas_reciente)

        time.sleep(EXPPARQUE_POLL_SECS)
        elapsed += EXPPARQUE_POLL_SECS
        log.info(f"   esperando... {elapsed}s")

    raise RuntimeError(f"ExpParque: no apareció archivo en "
                        f"{EXPPARQUE_TIMEOUT_SECS}s")


# ========= MAIN =========
def limpiar_descargas_anteriores() -> None:
    """Borra los archivos anteriores de la carpeta de descargas para evitar
    que Windows les agregue (1), (2), etc. al nombre al volver a descargar.

    IMPORTANTE: Solo borra los archivos que se descargan AUTOMÁTICAMENTE en
    cada corrida (SOP). NO toca PAF ni report.csv porque son manuales —
    si los borrara y la corrida fallara, se perderían y el pipeline quedaría
    bloqueado hasta volver a bajarlos a mano.
    """
    # SOLO archivos automáticos — los manuales se preservan
    PATRONES_A_LIMPIAR = [
        # SOP automáticos
        "Cumplimiento OT Domiciliarias y BH*.xlsx",
        "Cumplimiento OT Domiciliarias y BH*.xls",
        "Calidad_Tecnica*.xlsx",
        "Calidad_Tecnica*.xls",
        # ExpParque (cuando se automatice)
        "ExpParque*.csv",
        "ExpParque*.xlsx",
    ]

    # Archivos MANUALES que NO se tocan (hasta que se automaticen):
    #   - PAF*  (Looker Studio - descargar_paf.py pendiente)
    #   - report*.csv  (Salesforce - manual)

    borrados = []
    for patron in PATRONES_A_LIMPIAR:
        for f in DESCARGA_DIR.glob(patron):
            try:
                f.unlink()
                borrados.append(f.name)
            except Exception as e:
                log.warning(f"No se pudo borrar {f.name}: {e}")

    if borrados:
        log.info(f"Archivos anteriores borrados ({len(borrados)}):")
        for b in borrados:
            log.info(f"  - {b}")
    else:
        log.info("Sin archivos anteriores para limpiar")

    # Verificar que los manuales estén presentes (informativo, no bloqueante)
    paf_presente = any(DESCARGA_DIR.glob("PAF*Parque*Activo*"))
    report_presente = any(DESCARGA_DIR.glob("report*.csv"))
    if paf_presente:
        log.info("  PAF presente (preservado)")
    else:
        log.warning("  PAF NO presente — descargar manualmente desde Looker Studio")
    if report_presente:
        log.info("  report.csv presente (preservado)")
    else:
        log.warning("  report.csv NO presente — descargar manualmente desde Salesforce")


def main():
    try:
        import urllib3
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    except Exception:
        pass

    log.info(f"Carpeta de descargas: {DESCARGA_DIR}")
    log.info("Limpiando archivos anteriores...")
    limpiar_descargas_anteriores()
    driver = _build_driver()

    resultados = {}
    errores = {}

    try:
        # 1) Reportes SOP directos
        for nombre, cfg in REPORTES_SOP.items():
            try:
                p = descargar_reporte_sop(
                    driver, nombre=nombre,
                    codigo=cfg["codigo"], extensiones=cfg["extensiones"],
                )
                resultados[nombre] = p
            except Exception as e:
                log.error(f"   FALLÓ {nombre}: {e}")
                errores[nombre] = str(e)

        # 2) ExpParque (fallback)
        try:
            p = descargar_expparque(driver)
            resultados["ExpParque"] = p
        except Exception as e:
            log.error(f"   FALLÓ ExpParque: {e}")
            errores["ExpParque"] = str(e)
    finally:
        try:
            driver.quit()
        except Exception:
            pass

    log.info("=" * 55)
    log.info("Resumen de descargas:")
    for nombre, path in resultados.items():
        log.info(f"  OK   {nombre}: {path.name}")
    for nombre, err in errores.items():
        log.info(f"  FAIL {nombre}: {err}")

    # Verificar PAF (manual por ahora - Power BI)
    log.info("-" * 55)
    paf_patrones = ["PAF*Parque*Activo*.csv", "PAF*Parque*Activo*.xlsx"]
    matches = []
    for pat in paf_patrones:
        matches.extend(DESCARGA_DIR.glob(pat))
    if matches:
        paf = max(matches, key=lambda f: f.stat().st_mtime)
        mtime = datetime.fromtimestamp(paf.stat().st_mtime)
        antig = datetime.now() - mtime
        log.info(f"PAF encontrado: {paf.name} (modif. hace {antig})")
    else:
        presentes = list(DESCARGA_DIR.glob("*PAF*"))
        log.warning("PAF NO encontrado")
        log.warning(f"  -> Bajalo manualmente desde Power BI a: {DESCARGA_DIR}")
        log.warning(f"  -> Patrones esperados: {paf_patrones}")
        if presentes:
            log.warning(f"  -> Archivos con 'PAF' en la carpeta: "
                         f"{[p.name for p in presentes]}")

    # Categorizar errores: qué rompe el pipeline y qué es solo warning.
    # Cumplimiento y Calidad_Tecnica son CRÍTICOS (pipeline no corre sin ellos).
    # ExpParque es OPCIONAL — con Salesforce completando seriales, no es
    # imprescindible. Si falla, seguimos y emitimos solo un warning.
    CRITICOS = {"Cumplimiento OT Domiciliarias y BH", "Calidad_Tecnica"}
    errores_criticos = {k: v for k, v in errores.items() if k in CRITICOS}
    errores_opcionales = {k: v for k, v in errores.items() if k not in CRITICOS}

    if errores_opcionales:
        log.warning(
            f"Descargas opcionales fallidas (no rompe pipeline): "
            f"{list(errores_opcionales.keys())}"
        )

    if errores_criticos:
        log.error(
            f"Hubo {len(errores_criticos)} descargas CRÍTICAS fallidas: "
            f"{list(errores_criticos.keys())}"
        )
        sys.exit(1)

    log.info("Descargas completadas.")


if __name__ == "__main__":
    main()