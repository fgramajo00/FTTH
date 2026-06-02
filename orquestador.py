"""
orquestador.py — Motor del pipeline de Supervisión Calidad FTTH
Telecom Argentina — Región Tucumán

Etapas:
  1. INSUMOS       — descarga y procesamiento de datos fuente
  2. SALESFORCE    — login + completar seriales (login manual detectado por Selenium)
  3. BASE DE DATOS — carga OTs nuevas en pipeline.db
  4. TAU           — análisis de estado ONT (login manual detectado por Selenium)
  5. ALERTAS       — detección de patrones y anomalías via SQL
  6. NOTIFICACIÓN  — mails + WhatsApp por técnico

Uso:
    venv\\Scripts\\python orquestador.py
    venv\\Scripts\\python orquestador.py --desde 3   # arranca desde etapa 3
    venv\\Scripts\\python orquestador.py --solo 4    # corre solo etapa 4
    venv\\Scripts\\python orquestador.py --dry-run   # simula sin ejecutar
"""

import argparse
import importlib.util
import json
import logging
import os
import sqlite3
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

# ========= PATHS =========
SCRIPT_DIR  = Path(__file__).resolve().parent
CONFIG_FILE = Path(r"C:\Dx_db\config.json")
TRASH_DIR   = SCRIPT_DIR / "trash"
TRASH_DIR.mkdir(exist_ok=True)

# ========= LOGGING =========
log_file = TRASH_DIR / f"orquestador_{datetime.now():%Y%m%d_%H%M%S}.log"

# Forzar UTF-8 y flush inmediato para que el dashboard SSE lo vea en tiempo real
_file_handler = logging.FileHandler(log_file, encoding="utf-8")
_file_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))

_stream_handler = logging.StreamHandler(sys.stdout)
_stream_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))

logging.basicConfig(level=logging.INFO, handlers=[_file_handler, _stream_handler])
log = logging.getLogger(__name__)

# Forzar flush después de cada línea
class FlushHandler(logging.FileHandler):
    def emit(self, record):
        super().emit(record)
        self.flush()

_file_handler.__class__ = FlushHandler
log = logging.getLogger(__name__)


# ========= CONFIG =========
def cargar_config() -> dict:
    if not CONFIG_FILE.exists():
        log.error(f"No existe: {CONFIG_FILE}")
        log.error("Creá el archivo config.json en C:\\Dx_db\\")
        sys.exit(1)
    with CONFIG_FILE.open(encoding="utf-8") as f:
        return json.load(f)


# ========= DB =========
def conectar_db(config: dict) -> sqlite3.Connection:
    db_path = Path(config["paths"]["db"])
    if not db_path.exists():
        log.error(f"No existe la DB: {db_path}")
        sys.exit(1)
    conn = sqlite3.connect(str(db_path), timeout=60)
    conn.execute("PRAGMA journal_mode=WAL")
    return conn


def registrar_etapa(conn, corrida_id: str, etapa: int, nombre: str,
                    estado: str, mensaje: str = "",
                    inicio=None, fin=None, duracion=None):
    """Escribe el estado de la etapa en pipeline_estado para el dashboard."""
    conn.execute("""
        INSERT INTO pipeline_estado
        (corrida_id, etapa, etapa_nombre, estado, mensaje, inicio, fin, duracion_seg)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    """, (corrida_id, etapa, nombre, estado, mensaje,
          inicio.isoformat() if inicio else None,
          fin.isoformat() if fin else None,
          duracion))
    conn.commit()


# ========= RUNNER DE SCRIPTS =========
def correr_script(nombre: str, args_extra: list = None,
                  dry_run: bool = False) -> bool:
    """Corre un script Python del mismo directorio con el venv activo."""
    script = SCRIPT_DIR / nombre
    if not script.exists():
        log.error(f"Script no encontrado: {script}")
        return False

    cmd = [sys.executable, str(script)] + (args_extra or [])
    log.info(f"  Corriendo: {nombre} {' '.join(args_extra or [])}")

    if dry_run:
        log.info(f"  [DRY-RUN] {' '.join(cmd)}")
        return True

    try:
        result = subprocess.run(
            cmd, capture_output=False, text=True,
            cwd=str(SCRIPT_DIR)
        )
        if result.returncode != 0:
            log.error(f"  {nombre} terminó con código {result.returncode}")
            return False
        return True
    except Exception as e:
        log.error(f"  Error corriendo {nombre}: {e}")
        return False


# ========= EDGE DEBUG =========
def abrir_edge_debug(url: str) -> subprocess.Popen:
    """Mata Edge y lo abre en modo debug apuntando a la URL indicada."""
    # Matar instancias previas
    subprocess.run(
        ["taskkill", "/F", "/IM", "msedge.exe"],
        capture_output=True
    )
    time.sleep(2)

    # Buscar Edge
    rutas_edge = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    edge = next((p for p in rutas_edge if Path(p).exists()), None)
    if not edge:
        log.error("No se encontró msedge.exe")
        return None

    proc = subprocess.Popen([
        edge,
        "--remote-debugging-port=9222",
        "--user-data-dir=C:\\temp\\edge_selenium_profile",
        "--no-first-run",
        "--no-default-browser-check",
        url
    ])
    time.sleep(3)
    log.info(f"  Edge abierto → {url}")
    return proc


def cerrar_edge():
    subprocess.run(["taskkill", "/F", "/IM", "msedge.exe"], capture_output=True)
    log.info("  Edge cerrado")


# ========= DETECCIÓN DE LOGIN =========
def esperar_login_salesforce(timeout_min: int = 10) -> bool:
    """Espera hasta que Selenium detecte sesión activa en Salesforce."""
    from selenium import webdriver
    from selenium.webdriver.edge.options import Options
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    log.info("  Esperando login Salesforce (detección automática)...")
    opts = Options()
    opts.add_experimental_option("debuggerAddress", "localhost:9222")

    try:
        driver = webdriver.Edge(options=opts)
        wait = WebDriverWait(driver, timeout_min * 60)
        # Esperar que aparezca el header global de Salesforce Lightning
        wait.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, ".slds-global-header, .oneHeader, #brandBand_1")
        ))
        log.info("  ✅ Login Salesforce detectado")
        driver.quit()
        return True
    except Exception as e:
        log.error(f"  ❌ Timeout esperando login Salesforce: {e}")
        try:
            driver.quit()
        except Exception:
            pass
        return False


def esperar_token_tau(timeout_min: int = 10) -> bool:
    """Espera hasta que el token JWT de TAU sea capturado."""
    token_file = SCRIPT_DIR / "tau_token.txt"
    token_inicial = token_file.read_text().strip() if token_file.exists() else ""

    log.info("  Esperando login TAU (captura automática de token)...")
    inicio = time.time()
    while time.time() - inicio < timeout_min * 60:
        if token_file.exists():
            token_actual = token_file.read_text().strip()
            if token_actual and token_actual != token_inicial and len(token_actual) > 50:
                log.info("  ✅ Token TAU capturado")
                return True
        time.sleep(5)

    log.error("  ❌ Timeout esperando token TAU")
    return False


# ========= ALERTAS SQL =========
def generar_alertas(conn: sqlite3.Connection) -> list[dict]:
    """Genera alertas de calidad técnica via queries SQL."""
    alertas = []

    # 1. Técnicos con ratio de reiterados en alza
    try:
        rows = conn.execute("""
            WITH base AS (
                SELECT
                    oi.tecnico,
                    oi.supervisor,
                    COUNT(*) as n_ots,
                    SUM(CASE WHEN lr.reiterado_30d = 1 THEN 1 ELSE 0 END) as reit
                FROM ot_intervenciones oi
                LEFT JOIN labels_reiterado lr ON oi.id_ot = lr.id_ot
                WHERE date(oi.fecha_cierre) >= date('now', '-30 days')
                GROUP BY oi.tecnico, oi.supervisor
                HAVING n_ots >= 10
            ),
            hist AS (
                SELECT
                    oi.tecnico,
                    COUNT(*) as n_ots_60,
                    SUM(CASE WHEN lr.reiterado_30d = 1 THEN 1 ELSE 0 END) as reit_60
                FROM ot_intervenciones oi
                LEFT JOIN labels_reiterado lr ON oi.id_ot = lr.id_ot
                WHERE date(oi.fecha_cierre) BETWEEN
                    date('now', '-60 days') AND date('now', '-30 days')
                GROUP BY oi.tecnico
            )
            SELECT
                b.tecnico, b.supervisor,
                ROUND(100.0 * b.reit / b.n_ots, 1) as ratio_30d,
                ROUND(100.0 * h.reit_60 / h.n_ots_60, 1) as ratio_60d
            FROM base b
            LEFT JOIN hist h ON b.tecnico = h.tecnico
            WHERE b.reit > 0
              AND h.reit_60 IS NOT NULL
              AND (100.0 * b.reit / b.n_ots) > (100.0 * h.reit_60 / h.n_ots_60) * 1.5
            ORDER BY ratio_30d DESC
            LIMIT 5
        """).fetchall()
        for r in rows:
            alertas.append({
                "tipo": "alerta",
                "categoria": "tecnico",
                "texto": (f"{r[0].split(',')[0]} (sup. {r[1]}): "
                          f"ratio reiterados {r[2]}% vs {r[3]}% hace 30d "
                          f"(+{round((r[2]/r[3]-1)*100) if r[3] else 0}%)")
            })
    except Exception as e:
        log.warning(f"  Alerta técnicos: {e}")

    # 2. OLTs con concentración de INTERRUPTED
    try:
        rows = conn.execute("""
            SELECT
                tl.olt,
                COUNT(*) as total,
                SUM(CASE WHEN tl.estado_servicio = 'INTERRUPTED' THEN 1 ELSE 0 END) as int_count
            FROM tau_lecturas tl
            WHERE date(tl.fecha_consulta) >= date('now', '-7 days')
              AND tl.olt IS NOT NULL AND tl.olt != ''
            GROUP BY tl.olt
            HAVING int_count >= 3
            ORDER BY int_count DESC
            LIMIT 3
        """).fetchall()
        for r in rows:
            pct = round(r[2] / r[1] * 100)
            alertas.append({
                "tipo": "alerta",
                "categoria": "infraestructura",
                "texto": (f"OLT {r[0]}: {r[2]} de {r[1]} ONTs INTERRUPTED "
                          f"({pct}%) — posible problema de infraestructura")
            })
    except Exception as e:
        log.warning(f"  Alerta OLTs: {e}")

    # 3. Clientes hiper-recurrentes
    try:
        rows = conn.execute("""
            SELECT numero_identificacion, COUNT(*) as n_ots
            FROM ot_intervenciones
            WHERE date(fecha_cierre) >= date('now', '-60 days')
              AND numero_identificacion IS NOT NULL
              AND numero_identificacion != ''
            GROUP BY numero_identificacion
            HAVING n_ots >= 4
            ORDER BY n_ots DESC
            LIMIT 3
        """).fetchall()
        for r in rows:
            alertas.append({
                "tipo": "info",
                "categoria": "cliente",
                "texto": (f"Cliente DNI {r[0]}: {r[1]} OTs en 60 días — "
                          f"problema estructural, no del técnico")
            })
    except Exception as e:
        log.warning(f"  Alerta clientes: {e}")

    # 4. Comparación semana actual vs anterior
    try:
        row = conn.execute("""
            SELECT
                SUM(CASE WHEN date(tl.fecha_consulta) >= date('now', '-7 days')
                    AND tl.estado_servicio = 'INTERRUPTED' THEN 1 ELSE 0 END) as int_sem,
                SUM(CASE WHEN date(tl.fecha_consulta) BETWEEN
                    date('now', '-14 days') AND date('now', '-7 days')
                    AND tl.estado_servicio = 'INTERRUPTED' THEN 1 ELSE 0 END) as int_ant
            FROM tau_lecturas tl
        """).fetchone()
        if row and row[1] and row[1] > 0:
            diff = row[0] - row[1]
            pct = round(diff / row[1] * 100)
            tipo = "alerta" if diff > 0 else "mejora"
            signo = "+" if diff > 0 else ""
            alertas.append({
                "tipo": tipo,
                "categoria": "tendencia",
                "texto": (f"INTERRUPTED esta semana: {row[0]} vs {row[1]} "
                          f"semana anterior ({signo}{pct}%)")
            })
    except Exception as e:
        log.warning(f"  Alerta tendencia: {e}")

    # 5. DESCONOCIDO concentrados en zona
    try:
        rows = conn.execute("""
            SELECT
                tl.olt,
                COUNT(*) as desc_count
            FROM tau_lecturas tl
            WHERE tl.estado_servicio = 'DESCONOCIDO'
              AND date(tl.fecha_consulta) >= date('now', '-7 days')
              AND tl.olt IS NOT NULL
            GROUP BY tl.olt
            HAVING desc_count >= 5
            ORDER BY desc_count DESC
            LIMIT 3
        """).fetchall()
        for r in rows:
            alertas.append({
                "tipo": "info",
                "categoria": "infraestructura",
                "texto": (f"OLT {r[0]}: {r[1]} ONTs DESCONOCIDO — "
                          f"revisar registro en TAU")
            })
    except Exception as e:
        log.warning(f"  Alerta DESCONOCIDO: {e}")

    log.info(f"  {len(alertas)} alertas generadas")
    for a in alertas:
        emoji = "⚠" if a["tipo"] == "alerta" else "✅" if a["tipo"] == "mejora" else "ℹ"
        log.info(f"    {emoji} [{a['categoria']}] {a['texto']}")

    return alertas


def guardar_alertas(conn: sqlite3.Connection, alertas: list, corrida_id: str):
    """Guarda las alertas en pipeline_estado para que el dashboard las muestre."""
    alertas_json = json.dumps(alertas, ensure_ascii=False)
    conn.execute("""
        INSERT INTO pipeline_estado
        (corrida_id, etapa, etapa_nombre, estado, mensaje)
        VALUES (?, 5, 'ALERTAS', 'OK', ?)
    """, (corrida_id, alertas_json))
    conn.commit()


# ========= WHATSAPP =========
def enviar_whatsapp_tecnico(config: dict, telefono: str,
                             mensaje: str, dry_run: bool = False) -> bool:
    """Envía mensaje WhatsApp via Meta Cloud API."""
    import requests as req
    import urllib3
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    wa = config.get("whatsapp", {})
    token = wa.get("token", "")
    phone_id = wa.get("phone_number_id", "")
    version = wa.get("api_version", "v20.0")
    modo_prueba = wa.get("modo_prueba", True)

    if not token or not phone_id:
        log.warning("  WhatsApp no configurado — skip")
        return False

    if dry_run:
        log.info(f"  [DRY-RUN] WA → {telefono}: {mensaje[:60]}...")
        return True

    url = f"https://graph.facebook.com/{version}/{phone_id}/messages"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }
    body = {
        "messaging_product": "whatsapp",
        "to": telefono,
        "type": "text",
        "text": {"body": mensaje}
    }

    try:
        r = req.post(url, headers=headers, json=body, timeout=15, verify=False)
        if r.status_code == 200:
            log.info(f"  ✅ WA enviado → {telefono}")
            return True
        else:
            log.error(f"  ❌ WA error {r.status_code}: {r.text[:200]}")
            return False
    except Exception as e:
        log.error(f"  ❌ WA excepción: {e}")
        return False


def armar_mensaje_tecnico(tecnico: str, casos: list) -> str:
    """Arma el mensaje WhatsApp para un técnico con sus ONTs en falla."""
    nombre = tecnico.split(",")[0].title()
    fecha = datetime.now().strftime("%d/%m/%Y")

    lineas = [
        f"📡 Calidad FTTH — Telecom Argentina",
        f"",
        f"Técnico: {nombre}",
        f"Fecha: {fecha}",
        f"",
        f"ONTs con problema:",
    ]
    for caso in casos[:10]:  # máximo 10 por mensaje
        estado = caso.get("estado_servicio", "?")
        serial = caso.get("serial_number", "?")
        rxont = caso.get("rx_ont", "")
        emoji = "❌" if estado == "INTERRUPTED" else "⚠️"
        linea = f"{emoji} {serial} — {estado}"
        if rxont and str(rxont) not in ("None", "No-data", "Error"):
            linea += f" (rxOnt: {rxont} dBm)"
        lineas.append(linea)

    if len(casos) > 10:
        lineas.append(f"... y {len(casos)-10} más")

    lineas.extend([
        f"",
        f"Por favor verificar a la brevedad.",
    ])
    return "\n".join(lineas)


def notificar_whatsapp(conn: sqlite3.Connection,
                        config: dict, dry_run: bool = False):
    """Envía WhatsApp a cada técnico con ONTs en falla."""
    log.info("  Consultando técnicos con casos activos...")

    # Obtener casos INTERRUPTED de la última corrida
    rows = conn.execute("""
        SELECT DISTINCT
            tl.id_ot, tl.serial_number, tl.estado_servicio,
            tl.rx_ont, oi.tecnico, oi.supervisor
        FROM tau_lecturas tl
        INNER JOIN ot_intervenciones oi ON tl.id_ot = oi.id_ot
        WHERE tl.estado_servicio IN ('INTERRUPTED', 'DEGRADED')
          AND date(tl.fecha_consulta) = date('now')
          AND oi.tecnico IS NOT NULL
        ORDER BY oi.tecnico
    """).fetchall()

    if not rows:
        log.info("  Sin casos activos para notificar")
        return

    # Agrupar por técnico
    por_tecnico: dict[str, list] = {}
    for row in rows:
        tecnico = row[4]
        if tecnico not in por_tecnico:
            por_tecnico[tecnico] = []
        por_tecnico[tecnico].append({
            "id_ot": row[0], "serial_number": row[1],
            "estado_servicio": row[2], "rx_ont": row[3],
            "supervisor": row[5]
        })

    log.info(f"  {len(por_tecnico)} técnicos con casos activos")

    # Obtener contactos
    enviados = errores = sin_contacto = 0
    for tecnico, casos in por_tecnico.items():
        contacto = conn.execute("""
            SELECT telefono, whatsapp_habilitado
            FROM tecnicos_contactos
            WHERE tecnico = ?
        """, (tecnico,)).fetchone()

        if not contacto:
            log.warning(f"  Sin contacto: {tecnico.split(',')[0]}")
            sin_contacto += 1
            continue

        telefono, habilitado = contacto
        if not habilitado:
            log.info(f"  WA deshabilitado: {tecnico.split(',')[0]}")
            continue

        if not telefono:
            log.warning(f"  Sin teléfono: {tecnico.split(',')[0]}")
            sin_contacto += 1
            continue

        mensaje = armar_mensaje_tecnico(tecnico, casos)
        ok = enviar_whatsapp_tecnico(config, telefono, mensaje, dry_run)
        if ok:
            enviados += 1
            # Registrar en notificaciones_enviadas
            if not dry_run:
                conn.execute("""
                    INSERT INTO notificaciones_enviadas
                    (id_ot, canal, destinatario, estado, fecha_envio)
                    VALUES (?, 'whatsapp', ?, 'OK', ?)
                """, (casos[0]["id_ot"], telefono, datetime.now().isoformat()))
        else:
            errores += 1

    conn.commit()
    log.info(f"  WhatsApp: {enviados} enviados | {errores} errores | "
             f"{sin_contacto} sin contacto")


# ========= ETAPAS =========
def etapa_1_insumos(conn, corrida_id, config, dry_run) -> bool:
    log.info("\n" + "="*55)
    log.info("ETAPA 1 — INSUMOS")
    log.info("="*55)
    inicio = datetime.now()
    registrar_etapa(conn, corrida_id, 1, "INSUMOS", "CORRIENDO", inicio=inicio)

    ok = correr_script("descargar_insumos.py", dry_run=dry_run)
    if not ok:
        registrar_etapa(conn, corrida_id, 1, "INSUMOS", "FALLO",
                        "Error en descargar_insumos.py",
                        inicio=inicio, fin=datetime.now())
        return False

    ok = correr_script("procesar_unificado.py", dry_run=dry_run)
    if not ok:
        registrar_etapa(conn, corrida_id, 1, "INSUMOS", "FALLO",
                        "Error en procesar_unificado.py",
                        inicio=inicio, fin=datetime.now())
        return False

    fin = datetime.now()
    dur = (fin - inicio).total_seconds()
    registrar_etapa(conn, corrida_id, 1, "INSUMOS", "OK",
                    inicio=inicio, fin=fin, duracion=dur)
    log.info(f"  ✅ Etapa 1 OK ({dur:.0f}s)")
    return True


def etapa_2_salesforce(conn, corrida_id, config, dry_run) -> bool:
    log.info("\n" + "="*55)
    log.info("ETAPA 2 — SALESFORCE")
    log.info("="*55)
    inicio = datetime.now()
    registrar_etapa(conn, corrida_id, 2, "SALESFORCE",
                    "ESPERANDO_LOGIN", inicio=inicio)

    if not dry_run:
        abrir_edge_debug("https://telecomcrm.lightning.force.com")
        log.info("  Edge abierto → logueate a Salesforce")
        ok_login = esperar_login_salesforce(timeout_min=10)
        if not ok_login:
            log.warning("  Login no detectado — continuando igual")

    ok = correr_script("completar_seriales_sf.py", dry_run=dry_run)

    if not dry_run:
        cerrar_edge()

    fin = datetime.now()
    dur = (fin - inicio).total_seconds()
    estado = "OK" if ok else "FALLO_PARCIAL"
    msg = "" if ok else "Error en completar_seriales_sf.py — seriales incompletos"
    registrar_etapa(conn, corrida_id, 2, "SALESFORCE", estado,
                    msg, inicio=inicio, fin=fin, duracion=dur)

    if not ok:
        log.warning("  ⚠ Etapa 2 con error — continuando con seriales incompletos")
    else:
        log.info(f"  ✅ Etapa 2 OK ({dur:.0f}s)")
    return True  # no abortar por fallo de SF


def etapa_3_base_datos(conn, corrida_id, config, dry_run) -> bool:
    log.info("\n" + "="*55)
    log.info("ETAPA 3 — BASE DE DATOS")
    log.info("="*55)
    inicio = datetime.now()
    registrar_etapa(conn, corrida_id, 3, "BASE DE DATOS",
                    "CORRIENDO", inicio=inicio)

    ok = correr_script("db_loader.py", dry_run=dry_run)

    # Sincronizar acompañamientos desde Microsoft Forms
    if not dry_run:
        log.info("  Sincronizando acompañamientos desde Forms...")
        ok_acomp = correr_script("cargar_acompañamientos.py")
        if ok_acomp:
            log.info("  ✅ Acompañamientos sincronizados")
        else:
            log.warning("  ⚠ Acompañamientos: error — continuando")

    fin = datetime.now()
    dur = (fin - inicio).total_seconds()
    if not ok:
        registrar_etapa(conn, corrida_id, 3, "BASE DE DATOS", "FALLO",
                        "Error en db_loader.py",
                        inicio=inicio, fin=fin, duracion=dur)
        log.error("  ❌ Etapa 3 FALLÓ — abortando")
        return False

    registrar_etapa(conn, corrida_id, 3, "BASE DE DATOS", "OK",
                    inicio=inicio, fin=fin, duracion=dur)
    log.info(f"  ✅ Etapa 3 OK ({dur:.0f}s)")
    return True


def etapa_4_tau(conn, corrida_id, config, dry_run) -> bool:
    log.info("\n" + "="*55)
    log.info("ETAPA 4 — TAU")
    log.info("="*55)
    log.info("  tau_problematicas_v3.py maneja el login de TAU internamente.")
    log.info("  Escaneá el QR cuando Edge se abra solo.")
    inicio = datetime.now()
    registrar_etapa(conn, corrida_id, 4, "TAU",
                    "CORRIENDO", inicio=inicio)

    # tau_problematicas_v3.py abre Edge, captura el token y consulta TAU solo.
    # El orquestador NO toca Edge para esta etapa.
    ok = correr_script("tau_problematicas_v3.py", dry_run=dry_run)

    # Cargar lecturas TAU a la DB
    if ok and not dry_run:
        log.info("  Cargando lecturas TAU a pipeline.db...")
        correr_script("db_loader.py", args_extra=["--solo-tau"])

    # tau_universo.py: consulta rxOnt para TODAS las ONTs (activo desde 31/05/2026)
    # TAU ahora expone rxOnt para ONTs en estado OK — habilita detección de
    # degradación silenciosa antes del cambio de estado.
    if ok and not dry_run:
        log.info("  Corriendo tau_universo.py (rxOnt masivo)...")
        ok_univ = correr_script("tau_universo.py")
        if ok_univ:
            log.info("  ✅ TAU universo completado")
            # Cargar lecturas del universo a la DB
            correr_script("db_loader.py", args_extra=["--solo-tau"])
        else:
            log.warning("  ⚠ tau_universo.py falló — perfilador sin rxOnt de ONTs sanas")

    # Perfilador: métricas longitudinales por técnico (post-TAU)
    if not dry_run:
        log.info("  Corriendo perfilador_tecnicos.py...")
        ok_perf = correr_script("perfilador_tecnicos.py", dry_run=dry_run)
        if ok_perf:
            log.info("  ✅ Perfilador completado")
        else:
            log.warning("  ⚠ Perfilador falló — continuando sin perfil actualizado")

        # Medir impacto de intervenciones con 30+ días
        log.info("  Midiendo impacto de intervenciones...")
        ok_impacto = correr_script("medir_impacto.py")
        if ok_impacto:
            log.info("  ✅ Impacto de intervenciones evaluado")
        else:
            log.warning("  ⚠ medir_impacto.py falló — continuando")

    fin = datetime.now()
    dur = (fin - inicio).total_seconds()
    estado = "OK" if ok else "FALLO_PARCIAL"
    msg = "" if ok else "Error en tau_problematicas_v3.py"
    registrar_etapa(conn, corrida_id, 4, "TAU", estado,
                    msg, inicio=inicio, fin=fin, duracion=dur)

    if not ok:
        log.warning("  ⚠ Etapa 4 con error — continuando con datos parciales")
    else:
        log.info(f"  ✅ Etapa 4 OK ({dur:.0f}s)")
    return True  # no abortar por fallo parcial de TAU


def etapa_5_alertas(conn, corrida_id, config, dry_run) -> list:
    log.info("\n" + "="*55)
    log.info("ETAPA 5 — ALERTAS")
    log.info("="*55)
    inicio = datetime.now()
    registrar_etapa(conn, corrida_id, 5, "ALERTAS",
                    "CORRIENDO", inicio=inicio)

    alertas = generar_alertas(conn)
    guardar_alertas(conn, alertas, corrida_id)

    fin = datetime.now()
    dur = (fin - inicio).total_seconds()
    registrar_etapa(conn, corrida_id, 5, "ALERTAS", "OK",
                    f"{len(alertas)} alertas generadas",
                    inicio=inicio, fin=fin, duracion=dur)
    log.info(f"  ✅ Etapa 5 OK ({dur:.0f}s)")
    return alertas


def etapa_6_notificacion(conn, corrida_id, config, alertas, dry_run) -> bool:
    log.info("\n" + "="*55)
    log.info("ETAPA 6 — NOTIFICACIÓN")
    log.info("="*55)
    inicio = datetime.now()
    registrar_etapa(conn, corrida_id, 6, "NOTIFICACIÓN",
                    "CORRIENDO", inicio=inicio)

    errores = []

    # Generar informes Excel por supervisor
    log.info("  Generando informes por supervisor...")
    ok = correr_script("generar_informe.py", dry_run=dry_run)
    if not ok:
        errores.append("generar_informe.py")

    # Generar .eml por supervisor
    log.info("  Generando mails por supervisor...")
    ok = correr_script("notificar_desfasados.py", dry_run=dry_run)
    if not ok:
        errores.append("notificar_desfasados.py")

    # Enviar mails supervisores
    # DESACTIVADO temporalmente — los .eml se mandan manualmente desde
    # la carpeta C:\...\Dx\datos\notificaciones\ por doble click en Outlook.
    # Para reactivar: descomentar las 3 líneas siguientes.
    # log.info("  Enviando mails a supervisores...")
    # ok = correr_script("enviar_mails.py", dry_run=dry_run)
    # if not ok:
    #     errores.append("enviar_mails.py")
    log.info("  ⏭  Envío de mails DESACTIVADO — abrir los .eml manualmente")
    log.info(f"      Carpeta: {DATOS_DIR if False else 'datos/notificaciones/'}")

    # Generar análisis automático via Claude API
    log.info("  Generando análisis de calidad (Agente Claude)...")
    ok = correr_script("agente_claude.py", dry_run=dry_run)
    if not ok:
        log.warning("  ⚠ Agente Claude falló — mail gerencial sin análisis")
    else:
        log.info("  ✅ Análisis de calidad generado")

    # Enviar mail gerencial (incluye el análisis del agente)
    log.info("  Enviando resumen gerencial...")
    ok = correr_script("enviar_resumen_gerencial.py", dry_run=dry_run)
    if not ok:
        errores.append("enviar_resumen_gerencial.py")

    # WhatsApp por técnico
    log.info("  Enviando WhatsApp a técnicos...")
    try:
        notificar_whatsapp(conn, config, dry_run=dry_run)
    except Exception as e:
        log.error(f"  Error WhatsApp: {e}")
        errores.append("whatsapp")

    fin = datetime.now()
    dur = (fin - inicio).total_seconds()
    estado = "OK" if not errores else "FALLO_PARCIAL"
    msg = f"Errores en: {', '.join(errores)}" if errores else ""
    registrar_etapa(conn, corrida_id, 6, "NOTIFICACIÓN", estado,
                    msg, inicio=inicio, fin=fin, duracion=dur)

    if errores:
        log.warning(f"  ⚠ Etapa 6 con errores: {errores}")
    else:
        log.info(f"  ✅ Etapa 6 OK ({dur:.0f}s)")
    return not errores


# ========= MAIN =========
def main():
    parser = argparse.ArgumentParser(description="Orquestador Pipeline FTTH")
    parser.add_argument("--desde", type=int, default=1,
                        help="Empezar desde etapa N (1-6)")
    parser.add_argument("--solo", type=int, default=None,
                        help="Correr solo la etapa N")
    parser.add_argument("--dry-run", action="store_true",
                        help="Simula sin ejecutar nada")
    args = parser.parse_args()

    log.info("=" * 55)
    log.info("Pipeline Supervisión Calidad FTTH — Telecom Argentina")
    log.info(f"Región Tucumán | {datetime.now():%d/%m/%Y %H:%M}")
    if args.dry_run:
        log.info("*** MODO DRY-RUN — sin ejecución real ***")
    log.info("=" * 55)

    config = cargar_config()
    conn = conectar_db(config)
    corrida_id = datetime.now().strftime("%Y%m%d_%H%M%S")

    # Log MVP status
    mvp = config.get("mvp", {})
    if mvp.get("activo"):
        log.info(f"🔬 MODO MVP ACTIVO → supervisor: '{mvp.get('supervisor')}'")
        log.info("   Para masivo: cambiar mvp.activo=false en config.json")
    else:
        log.info("🌐 Modo PRODUCCIÓN — todos los supervisores")

    # Definir etapas a correr
    if args.solo:
        etapas = [args.solo]
    else:
        etapas = list(range(args.desde, 7))

    log.info(f"Etapas a correr: {etapas}")
    log.info(f"Corrida ID: {corrida_id}")

    inicio_total = datetime.now()
    alertas = []

    try:
        # Etapa 1
        if 1 in etapas:
            ok = etapa_1_insumos(conn, corrida_id, config, args.dry_run)
            if not ok:
                log.error("❌ Pipeline abortado en Etapa 1")
                return

        # Etapa 2
        if 2 in etapas:
            etapa_2_salesforce(conn, corrida_id, config, args.dry_run)

        # Etapa 3
        if 3 in etapas:
            ok = etapa_3_base_datos(conn, corrida_id, config, args.dry_run)
            if not ok:
                log.error("❌ Pipeline abortado en Etapa 3")
                return

        # Etapa 4
        if 4 in etapas:
            etapa_4_tau(conn, corrida_id, config, args.dry_run)

        # Etapa 5
        if 5 in etapas:
            alertas = etapa_5_alertas(conn, corrida_id, config, args.dry_run)

        # Etapa 6
        if 6 in etapas:
            etapa_6_notificacion(conn, corrida_id, config, alertas, args.dry_run)

    except KeyboardInterrupt:
        log.warning("\n⚠ Pipeline interrumpido por el usuario")
    except Exception as e:
        log.error(f"\n❌ Error inesperado: {e}", exc_info=True)
    finally:
        fin_total = datetime.now()
        dur_total = (fin_total - inicio_total).total_seconds()
        log.info("\n" + "=" * 55)
        log.info(f"Pipeline finalizado: {dur_total/60:.1f} minutos")
        log.info(f"Log guardado en: {log_file}")
        log.info("=" * 55)
        conn.close()


if __name__ == "__main__":
    main()
