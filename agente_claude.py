"""
agente_claude.py — Fase 4: Análisis automático via API de Claude

Lee el contexto del perfilador (perfil_tecnicos, alertas_tempranas,
alertas_infraestructura, intervenciones_supervisor) y llama a la API
de Claude para generar el análisis estructurado de calidad técnica.

El output se guarda en datos/analisis_agente_YYYYMMDD.txt y se devuelve
como string para integrarlo al mail gerencial.

Uso:
    python agente_claude.py              # genera análisis
    python agente_claude.py --dry-run    # muestra contexto sin llamar a la API
    python agente_claude.py --forzar     # regenera aunque ya exista el archivo del día
"""

import argparse
import json
import logging
import sqlite3
import sys
from datetime import datetime, timedelta
from pathlib import Path

import requests

# ========= CONFIG =========
SCRIPT_DIR = Path(__file__).resolve().parent
DB_FILE    = Path(r"C:\Dx_db\pipeline.db")
DATOS_DIR  = Path(r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos")
TRASH_DIR  = SCRIPT_DIR / "trash"
TRASH_DIR.mkdir(exist_ok=True)

_CONFIG_CANDIDATOS = [
    Path(r"C:\Dx_db\config.json"),
    Path(r"C:\Dx_pipeline\db\config.json"),
    SCRIPT_DIR / "db" / "config.json",
    SCRIPT_DIR / "config.json",
]

API_URL   = "https://api.anthropic.com/v1/messages"
API_MODEL = "claude-sonnet-4-6"
MAX_TOKENS = 8192          # ← FIX: era 4096, se cortaba el análisis

# ========= LOGGING =========
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"agente_claude_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8",
        ),
    ],
)
log = logging.getLogger(__name__)


# ========= CARGA DE CONFIG =========
def cargar_api_key() -> str:
    for p in _CONFIG_CANDIDATOS:
        if p.exists():
            try:
                cfg = json.loads(p.read_text(encoding="utf-8"))
                key = cfg.get("anthropic", {}).get("api_key", "")
                if key and key.startswith("sk-ant"):
                    log.info(f"  API key cargada desde: {p}")
                    return key
            except Exception:
                continue
    log.error("❌ No se encontró api_key en config.json")
    sys.exit(1)


# ========= RECOLECCIÓN DE CONTEXTO =========
def conectar_db() -> sqlite3.Connection:
    if not DB_FILE.exists():
        log.error(f"❌ DB no encontrada: {DB_FILE}")
        sys.exit(1)
    conn = sqlite3.connect(str(DB_FILE), timeout=30)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.row_factory = sqlite3.Row
    return conn


def obtener_perfil_tecnicos(conn: sqlite3.Connection) -> list[dict]:
    """Lee el perfil de la última corrida de perfil_tecnicos."""
    try:
        rows = conn.execute("""
            SELECT pt.*
            FROM perfil_tecnicos pt
            INNER JOIN (
                SELECT tecnico, MAX(corrida) as ultima_corrida
                FROM perfil_tecnicos
                GROUP BY tecnico
            ) ult ON pt.tecnico = ult.tecnico AND pt.corrida = ult.ultima_corrida
            ORDER BY COALESCE(pt.tasa_falla_30d, 0) DESC
        """).fetchall()
        return [dict(r) for r in rows]
    except Exception as e:
        log.warning(f"  ⚠ No se pudo leer perfil_tecnicos: {e}")
        return []


def obtener_alertas_tempranas(conn: sqlite3.Connection) -> list[dict]:
    """Lee alertas tempranas de la última corrida."""
    try:
        rows = conn.execute("""
            SELECT at.*
            FROM alertas_tempranas at
            WHERE at.corrida = (SELECT MAX(corrida) FROM alertas_tempranas)
              AND at.riesgo IN ('alto', 'medio')
            ORDER BY at.riesgo, at.pendiente_rx
        """).fetchall()
        return [dict(r) for r in rows]
    except Exception as e:
        log.warning(f"  ⚠ No se pudo leer alertas_tempranas: {e}")
        return []


def obtener_alertas_infraestructura(conn: sqlite3.Connection) -> list[dict]:
    """Lee alertas de infraestructura de la última corrida."""
    try:
        rows = conn.execute("""
            SELECT ai.*
            FROM alertas_infraestructura ai
            WHERE ai.corrida = (SELECT MAX(corrida) FROM alertas_infraestructura)
            ORDER BY ai.cant_fallas DESC
        """).fetchall()
        return [dict(r) for r in rows]
    except Exception as e:
        log.warning(f"  ⚠ No se pudo leer alertas_infraestructura: {e}")
        return []


def obtener_intervenciones(conn: sqlite3.Connection) -> list[dict]:
    """Lee intervenciones de los últimos 90 días."""
    try:
        rows = conn.execute("""
            SELECT tecnico, fecha, tipo, areas_trabajadas,
                   calificacion, tasa_pre_30d, tasa_post_30d,
                   delta_tasa, impacto_evaluado, observacion
            FROM intervenciones_supervisor
            WHERE date(fecha) >= date('now', '-90 days')
            ORDER BY fecha DESC
        """).fetchall()
        return [dict(r) for r in rows]
    except Exception as e:
        log.warning(f"  ⚠ No se pudo leer intervenciones_supervisor: {e}")
        return []


def formatear_pct(valor) -> str:
    """Convierte decimal a porcentaje legible."""
    if valor is None:
        return "s/d"
    try:
        return f"{float(valor) * 100:.1f}%"
    except (TypeError, ValueError):
        return "s/d"


def formatear_delta(valor) -> str:
    """Formatea delta de tasa con signo."""
    if valor is None:
        return "s/d"
    try:
        v = float(valor) * 100
        signo = "+" if v > 0 else ""
        return f"{signo}{v:.1f}pp"
    except (TypeError, ValueError):
        return "s/d"


def construir_contexto(perfil: list, alertas_temp: list,
                       alertas_infra: list, intervenciones: list) -> str:
    """Construye el texto de contexto para el prompt del agente."""

    hoy = datetime.now().strftime("%d/%m/%Y %H:%M")
    lineas = [f"=== CORRIDA: {hoy} ===\n"]

    # --- PERFIL DE TÉCNICOS ---
    lineas.append("## PERFIL DE TÉCNICOS (última corrida)\n")
    if not perfil:
        lineas.append("Sin datos de perfil disponibles.\n")
    else:
        for p in perfil:
            tec = p.get("tecnico", "?")
            t30 = formatear_pct(p.get("tasa_falla_30d"))
            t60 = formatear_pct(p.get("tasa_falla_60d"))
            t90 = formatear_pct(p.get("tasa_falla_90d"))
            delta = formatear_delta(p.get("delta_tasa_30d"))
            s1  = formatear_pct(p.get("salud_dia_1"))
            s7  = formatear_pct(p.get("salud_dia_7"))
            s14 = formatear_pct(p.get("salud_dia_14"))
            s30 = formatear_pct(p.get("salud_dia_30"))
            ots = p.get("ots_totales", 0)
            riesgo_alto  = p.get("onts_riesgo_alto", 0)
            riesgo_medio = p.get("onts_riesgo_medio", 0)

            lineas.append(f"### {tec} (n={ots} OTs)")
            lineas.append(f"  Tasa falla: 30d={t30} | 60d={t60} | 90d={t90} | delta={delta}")
            lineas.append(f"  Curva salud: día1={s1} | día7={s7} | día14={s14} | día30={s30}")
            if riesgo_alto or riesgo_medio:
                lineas.append(f"  ONTs en riesgo: alto={riesgo_alto} | medio={riesgo_medio}")
            lineas.append("")

    # --- ALERTAS TEMPRANAS ---
    lineas.append("## ALERTAS TEMPRANAS (ONTs degradándose)\n")
    if not alertas_temp:
        lineas.append("Sin alertas tempranas activas.\n")
    else:
        for a in alertas_temp:
            tec   = a.get("tecnico", "?")
            dias  = a.get("dias_desde_cierre", "?")
            rx    = a.get("rx_ont_actual", "?")
            rx_ant = a.get("rx_ont_anterior", "?")
            pend  = a.get("pendiente_rx", "?")
            riesgo = a.get("riesgo", "?").upper()
            motivo = a.get("motivo_riesgo", "?")
            serial = a.get("serial_number", "?")
            olt   = a.get("olt", "?")
            slot  = a.get("slot", "?")
            port  = a.get("port", "?")
            lineas.append(
                f"  [{riesgo}] {tec} | serial={serial} | {dias}d post-cierre | "
                f"rx={rx}→{rx_ant} dBm | pendiente={pend} dBm/día | "
                f"motivo={motivo} | red={olt}/{slot}/{port}"
            )
        lineas.append("")

    # --- ALERTAS INFRAESTRUCTURA ---
    lineas.append("## ALERTAS INFRAESTRUCTURA (fallas multi-técnico)\n")
    if not alertas_infra:
        lineas.append("Sin puntos de red con fallas multi-técnico.\n")
    else:
        for a in alertas_infra:
            olt  = a.get("olt", "?")
            slot = a.get("slot", "?")
            port = a.get("port", "?")
            tecs = a.get("cant_tecnicos", 0)
            fallas = a.get("cant_fallas", 0)
            tasa_port = formatear_pct(a.get("tasa_falla_port"))
            tasa_olt  = formatear_pct(a.get("tasa_falla_olt"))
            tecnicos_json = a.get("tecnicos_afectados", "[]")
            try:
                nombres = ", ".join(json.loads(tecnicos_json))
            except Exception:
                nombres = tecnicos_json
            lineas.append(
                f"  {olt}/{slot}/{port} | {tecs} técnicos ({nombres}) | "
                f"{fallas} fallas | tasa_port={tasa_port} vs tasa_olt={tasa_olt}"
            )
        lineas.append("")

    # --- INTERVENCIONES ---
    lineas.append("## HISTORIAL DE INTERVENCIONES (últimos 90 días)\n")
    if not intervenciones:
        lineas.append("Sin intervenciones registradas. Dimensión 4 no aplica.\n")
    else:
        for i in intervenciones:
            tec   = i.get("tecnico", "?")
            fecha = i.get("fecha", "?")
            tipo  = i.get("tipo", "?")
            cal   = i.get("calificacion", "?")
            pre   = formatear_pct(i.get("tasa_pre_30d"))
            post  = formatear_pct(i.get("tasa_post_30d"))
            delta = formatear_delta(i.get("delta_tasa"))
            eval_ok = i.get("impacto_evaluado", 0)
            obs   = i.get("observacion", "") or ""
            try:
                areas = ", ".join(json.loads(i.get("areas_trabajadas") or "[]"))
            except Exception:
                areas = i.get("areas_trabajadas", "") or ""

            estado_eval = f"pre={pre} → post={post} (Δ{delta})" if eval_ok else "pendiente T+30"
            lineas.append(
                f"  {fecha} | {tec} | {tipo} | cal={cal} | "
                f"áreas=[{areas}] | impacto={estado_eval}"
            )
            if obs:
                lineas.append(f"    obs: {obs[:100]}")
        lineas.append("")

    return "\n".join(lineas)


# ========= LLAMADA A API =========
def cargar_system_prompt() -> str:
    """Carga el system prompt desde PROMPT_AGENTE_CALIDAD_v5.md si existe."""
    # FIX: buscar v5 primero, después sin versión como fallback
    candidatos = [
        SCRIPT_DIR / "README" / "PROMPT_AGENTE_CALIDAD_v5.md",
        SCRIPT_DIR / "PROMPT_AGENTE_CALIDAD_v5.md",
        SCRIPT_DIR / "README" / "PROMPT_AGENTE_CALIDAD.md",
        SCRIPT_DIR / "PROMPT_AGENTE_CALIDAD.md",
        SCRIPT_DIR / "datos" / "PROMPT_AGENTE_CALIDAD.md",
    ]
    for p in candidatos:
        if p.exists():
            contenido = p.read_text(encoding="utf-8")
            log.info(f"  System prompt cargado desde: {p} ({len(contenido)} chars)")
            # Extraer solo entre SYSTEM PROMPT — INICIO y FIN si existen esos marcadores
            if "SYSTEM PROMPT — INICIO" in contenido:
                inicio = contenido.find("SYSTEM PROMPT — INICIO") + len("SYSTEM PROMPT — INICIO")
                fin = contenido.find("SYSTEM PROMPT — FIN")
                if fin > inicio:
                    return contenido[inicio:fin].strip()
            return contenido.strip()

    # Fallback: prompt mínimo
    log.warning("  ⚠ No se encontró PROMPT_AGENTE_CALIDAD_v5.md — usando prompt mínimo")
    return (
        "Sos un agente de calidad técnica FTTH para Telecom Argentina, región Tucumán. "
        "Analizás el perfil de técnicos, detectás degradaciones y recomendás acciones concretas. "
        "Respondés con análisis estructurado: alertas tempranas, técnicos con anomalía, "
        "infraestructura, y balance aptitud/actitud si hay datos de intervenciones."
    )


def llamar_api(system_prompt: str, contexto: str, api_key: str) -> str:
    """Llama a la API de Claude y devuelve el texto del análisis."""
    headers = {
        "Content-Type": "application/json",
        "x-api-key": api_key,
        "anthropic-version": "2023-06-01",
    }

    mensaje_usuario = (
        f"Tenés los datos de la corrida de hoy. Generá el análisis completo "
        f"siguiendo la estructura de las 4 dimensiones (o 3 si no hay intervenciones).\n\n"
        f"{contexto}"
    )

    body = {
        "model": API_MODEL,
        "max_tokens": MAX_TOKENS,
        "system": system_prompt,
        "messages": [
            {"role": "user", "content": mensaje_usuario}
        ],
    }

    log.info(f"  Llamando a API Claude ({API_MODEL}, max_tokens={MAX_TOKENS})...")
    log.info(f"  Contexto: {len(contexto)} chars | System: {len(system_prompt)} chars")

    try:
        resp = requests.post(
            API_URL,
            headers=headers,
            json=body,
            timeout=180,       # ← FIX: era 120, con prompt v5 largo puede necesitar más
            verify=False,      # proxy corporativo Telecom
        )

        if resp.status_code != 200:
            log.error(f"  ❌ API error {resp.status_code}: {resp.text[:300]}")
            return f"[ERROR API {resp.status_code}] {resp.text[:200]}"

        data = resp.json()

        # FIX: concatenar TODOS los bloques de texto (no solo el primero)
        texto = "".join(
            bloque.get("text", "")
            for bloque in data.get("content", [])
            if bloque.get("type") == "text"
        )

        tokens_in  = data.get("usage", {}).get("input_tokens", 0)
        tokens_out = data.get("usage", {}).get("output_tokens", 0)
        stop       = data.get("stop_reason", "?")
        log.info(f"  ✅ Análisis generado | tokens: {tokens_in} in / {tokens_out} out | stop: {stop}")

        # Avisar si se cortó por max_tokens
        if stop == "max_tokens":
            log.warning(f"  ⚠ Respuesta cortada por max_tokens ({MAX_TOKENS}). Considerar subir el límite.")

        return texto.strip()

    except requests.exceptions.Timeout:
        log.error("  ❌ Timeout llamando a la API (180s)")
        return "[ERROR] Timeout al llamar a la API de Claude."
    except Exception as e:
        log.error(f"  ❌ Error llamando a la API: {e}")
        return f"[ERROR] {e}"


# ========= GUARDAR OUTPUT =========
def guardar_analisis(texto: str) -> Path:
    """Guarda el análisis en datos/ y devuelve la ruta."""
    DATOS_DIR.mkdir(parents=True, exist_ok=True)
    nombre = f"analisis_agente_{datetime.now():%Y%m%d}.txt"
    ruta = DATOS_DIR / nombre

    encabezado = (
        f"ANÁLISIS DE CALIDAD TÉCNICA FTTH — {datetime.now():%d/%m/%Y %H:%M}\n"
        f"Generado por: Agente Claude (Pipeline Supervisión Calidad FTTH)\n"
        f"{'='*70}\n\n"
    )
    ruta.write_text(encabezado + texto, encoding="utf-8")
    log.info(f"  Análisis guardado en: {ruta}")
    return ruta


def analisis_existe_hoy() -> tuple[bool, Path | None]:
    """Verifica si ya existe un análisis del día de hoy."""
    nombre = f"analisis_agente_{datetime.now():%Y%m%d}.txt"
    ruta = DATOS_DIR / nombre
    if ruta.exists():
        return True, ruta
    return False, None


# ========= MAIN =========
def generar_analisis(dry_run: bool = False, forzar: bool = False) -> str:
    """Función principal exportable para el orquestador.

    Returns:
        El texto del análisis generado, o "" si hubo error.
    """
    import urllib3
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    log.info("=" * 55)
    log.info("Agente Claude — Análisis de Calidad Técnica FTTH")
    log.info("=" * 55)

    # Verificar si ya existe el análisis de hoy
    if not forzar:
        existe, ruta = analisis_existe_hoy()
        if existe:
            log.info(f"  Análisis del día ya existe: {ruta}")
            log.info("  Usá --forzar para regenerar.")
            return ruta.read_text(encoding="utf-8")

    # Cargar datos
    conn = conectar_db()
    try:
        log.info("  Recopilando contexto...")
        perfil        = obtener_perfil_tecnicos(conn)
        alertas_temp  = obtener_alertas_tempranas(conn)
        alertas_infra = obtener_alertas_infraestructura(conn)
        intervenciones = obtener_intervenciones(conn)
    finally:
        conn.close()

    log.info(
        f"  Contexto: {len(perfil)} técnicos | "
        f"{len(alertas_temp)} alertas temp | "
        f"{len(alertas_infra)} alertas infra | "
        f"{len(intervenciones)} intervenciones"
    )

    contexto = construir_contexto(perfil, alertas_temp, alertas_infra, intervenciones)

    if dry_run:
        log.info("\n[DRY-RUN] Contexto que se enviaría a la API:")
        log.info(contexto[:2000] + ("..." if len(contexto) > 2000 else ""))
        return contexto

    # Cargar API key y system prompt
    api_key = cargar_api_key()
    system_prompt = cargar_system_prompt()

    # Llamar a la API
    analisis = llamar_api(system_prompt, contexto, api_key)

    if not analisis or analisis.startswith("[ERROR"):
        log.error("  ❌ Análisis no generado")
        return ""

    # Guardar
    guardar_analisis(analisis)

    log.info("✅ Análisis de calidad completado")
    return analisis


def main():
    parser = argparse.ArgumentParser(
        description="Genera análisis automático de calidad técnica via Claude API"
    )
    parser.add_argument("--dry-run", action="store_true",
                        help="Muestra contexto sin llamar a la API")
    parser.add_argument("--forzar", action="store_true",
                        help="Regenera análisis aunque ya exista el del día")
    args = parser.parse_args()

    resultado = generar_analisis(dry_run=args.dry_run, forzar=args.forzar)

    if resultado and not args.dry_run:
        print("\n" + "="*55)
        print("ANÁLISIS GENERADO:")
        print("="*55)
        print(resultado)    # ← FIX: imprime todo, no solo los primeros 3000 chars


if __name__ == "__main__":
    main()
