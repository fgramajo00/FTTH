"""
medir_impacto.py — Mide el impacto de intervenciones de supervisores sobre técnicos.

Se ejecuta como parte del perfilador (etapa 4.5) o de forma independiente.
Para cada intervención registrada en `intervenciones_supervisor` que tenga
30+ días de antigüedad y no haya sido evaluada aún, calcula:

  - tasa_pre_30d:  tasa de falla del técnico en los 30 días ANTES de la intervención
  - tasa_post_30d: tasa de falla del técnico en los 30 días DESPUÉS
  - delta_tasa:    tasa_post - tasa_pre (negativo = mejoró)

Marca impacto_evaluado = 1 para no recalcular en corridas futuras.

Uso standalone:
    python medir_impacto.py                 # evalúa intervenciones pendientes
    python medir_impacto.py --resumen       # muestra estadísticas de impacto
    python medir_impacto.py --forzar        # reevalúa todas (ignora flag)

Integración con perfilador_tecnicos.py:
    from medir_impacto import medir_impacto_intervenciones
    medir_impacto_intervenciones(conn)
"""

import argparse
import json
import logging
import sqlite3
import sys
from datetime import datetime, timedelta
from pathlib import Path

# ========= CONFIG =========
DB_FILE = Path(r"C:\Dx_db\pipeline.db")
SCRIPT_DIR = Path(__file__).resolve().parent
TRASH_DIR = SCRIPT_DIR / "trash"

# Estados que cuentan como falla (mismo criterio que perfilador_tecnicos.py)
ESTADOS_FALLA = {"INTERRUPTED", "DEGRADED"}
# Estados excluidos del denominador
ESTADOS_EXCLUIR_DENOM = {"SWITCHED_OFF", "DESCONOCIDO", "UNKNOW"}

log = logging.getLogger(__name__)


# ========= FUNCIONES PRINCIPALES =========

def calcular_tasa_ventana(conn: sqlite3.Connection, tecnico: str,
                          fecha_inicio: str, fecha_fin: str) -> float | None:
    """Calcula la tasa de falla de un técnico en una ventana temporal.

    Usa tau_lecturas (última lectura por OT) cruzada con ot_intervenciones
    para obtener las OTs cerradas en la ventana y su estado TAU más reciente.

    Returns:
        float entre 0.0 y 1.0, o None si no hay OTs en la ventana.
    """
    query = """
    WITH ots_ventana AS (
        SELECT oi.id_ot, oi.serial_number
        FROM ot_intervenciones oi
        WHERE oi.tecnico = ?
          AND oi.fecha_cierre BETWEEN ? AND ?
          AND oi.serial_number IS NOT NULL
          AND oi.serial_number != ''
    ),
    ultima_lectura AS (
        SELECT tl.id_ot, tl.estado_servicio, tl.rx_ont,
               ROW_NUMBER() OVER (PARTITION BY tl.id_ot ORDER BY tl.fecha_consulta DESC) as rn
        FROM tau_lecturas tl
        INNER JOIN ots_ventana ov ON tl.id_ot = ov.id_ot
    )
    SELECT estado_servicio, COUNT(*) as n
    FROM ultima_lectura
    WHERE rn = 1
      AND estado_servicio IS NOT NULL
    GROUP BY estado_servicio
    """

    rows = conn.execute(query, (tecnico, fecha_inicio, fecha_fin)).fetchall()

    if not rows:
        return None

    total = 0
    fallas = 0
    for estado, n in rows:
        estado_upper = estado.upper() if estado else ""
        if estado_upper in ESTADOS_EXCLUIR_DENOM:
            continue  # No cuenta ni en numerador ni en denominador
        total += n
        if estado_upper in ESTADOS_FALLA:
            fallas += n

    if total == 0:
        return None

    return round(fallas / total, 4)


def medir_impacto_intervenciones(conn: sqlite3.Connection,
                                  forzar: bool = False) -> dict:
    """Evalúa el impacto de intervenciones pendientes.

    Para cada intervención con 30+ días de antigüedad y no evaluada:
    1. Calcula tasa de falla 30 días pre-intervención
    2. Calcula tasa de falla 30 días post-intervención
    3. Calcula delta (negativo = mejora)
    4. Actualiza la fila en DB

    Args:
        conn: conexión SQLite abierta
        forzar: si True, reevalúa todas las intervenciones

    Returns:
        dict con contadores: evaluadas, sin_datos, ya_evaluadas
    """
    resultado = {"evaluadas": 0, "sin_datos": 0, "ya_evaluadas": 0, "total": 0}

    # Buscar intervenciones pendientes de evaluación
    where_clause = "" if forzar else "AND impacto_evaluado = 0"
    query = f"""
    SELECT id, tecnico, fecha, tipo, calificacion
    FROM intervenciones_supervisor
    WHERE date(fecha) <= date('now', '-30 days')
    {where_clause}
    ORDER BY fecha
    """

    intervenciones = conn.execute(query).fetchall()
    resultado["total"] = len(intervenciones)

    if not intervenciones:
        log.info("  Sin intervenciones pendientes de evaluación de impacto")
        return resultado

    log.info(f"  Evaluando impacto de {len(intervenciones)} intervenciones...")

    for id_interv, tecnico, fecha, tipo, calificacion in intervenciones:
        fecha_dt = datetime.strptime(fecha, "%Y-%m-%d")

        # Ventana PRE: 30 días antes de la intervención
        pre_inicio = (fecha_dt - timedelta(days=30)).strftime("%Y-%m-%d")
        pre_fin = fecha

        # Ventana POST: día 1 a día 30 después de la intervención
        post_inicio = (fecha_dt + timedelta(days=1)).strftime("%Y-%m-%d")
        post_fin = (fecha_dt + timedelta(days=30)).strftime("%Y-%m-%d")

        tasa_pre = calcular_tasa_ventana(conn, tecnico, pre_inicio, pre_fin)
        tasa_post = calcular_tasa_ventana(conn, tecnico, post_inicio, post_fin)

        if tasa_pre is None and tasa_post is None:
            log.info(f"    ⚠ {tecnico} ({fecha}) — sin datos TAU en ninguna ventana")
            resultado["sin_datos"] += 1
            continue

        delta = None
        if tasa_pre is not None and tasa_post is not None:
            delta = round(tasa_post - tasa_pre, 4)

        # Actualizar DB
        conn.execute(
            """UPDATE intervenciones_supervisor
               SET tasa_pre_30d = ?,
                   tasa_post_30d = ?,
                   delta_tasa = ?,
                   impacto_evaluado = 1
               WHERE id = ?""",
            (tasa_pre, tasa_post, delta, id_interv),
        )

        # Log
        pre_str = f"{tasa_pre * 100:.1f}%" if tasa_pre is not None else "s/d"
        post_str = f"{tasa_post * 100:.1f}%" if tasa_post is not None else "s/d"
        delta_str = ""
        if delta is not None:
            signo = "+" if delta > 0 else ""
            emoji = "📈" if delta > 0 else "📉" if delta < 0 else "➡️"
            delta_str = f" → delta: {signo}{delta * 100:.1f}% {emoji}"

        cal_str = f"cal={calificacion}" if calificacion else "s/cal"
        log.info(
            f"    ✅ {tecnico} ({fecha}, {tipo}, {cal_str}): "
            f"pre={pre_str}, post={post_str}{delta_str}"
        )
        resultado["evaluadas"] += 1

    conn.commit()
    return resultado


def generar_resumen_impacto(conn: sqlite3.Connection) -> None:
    """Genera resumen estadístico del impacto de las intervenciones."""
    total = conn.execute(
        "SELECT COUNT(*) FROM intervenciones_supervisor"
    ).fetchone()[0]

    evaluados = conn.execute(
        "SELECT COUNT(*) FROM intervenciones_supervisor WHERE impacto_evaluado = 1"
    ).fetchone()[0]

    print(f"\n{'=' * 60}")
    print(f"RESUMEN DE IMPACTO DE INTERVENCIONES")
    print(f"{'=' * 60}")
    print(f"Total registradas: {total}")
    print(f"Con impacto evaluado: {evaluados}")
    print(f"Pendientes de evaluación: {total - evaluados}")

    if evaluados == 0:
        print("\nAún no hay intervenciones con impacto evaluado.")
        print("Se evalúan automáticamente después de 30 días de la intervención.")
        return

    # Por calificación
    print(f"\n{'─' * 60}")
    print("IMPACTO POR CALIFICACIÓN DEL SUPERVISOR")
    print(f"{'─' * 60}")
    print(f"{'Cal':>4} {'N':>4} {'Pre':>8} {'Post':>8} {'Delta':>8} {'Interpretación'}")
    print(f"{'─' * 60}")

    rows = conn.execute("""
        SELECT calificacion,
               COUNT(*) as n,
               ROUND(AVG(tasa_pre_30d) * 100, 1) as pre_avg,
               ROUND(AVG(tasa_post_30d) * 100, 1) as post_avg,
               ROUND(AVG(delta_tasa) * 100, 1) as delta_avg
        FROM intervenciones_supervisor
        WHERE impacto_evaluado = 1
          AND calificacion IS NOT NULL
          AND delta_tasa IS NOT NULL
        GROUP BY calificacion
        ORDER BY calificacion
    """).fetchall()

    for cal, n, pre, post, delta in rows:
        if delta is not None:
            signo = "+" if delta > 0 else ""
            if cal >= 4 and delta < 0:
                interp = "✅ APTITUD — respondió bien"
            elif cal <= 2 and delta >= 0:
                interp = "⚠ ACTITUD — no responde a intervención"
            elif cal <= 2 and delta < 0:
                interp = "🔍 Mejoró pese a eval baja — revisar"
            elif cal == 3:
                interp = "⏳ En proceso"
            else:
                interp = ""
            print(f"  {cal:>2}   {n:>3}   {pre:>6.1f}%  {post:>6.1f}%  {signo}{delta:>5.1f}%  {interp}")

    # Por técnico
    print(f"\n{'─' * 60}")
    print("IMPACTO POR TÉCNICO")
    print(f"{'─' * 60}")

    rows = conn.execute("""
        SELECT tecnico,
               COUNT(*) as n_interv,
               ROUND(AVG(calificacion), 1) as cal_prom,
               ROUND(AVG(delta_tasa) * 100, 1) as delta_prom,
               SUM(CASE WHEN delta_tasa < 0 THEN 1 ELSE 0 END) as mejoras,
               SUM(CASE WHEN delta_tasa >= 0 THEN 1 ELSE 0 END) as sin_mejora
        FROM intervenciones_supervisor
        WHERE impacto_evaluado = 1 AND delta_tasa IS NOT NULL
        GROUP BY tecnico
        ORDER BY delta_prom
    """).fetchall()

    for tec, n, cal, delta, mejoras, sin_mejora in rows:
        if delta is not None:
            signo = "+" if delta > 0 else ""
            print(
                f"  {tec:<15s}  {n:>2} interv  cal_prom={cal}  "
                f"delta={signo}{delta:.1f}%  mejoras={mejoras}/{n}"
            )

    # Por área trabajada
    print(f"\n{'─' * 60}")
    print("EFECTIVIDAD POR ÁREA TRABAJADA")
    print(f"{'─' * 60}")

    rows = conn.execute("""
        SELECT areas_trabajadas, delta_tasa, calificacion
        FROM intervenciones_supervisor
        WHERE impacto_evaluado = 1 AND delta_tasa IS NOT NULL
    """).fetchall()

    area_stats = {}
    for areas_json, delta, cal in rows:
        try:
            areas = json.loads(areas_json) if areas_json else []
        except (json.JSONDecodeError, TypeError):
            continue
        for area in areas:
            if area not in area_stats:
                area_stats[area] = {"deltas": [], "cals": []}
            area_stats[area]["deltas"].append(delta)
            if cal:
                area_stats[area]["cals"].append(cal)

    for area, stats in sorted(area_stats.items(), key=lambda x: sum(x[1]["deltas"]) / len(x[1]["deltas"]) if x[1]["deltas"] else 0):
        n = len(stats["deltas"])
        if n == 0:
            continue
        delta_avg = sum(stats["deltas"]) / n * 100
        cal_avg = sum(stats["cals"]) / len(stats["cals"]) if stats["cals"] else 0
        signo = "+" if delta_avg > 0 else ""
        print(f"  {area[:45]:<45s}  n={n:>2}  delta={signo}{delta_avg:.1f}%  cal={cal_avg:.1f}")

    print(f"\n{'=' * 60}")


# ========= MAIN (standalone) =========
def main():
    parser = argparse.ArgumentParser(
        description="Mide impacto de intervenciones de supervisores"
    )
    parser.add_argument("--resumen", action="store_true", help="Muestra estadísticas de impacto")
    parser.add_argument("--forzar", action="store_true", help="Reevalúa todas las intervenciones")
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[logging.StreamHandler()],
    )

    if not DB_FILE.exists():
        log.error(f"❌ Base de datos no encontrada: {DB_FILE}")
        sys.exit(1)

    conn = sqlite3.connect(str(DB_FILE), timeout=30.0)
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA foreign_keys = ON")

    try:
        if args.resumen:
            generar_resumen_impacto(conn)
        else:
            log.info("Midiendo impacto de intervenciones...")
            resultado = medir_impacto_intervenciones(conn, forzar=args.forzar)
            log.info(f"  Evaluadas: {resultado['evaluadas']}")
            log.info(f"  Sin datos: {resultado['sin_datos']}")
            if resultado["evaluadas"] > 0:
                log.info("✅ Impacto evaluado — corré --resumen para ver estadísticas")
    finally:
        conn.close()


if __name__ == "__main__":
    main()
