"""
ml_labeler.py — Calcula labels de reincidencia (reiterado_30d) para el modelo.

Definición:
  Una OT cerrada en fecha F tiene reiterado_30d = 1 si EXISTE otra OT del
  mismo cliente (mismo numero_identificacion) cerrada en (F, F+30 días].
  Caso contrario, reiterado_30d = 0.

CRITERIOS:
  - Solo etiqueta OTs que tengan al menos 30 días de "ventana visible"
    (fecha_cierre + 30 días <= hoy). Las OTs más recientes NO tienen label
    todavía: las veremos cuando pasen los 30 días.
  - Idempotente: re-correrlo no duplica labels ni rompe nada.
  - DNI inválido o NULL → no se etiqueta esa OT.

Uso:
    python ml_labeler.py                   # calcula labels faltantes
    python ml_labeler.py --recalcular      # borra todo y recalcula
    python ml_labeler.py --info            # estado actual
"""

import argparse
import logging
import sqlite3
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd


# ========= CONFIG =========
DB_DIR = Path(r"C:\Dx_db")
DB_FILE = DB_DIR / "pipeline.db"

SCRIPT_DIR = Path(__file__).resolve().parent
TRASH_DIR = SCRIPT_DIR / "trash"

VENTANA_REINCIDENCIA_DIAS = 30


# ========= LOGGING =========
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"ml_labeler_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


# ========= UTILS =========
def conectar() -> sqlite3.Connection:
    if not DB_FILE.exists():
        log.error(f"No existe la DB: {DB_FILE}")
        sys.exit(1)
    conn = sqlite3.connect(str(DB_FILE), timeout=60.0)
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


# ========= LÓGICA PRINCIPAL =========
def calcular_labels(conn: sqlite3.Connection,
                     recalcular: bool = False) -> dict:
    """Calcula reiterado_30d para todas las OTs etiquetables."""

    if recalcular:
        log.info("Borrando labels existentes (--recalcular)...")
        conn.execute("DELETE FROM labels_reiterado")
        conn.commit()

    # Una OT es "etiquetable" cuando:
    #   - Tiene fecha_cierre válida
    #   - Tiene DNI válido (sino no podemos buscar reiterados del mismo cliente)
    #   - Pasaron al menos 30 días desde su cierre
    #   - No tiene label todavía
    sql_etiquetables = f"""
        SELECT
            ot.id_ot,
            ot.fecha_cierre,
            ot.numero_identificacion AS dni,
            ot.tipo_trabajo
        FROM ot_intervenciones ot
        LEFT JOIN labels_reiterado l ON ot.id_ot = l.id_ot
        WHERE l.id_ot IS NULL
          AND ot.fecha_cierre IS NOT NULL
          AND ot.fecha_cierre != ''
          AND ot.numero_identificacion IS NOT NULL
          AND ot.numero_identificacion != ''
          AND date(ot.fecha_cierre) <= date('now', '-{VENTANA_REINCIDENCIA_DIAS} days')
        ORDER BY ot.fecha_cierre
    """

    df_pend = pd.read_sql(sql_etiquetables, conn)
    log.info(f"OTs etiquetables (fecha_cierre + 30d <= hoy): {len(df_pend):,}")

    if len(df_pend) == 0:
        log.info("No hay OTs nuevas para etiquetar")
        return {"calculadas": 0, "con_reiterado": 0, "sin_reiterado": 0}

    # Para cada OT pendiente, buscar la PRIMERA OT del mismo cliente
    # cerrada después en la ventana de 30 días.
    # En vez de un loop con N queries, hacemos un solo query masivo:
    # cargamos a memoria un mapa DNI -> [(fecha, id_ot, tipo)] y resolvemos
    # cada OT contra ese mapa.

    log.info("Cargando histórico completo de OTs (para lookup)...")
    df_all = pd.read_sql("""
        SELECT id_ot, numero_identificacion AS dni,
               fecha_cierre, tipo_trabajo
        FROM ot_intervenciones
        WHERE numero_identificacion IS NOT NULL
          AND numero_identificacion != ''
          AND fecha_cierre IS NOT NULL
          AND fecha_cierre != ''
    """, conn)

    # Convertir fechas a datetime
    df_all["fecha_cierre"] = pd.to_datetime(df_all["fecha_cierre"],
                                              errors="coerce")
    df_all = df_all.dropna(subset=["fecha_cierre"])
    df_all = df_all.sort_values(["dni", "fecha_cierre"])

    df_pend["fecha_cierre"] = pd.to_datetime(df_pend["fecha_cierre"],
                                               errors="coerce")
    df_pend = df_pend.dropna(subset=["fecha_cierre"])

    log.info(f"Histórico total: {len(df_all):,} OTs con DNI válido")
    log.info(f"DNIs únicos: {df_all['dni'].nunique():,}")

    # Indexar por DNI para lookup rápido
    log.info("Indexando por DNI...")
    grupos = {dni: g for dni, g in df_all.groupby("dni")}

    # Procesar cada OT pendiente
    log.info(f"Calculando labels para {len(df_pend):,} OTs...")
    labels = []
    con_reit = 0
    sin_reit = 0
    avance = max(1, len(df_pend) // 10)

    ventana = pd.Timedelta(days=VENTANA_REINCIDENCIA_DIAS)

    for idx, (_, row) in enumerate(df_pend.iterrows(), 1):
        if idx % avance == 0:
            log.info(f"  Procesado {idx:,}/{len(df_pend):,} "
                     f"({100*idx/len(df_pend):.0f}%)")

        dni = row["dni"]
        fecha = row["fecha_cierre"]
        id_ot = row["id_ot"]

        grupo = grupos.get(dni)
        if grupo is None or len(grupo) <= 1:
            # No hay otras OTs de ese cliente
            labels.append({
                "id_ot": id_ot,
                "fecha_cierre_origen": row["fecha_cierre"].strftime("%Y-%m-%d"),
                "reiterado_30d": 0,
                "id_ot_reiterado": None,
                "fecha_reiterado": None,
                "dias_a_reiterado": None,
                "tipo_trabajo_reit": None,
            })
            sin_reit += 1
            continue

        # Buscar OTs futuras dentro de la ventana, EXCLUYENDO la propia
        mask = (
            (grupo["fecha_cierre"] > fecha) &
            (grupo["fecha_cierre"] <= fecha + ventana) &
            (grupo["id_ot"] != id_ot)
        )
        futuras = grupo[mask]

        if len(futuras) == 0:
            labels.append({
                "id_ot": id_ot,
                "fecha_cierre_origen": row["fecha_cierre"].strftime("%Y-%m-%d"),
                "reiterado_30d": 0,
                "id_ot_reiterado": None,
                "fecha_reiterado": None,
                "dias_a_reiterado": None,
                "tipo_trabajo_reit": None,
            })
            sin_reit += 1
        else:
            primera = futuras.iloc[0]
            dias = (primera["fecha_cierre"] - fecha).days
            labels.append({
                "id_ot": id_ot,
                "fecha_cierre_origen": row["fecha_cierre"].strftime("%Y-%m-%d"),
                "reiterado_30d": 1,
                "id_ot_reiterado": primera["id_ot"],
                "fecha_reiterado": primera["fecha_cierre"].strftime("%Y-%m-%d"),
                "dias_a_reiterado": int(dias),
                "tipo_trabajo_reit": primera["tipo_trabajo"],
            })
            con_reit += 1

    # Insertar en la DB en batch
    log.info(f"Insertando {len(labels):,} labels en la DB...")
    cur = conn.cursor()
    sql_insert = """
        INSERT INTO labels_reiterado
        (id_ot, fecha_cierre_origen, reiterado_30d, id_ot_reiterado,
         fecha_reiterado, dias_a_reiterado, tipo_trabajo_reit)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """
    for lbl in labels:
        cur.execute(sql_insert, (
            lbl["id_ot"],
            lbl["fecha_cierre_origen"],
            lbl["reiterado_30d"],
            lbl["id_ot_reiterado"],
            lbl["fecha_reiterado"],
            lbl["dias_a_reiterado"],
            lbl["tipo_trabajo_reit"],
        ))
    conn.commit()

    return {
        "calculadas": len(labels),
        "con_reiterado": con_reit,
        "sin_reiterado": sin_reit,
    }


# ========= INFO =========
def mostrar_info(conn: sqlite3.Connection) -> None:
    log.info("=" * 60)
    log.info("Estado de labels")
    log.info("=" * 60)

    n_total_ot = conn.execute(
        "SELECT COUNT(*) FROM ot_intervenciones"
    ).fetchone()[0]
    n_labels = conn.execute(
        "SELECT COUNT(*) FROM labels_reiterado"
    ).fetchone()[0]

    log.info(f"OTs totales:        {n_total_ot:,}")
    log.info(f"Labels calculados:  {n_labels:,}")

    if n_labels == 0:
        log.info("(Sin labels — corré sin --info para calcular)")
        return

    n_reit = conn.execute(
        "SELECT SUM(reiterado_30d) FROM labels_reiterado"
    ).fetchone()[0] or 0
    pct = 100.0 * n_reit / n_labels if n_labels else 0
    log.info(f"  → reiterados:     {n_reit:,} ({pct:.2f}%)")
    log.info(f"  → no reiterados:  {n_labels - n_reit:,} ({100-pct:.2f}%)")

    # Distribución de días al reiterado
    log.info("")
    log.info("Distribución de días al reiterado:")
    rows = conn.execute("""
        SELECT 
          CASE
            WHEN dias_a_reiterado <= 7 THEN '01-07 días'
            WHEN dias_a_reiterado <= 14 THEN '08-14 días'
            WHEN dias_a_reiterado <= 21 THEN '15-21 días'
            WHEN dias_a_reiterado <= 30 THEN '22-30 días'
          END AS rango,
          COUNT(*) AS n
        FROM labels_reiterado
        WHERE reiterado_30d = 1
        GROUP BY rango ORDER BY rango
    """).fetchall()
    for r in rows:
        log.info(f"  {r[0]}: {r[1]:,}")

    # Tasa por mes
    log.info("")
    log.info("Tasa por mes (de OTs etiquetadas):")
    rows = conn.execute("""
        SELECT 
          substr(fecha_cierre_origen, 1, 7) AS mes,
          COUNT(*) AS n,
          SUM(reiterado_30d) AS reit,
          ROUND(100.0 * SUM(reiterado_30d) / COUNT(*), 2) AS tasa
        FROM labels_reiterado
        GROUP BY mes ORDER BY mes
    """).fetchall()
    for r in rows:
        log.info(f"  {r[0]}: {r[1]:>5,} OTs  →  {r[2]:>4,} reit  ({r[3]}%)")

    # OTs sin label aún (recientes, dentro de los 30 días)
    log.info("")
    n_pendientes = conn.execute("""
        SELECT COUNT(*) FROM ot_intervenciones ot
        LEFT JOIN labels_reiterado l ON ot.id_ot = l.id_ot
        WHERE l.id_ot IS NULL
          AND ot.fecha_cierre IS NOT NULL
          AND ot.fecha_cierre != ''
          AND ot.numero_identificacion IS NOT NULL
          AND ot.numero_identificacion != ''
    """).fetchone()[0]
    log.info(f"OTs en ventana de espera (cerradas hace <30d): {n_pendientes:,}")
    log.info("(Estas se etiquetarán automáticamente cuando pasen los 30 días)")


# ========= MAIN =========
def main():
    parser = argparse.ArgumentParser(
        description="Calcula labels de reincidencia para el modelo"
    )
    parser.add_argument("--recalcular", action="store_true",
                        help="Borra labels existentes y recalcula todo")
    parser.add_argument("--info", action="store_true",
                        help="Solo muestra estado actual")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("ml_labeler — Cálculo de reiterado_30d")
    log.info(f"Ventana: {VENTANA_REINCIDENCIA_DIAS} días")
    log.info("=" * 60)

    conn = conectar()
    try:
        if args.info:
            mostrar_info(conn)
            return

        resultado = calcular_labels(conn, recalcular=args.recalcular)
        log.info("=" * 60)
        log.info("Resultados:")
        log.info(f"  Labels calculados: {resultado['calculadas']:,}")
        log.info(f"  Con reiterado:     {resultado['con_reiterado']:,}")
        log.info(f"  Sin reiterado:     {resultado['sin_reiterado']:,}")
        if resultado["calculadas"]:
            tasa = 100 * resultado["con_reiterado"] / resultado["calculadas"]
            log.info(f"  Tasa reiterados:   {tasa:.2f}%")
        log.info("=" * 60)

        mostrar_info(conn)

    finally:
        conn.close()


if __name__ == "__main__":
    main()
