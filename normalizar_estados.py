#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
normalizar_estados.py — Normalización canónica de estados TAU en pipeline.db
Versión 1.0 — Mayo 2026

Problema que resuelve:
  OLTs Nokia no reportan estado → TAU guarda DESCONOCIDO/UNKNOW.
  El rx_ont SÍ viene correcto. Este script reclasifica por potencia óptica.

  NULL en estado_servicio → OK (TAU solo marca las problemáticas)

Umbrales oficiales TAU:
  rx_ont >= -24.5 dBm        → OK (señal buena)
  -24.5 > rx_ont >= -30 dBm  → REDUCED_ROBUSTNESS (degradación óptica)
  rx_ont < -30 dBm           → INTERRUPTED (sin potencia)
  rx_ont es NULL              → DESCONOCIDO se mantiene (indeterminado)

Uso:
  Standalone:       python normalizar_estados.py
  Desde otro script: from normalizar_estados import normalizar_tau_lecturas

Idempotente: correr N veces da el mismo resultado.
"""

import logging
import sqlite3
import sys
from pathlib import Path

log = logging.getLogger("normalizar_estados")

# ── Umbrales oficiales TAU ────────────────────────────────────────
RX_MARGINAL = -24.5    # umbral REDUCED_ROBUSTNESS (rx < -24.5 + BIP < 100)
RX_SIN_POTENCIA = -30.0  # sin potencia = efectivamente INTERRUPTED

# ── Ruta default ──────────────────────────────────────────────────
DB_PATH_DEFAULT = Path(r"C:\Dx_db\pipeline.db")


def normalizar_tau_lecturas(conn=None, db_path=None, cerrar_conn=False):
    """
    Normaliza estado_servicio en tau_lecturas.
    Se puede llamar con una conexión existente o una ruta a la DB.

    Retorna dict con conteos de cambios.
    """
    if conn is None:
        ruta = db_path or DB_PATH_DEFAULT
        if not Path(ruta).exists():
            log.error(f"❌ No existe DB en {ruta}")
            return {"error": str(ruta)}
        conn = sqlite3.connect(str(ruta), timeout=30)
        cerrar_conn = True

    cursor = conn.cursor()
    resultado = {
        "null_a_ok": 0,
        "desc_a_ok": 0,
        "desc_a_reduced": 0,
        "desc_a_interrupted": 0,
        "desc_sin_rx": 0,
        "total_modificados": 0,
    }

    # ── Paso 1: NULL → OK ──────────────────────────────────────────
    cursor.execute("""
        UPDATE tau_lecturas
        SET estado_servicio = 'OK'
        WHERE estado_servicio IS NULL
    """)
    resultado["null_a_ok"] = cursor.rowcount

    # ── Paso 2: DESCONOCIDO/UNKNOW con rx_ont → estado real ───────
    # rx >= -24.5 → OK
    cursor.execute("""
        UPDATE tau_lecturas
        SET estado_servicio = 'OK'
        WHERE estado_servicio IN ('DESCONOCIDO', 'UNKNOW')
          AND rx_ont IS NOT NULL
          AND CAST(rx_ont AS REAL) >= ?
    """, (RX_MARGINAL,))
    resultado["desc_a_ok"] = cursor.rowcount

    # -24.5 > rx >= -30 → REDUCED_ROBUSTNESS
    cursor.execute("""
        UPDATE tau_lecturas
        SET estado_servicio = 'REDUCED_ROBUSTNESS'
        WHERE estado_servicio IN ('DESCONOCIDO', 'UNKNOW')
          AND rx_ont IS NOT NULL
          AND CAST(rx_ont AS REAL) < ?
          AND CAST(rx_ont AS REAL) >= ?
    """, (RX_MARGINAL, RX_SIN_POTENCIA))
    resultado["desc_a_reduced"] = cursor.rowcount

    # rx < -30 → INTERRUPTED
    cursor.execute("""
        UPDATE tau_lecturas
        SET estado_servicio = 'INTERRUPTED'
        WHERE estado_servicio IN ('DESCONOCIDO', 'UNKNOW')
          AND rx_ont IS NOT NULL
          AND CAST(rx_ont AS REAL) < ?
    """, (RX_SIN_POTENCIA,))
    resultado["desc_a_interrupted"] = cursor.rowcount

    # Contar los que quedaron como DESCONOCIDO (sin rx_ont)
    cursor.execute("""
        SELECT COUNT(*) FROM tau_lecturas
        WHERE estado_servicio IN ('DESCONOCIDO', 'UNKNOW')
    """)
    resultado["desc_sin_rx"] = cursor.fetchone()[0]

    conn.commit()

    resultado["total_modificados"] = (
        resultado["null_a_ok"]
        + resultado["desc_a_ok"]
        + resultado["desc_a_reduced"]
        + resultado["desc_a_interrupted"]
    )

    if cerrar_conn:
        conn.close()

    return resultado


def main():
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)-7s | %(message)s",
        datefmt="%H:%M:%S",
    )

    log.info("═" * 60)
    log.info("NORMALIZACIÓN DE ESTADOS TAU")
    log.info("═" * 60)

    # Verificar estado ANTES
    conn = sqlite3.connect(str(DB_PATH_DEFAULT), timeout=30)
    cursor = conn.cursor()

    log.info("Estado ANTES:")
    rows = cursor.execute("""
        SELECT estado_servicio, COUNT(*)
        FROM tau_lecturas
        GROUP BY estado_servicio
        ORDER BY COUNT(*) DESC
    """).fetchall()
    for estado, n in rows:
        log.info(f"   {estado or 'NULL':25s} → {n:,}")

    # Normalizar
    r = normalizar_tau_lecturas(conn=conn)

    # Verificar estado DESPUÉS
    log.info("")
    log.info("Cambios aplicados:")
    log.info(f"   NULL → OK:                  {r['null_a_ok']:,}")
    log.info(f"   DESCONOCIDO/UNKNOW → OK:    {r['desc_a_ok']:,}")
    log.info(f"   DESCONOCIDO/UNKNOW → REDUCED_ROBUSTNESS: {r['desc_a_reduced']:,}")
    log.info(f"   DESCONOCIDO/UNKNOW → INTERRUPTED:        {r['desc_a_interrupted']:,}")
    log.info(f"   DESCONOCIDO/UNKNOW sin rx (indeterminados): {r['desc_sin_rx']:,}")
    log.info(f"   Total modificados:          {r['total_modificados']:,}")

    log.info("")
    log.info("Estado DESPUÉS:")
    rows = cursor.execute("""
        SELECT estado_servicio, COUNT(*)
        FROM tau_lecturas
        GROUP BY estado_servicio
        ORDER BY COUNT(*) DESC
    """).fetchall()
    for estado, n in rows:
        log.info(f"   {estado or 'NULL':25s} → {n:,}")

    conn.close()
    log.info("")
    log.info("✅ Normalización completada")


if __name__ == "__main__":
    main()
