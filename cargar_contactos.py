"""
cargar_contactos.py — Sincroniza tecnicos_contactos.xlsx → pipeline.db

Formato del Excel:
  tecnico             : "NOMBRE APELLIDO,CODIGO" (igual que en ot_intervenciones)
  telefono            : número WhatsApp en formato internacional (ej: 543816456700)
  mail                : mail del supervisor
  supervisor          : nombre del supervisor
  telefono_supervisor : número WhatsApp del supervisor

Uso:
    python cargar_contactos.py                  # carga/actualiza desde Excel
    python cargar_contactos.py --info           # muestra estado actual
    python cargar_contactos.py --habilitar XXX  # habilita WhatsApp para técnico
    python cargar_contactos.py --deshabilitar XXX
"""

import argparse
import logging
import sqlite3
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

# ========= CONFIG =========
DATOS_DIR = Path(
    r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos"
)
DB_FILE = Path(r"C:\Dx_db\pipeline.db")
EXCEL_CONTACTOS = DATOS_DIR / "tecnicos_contactos.xlsx"

SCRIPT_DIR = Path(__file__).resolve().parent
TRASH_DIR = SCRIPT_DIR / "trash"
TRASH_DIR.mkdir(exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"cargar_contactos_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


def conectar() -> sqlite3.Connection:
    if not DB_FILE.exists():
        log.error(f"No existe: {DB_FILE}")
        sys.exit(1)
    conn = sqlite3.connect(str(DB_FILE), timeout=60)
    conn.execute("PRAGMA journal_mode=WAL")

    # Crear tablas si no existen (idempotente)
    conn.executescript("""
        CREATE TABLE IF NOT EXISTS tecnicos_contactos (
            tecnico             TEXT PRIMARY KEY,
            nombre              TEXT,
            codigo              TEXT,
            telefono            TEXT,
            mail_supervisor     TEXT,
            supervisor          TEXT,
            telefono_supervisor TEXT,
            whatsapp_habilitado INTEGER DEFAULT 1,
            updated_at          TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS ont_excluidas (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            serial_number   TEXT NOT NULL,
            supervisor      TEXT,
            tecnico         TEXT,
            id_ot           TEXT,
            motivo          TEXT,
            fecha_exclusion TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            excluido_por    TEXT
        );

        CREATE TABLE IF NOT EXISTS pipeline_estado (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            corrida_id   TEXT,
            etapa        INTEGER,
            etapa_nombre TEXT,
            estado       TEXT,
            mensaje      TEXT,
            inicio       TIMESTAMP,
            fin          TIMESTAMP,
            duracion_seg REAL
        );

        CREATE TABLE IF NOT EXISTS ml_readiness (
            id                INTEGER PRIMARY KEY,
            fecha             TIMESTAMP,
            listo             INTEGER,
            pct_completado    INTEGER,
            dias_tau          INTEGER,
            positivos_con_tau INTEGER,
            ots_con_rxont     INTEGER,
            mensaje           TEXT
        );

        CREATE TABLE IF NOT EXISTS notificaciones_enviadas (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            id_ot        TEXT,
            canal        TEXT,
            destinatario TEXT,
            estado       TEXT,
            fecha_envio  TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    conn.commit()
    return conn


def cargar_excel() -> pd.DataFrame:
    if not EXCEL_CONTACTOS.exists():
        log.error(f"No existe: {EXCEL_CONTACTOS}")
        log.error("Creá el archivo con columnas: tecnico, telefono, mail, "
                  "supervisor, telefono_supervisor")
        sys.exit(1)

    df = pd.read_excel(EXCEL_CONTACTOS, dtype=str)
    df.columns = [c.strip().lower() for c in df.columns]

    # Validar columnas mínimas
    requeridas = {"tecnico", "telefono", "supervisor"}
    faltantes = requeridas - set(df.columns)
    if faltantes:
        log.error(f"Faltan columnas en el Excel: {faltantes}")
        sys.exit(1)

    # Limpiar
    df = df.dropna(subset=["tecnico", "telefono"])
    df["tecnico"] = df["tecnico"].str.strip()
    df["telefono"] = df["telefono"].str.strip().str.replace(r"\D", "", regex=True)
    df["supervisor"] = df.get("supervisor", pd.Series(dtype=str)).str.strip()
    df["mail_supervisor"] = df.get("mail", pd.Series(dtype=str)).str.strip()
    df["telefono_supervisor"] = df.get(
        "telefono_supervisor", pd.Series(dtype=str)
    ).str.strip().str.replace(r"\D", "", regex=True)

    # Separar nombre y código del técnico
    # Formato: "NOMBRE APELLIDO,CODIGO"
    df["nombre"] = df["tecnico"].str.split(",").str[0].str.strip()
    df["codigo"] = df["tecnico"].str.split(",").str[1].str.strip()

    log.info(f"Excel leído: {len(df)} técnicos")
    return df


def sincronizar(conn: sqlite3.Connection, df: pd.DataFrame) -> dict:
    cur = conn.cursor()
    insertados = actualizados = sin_ot = 0

    for _, row in df.iterrows():
        tecnico = row["tecnico"]
        telefono = row.get("telefono", "")
        nombre = row.get("nombre", "")
        codigo = row.get("codigo", "")
        supervisor = row.get("supervisor", "")
        mail_sup = row.get("mail_supervisor", "")
        tel_sup = row.get("telefono_supervisor", "")

        # Verificar que el técnico existe en OTs
        existe_ot = cur.execute(
            "SELECT 1 FROM ot_intervenciones WHERE tecnico = ? LIMIT 1",
            (tecnico,)
        ).fetchone()

        if not existe_ot:
            log.warning(f"  Técnico no encontrado en OTs: '{tecnico}' — igual lo cargo")
            sin_ot += 1

        # Validar teléfono
        if not telefono or len(telefono) < 10:
            log.warning(f"  Teléfono inválido para '{nombre}': '{telefono}'")

        # Upsert
        existe = cur.execute(
            "SELECT 1 FROM tecnicos_contactos WHERE tecnico = ?", (tecnico,)
        ).fetchone()

        if existe:
            cur.execute("""
                UPDATE tecnicos_contactos SET
                    nombre = ?, codigo = ?, telefono = ?,
                    mail_supervisor = ?, supervisor = ?,
                    telefono_supervisor = ?, updated_at = ?
                WHERE tecnico = ?
            """, (nombre, codigo, telefono, mail_sup, supervisor,
                  tel_sup, datetime.now().isoformat(), tecnico))
            actualizados += 1
        else:
            cur.execute("""
                INSERT INTO tecnicos_contactos
                (tecnico, nombre, codigo, telefono, mail_supervisor,
                 supervisor, telefono_supervisor, whatsapp_habilitado, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?)
            """, (tecnico, nombre, codigo, telefono, mail_sup,
                  supervisor, tel_sup, datetime.now().isoformat()))
            insertados += 1

    conn.commit()
    return {"insertados": insertados, "actualizados": actualizados, "sin_ot": sin_ot}


def mostrar_info(conn: sqlite3.Connection):
    log.info("=" * 60)
    log.info("Estado de tecnicos_contactos")
    log.info("=" * 60)

    total = conn.execute("SELECT COUNT(*) FROM tecnicos_contactos").fetchone()[0]
    hab = conn.execute(
        "SELECT COUNT(*) FROM tecnicos_contactos WHERE whatsapp_habilitado=1"
    ).fetchone()[0]
    sin_tel = conn.execute(
        "SELECT COUNT(*) FROM tecnicos_contactos WHERE telefono IS NULL OR telefono=''"
    ).fetchone()[0]

    log.info(f"  Total técnicos:         {total}")
    log.info(f"  Con WhatsApp habilitado: {hab}")
    log.info(f"  Sin teléfono:           {sin_tel}")

    log.info("\n  Por supervisor:")
    rows = conn.execute("""
        SELECT supervisor, COUNT(*) as n,
               SUM(whatsapp_habilitado) as hab
        FROM tecnicos_contactos
        GROUP BY supervisor
        ORDER BY supervisor
    """).fetchall()
    for r in rows:
        log.info(f"    {r[0]}: {r[1]} técnicos ({r[2]} con WhatsApp)")

    log.info("\n  Detalle:")
    rows = conn.execute("""
        SELECT nombre, codigo, telefono, supervisor, whatsapp_habilitado
        FROM tecnicos_contactos
        ORDER BY supervisor, nombre
    """).fetchall()
    for r in rows:
        estado = "✅" if r[4] else "❌"
        log.info(f"    {estado} {r[0]} ({r[1]}) — {r[2]} — {r[3]}")


def set_habilitado(conn: sqlite3.Connection, tecnico_partial: str, valor: int):
    """Habilita o deshabilita WhatsApp para un técnico (búsqueda parcial)."""
    rows = conn.execute("""
        SELECT tecnico, nombre FROM tecnicos_contactos
        WHERE nombre LIKE ? OR tecnico LIKE ?
    """, (f"%{tecnico_partial.upper()}%", f"%{tecnico_partial.upper()}%")).fetchall()

    if not rows:
        log.error(f"No se encontró técnico con '{tecnico_partial}'")
        return

    if len(rows) > 1:
        log.warning(f"Múltiples coincidencias — especificá más:")
        for r in rows:
            log.warning(f"  '{r[0]}' ({r[1]})")
        return

    tecnico, nombre = rows[0]
    conn.execute(
        "UPDATE tecnicos_contactos SET whatsapp_habilitado=? WHERE tecnico=?",
        (valor, tecnico)
    )
    conn.commit()
    estado = "habilitado" if valor else "deshabilitado"
    log.info(f"✅ WhatsApp {estado} para: {nombre}")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--info", action="store_true")
    parser.add_argument("--habilitar", type=str, default=None)
    parser.add_argument("--deshabilitar", type=str, default=None)
    args = parser.parse_args()

    conn = conectar()

    if args.info:
        mostrar_info(conn)
        conn.close()
        return

    if args.habilitar:
        set_habilitado(conn, args.habilitar, 1)
        conn.close()
        return

    if args.deshabilitar:
        set_habilitado(conn, args.deshabilitar, 0)
        conn.close()
        return

    # Carga normal
    log.info("=" * 60)
    log.info("Carga de contactos de técnicos")
    log.info("=" * 60)

    df = cargar_excel()
    resultado = sincronizar(conn, df)

    log.info("=" * 60)
    log.info(f"Insertados:  {resultado['insertados']}")
    log.info(f"Actualizados: {resultado['actualizados']}")
    if resultado["sin_ot"] > 0:
        log.info(f"Sin OT en DB: {resultado['sin_ot']} (cargados igual)")
    log.info("=" * 60)

    mostrar_info(conn)
    conn.close()


if __name__ == "__main__":
    main()
