"""
db_init.py — Inicializa la base de datos SQLite del pipeline.

Crea el schema completo con todas las tablas, índices y vistas necesarias
para el sistema predictivo. Idempotente: se puede correr múltiples veces sin
problema, solo crea lo que falta.

Uso:
    python db_init.py             # crea/actualiza el schema
    python db_init.py --reset     # BORRA TODO y recrea (pide confirmación)
    python db_init.py --info      # muestra estado actual de la DB
"""

import argparse
import logging
import sqlite3
import sys
from datetime import datetime
from pathlib import Path


# ========= CONFIG =========
DB_DIR = Path(r"C:\Dx_db")
DB_FILE = DB_DIR / "pipeline.db"

SCRIPT_DIR = Path(__file__).resolve().parent
TRASH_DIR = SCRIPT_DIR / "trash"


# ========= LOGGING =========
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"db_init_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


# ========= SCHEMA =========
# Cada bloque DDL es independiente y idempotente (CREATE IF NOT EXISTS).
# El orden importa: primero tablas, después índices, después vistas.

SCHEMA_TABLAS = [
    # =================================================================
    # 1. Universo de OTs cerradas (snapshot histórico acumulado)
    # =================================================================
    """
    CREATE TABLE IF NOT EXISTS ot_intervenciones (
        id_ot               TEXT PRIMARY KEY,
        codcaso             TEXT,
        appointmentnumber   TEXT,
        periodo             TEXT,
        fecha_cierre        DATE,
        base_red            TEXT,
        supervisor          TEXT,
        tecnico             TEXT,
        tipo_trabajo        TEXT,
        motivo_bloqueo      TEXT,
        clasificacion_ot    TEXT,
        numero_identificacion TEXT,
        telef_contacto      TEXT,
        calle               TEXT,
        localidad           TEXT,
        equipos             TEXT,
        serial_number       TEXT,
        -- Señal histórica del PAF (Power BI)
        pod_nacimiento      REAL,
        pod1d               REAL,
        pod2d               REAL,
        pod3d               REAL,
        pod4d               REAL,
        pod5d               REAL,
        pod6d               REAL,
        pod7d               REAL,
        pod14d              REAL,
        pod21d              REAL,
        pod28d              REAL,
        -- Trazabilidad
        fuente_carga        TEXT,
        fecha_carga         TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """,

    # =================================================================
    # 2. Lecturas de TAU (estado del servicio en distintos momentos)
    # =================================================================
    """
    CREATE TABLE IF NOT EXISTS tau_lecturas (
        id_lectura          INTEGER PRIMARY KEY AUTOINCREMENT,
        id_ot               TEXT NOT NULL,
        serial_number       TEXT,
        fecha_consulta      TIMESTAMP NOT NULL,
        estado_servicio     TEXT,
        estado_tau_raw      TEXT,
        rx_ont              REAL,
        olt                 TEXT,
        slot                INTEGER,
        port                INTEGER,
        last_up_time        TIMESTAMP,
        last_dn_time        TIMESTAMP,
        down_cause          TEXT,
        distance            REAL,
        equipment_type      TEXT,
        caidas_total        INTEGER,
        ultima_caida_inicio TIMESTAMP,
        ultima_caida_fin    TIMESTAMP,
        ultima_caida_durac  TEXT,
        FOREIGN KEY (id_ot) REFERENCES ot_intervenciones(id_ot)
    )
    """,

    # =================================================================
    # 3. Feature store — features calculadas por OT para el modelo
    # =================================================================
    """
    CREATE TABLE IF NOT EXISTS features_ot (
        id_ot               TEXT PRIMARY KEY,
        fecha_cierre        DATE NOT NULL,
        -- Cliente
        cli_n_ots_30d       INTEGER,
        cli_n_ots_60d       INTEGER,
        cli_n_ots_90d       INTEGER,
        cli_dias_desde_ult_ot REAL,
        cli_n_reiterados_hist INTEGER,
        cli_es_recurrente   INTEGER,  -- 0/1
        -- Técnico (CRÍTICO: calculadas excluyendo la propia OT)
        tec_n_ots_7d        INTEGER,
        tec_n_ots_30d       INTEGER,
        tec_n_ots_60d       INTEGER,
        tec_ratio_reit_7d   REAL,
        tec_ratio_reit_30d  REAL,
        tec_ratio_reit_60d  REAL,
        tec_drift_30v60     REAL,    -- ratio_30d - ratio_60d (deterioro)
        tec_dias_activo     INTEGER,
        -- Supervisor
        sup_ratio_reit_30d  REAL,
        sup_n_tecnicos_act  INTEGER,
        -- Red — del PAF (señal histórica)
        red_pod_nacimiento  REAL,
        red_pod_actual      REAL,    -- pod1d
        red_caida_pod_7d    REAL,    -- pod1d - pod7d (delta señal)
        red_caida_pod_28d   REAL,    -- pod1d - pod28d
        red_pod_volatilidad REAL,    -- desv. estándar de pod1-pod7
        -- Red — de TAU (al momento de la OT, si existe)
        red_estado_tau      TEXT,
        red_rx_ont          REAL,    -- potencia online de TAU
        red_caida_inmediata REAL,    -- pod1d - rx_ont (caída entre ayer y ahora)
        red_caidas_30d      INTEGER,
        red_dias_desde_caida REAL,
        -- Trabajo
        trab_tipo           TEXT,
        trab_clasificacion  TEXT,
        -- Meta
        modelo_version      TEXT,    -- versión del feature engineering
        fecha_calc          TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (id_ot) REFERENCES ot_intervenciones(id_ot)
    )
    """,

    # =================================================================
    # 4. Labels — outcome real conocido (calculado mirando OTs futuras)
    # =================================================================
    """
    CREATE TABLE IF NOT EXISTS labels_reiterado (
        id_ot               TEXT PRIMARY KEY,
        fecha_cierre_origen DATE NOT NULL,
        reiterado_30d       INTEGER NOT NULL,  -- 0 o 1
        id_ot_reiterado     TEXT,
        fecha_reiterado     DATE,
        dias_a_reiterado    INTEGER,
        tipo_trabajo_reit   TEXT,
        fecha_calculado     TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (id_ot) REFERENCES ot_intervenciones(id_ot)
    )
    """,

    # =================================================================
    # 5. Predicciones del modelo (versionadas)
    # =================================================================
    """
    CREATE TABLE IF NOT EXISTS predicciones (
        id_pred             INTEGER PRIMARY KEY AUTOINCREMENT,
        id_ot               TEXT NOT NULL,
        fecha_pred          TIMESTAMP NOT NULL,
        modelo_version      TEXT NOT NULL,
        prob_reincidencia   REAL NOT NULL,
        riesgo_categoria    TEXT NOT NULL,    -- BAJO / MEDIO / ALTO
        decision            TEXT NOT NULL,    -- IGNORAR / SEGUIR / NOTIFICAR
        threshold_alto      REAL,
        threshold_medio     REAL,
        features_snapshot   TEXT,             -- JSON con features del momento
        FOREIGN KEY (id_ot) REFERENCES ot_intervenciones(id_ot)
    )
    """,

    # =================================================================
    # 6. Feedback — outcome real para cerrar el ciclo
    # =================================================================
    """
    CREATE TABLE IF NOT EXISTS feedback_predicciones (
        id_pred             INTEGER PRIMARY KEY,
        fecha_feedback      TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        hubo_reiterado      INTEGER NOT NULL,
        accion_tomada       TEXT,
        notas               TEXT,
        FOREIGN KEY (id_pred) REFERENCES predicciones(id_pred)
    )
    """,

    # =================================================================
    # 7. Notificaciones enviadas (reemplaza el JSON actual)
    # =================================================================
    """
    CREATE TABLE IF NOT EXISTS notificaciones_enviadas (
        id_notif            INTEGER PRIMARY KEY AUTOINCREMENT,
        id_ot               TEXT NOT NULL,
        codcaso             TEXT,
        serial_number       TEXT,
        tecnico             TEXT,
        canal               TEXT,             -- WHATSAPP / MAIL_SUPERVISOR
        fecha_notif         TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY (id_ot) REFERENCES ot_intervenciones(id_ot)
    )
    """,

    # =================================================================
    # 8. Versiones del modelo (registro de cada entrenamiento)
    # =================================================================
    """
    CREATE TABLE IF NOT EXISTS modelo_versiones (
        modelo_version      TEXT PRIMARY KEY,
        fecha_entrenamiento TIMESTAMP NOT NULL,
        n_muestras_train    INTEGER,
        n_muestras_val      INTEGER,
        pr_auc              REAL,
        roc_auc             REAL,
        precision_top10     REAL,
        recall_top10        REAL,
        threshold_alto      REAL,
        threshold_medio     REAL,
        ruta_pkl            TEXT,
        notas               TEXT
    )
    """,

    # =================================================================
    # 9. Intervenciones del supervisor (acompañamientos en campo)
    # Cierra el loop: pipeline detecta → supervisor interviene → sistema
    # mide si funcionó. Permite separar aptitud de actitud.
    # =================================================================
    """
    CREATE TABLE IF NOT EXISTS intervenciones_supervisor (
        id                  INTEGER PRIMARY KEY AUTOINCREMENT,
        tecnico             TEXT NOT NULL,
        supervisor          TEXT NOT NULL,
        fecha               DATE NOT NULL,          -- fecha del acompañamiento
        tipo                TEXT NOT NULL,           -- acompañamiento | capacitacion | llamado | observacion
        motivo              TEXT,                    -- qué disparó la intervención (texto libre)
        areas_trabajadas    TEXT,                    -- JSON array de categorías trabajadas
        codcasos_ref        TEXT,                    -- JSON array de OTs relacionadas (Flujo A), null si Flujo B
        serial_ref          TEXT,                    -- serial de la ONT (Flujo B), null si Flujo A
        corrida_ref         TEXT,                    -- corrida TAU de referencia (para medir delta antes/después)
        observacion         TEXT,                    -- texto libre opcional, contexto adicional
        calificacion        INTEGER CHECK (calificacion BETWEEN 1 AND 5),
                                                    -- 1=no quiso mejorar, 5=cambio inmediato y sostenido
        -- Campos calculados por perfilador (post-intervención)
        tasa_pre_30d        REAL,                   -- tasa de falla 30d ANTES de la intervención
        tasa_post_30d       REAL,                   -- tasa de falla 30d DESPUÉS (se llena a T+30)
        delta_tasa          REAL,                   -- tasa_post - tasa_pre (negativo = mejoró)
        impacto_evaluado    INTEGER DEFAULT 0,      -- 1 cuando perfilador calculó el delta
        -- Trazabilidad
        registrado_por      TEXT,                   -- supervisor que registra
        fecha_registro      TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )
    """,
]


# Índices — críticos para que las queries con ventanas móviles sean rápidas
SCHEMA_INDICES = [
    # ot_intervenciones: las queries del feature engineering filtran muchísimo
    # por DNI + fecha (cliente) y técnico + fecha
    "CREATE INDEX IF NOT EXISTS ix_ot_dni_fecha "
    "ON ot_intervenciones(numero_identificacion, fecha_cierre)",
    "CREATE INDEX IF NOT EXISTS ix_ot_tecnico_fecha "
    "ON ot_intervenciones(tecnico, fecha_cierre)",
    "CREATE INDEX IF NOT EXISTS ix_ot_supervisor_fecha "
    "ON ot_intervenciones(supervisor, fecha_cierre)",
    "CREATE INDEX IF NOT EXISTS ix_ot_serial "
    "ON ot_intervenciones(serial_number)",
    "CREATE INDEX IF NOT EXISTS ix_ot_fecha_cierre "
    "ON ot_intervenciones(fecha_cierre)",

    # tau_lecturas: lookup por id_ot y por serial+fecha
    "CREATE INDEX IF NOT EXISTS ix_tau_id_ot "
    "ON tau_lecturas(id_ot)",
    "CREATE INDEX IF NOT EXISTS ix_tau_serial_fecha "
    "ON tau_lecturas(serial_number, fecha_consulta)",

    # features_ot
    "CREATE INDEX IF NOT EXISTS ix_feat_fecha "
    "ON features_ot(fecha_cierre)",
    "CREATE INDEX IF NOT EXISTS ix_feat_modelo "
    "ON features_ot(modelo_version)",

    # labels
    "CREATE INDEX IF NOT EXISTS ix_lab_fecha "
    "ON labels_reiterado(fecha_cierre_origen)",
    "CREATE INDEX IF NOT EXISTS ix_lab_reit "
    "ON labels_reiterado(reiterado_30d)",

    # predicciones
    "CREATE INDEX IF NOT EXISTS ix_pred_id_ot "
    "ON predicciones(id_ot)",
    "CREATE INDEX IF NOT EXISTS ix_pred_fecha "
    "ON predicciones(fecha_pred)",
    "CREATE INDEX IF NOT EXISTS ix_pred_modelo "
    "ON predicciones(modelo_version)",
    "CREATE INDEX IF NOT EXISTS ix_pred_riesgo "
    "ON predicciones(riesgo_categoria)",

    # notificaciones
    "CREATE INDEX IF NOT EXISTS ix_notif_id_ot "
    "ON notificaciones_enviadas(id_ot)",
    "CREATE INDEX IF NOT EXISTS ix_notif_codcaso "
    "ON notificaciones_enviadas(codcaso)",

    # intervenciones_supervisor: lookup por técnico+fecha para medir impacto
    "CREATE INDEX IF NOT EXISTS ix_interv_tecnico_fecha "
    "ON intervenciones_supervisor(tecnico, fecha)",
    "CREATE INDEX IF NOT EXISTS ix_interv_supervisor "
    "ON intervenciones_supervisor(supervisor)",
    "CREATE INDEX IF NOT EXISTS ix_interv_impacto "
    "ON intervenciones_supervisor(impacto_evaluado)",
]


# Vistas — facilitan queries frecuentes sin escribir SQL crudo
SCHEMA_VISTAS = [
    # Vista 1: dataset completo de entrenamiento (features + label)
    """
    CREATE VIEW IF NOT EXISTS v_training_dataset AS
    SELECT
        f.*,
        l.reiterado_30d,
        l.dias_a_reiterado
    FROM features_ot f
    INNER JOIN labels_reiterado l ON f.id_ot = l.id_ot
    """,

    # Vista 2: performance del modelo (predicción vs realidad)
    """
    CREATE VIEW IF NOT EXISTS v_modelo_performance AS
    SELECT
        p.modelo_version,
        p.fecha_pred,
        p.id_ot,
        p.prob_reincidencia,
        p.riesgo_categoria,
        p.decision,
        f.hubo_reiterado AS realidad,
        f.accion_tomada
    FROM predicciones p
    LEFT JOIN feedback_predicciones f ON p.id_pred = f.id_pred
    """,

    # Vista 3: estado actual de OTs sin label aún (las recientes)
    """
    CREATE VIEW IF NOT EXISTS v_ots_pendientes_label AS
    SELECT
        ot.id_ot,
        ot.fecha_cierre,
        ot.tecnico,
        ot.supervisor,
        CAST(julianday('now') - julianday(ot.fecha_cierre) AS INTEGER) AS dias_desde_cierre
    FROM ot_intervenciones ot
    LEFT JOIN labels_reiterado l ON ot.id_ot = l.id_ot
    WHERE l.id_ot IS NULL
      AND date(ot.fecha_cierre) >= date('now', '-90 days')
    """,

    # Vista 4: ranking de técnicos (último mes) — útil para alertas
    """
    CREATE VIEW IF NOT EXISTS v_ranking_tecnicos_30d AS
    SELECT
        ot.tecnico,
        ot.supervisor,
        COUNT(*) AS n_ots,
        SUM(COALESCE(l.reiterado_30d, 0)) AS n_reiterados,
        ROUND(100.0 * SUM(COALESCE(l.reiterado_30d, 0)) / COUNT(*), 2)
            AS ratio_reiterados_pct
    FROM ot_intervenciones ot
    LEFT JOIN labels_reiterado l ON ot.id_ot = l.id_ot
    WHERE date(ot.fecha_cierre) >= date('now', '-30 days')
      AND ot.tecnico IS NOT NULL
    GROUP BY ot.tecnico, ot.supervisor
    HAVING COUNT(*) >= 3
    ORDER BY ratio_reiterados_pct DESC, n_ots DESC
    """,
]


# ========= FUNCIONES =========
def conectar() -> sqlite3.Connection:
    """Abre conexión con configuración óptima para SQLite en Windows."""
    DB_DIR.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(DB_FILE), timeout=30.0)
    # WAL mejora concurrencia (varias lecturas + 1 escritura simultáneas)
    conn.execute("PRAGMA journal_mode = WAL")
    # Foreign keys ON (no es default en SQLite, sí o sí lo queremos)
    conn.execute("PRAGMA foreign_keys = ON")
    # Sincronización balanceada (rápido pero seguro)
    conn.execute("PRAGMA synchronous = NORMAL")
    return conn


def crear_schema(conn: sqlite3.Connection) -> dict:
    """Ejecuta todo el DDL. Devuelve diccionario con conteos."""
    contadores = {"tablas": 0, "indices": 0, "vistas": 0}

    log.info("Creando tablas...")
    for ddl in SCHEMA_TABLAS:
        nombre = ddl.split("EXISTS ")[1].split("(")[0].strip()
        try:
            conn.execute(ddl)
            log.info(f"  OK: {nombre}")
            contadores["tablas"] += 1
        except Exception as e:
            log.error(f"  FAIL {nombre}: {e}")
            raise

    log.info("Creando índices...")
    for ddl in SCHEMA_INDICES:
        nombre = ddl.split("EXISTS ")[1].split(" ON")[0].strip()
        try:
            conn.execute(ddl)
            contadores["indices"] += 1
        except Exception as e:
            log.error(f"  FAIL {nombre}: {e}")
            raise
    log.info(f"  {contadores['indices']} índices OK")

    log.info("Creando vistas...")
    for ddl in SCHEMA_VISTAS:
        nombre = ddl.split("EXISTS ")[1].split(" AS")[0].strip()
        try:
            conn.execute(ddl)
            log.info(f"  OK: {nombre}")
            contadores["vistas"] += 1
        except Exception as e:
            log.error(f"  FAIL {nombre}: {e}")
            raise

    conn.commit()
    return contadores


# ========= MIGRACIONES =========
# Lista de columnas que pueden faltar en DBs existentes y deben agregarse.
# Formato: (tabla, columna, tipo_sql)
# Para agregar una nueva migración: tirar una entrada acá. La función
# migrar_schema() corre ALTER TABLE solo si la columna NO existe.
MIGRACIONES_COLUMNAS = [
    # Agregada en abril 2026: caída entre PAF (ayer) y TAU (online)
    ("features_ot", "red_caida_inmediata", "REAL"),
]


def migrar_schema(conn: sqlite3.Connection) -> dict:
    """Aplica migraciones suaves: agrega columnas que faltan en tablas
    existentes sin recrearlas (preserva datos).

    SQLite no soporta 'ALTER TABLE ... ADD COLUMN IF NOT EXISTS' nativo,
    así que verificamos manualmente con PRAGMA table_info.
    """
    contadores = {"agregadas": 0, "ya_existian": 0, "sin_tabla": 0}

    log.info("Aplicando migraciones de schema...")
    for tabla, columna, tipo in MIGRACIONES_COLUMNAS:
        # ¿Existe la tabla?
        existe = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name=?",
            (tabla,)
        ).fetchone()
        if not existe:
            log.info(f"  Tabla {tabla} no existe — la creará crear_schema")
            contadores["sin_tabla"] += 1
            continue

        # ¿Existe la columna?
        cols_existentes = [
            r[1] for r in conn.execute(f"PRAGMA table_info({tabla})").fetchall()
        ]
        if columna in cols_existentes:
            contadores["ya_existian"] += 1
            continue

        # Agregar columna
        try:
            conn.execute(f"ALTER TABLE {tabla} ADD COLUMN {columna} {tipo}")
            log.info(f"  + {tabla}.{columna} ({tipo})")
            contadores["agregadas"] += 1
        except Exception as e:
            log.error(f"  FAIL {tabla}.{columna}: {e}")
            raise

    if contadores["agregadas"] == 0 and contadores["ya_existian"] > 0:
        log.info(f"  Schema al día ({contadores['ya_existian']} columnas ya existían)")

    conn.commit()
    return contadores


def info_db(conn: sqlite3.Connection) -> None:
    """Imprime estado actual de la DB."""
    log.info("=" * 60)
    log.info(f"Base: {DB_FILE}")
    if DB_FILE.exists():
        log.info(f"Tamaño: {DB_FILE.stat().st_size / 1024:.1f} KB")
        mtime = datetime.fromtimestamp(DB_FILE.stat().st_mtime)
        log.info(f"Última modificación: {mtime:%Y-%m-%d %H:%M:%S}")
    log.info("=" * 60)

    # Tablas con conteo de filas
    cur = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table' "
        "AND name NOT LIKE 'sqlite_%' ORDER BY name"
    )
    tablas = [r[0] for r in cur.fetchall()]
    if not tablas:
        log.info("(Base vacía — sin tablas)")
        return

    log.info("Tablas:")
    for t in tablas:
        try:
            n = conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
            log.info(f"  {t:<30s}  {n:>10,} filas")
        except Exception as e:
            log.warning(f"  {t}: {e}")

    # Vistas
    cur = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='view' ORDER BY name"
    )
    vistas = [r[0] for r in cur.fetchall()]
    if vistas:
        log.info("Vistas:")
        for v in vistas:
            log.info(f"  {v}")

    # Índices
    cur = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='index' "
        "AND name NOT LIKE 'sqlite_%' ORDER BY name"
    )
    indices = [r[0] for r in cur.fetchall()]
    if indices:
        log.info(f"Índices: {len(indices)}")


def reset_db() -> None:
    """Borra el archivo de DB. Pide confirmación explícita."""
    if not DB_FILE.exists():
        log.info("No hay DB para borrar")
        return
    print(f"\n⚠️  Estás por BORRAR {DB_FILE}")
    print(f"   Tamaño actual: {DB_FILE.stat().st_size / 1024:.1f} KB")
    print(f"   Esta acción es IRREVERSIBLE.\n")
    resp = input("Escribí 'BORRAR' para confirmar: ").strip()
    if resp != "BORRAR":
        log.info("Cancelado")
        return
    # Borrar también los archivos auxiliares de WAL si existen
    for path in [DB_FILE, DB_FILE.with_suffix(".db-wal"),
                 DB_FILE.with_suffix(".db-shm")]:
        if path.exists():
            path.unlink()
            log.info(f"  Borrado: {path.name}")


# ========= MAIN =========
def main():
    parser = argparse.ArgumentParser(description="Inicializa la base SQLite")
    parser.add_argument("--reset", action="store_true",
                        help="Borra la DB y recrea (PIDE CONFIRMACIÓN)")
    parser.add_argument("--info", action="store_true",
                        help="Solo muestra estado actual")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("Inicialización de base SQLite del pipeline")
    log.info(f"Path: {DB_FILE}")
    log.info("=" * 60)

    if args.reset:
        reset_db()

    if args.info:
        if not DB_FILE.exists():
            log.info("La DB no existe. Corré sin --info para crearla.")
            sys.exit(0)
        with conectar() as conn:
            info_db(conn)
        return

    # Crear/actualizar schema
    DB_DIR.mkdir(parents=True, exist_ok=True)
    es_nueva = not DB_FILE.exists()
    if es_nueva:
        log.info("Creando base nueva...")
    else:
        log.info("Base existente — verificando/actualizando schema...")

    with conectar() as conn:
        contadores = crear_schema(conn)
        # Migraciones: agregar columnas nuevas a tablas existentes sin
        # romper data ya cargada
        contadores_mig = migrar_schema(conn)
        log.info("=" * 60)
        log.info(f"Tablas:  {contadores['tablas']}")
        log.info(f"Índices: {contadores['indices']}")
        log.info(f"Vistas:  {contadores['vistas']}")
        if contadores_mig["agregadas"] > 0:
            log.info(f"Migraciones aplicadas: {contadores_mig['agregadas']} columnas")
        log.info("=" * 60)
        info_db(conn)

    log.info("Listo")


if __name__ == "__main__":
    main()
