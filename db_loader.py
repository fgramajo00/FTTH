"""
db_loader.py — Carga histórico de archivos Excel a la base SQLite.

Lo que hace:
  1. Busca todos los final*.xlsx en datos\\ (incluye versiones anteriores)
     y los ingesta a `ot_intervenciones`. Idempotente: si una OT ya está,
     no la duplica (UPSERT por id_ot).

  2. Busca todos los final_con_tau_v2_*.xlsx y carga la hoja TAU_Detalle
     a `tau_lecturas`. La fecha_consulta se infiere del timestamp del archivo.

Idempotencia:
  - ot_intervenciones: PK = id_ot. Si vuelve a aparecer, hace UPDATE.
  - tau_lecturas: clave compuesta (id_ot + fecha_consulta). Si volvés a
    cargar el mismo archivo dos veces, no duplica.

Uso:
    python db_loader.py                           # carga todo lo que encuentre
    python db_loader.py --solo-ot                 # solo final*.xlsx
    python db_loader.py --solo-tau                # solo TAU
    python db_loader.py --archivo C:/datos/x.xlsx  # un archivo específico
    python db_loader.py --info                    # estado de carga, sin escribir
"""

import argparse
import logging
import re
import sqlite3
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd

from normalizar_estados import normalizar_tau_lecturas


# ========= CONFIG =========
DB_DIR = Path(r"C:\Dx_db")
DB_FILE = DB_DIR / "pipeline.db"

DATOS_DIR = Path(
    r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos"
)

SCRIPT_DIR = Path(__file__).resolve().parent
TRASH_DIR = SCRIPT_DIR / "trash"

# Patrones de archivos a buscar
PATRON_FINAL = "final*.xlsx"                           # final.xlsx y backups
PATRON_TAU_V2 = "final_con_tau_v2_*.xlsx"             # output tau_problematicas v2
PATRON_TAU_V3 = "final_con_tau_v3_*.xlsx"             # output tau_problematicas v3 (actual)

# Condiciones de readiness para activar ML
ML_MIN_DIAS_TAU = 90          # días de historial TAU con rx_ont no nulo
ML_MIN_POSITIVOS_CON_TAU = 300  # labels positivos en período con TAU
ML_MIN_OTS_CON_RXONT = 2000   # OTs con rx_ont no nulo en features

# Mapeo entre columnas del Excel y columnas de la DB.
# Si una columna no aparece, se carga NULL.
MAPEO_OT = {
    # Excel              ->  DB
    "id_ot":               "id_ot",
    "codcaso":             "codcaso",
    "Appointmentnumber":   "appointmentnumber",
    "Periodo":             "periodo",
    "fecha_cierre":        "fecha_cierre",
    "Base_Red":            "base_red",
    "supervisor":          "supervisor",
    "tecnico":             "tecnico",
    "tipo_trabajo":        "tipo_trabajo",
    "motivo_bloqueo":      "motivo_bloqueo",
    "clasificacion_ot":    "clasificacion_ot",
    "numero_identificacion": "numero_identificacion",
    "Telef_Contacto":      "telef_contacto",
    "Calle":               "calle",
    "Localidad":           "localidad",
    "equipos":             "equipos",
    "Serial Number":       "serial_number",
    # Señal histórica del PAF
    "pod_nacimiento":      "pod_nacimiento",
    "pod1d":               "pod1d",
    "pod2d":               "pod2d",
    "pod3d":               "pod3d",
    "pod4d":               "pod4d",
    "pod5d":               "pod5d",
    "pod6d":               "pod6d",
    "pod7d":               "pod7d",
    "pod14d":              "pod14d",
    "pod21d":              "pod21d",
    "pod28d":              "pod28d",
}

MAPEO_TAU = {
    "id_ot":               "id_ot",
    "Serial Number":       "serial_number",
    "estado_servicio":     "estado_servicio",
    "estado_tau":          "estado_tau_raw",
    "tau_rxOnt":           "rx_ont",
    "olt":                 "olt",
    "slot":                "slot",
    "port":                "port",
    "lastUpTime":          "last_up_time",
    "lastDnTime":          "last_dn_time",
    "downCause":           "down_cause",
    "distance":            "distance",
    "equipmentType":       "equipment_type",
    "caidas_total":        "caidas_total",
    "ultima_caida_inicio": "ultima_caida_inicio",
    "ultima_caida_fin":    "ultima_caida_fin",
    "ultima_caida_duracion": "ultima_caida_durac",
}

# Mapeo para hoja Total de v3 (todas las ONTs, no solo problematicas)
MAPEO_TAU_TOTAL = {
    "id_ot":           "id_ot",
    "Serial Number":   "serial_number",
    "estado_servicio": "estado_servicio",
    "tau_rxOnt":       "rx_ont",
    "olt":             "olt",
    "slot":            "slot",
    "port":            "port",
}


# ========= LOGGING =========
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"db_loader_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


# ========= UTILS =========
def conectar() -> sqlite3.Connection:
    if not DB_FILE.exists():
        log.error(f"No existe la DB: {DB_FILE}")
        log.error("Corré primero: python db_init.py")
        sys.exit(1)
    conn = sqlite3.connect(str(DB_FILE), timeout=60.0)
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def normalizar_columna(s: str) -> str:
    """Normaliza nombres de columna para comparar (case/acento-insensitive)."""
    s = str(s).strip().lower()
    s = "".join(c for c in unicodedata.normalize("NFD", s)
                if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", "_", s)


def fecha_archivo(path: Path) -> datetime:
    """Extrae fecha del nombre del archivo (ej: final_con_tau_v2_20260425_143022)
    o usa mtime si no hay timestamp en el nombre."""
    m = re.search(r"(\d{8})_(\d{6})", path.name)
    if m:
        try:
            return datetime.strptime(m.group(1) + m.group(2),
                                      "%Y%m%d%H%M%S")
        except ValueError:
            pass
    return datetime.fromtimestamp(path.stat().st_mtime)


def derivar_id_ot(row: pd.Series) -> str | None:
    """Genera id_ot único. Prioriza la columna id_ot si existe; sino usa
    codcaso + appointmentnumber + fecha como fallback."""
    if "id_ot" in row.index and pd.notna(row.get("id_ot")):
        return str(row["id_ot"]).strip()
    # Fallback: combinación de campos identificatorios
    cod = str(row.get("codcaso", "")).strip()
    appt = str(row.get("Appointmentnumber", "")).strip()
    if cod and appt:
        return f"{cod}_{appt}"
    if cod:
        return cod
    return None


def normalizar_dni(v) -> str | None:
    """Aplica la misma normalización que procesar_unificado.py:
    11 chars -> 8 del medio, 7 chars -> agrega 0 al inicio."""
    if pd.isna(v) or str(v).strip() == "":
        return None
    s = re.sub(r"\D", "", str(v))
    if not s:
        return None
    if len(s) == 11:
        return s[2:10]
    if len(s) == 7:
        return "0" + s
    return s


def construir_columnas_select(df: pd.DataFrame, mapeo: dict) -> dict:
    """Devuelve dict {col_db: col_excel_real} matcheando por normalización."""
    cols_excel_norm = {normalizar_columna(c): c for c in df.columns}
    out = {}
    for col_excel, col_db in mapeo.items():
        norm = normalizar_columna(col_excel)
        if norm in cols_excel_norm:
            out[col_db] = cols_excel_norm[norm]
    return out


# ========= CARGA DE OT =========
def cargar_archivo_ot(conn: sqlite3.Connection, archivo: Path) -> dict:
    """Carga un final*.xlsx a ot_intervenciones. Devuelve métricas."""
    log.info(f"Procesando OT: {archivo.name}")

    try:
        # final.xlsx tiene la hoja única, los con_tau_v2 tienen "Total"
        xl = pd.ExcelFile(archivo)
        if "Total" in xl.sheet_names:
            df = pd.read_excel(archivo, sheet_name="Total", dtype=object)
        else:
            df = pd.read_excel(archivo, sheet_name=xl.sheet_names[0],
                                dtype=object)
    except Exception as e:
        log.error(f"  No se pudo leer: {e}")
        return {"leidas": 0, "insertadas": 0, "actualizadas": 0, "saltadas": 0}

    if len(df) == 0:
        log.info("  Archivo vacío")
        return {"leidas": 0, "insertadas": 0, "actualizadas": 0, "saltadas": 0}

    cols_disponibles = construir_columnas_select(df, MAPEO_OT)
    log.info(f"  Filas en archivo: {len(df)}")
    log.info(f"  Columnas mapeadas: {len(cols_disponibles)}/{len(MAPEO_OT)}")

    # Construir lista de filas a UPSERTear
    insertadas = 0
    actualizadas = 0
    saltadas = 0

    cols_db = list(cols_disponibles.keys())
    if "id_ot" not in cols_db:
        cols_db.append("id_ot")
    if "numero_identificacion" not in cols_db and \
            "numero_identificacion" in MAPEO_OT.values():
        cols_db.append("numero_identificacion")

    cols_db.append("fuente_carga")

    placeholders = ",".join(["?"] * len(cols_db))
    cols_sql = ",".join(cols_db)

    # ON CONFLICT: actualiza todas las columnas excepto id_ot y fecha_carga
    cols_update = [c for c in cols_db if c != "id_ot"]
    set_clause = ",".join([f"{c}=excluded.{c}" for c in cols_update])
    sql = (f"INSERT INTO ot_intervenciones ({cols_sql}) VALUES ({placeholders}) "
           f"ON CONFLICT(id_ot) DO UPDATE SET {set_clause}")

    cur = conn.cursor()
    fuente = archivo.name

    for _, row in df.iterrows():
        id_ot = derivar_id_ot(row)
        if not id_ot:
            saltadas += 1
            continue

        valores = []
        for col_db in cols_db:
            if col_db == "id_ot":
                valores.append(id_ot)
            elif col_db == "fuente_carga":
                valores.append(fuente)
            elif col_db == "numero_identificacion":
                # Aplicar normalización de DNI
                col_excel = cols_disponibles.get(col_db)
                v = row.get(col_excel) if col_excel else None
                valores.append(normalizar_dni(v))
            elif col_db == "tecnico":
                # Limpiar código de empleado: "NOMBRE APELLIDO,61LTD035" → "NOMBRE APELLIDO"
                col_excel = cols_disponibles.get(col_db)
                v = row.get(col_excel) if col_excel else None
                if pd.isna(v) or v is None:
                    valores.append(None)
                else:
                    clean = str(v).split(",")[0].strip()
                    valores.append(clean if clean else None)
            else:
                col_excel = cols_disponibles[col_db]
                v = row.get(col_excel)
                if pd.isna(v):
                    valores.append(None)
                else:
                    valores.append(v)

        try:
            # Detectar si era insert o update revisando antes
            existe = cur.execute(
                "SELECT 1 FROM ot_intervenciones WHERE id_ot = ?", (id_ot,)
            ).fetchone()
            cur.execute(sql, valores)
            if existe:
                actualizadas += 1
            else:
                insertadas += 1
        except sqlite3.Error as e:
            log.warning(f"  Error en id_ot={id_ot}: {e}")
            saltadas += 1

    conn.commit()
    log.info(f"  Insertadas: {insertadas}  Actualizadas: {actualizadas}  "
             f"Saltadas: {saltadas}")
    return {
        "leidas": len(df),
        "insertadas": insertadas,
        "actualizadas": actualizadas,
        "saltadas": saltadas,
    }


# ========= CARGA DE TAU =========
def cargar_archivo_tau(conn: sqlite3.Connection, archivo: Path) -> dict:
    """Carga la hoja TAU_Detalle de un final_con_tau_v2_*.xlsx."""
    log.info(f"Procesando TAU: {archivo.name}")

    try:
        xl = pd.ExcelFile(archivo)
        if "TAU_Detalle" not in xl.sheet_names:
            log.info(f"  Sin hoja TAU_Detalle (hojas: {xl.sheet_names}) — salto")
            return {"leidas": 0, "insertadas": 0, "saltadas": 0}
        df = pd.read_excel(archivo, sheet_name="TAU_Detalle", dtype=object)
    except Exception as e:
        log.error(f"  No se pudo leer: {e}")
        return {"leidas": 0, "insertadas": 0, "saltadas": 0}

    if len(df) == 0:
        log.info("  TAU_Detalle vacía")
        return {"leidas": 0, "insertadas": 0, "saltadas": 0}

    fecha_consulta = fecha_archivo(archivo)
    log.info(f"  fecha_consulta inferida: {fecha_consulta:%Y-%m-%d %H:%M:%S}")

    cols_disponibles = construir_columnas_select(df, MAPEO_TAU)
    log.info(f"  Filas: {len(df)}  Columnas mapeadas: {len(cols_disponibles)}")

    insertadas = 0
    saltadas = 0

    cols_db = list(cols_disponibles.keys()) + ["fecha_consulta"]
    placeholders = ",".join(["?"] * len(cols_db))
    cols_sql = ",".join(cols_db)
    sql = f"INSERT INTO tau_lecturas ({cols_sql}) VALUES ({placeholders})"

    # Para evitar duplicar la MISMA carga (mismo archivo cargado 2 veces),
    # primero verificamos si ya existe alguna fila con esta fecha_consulta
    n_existentes = conn.execute(
        "SELECT COUNT(*) FROM tau_lecturas WHERE fecha_consulta = ?",
        (fecha_consulta,)
    ).fetchone()[0]
    if n_existentes > 0:
        log.info(f"  Ya hay {n_existentes} lecturas con esa fecha — salto archivo")
        return {"leidas": len(df), "insertadas": 0, "saltadas": len(df)}

    cur = conn.cursor()
    for _, row in df.iterrows():
        id_ot = derivar_id_ot(row)
        if not id_ot:
            saltadas += 1
            continue

        # id_ot debe existir en ot_intervenciones (FK)
        existe = cur.execute(
            "SELECT 1 FROM ot_intervenciones WHERE id_ot = ?", (id_ot,)
        ).fetchone()
        if not existe:
            saltadas += 1
            continue

        valores = []
        for col_db in cols_db:
            if col_db == "fecha_consulta":
                valores.append(fecha_consulta)
            elif col_db == "id_ot":
                valores.append(id_ot)
            else:
                col_excel = cols_disponibles[col_db]
                v = row.get(col_excel)
                valores.append(None if pd.isna(v) else v)

        try:
            cur.execute(sql, valores)
            insertadas += 1
        except sqlite3.Error as e:
            log.warning(f"  Error en id_ot={id_ot}: {e}")
            saltadas += 1

    conn.commit()
    log.info(f"  Insertadas: {insertadas}  Saltadas: {saltadas}")
    return {"leidas": len(df), "insertadas": insertadas, "saltadas": saltadas}


def cargar_archivo_tau_universo(conn: sqlite3.Connection, archivo: Path) -> dict:
    """Carga la hoja Total de un final_con_tau_universo_*.xlsx.

    Diferencia con cargar_archivo_tau:
      - cargar_archivo_tau          → hoja TAU_Detalle (solo problemáticas, con
                                        info completa: olt, slot, port, caídas)
      - cargar_archivo_tau_universo → hoja Total (TODAS las OTs, solo con
                                        tau_rxOnt — alimenta al modelo ML)

    Inserta en tau_lecturas una fila por OT con tau_rxOnt cargado y
    fecha_consulta = timestamp del archivo. Idempotente: si el archivo ya
    se cargó (mismo timestamp), salta.
    """
    log.info(f"Procesando TAU UNIVERSO: {archivo.name}")

    try:
        xl = pd.ExcelFile(archivo)
        if "Total" not in xl.sheet_names:
            log.info(f"  Sin hoja Total (hojas: {xl.sheet_names}) — salto")
            return {"leidas": 0, "insertadas": 0, "saltadas": 0}
        df = pd.read_excel(archivo, sheet_name="Total", dtype=object)
    except Exception as e:
        log.error(f"  No se pudo leer: {e}")
        return {"leidas": 0, "insertadas": 0, "saltadas": 0}

    if len(df) == 0:
        log.info("  Total vacía")
        return {"leidas": 0, "insertadas": 0, "saltadas": 0}

    # Verificar que tenga la columna tau_rxOnt (sino no es output de tau_universo)
    if "tau_rxOnt" not in df.columns:
        log.warning(f"  Sin columna tau_rxOnt — no es output de tau_universo, salto")
        return {"leidas": len(df), "insertadas": 0, "saltadas": len(df)}

    # Solo cargar filas que tengan tau_rxOnt no nulo y no de error
    valores_excluir = {"error", "sin ont", "no-data", "--", "nan", ""}
    mask_validos = df["tau_rxOnt"].apply(
        lambda v: pd.notna(v) and str(v).strip().lower() not in valores_excluir
    )
    df_validos = df[mask_validos].copy()
    log.info(f"  Filas: {len(df)}  Con tau_rxOnt válido: {len(df_validos)}")

    if len(df_validos) == 0:
        return {"leidas": len(df), "insertadas": 0, "saltadas": len(df)}

    fecha_consulta = fecha_archivo(archivo)
    log.info(f"  fecha_consulta inferida: {fecha_consulta:%Y-%m-%d %H:%M:%S}")

    # Idempotencia: si ya hay lecturas masivas con esta fecha, saltar
    n_existentes = conn.execute(
        "SELECT COUNT(*) FROM tau_lecturas WHERE fecha_consulta = ?",
        (fecha_consulta,)
    ).fetchone()[0]
    if n_existentes > 0:
        log.info(f"  Ya hay {n_existentes} lecturas con esa fecha — salto archivo")
        return {"leidas": len(df), "insertadas": 0, "saltadas": len(df)}

    insertadas = 0
    saltadas = 0
    cur = conn.cursor()

    sql_insert = """
        INSERT INTO tau_lecturas
        (id_ot, serial_number, fecha_consulta, rx_ont)
        VALUES (?, ?, ?, ?)
    """

    for _, row in df_validos.iterrows():
        id_ot = derivar_id_ot(row)
        if not id_ot:
            saltadas += 1
            continue

        # id_ot debe existir en ot_intervenciones (FK)
        existe = cur.execute(
            "SELECT 1 FROM ot_intervenciones WHERE id_ot = ?", (id_ot,)
        ).fetchone()
        if not existe:
            saltadas += 1
            continue

        rxont_raw = row.get("tau_rxOnt")
        try:
            rxont = float(rxont_raw)
        except (TypeError, ValueError):
            saltadas += 1
            continue

        sn = row.get("Serial Number")
        sn = str(sn).strip() if pd.notna(sn) else None

        try:
            cur.execute(sql_insert, (id_ot, sn, fecha_consulta, rxont))
            insertadas += 1
        except sqlite3.Error as e:
            log.warning(f"  Error en id_ot={id_ot}: {e}")
            saltadas += 1

    conn.commit()
    log.info(f"  Insertadas: {insertadas}  Saltadas: {saltadas}")
    return {"leidas": len(df), "insertadas": insertadas, "saltadas": saltadas}


# ========= CARGA TOTAL V3 (todas las ONTs con rxOnt, incluyendo rescatadas) =========
def cargar_archivo_tau_total_v3(conn: sqlite3.Connection, archivo: Path) -> dict:
    """Carga hoja Total de final_con_tau_v3_*.xlsx a tau_lecturas.
    A diferencia de TAU_Detalle (solo problemáticas), la hoja Total tiene
    TODAS las ONTs con su estado_servicio y tau_rxOnt (incluyendo las
    rescatadas por la fase RESCATE). Esto alimenta los features red_* del ML.
    Solo carga filas con tau_rxOnt no nulo — las OK sin señal quedan en NULL.
    """
    log.info(f"Procesando TAU Total v3: {archivo.name}")

    try:
        xl = pd.ExcelFile(archivo)
        if "Total" not in xl.sheet_names:
            log.info(f"  Sin hoja Total — salto")
            return {"leidas": 0, "insertadas": 0, "saltadas": 0}
        df = pd.read_excel(archivo, sheet_name="Total", dtype=object)
    except Exception as e:
        log.error(f"  No se pudo leer: {e}")
        return {"leidas": 0, "insertadas": 0, "saltadas": 0}

    if len(df) == 0 or "tau_rxOnt" not in df.columns:
        return {"leidas": len(df), "insertadas": 0, "saltadas": len(df)}

    fecha_consulta = fecha_archivo(archivo)

    # Idempotencia por timestamp del archivo
    n_existentes = conn.execute(
        "SELECT COUNT(*) FROM tau_lecturas WHERE fecha_consulta = ?",
        (fecha_consulta.isoformat(),)
    ).fetchone()[0]
    if n_existentes > 0:
        log.info(f"  Ya cargado ({n_existentes} filas) — salto")
        return {"leidas": len(df), "insertadas": 0, "saltadas": len(df)}

    # Solo filas con rxOnt válido
    valores_excluir = {"error", "sin ont", "no-data", "--", "nan", ""}
    mask_validos = df["tau_rxOnt"].apply(
        lambda v: pd.notna(v) and str(v).strip().lower() not in valores_excluir
    )
    df_validos = df[mask_validos].copy()
    log.info(f"  Total: {len(df)} filas | con rxOnt válido: {len(df_validos)}")

    cols = construir_columnas_select(df_validos, MAPEO_TAU_TOTAL)
    cur = conn.cursor()
    insertadas = saltadas = 0

    for _, row in df_validos.iterrows():
        id_ot = derivar_id_ot(row)
        if not id_ot:
            saltadas += 1
            continue

        existe = cur.execute(
            "SELECT 1 FROM ot_intervenciones WHERE id_ot = ?", (id_ot,)
        ).fetchone()
        if not existe:
            saltadas += 1
            continue

        try:
            rxont = float(row.get("tau_rxOnt"))
        except (TypeError, ValueError):
            saltadas += 1
            continue

        sn = str(row.get("Serial Number", "")).strip() or None
        estado = str(row.get("estado_servicio", "")).strip() or None
        olt = str(row.get("olt", "")).strip() or None
        slot_raw = row.get("slot")
        port_raw = row.get("port")
        try:
            slot = int(slot_raw) if pd.notna(slot_raw) else None
            port = int(port_raw) if pd.notna(port_raw) else None
        except (ValueError, TypeError):
            slot = port = None

        try:
            cur.execute("""
                INSERT INTO tau_lecturas
                (id_ot, serial_number, fecha_consulta, estado_servicio,
                 rx_ont, olt, slot, port)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """, (id_ot, sn, fecha_consulta.isoformat(),
                  estado, rxont, olt, slot, port))
            insertadas += 1
        except sqlite3.Error as e:
            log.warning(f"  Error id_ot={id_ot}: {e}")
            saltadas += 1

    conn.commit()
    log.info(f"  Insertadas: {insertadas}  Saltadas: {saltadas}")
    return {"leidas": len(df), "insertadas": insertadas, "saltadas": saltadas}


def actualizar_onts_resueltas(conn: sqlite3.Connection, archivo: Path) -> dict:
    """Detecta ONTs que estaban INTERRUPTED/DEGRADED y ahora están OK.

    Lee la hoja Total del Excel más reciente. Cruza contra tau_lecturas:
    si una ONT tenía INTERRUPTED/DEGRADED como último estado y ahora
    aparece como OK en el Excel, inserta una fila nueva en tau_lecturas
    con estado_servicio='OK'. Esto limpia las alertas stale del perfilador.
    """
    log.info(f"Buscando ONTs resueltas en: {archivo.name}")

    try:
        xl = pd.ExcelFile(archivo)
        if "Total" not in xl.sheet_names:
            return {"resueltas": 0}
        df = pd.read_excel(archivo, sheet_name="Total", dtype=object)
    except Exception as e:
        log.error(f"  No se pudo leer: {e}")
        return {"resueltas": 0}

    if "estado_servicio" not in df.columns or "Serial Number" not in df.columns:
        return {"resueltas": 0}

    # ONTs que ahora están OK en el Excel
    ok_ahora = set(
        df[df["estado_servicio"].astype(str).str.upper() == "OK"]["Serial Number"]
        .astype(str).str.strip()
    )
    if not ok_ahora:
        return {"resueltas": 0}

    # ONTs cuyo último estado en tau_lecturas es INTERRUPTED o DEGRADED
    cur = conn.cursor()
    rows_problema = cur.execute("""
        SELECT t.serial_number, t.estado_servicio, t.id_ot, t.olt, t.slot, t.port
        FROM tau_lecturas t
        INNER JOIN (
            SELECT serial_number, MAX(fecha_consulta) as max_fecha
            FROM tau_lecturas
            WHERE serial_number IS NOT NULL
            GROUP BY serial_number
        ) ult ON t.serial_number = ult.serial_number
              AND t.fecha_consulta = ult.max_fecha
        WHERE t.estado_servicio IN ('INTERRUPTED', 'DEGRADED')
    """).fetchall()

    if not rows_problema:
        log.info("  No hay ONTs con INTERRUPTED/DEGRADED pendientes")
        return {"resueltas": 0}

    # Cruzar: si estaban en problema y ahora están OK → insertar resolución
    fecha_resolucion = datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
    resueltas = 0

    for sn, estado_ant, id_ot, olt, slot, port in rows_problema:
        sn_limpio = str(sn).strip()
        if sn_limpio in ok_ahora:
            try:
                cur.execute("""
                    INSERT INTO tau_lecturas
                    (id_ot, serial_number, fecha_consulta, estado_servicio,
                     rx_ont, olt, slot, port)
                    VALUES (?, ?, ?, 'OK', NULL, ?, ?, ?)
                """, (id_ot, sn_limpio, fecha_resolucion, olt, slot, port))
                resueltas += 1
                log.info(f"  ✅ {sn_limpio}: {estado_ant} → OK")
            except sqlite3.Error as e:
                log.warning(f"  Error actualizando {sn_limpio}: {e}")

    conn.commit()
    log.info(f"  ONTs resueltas: {resueltas} de {len(rows_problema)} en problema")
    return {"resueltas": resueltas}


# ========= RESUMEN DE CORRIDA =========
def crear_tabla_resumen(conn: sqlite3.Connection):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS tau_corrida_resumen (
            id               INTEGER PRIMARY KEY AUTOINCREMENT,
            archivo          TEXT,
            fecha_corrida    TEXT,
            supervisor       TEXT DEFAULT '_GLOBAL_',
            ot_totales       INTEGER DEFAULT 0,
            ot_ok            INTEGER DEFAULT 0,
            ot_reduced       INTEGER DEFAULT 0,
            ot_degraded      INTEGER DEFAULT 0,
            ot_interrumpidas INTEGER DEFAULT 0,
            ot_switched_off  INTEGER DEFAULT 0,
            ot_unknow        INTEGER DEFAULT 0,
            ot_desconocidas  INTEGER DEFAULT 0,
            ot_revision_manual INTEGER DEFAULT 0,
            created_at       TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)
    conn.commit()


def cargar_resumen_corrida(conn: sqlite3.Connection, archivo: Path) -> dict:
    """Lee hoja Resumen_Global del Excel y carga totales en tau_corrida_resumen.
    El dashboard usa esta tabla para mostrar la distribución correcta de estados.
    """
    crear_tabla_resumen(conn)

    ya_cargado = conn.execute(
        "SELECT 1 FROM tau_corrida_resumen WHERE archivo = ?",
        (archivo.name,)
    ).fetchone()
    if ya_cargado:
        log.info(f"  Resumen ya cargado para {archivo.name} — skip")
        return {"ok": True, "skipped": True}

    try:
        xl = pd.ExcelFile(archivo)
        hoja = next(
            (h for h in xl.sheet_names
             if "resumen" in h.lower() or "global" in h.lower()),
            None
        )
        if not hoja:
            log.warning(f"  Sin hoja Resumen en {archivo.name}")
            return {"ok": False}
        df = pd.read_excel(archivo, sheet_name=hoja, dtype=object)
        df.columns = [str(c).strip().lower() for c in df.columns]
    except Exception as e:
        log.error(f"  Error leyendo Resumen de {archivo.name}: {e}")
        return {"ok": False}

    import re as _re
    m = _re.search(r"(\d{8})_(\d{6})", archivo.name)
    fecha_corrida = (
        f"{m.group(1)[:4]}-{m.group(1)[4:6]}-{m.group(1)[6:]}"
        if m else None
    )

    col_map = {
        "ot_totales":       ["ot_totales"],
        "ot_ok":            ["ot_ok"],
        "ot_reduced":       ["ot_reduced_robustness", "ot_reduced"],
        "ot_degraded":      ["ot_degraded"],
        "ot_interrumpidas": ["ot_interrumpidas"],
        "ot_switched_off":  ["ot_switched_off"],
        "ot_unknow":        ["ot_unknow"],
        "ot_desconocidas":  ["ot_desconocidas"],
        "ot_revision_manual": ["ot_revision_manual"],
    }

    def _get(frame, opciones):
        for op in opciones:
            for c in frame.columns:
                if op in c:
                    return pd.to_numeric(frame[c], errors="coerce").fillna(0)
        return pd.Series([0] * len(frame))

    totales = {k: int(_get(df, v).sum()) for k, v in col_map.items()}

    conn.execute("""
        INSERT INTO tau_corrida_resumen
        (archivo, fecha_corrida, supervisor,
         ot_totales, ot_ok, ot_reduced, ot_degraded,
         ot_interrumpidas, ot_switched_off, ot_unknow,
         ot_desconocidas, ot_revision_manual)
        VALUES (?, ?, '_GLOBAL_', ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        archivo.name, fecha_corrida,
        totales["ot_totales"], totales["ot_ok"], totales["ot_reduced"],
        totales["ot_degraded"], totales["ot_interrumpidas"],
        totales["ot_switched_off"], totales["ot_unknow"],
        totales["ot_desconocidas"], totales["ot_revision_manual"],
    ))

    if "supervisor" in df.columns:
        for sup, grp in df.groupby("supervisor"):
            if not sup or str(sup).strip() in ("", "nan"):
                continue
            ts = {k: int(_get(grp, v).sum()) for k, v in col_map.items()}
            conn.execute("""
                INSERT INTO tau_corrida_resumen
                (archivo, fecha_corrida, supervisor,
                 ot_totales, ot_ok, ot_reduced, ot_degraded,
                 ot_interrumpidas, ot_switched_off, ot_unknow,
                 ot_desconocidas, ot_revision_manual)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                archivo.name, fecha_corrida, str(sup).strip(),
                ts["ot_totales"], ts["ot_ok"], ts["ot_reduced"],
                ts["ot_degraded"], ts["ot_interrumpidas"],
                ts["ot_switched_off"], ts["ot_unknow"],
                ts["ot_desconocidas"], ts["ot_revision_manual"],
            ))

    conn.commit()
    log.info(
        f"  Resumen cargado: {totales['ot_totales']} OTs | "
        f"OK:{totales['ot_ok']} INT:{totales['ot_interrumpidas']} "
        f"DESC:{totales['ot_desconocidas']}"
    )
    return {"ok": True, "totales": totales}


# ========= ML READINESS =========
def evaluar_ml_readiness(conn: sqlite3.Connection) -> dict:
    """Evalúa si el sistema tiene suficientes datos para activar el modelo ML.

    Condiciones (todas deben cumplirse):
      1. >= 90 días de historial TAU con rx_ont no nulo
      2. >= 300 labels positivos en período con TAU
      3. >= 2000 OTs con rx_ont no nulo en tau_lecturas

    Retorna un dict con el estado de cada condición y el estado global.
    """
    resultado = {
        "listo": False,
        "condiciones": {},
        "mensaje": "",
        "pct_completado": 0,
    }

    # Condición 1: días de historial TAU con datos
    row = conn.execute("""
        SELECT
            MIN(DATE(fecha_consulta)) AS desde,
            MAX(DATE(fecha_consulta)) AS hasta,
            CAST(julianday(MAX(DATE(fecha_consulta))) -
                 julianday(MIN(DATE(fecha_consulta))) AS INTEGER) AS dias
        FROM tau_lecturas
        WHERE rx_ont IS NOT NULL
    """).fetchone()
    dias_tau = row[2] or 0
    c1 = dias_tau >= ML_MIN_DIAS_TAU
    resultado["condiciones"]["dias_historial_tau"] = {
        "valor": dias_tau,
        "minimo": ML_MIN_DIAS_TAU,
        "cumple": c1,
        "detalle": f"{dias_tau} días (desde {row[0]} hasta {row[1]})",
    }

    # Condición 2: labels positivos en período con TAU
    row2 = conn.execute("""
        SELECT COUNT(*)
        FROM labels_reiterado l
        INNER JOIN tau_lecturas t ON l.id_ot = t.id_ot
        WHERE l.reiterado_30d = 1
          AND t.rx_ont IS NOT NULL
    """).fetchone()
    positivos_con_tau = row2[0] or 0
    c2 = positivos_con_tau >= ML_MIN_POSITIVOS_CON_TAU
    resultado["condiciones"]["positivos_con_tau"] = {
        "valor": positivos_con_tau,
        "minimo": ML_MIN_POSITIVOS_CON_TAU,
        "cumple": c2,
        "detalle": f"{positivos_con_tau} labels positivos con lectura TAU",
    }

    # Condición 3: OTs totales con rx_ont
    row3 = conn.execute("""
        SELECT COUNT(DISTINCT id_ot)
        FROM tau_lecturas
        WHERE rx_ont IS NOT NULL
    """).fetchone()
    ots_con_rxont = row3[0] or 0
    c3 = ots_con_rxont >= ML_MIN_OTS_CON_RXONT
    resultado["condiciones"]["ots_con_rxont"] = {
        "valor": ots_con_rxont,
        "minimo": ML_MIN_OTS_CON_RXONT,
        "cumple": c3,
        "detalle": f"{ots_con_rxont} OTs únicas con rx_ont no nulo",
    }

    # Evaluación global
    cumplidas = sum([c1, c2, c3])
    resultado["pct_completado"] = round(cumplidas / 3 * 100)
    resultado["listo"] = cumplidas == 3

    if resultado["listo"]:
        resultado["mensaje"] = (
            "✅ El modelo ML tiene datos suficientes para activarse. "
            "Correr ml_feature_engineering.py → ml_train_v2.py para entrenar."
        )
    else:
        pendientes = []
        if not c1:
            pendientes.append(
                f"historial TAU: {dias_tau}/{ML_MIN_DIAS_TAU} días"
            )
        if not c2:
            pendientes.append(
                f"labels positivos con TAU: {positivos_con_tau}/{ML_MIN_POSITIVOS_CON_TAU}"
            )
        if not c3:
            pendientes.append(
                f"OTs con rxOnt: {ots_con_rxont}/{ML_MIN_OTS_CON_RXONT}"
            )
        resultado["mensaje"] = (
            f"⏳ ML no activo ({cumplidas}/3 condiciones). "
            f"Pendiente: {' | '.join(pendientes)}"
        )

    log.info("=" * 60)
    log.info("ML READINESS")
    log.info("=" * 60)
    for k, v in resultado["condiciones"].items():
        estado = "✅" if v["cumple"] else "❌"
        log.info(f"  {estado} {k}: {v['detalle']}")
    log.info(f"  {resultado['mensaje']}")
    log.info("=" * 60)

    # Guardar en DB para que el dashboard lo lea
    conn.execute("""
        CREATE TABLE IF NOT EXISTS ml_readiness (
            id INTEGER PRIMARY KEY,
            fecha TIMESTAMP,
            listo INTEGER,
            pct_completado INTEGER,
            dias_tau INTEGER,
            positivos_con_tau INTEGER,
            ots_con_rxont INTEGER,
            mensaje TEXT
        )
    """)
    conn.execute("""
        INSERT INTO ml_readiness
        (fecha, listo, pct_completado, dias_tau, positivos_con_tau,
         ots_con_rxont, mensaje)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (
        datetime.now().isoformat(),
        int(resultado["listo"]),
        resultado["pct_completado"],
        dias_tau, positivos_con_tau, ots_con_rxont,
        resultado["mensaje"],
    ))
    conn.commit()

    return resultado
def info(conn: sqlite3.Connection) -> None:
    log.info("=" * 60)
    log.info("Estado de carga")
    log.info("=" * 60)

    n_ot = conn.execute("SELECT COUNT(*) FROM ot_intervenciones").fetchone()[0]
    n_tau = conn.execute("SELECT COUNT(*) FROM tau_lecturas").fetchone()[0]

    log.info(f"  ot_intervenciones: {n_ot:,}")
    log.info(f"  tau_lecturas:      {n_tau:,}")

    if n_ot > 0:
        rng = conn.execute(
            "SELECT MIN(fecha_cierre), MAX(fecha_cierre) "
            "FROM ot_intervenciones WHERE fecha_cierre IS NOT NULL"
        ).fetchone()
        log.info(f"  Rango fechas:      {rng[0]}  →  {rng[1]}")

        ult = conn.execute(
            "SELECT fuente_carga, COUNT(*) FROM ot_intervenciones "
            "GROUP BY fuente_carga ORDER BY COUNT(*) DESC LIMIT 5"
        ).fetchall()
        log.info("  Últimas fuentes:")
        for f, n in ult:
            log.info(f"    {f}: {n:,}")

    if n_tau > 0:
        rng = conn.execute(
            "SELECT MIN(fecha_consulta), MAX(fecha_consulta) FROM tau_lecturas"
        ).fetchone()
        log.info(f"  TAU rango:         {rng[0]}  →  {rng[1]}")


# ========= MAIN =========
def main():
    parser = argparse.ArgumentParser(description="Carga histórico Excel a SQLite")
    parser.add_argument("--solo-ot", action="store_true",
                        help="Solo carga final*.xlsx")
    parser.add_argument("--solo-tau", action="store_true",
                        help="Solo carga final_con_tau_v2_*.xlsx")
    parser.add_argument("--archivo", type=str,
                        help="Cargar un archivo específico (auto-detecta tipo)")
    parser.add_argument("--info", action="store_true",
                        help="Solo muestra estado de carga")
    args = parser.parse_args()

    log.info(f"DB: {DB_FILE}")
    log.info(f"Datos: {DATOS_DIR}")

    conn = conectar()

    try:
        if args.info:
            info(conn)
            return

        # Caso: archivo específico
        if args.archivo:
            archivo = Path(args.archivo)
            if not archivo.exists():
                log.error(f"No existe: {archivo}")
                sys.exit(1)
            nombre = archivo.name.lower()
            if "universo" in nombre:
                cargar_archivo_tau_universo(conn, archivo)
            elif "tau" in nombre:
                cargar_archivo_tau(conn, archivo)
            else:
                cargar_archivo_ot(conn, archivo)
            info(conn)
            return

        # Caso normal: barrido de la carpeta
        if not args.solo_tau:
            archivos_ot = sorted(DATOS_DIR.glob(PATRON_FINAL),
                                  key=lambda p: p.stat().st_mtime)
            archivos_ot = [p for p in archivos_ot
                           if "con_tau" not in p.name.lower()]
            log.info(f"Archivos OT encontrados: {len(archivos_ot)}")
            tot = {"leidas": 0, "insertadas": 0, "actualizadas": 0, "saltadas": 0}
            for arch in archivos_ot:
                r = cargar_archivo_ot(conn, arch)
                for k in tot:
                    tot[k] += r.get(k, 0)
            log.info(f"OT — Total: {tot}")

        if not args.solo_ot:
            # Output de tau_problematicas v2: hoja TAU_Detalle (problemáticas)
            archivos_v2 = sorted(DATOS_DIR.glob(PATRON_TAU_V2),
                                   key=lambda p: p.stat().st_mtime)
            log.info(f"Archivos TAU v2 encontrados: {len(archivos_v2)}")
            tot = {"leidas": 0, "insertadas": 0, "saltadas": 0}
            for arch in archivos_v2:
                r = cargar_archivo_tau(conn, arch)
                for k in tot:
                    tot[k] += r.get(k, 0)
            log.info(f"TAU v2 — Total: {tot}")

            # Output de tau_problematicas v3: hoja TAU_Detalle (problemáticas)
            # + hoja Total (todas las ONTs con rxOnt, incluye rescatadas)
            archivos_v3 = sorted(DATOS_DIR.glob(PATRON_TAU_V3),
                                   key=lambda p: p.stat().st_mtime)
            log.info(f"Archivos TAU v3 encontrados: {len(archivos_v3)}")
            tot_det = {"leidas": 0, "insertadas": 0, "saltadas": 0}
            tot_tot = {"leidas": 0, "insertadas": 0, "saltadas": 0}
            for arch in archivos_v3:
                # TAU_Detalle: info completa de problemáticas
                r = cargar_archivo_tau(conn, arch)
                for k in tot_det:
                    tot_det[k] += r.get(k, 0)
                # Total: todas las ONTs con rxOnt (para ML)
                r2 = cargar_archivo_tau_total_v3(conn, arch)
                for k in tot_tot:
                    tot_tot[k] += r2.get(k, 0)
                # Resumen de estados para el dashboard
                cargar_resumen_corrida(conn, arch)
            log.info(f"TAU v3 Detalle — Total: {tot_det}")
            log.info(f"TAU v3 Total   — Total: {tot_tot}")

            # Limpiar alertas stale: si una ONT pasó de INTERRUPTED a OK,
            # insertar la resolución en tau_lecturas
            if archivos_v3:
                arch_mas_reciente = archivos_v3[-1]  # el más reciente
                r_res = actualizar_onts_resueltas(conn, arch_mas_reciente)
                if r_res.get("resueltas", 0) > 0:
                    log.info(f"ONTs resueltas: {r_res['resueltas']}")

        # Normalizar estados TAU (OLTs Nokia: DESCONOCIDO/UNKNOW → estado real por rx_ont)
        log.info("")
        r_norm = normalizar_tau_lecturas(conn=conn)
        log.info(f"✅ Estados TAU normalizados: {r_norm['total_modificados']} registros")

        # Evaluar readiness del modelo ML
        log.info("")
        evaluar_ml_readiness(conn)

        info(conn)

    finally:
        conn.close()

    log.info("Listo")


if __name__ == "__main__":
    main()
