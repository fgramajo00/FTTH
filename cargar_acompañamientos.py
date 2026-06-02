"""
cargar_acompañamientos.py — Carga respuestas de Microsoft Forms a pipeline.db

Lee el Excel generado automáticamente por Microsoft Forms (sincronizado via
OneDrive), detecta filas nuevas, valida, normaliza y las inserta en la tabla
`intervenciones_supervisor`.

Idempotente: puede correr múltiples veces sin duplicar registros.

Uso:
    python cargar_acompañamientos.py              # carga nuevas respuestas
    python cargar_acompañamientos.py --test        # modo prueba (no escribe a DB)
    python cargar_acompañamientos.py --seed FILE   # carga seed desde Excel manual
    python cargar_acompañamientos.py --resumen     # muestra intervenciones cargadas
    python cargar_acompañamientos.py --forzar      # ignora tracking, reprocesa todo

Integración con el pipeline:
    Se puede llamar desde orquestador.py al inicio de cada corrida (etapa 3)
    o correr manualmente cuando se quiera sincronizar.

Requiere:
    - config.json con sección "acompañamiento"
    - Tabla intervenciones_supervisor en pipeline.db (crear con db_init.py)
    - pip install openpyxl pandas --break-system-packages
"""

import argparse
import json
import logging
import sqlite3
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd


# ========= CONFIG =========
SCRIPT_DIR = Path(__file__).resolve().parent
DB_FILE = Path(r"C:\Dx_db\pipeline.db")

# Buscar config.json en todas las ubicaciones posibles (orden de prioridad)
_CONFIG_CANDIDATOS = [
    Path(r"C:\Dx_db\config.json"),
    Path(r"C:\Dx_pipeline\db\config.json"),
    Path(r"C:\Dx_pipeline\config.json"),
    SCRIPT_DIR / "db" / "config.json",
    SCRIPT_DIR / "config.json",
]
CONFIG_FILE = next((p for p in _CONFIG_CANDIDATOS if p.exists()), _CONFIG_CANDIDATOS[0])
TRACKING_FILE = SCRIPT_DIR / "acompañamientos_tracking.json"
TRASH_DIR = SCRIPT_DIR / "trash"

# Categorías válidas para areas_trabajadas (deben coincidir con el Forms)
AREAS_VALIDAS = {
    "Armado de conectores / pulido",
    "Tendido de fibra / radio de curvatura",
    "Procedimiento de conexión y activación",
    "Uso de herramienta (clivadora, pulidora)",
    "Actitud y disposición al trabajo",
    "Cobertura de ONT / Ubicación",
    "Identificación de falla en red (splitter, port)",
    "Otro",
}

# Mapeo de tipos de intervención (Forms → DB)
TIPOS_NORMALIZADOS = {
    "acompañamiento en campo": "acompañamiento",
    "acompañamiento": "acompañamiento",
    "capacitación": "capacitacion",
    "capacitacion": "capacitacion",
    "llamado telefónico": "llamado",
    "llamado telefonico": "llamado",
    "llamado": "llamado",
    "observación sin intervención": "observacion",
    "observación": "observacion",
    "observacion sin intervencion": "observacion",
    "observacion": "observacion",
}

# Mapeo de técnicos: nombre completo (Forms) → apellido (DB)
# Nombres exactos del Microsoft Forms → clave en ot_intervenciones
TECNICOS_NORMALIZADOS = {
    # Nombre completo en minúsculas                    → apellido DB
    "eduardo nicolas garcia":          "GARCIA",
    "mauro exequiel falcon":           "FALCON",
    "adrian juarez":                   "JUAREZ",
    "gonzalo daniel medina":           "MEDINA",
    "luis daniel palmeri":             "PALMERI",
    "luis danel palmeri":              "PALMERI",   # typo frecuente en el Forms
    "sebastian jose ibanez":           "IBAÑEZ",
    "sebastian jose ibañez":           "IBAÑEZ",
    "walter maximiliano albornoz":     "ALBORNOZ",
    "jose david el gandur":            "EL GANDUR",
    "hector luciano basualdo":         "BASUALDO",
    "edgardo nicolas ramirez":         "RAMIREZ",
    "mario paolo vera":                "VERA",
}

# Mapeo de supervisores (Forms → DB)
SUPERVISORES_NORMALIZADOS = {
    "federico gramajo": "FEDERICO GRAMAJO",
    "claudio maciel medina": "CLAUDIO MACIEL MEDINA",
    "lucas ezequiel femenias": "LUCAS EZEQUIEL FEMENIAS",
    "amado horacio silva": "AMADO HORACIO SILVA",
    "maría cecilia diaz falcao": "MARIA CECILIA DIAZ FALCAO",
    "maria cecilia diaz falcao": "MARIA CECILIA DIAZ FALCAO",
}


# ========= LOGGING =========
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"cargar_acomp_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8",
        ),
    ],
)
log = logging.getLogger(__name__)


# ========= COLUMNAS ESPERADAS DEL EXCEL DE FORMS =========
# Microsoft Forms genera columnas con estos nombres (pueden variar levemente
# según el idioma de la cuenta). El script busca por posición Y por nombre.
#
# Columnas de Forms (orden fijo):
#   A: ID
#   B: Hora de inicio
#   C: Hora de finalización
#   D: Correo electrónico
#   E: Nombre
#   F: Supervisor que registra
#   G: Técnico intervenido
#   H: Fecha del acompañamiento
#   I: Tipo de intervención
#   J: ¿Tiene OT asociada?
#   K: Número/s de OT o codcaso
#   L: Serial de la ONT
#   M: ¿Qué aspectos se trabajaron?
#   N: Observación adicional
#   O: Evaluación del técnico

# Mapeo de columnas por posición (fallback si los nombres no matchean)
COL_MAP_POSICION = {
    0: "id_forms",
    1: "hora_inicio",
    2: "hora_fin",
    3: "email",
    4: "nombre",
    5: "supervisor",
    6: "tecnico",
    7: "fecha",
    8: "tipo",
    9: "tiene_ot",
    10: "codcasos",
    11: "serial",
    12: "areas",
    13: "observacion",
    14: "calificacion",
}

# Mapeo de columnas por nombre (preferido, case-insensitive).
# Las claves deben estar en formato normalizado: sin tildes, sin \xa0/\n,
# en minúsculas, espacios simples. La función limpiar() en mapear_columnas
# aplica la misma transformación a los nombres reales del Forms antes de comparar.
COL_MAP_NOMBRE = {
    # --- Metadatos Forms ---
    "id": "id_forms",
    "hora de inicio": "hora_inicio",
    "hora de finalizacion": "hora_fin",
    "correo electronico": "email",
    "nombre": "nombre",
    # --- Campos del formulario ---
    # Supervisor
    "supervisor que registra": "supervisor",
    "supervisor": "supervisor",
    # Técnico — el Forms usa "Tecnico acompañado:" (con tilde y dos puntos)
    "tecnico acompanado": "tecnico",
    "tecnico intervenido": "tecnico",
    "tecnico": "tecnico",
    # Fecha — el Forms usa "Fecha del acompañamiento:\xa0" (con \xa0 al final)
    "fecha del acompanamiento": "fecha",
    "fecha": "fecha",
    # Tipo — el Forms usa "Tipo de intervencion:\xa0"
    "tipo de intervencion": "tipo",
    "tipo": "tipo",
    # ¿Tiene OT?
    "la intervencion tiene ot asociada": "tiene_ot",
    "tiene ot asociada": "tiene_ot",
    # Codcasos
    "numero/s de ot o codcaso (separados por coma si son varios)": "codcasos",
    "numero/s de ot": "codcasos",
    "ot": "codcasos",
    # Serial
    "serial de la ont": "serial",
    "serial": "serial",
    # Áreas trabajadas
    "que aspectos se trabajaron": "areas",
    "aspectos se trabajaron": "areas",
    "aspectos": "areas",
    # Observación
    "observacion adicional (opcional": "observacion",
    "observacion adicional": "observacion",
    "observacion": "observacion",
    # Calificación — el Forms usa "Evaluación del técnico en la intervención"
    "evaluacion del tecnico en la intervencion": "calificacion",
    "evaluacion del tecnico": "calificacion",
    "evaluacion": "calificacion",
    "calificacion": "calificacion",
}


# ========= FUNCIONES =========

def cargar_config() -> dict:
    """Carga la sección 'acompañamiento' de config.json.
    
    Busca el archivo en múltiples ubicaciones. Usa la primera que encuentre.
    """
    candidatos = [
        Path(r"C:\Dx_db\config.json"),
        Path(r"C:\Dx_pipeline\db\config.json"),
        Path(r"C:\Dx_pipeline\config.json"),
        SCRIPT_DIR / "db" / "config.json",
        SCRIPT_DIR / "config.json",
    ]
    
    config_path = next((p for p in candidatos if p.exists()), None)
    
    if config_path is None:
        rutas = ", ".join(str(p) for p in candidatos)
        log.warning(f"⚠ config.json no encontrado en ninguna ruta: {rutas}")
        return {}
    
    log.info(f"  Config cargado desde: {config_path}")
    cfg = json.loads(config_path.read_text(encoding="utf-8"))
    return cfg.get("acompañamiento", cfg.get("acompanamiento", {}))


def cargar_tracking() -> dict:
    """Carga el archivo de tracking (IDs ya procesados)."""
    if TRACKING_FILE.exists():
        return json.loads(TRACKING_FILE.read_text(encoding="utf-8"))
    return {"ultimo_id": 0, "ids_procesados": [], "ultima_corrida": None}


def guardar_tracking(tracking: dict) -> None:
    """Guarda el archivo de tracking."""
    tracking["ultima_corrida"] = datetime.now().isoformat()
    TRACKING_FILE.write_text(
        json.dumps(tracking, indent=2, ensure_ascii=False), encoding="utf-8"
    )


def conectar_db() -> sqlite3.Connection:
    """Abre conexión a pipeline.db con configuración estándar."""
    if not DB_FILE.exists():
        log.error(f"❌ Base de datos no encontrada: {DB_FILE}")
        log.error("   Corré db_init.py primero para crear el schema.")
        sys.exit(1)

    conn = sqlite3.connect(str(DB_FILE), timeout=30.0)
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA synchronous = NORMAL")
    return conn


def mapear_columnas(df: pd.DataFrame) -> pd.DataFrame:
    """Mapea las columnas del Excel de Forms a nombres internos.

    Limpia \\xa0, \\n y otros caracteres invisibles antes de comparar.
    Intenta primero por nombre exacto (normalizado), luego por coincidencia
    parcial, luego por posición como fallback garantizado.
    """
    import unicodedata

    def limpiar(s: str) -> str:
        """Normaliza string: elimina \\xa0, \\n, tildes, puntuación y espacios múltiples."""
        s = str(s)
        s = s.replace('\xa0', ' ').replace('\n', ' ').replace('\r', ' ').replace('\t', ' ')
        s = unicodedata.normalize('NFKD', s)
        s = s.encode('ascii', 'ignore').decode('ascii')
        s = s.replace(':', '').replace('?', '').replace('¿', '').replace('¡', '')
        s = ' '.join(s.split())
        return s.strip().lower()

    columnas_mapeadas = {}

    # Intento 1: por nombre exacto (con limpieza de caracteres invisibles)
    for col_original in df.columns:
        col_limpia = limpiar(col_original)
        if col_limpia in COL_MAP_NOMBRE:
            columnas_mapeadas[col_original] = COL_MAP_NOMBRE[col_limpia]
            log.debug(f"  Mapeado (exacto): '{col_original}' → '{COL_MAP_NOMBRE[col_limpia]}'")

    # Intento 2: por coincidencia parcial (con limpieza)
    for col_original in df.columns:
        if col_original in columnas_mapeadas:
            continue
        col_limpia = limpiar(col_original)
        for clave, valor in COL_MAP_NOMBRE.items():
            clave_limpia = limpiar(clave)
            if (clave_limpia in col_limpia or col_limpia in clave_limpia) and \
               valor not in columnas_mapeadas.values():
                columnas_mapeadas[col_original] = valor
                log.debug(f"  Mapeado (parcial): '{col_original}' → '{valor}'")
                break

    # Si mapeó al menos 5 columnas, usar ese mapeo
    if len(columnas_mapeadas) >= 5:
        df = df.rename(columns=columnas_mapeadas)
        log.info(f"  Columnas mapeadas por nombre: {len(columnas_mapeadas)}")
        return df

    # Intento 3: por posición (fallback garantizado)
    log.info("  Mapeando columnas por posición (fallback — nombres no coincidieron)")
    nuevos_nombres = {}
    for idx, col in enumerate(df.columns):
        if idx in COL_MAP_POSICION:
            nuevos_nombres[col] = COL_MAP_POSICION[idx]
    df = df.rename(columns=nuevos_nombres)
    return df


def normalizar_tecnico(nombre: str) -> str:
    """Normaliza el nombre del técnico.
    
    - Si viene como nombre completo (ej: 'Maximiliano Albornoz') → mapea a apellido (ej: 'ALBORNOZ')
    - Si ya es apellido solo → lo devuelve en mayúsculas
    - Si es un valor inválido (ej: 'OPCIÓN 1', vacío) → devuelve "" para que la fila se descarte
    """
    if pd.isna(nombre) or not str(nombre).strip():
        return ""
    
    nombre_str = str(nombre).strip()
    nombre_lower = nombre_str.lower()
    
    # Intentar mapeo exacto por nombre completo
    if nombre_lower in TECNICOS_NORMALIZADOS:
        return TECNICOS_NORMALIZADOS[nombre_lower]
    
    # Intentar match parcial — nombre completo contiene la clave o viceversa
    for clave, apellido in TECNICOS_NORMALIZADOS.items():
        if nombre_lower in clave or clave in nombre_lower:
            return apellido

    # Intentar match por apellido solo — buscar si alguna palabra del nombre
    # coincide con el apellido de alguna clave del diccionario
    palabras = nombre_lower.split()
    for palabra in palabras:
        if len(palabra) > 3:  # ignorar palabras cortas: de, la, el, etc.
            for clave, apellido in TECNICOS_NORMALIZADOS.items():
                if palabra in clave.split():
                    return apellido

    log.warning(f"  ⚠ Técnico no reconocido: '{nombre_str}' — fila descartada")
    return ""


def normalizar_supervisor(nombre: str) -> str:
    """Normaliza el nombre del supervisor."""
    if pd.isna(nombre) or not str(nombre).strip():
        return ""
    nombre_lower = str(nombre).strip().lower()
    return SUPERVISORES_NORMALIZADOS.get(nombre_lower, str(nombre).strip().upper())


def normalizar_tipo(tipo: str) -> str:
    """Normaliza el tipo de intervención."""
    if pd.isna(tipo) or not str(tipo).strip():
        return "observacion"
    tipo_lower = str(tipo).strip().lower()
    return TIPOS_NORMALIZADOS.get(tipo_lower, tipo_lower)


def normalizar_fecha(fecha) -> str:
    """Normaliza fecha a formato YYYY-MM-DD."""
    if pd.isna(fecha):
        return datetime.now().strftime("%Y-%m-%d")

    if isinstance(fecha, datetime):
        return fecha.strftime("%Y-%m-%d")

    fecha_str = str(fecha).strip()

    # Intentar varios formatos
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%Y-%m-%dT%H:%M:%S",
                "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(fecha_str[:10], fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue

    log.warning(f"  ⚠ Fecha no reconocida: '{fecha_str}', usando hoy")
    return datetime.now().strftime("%Y-%m-%d")


def normalizar_areas(areas_raw: str) -> str:
    """Convierte las áreas separadas por ; de Forms a JSON array."""
    if pd.isna(areas_raw) or not str(areas_raw).strip():
        return "[]"

    areas = [a.strip() for a in str(areas_raw).split(";") if a.strip()]

    # Validar contra categorías conocidas
    areas_validas = []
    for area in areas:
        # Buscar match parcial (por si Forms trunca o cambia algo)
        matched = False
        for valida in AREAS_VALIDAS:
            if area.lower() in valida.lower() or valida.lower() in area.lower():
                areas_validas.append(valida)
                matched = True
                break
        if not matched:
            areas_validas.append(area)  # Guardar tal cual si no matchea

    return json.dumps(areas_validas, ensure_ascii=False)


def normalizar_calificacion(cal) -> int | None:
    """Extrae el número de calificación (1-5)."""
    if pd.isna(cal):
        return None

    # Si es número directo
    try:
        val = int(float(cal))
        if 1 <= val <= 5:
            return val
    except (ValueError, TypeError):
        pass

    # Si viene como texto "4 - Absorbió y aplicó"
    cal_str = str(cal).strip()
    if cal_str and cal_str[0].isdigit():
        try:
            val = int(cal_str[0])
            if 1 <= val <= 5:
                return val
        except ValueError:
            pass

    log.warning(f"  ⚠ Calificación no reconocida: '{cal}', dejando NULL")
    return None


def normalizar_codcasos(codcasos_raw: str) -> str | None:
    """Convierte codcasos separados por coma a JSON array."""
    if pd.isna(codcasos_raw) or not str(codcasos_raw).strip():
        return None
    casos = [c.strip() for c in str(codcasos_raw).split(",") if c.strip()]
    if not casos:
        return None
    return json.dumps(casos, ensure_ascii=False)


def normalizar_serial(serial_raw: str) -> str | None:
    """Normaliza el serial de ONT."""
    if pd.isna(serial_raw) or not str(serial_raw).strip():
        return None
    return str(serial_raw).strip().upper()


def determinar_motivo(tiene_ot: str) -> str:
    """Genera el motivo basado en el flujo."""
    if pd.isna(tiene_ot) or not str(tiene_ot).strip():
        return "No especificado"
    tiene = str(tiene_ot).strip().lower()
    if "sí" in tiene or "si" in tiene or "reiterado" in tiene:
        return "Reiterado con OT (Flujo A)"
    return "Detectado por pipeline / preventivo (Flujo B)"


def existe_en_db(conn: sqlite3.Connection, tecnico: str, fecha: str,
                 tipo: str, hora_inicio: str) -> bool:
    """Verifica si un registro ya existe en la DB (dedup).

    Usa la combinación (tecnico, fecha, tipo) + hora de inicio de Forms
    como clave natural para evitar duplicados.
    """
    # Primero intenta match exacto con hora
    if hora_inicio:
        cur = conn.execute(
            """SELECT COUNT(*) FROM intervenciones_supervisor
               WHERE tecnico = ? AND fecha = ? AND tipo = ?
               AND fecha_registro LIKE ?""",
            (tecnico, fecha, tipo, f"{hora_inicio[:16]}%"),
        )
        if cur.fetchone()[0] > 0:
            return True

    # Fallback: match por tecnico + fecha + tipo (sin hora)
    # Permite múltiples intervenciones del mismo tipo en el mismo día
    # solo si tienen hora distinta
    if not hora_inicio:
        cur = conn.execute(
            """SELECT COUNT(*) FROM intervenciones_supervisor
               WHERE tecnico = ? AND fecha = ? AND tipo = ?""",
            (tecnico, fecha, tipo),
        )
        if cur.fetchone()[0] > 0:
            return True

    return False


def procesar_fila(row: pd.Series) -> dict | None:
    """Procesa una fila del Excel de Forms y devuelve un dict normalizado.

    Returns None si la fila no es válida.
    """
    tecnico = normalizar_tecnico(row.get("tecnico", ""))
    if not tecnico:
        return None

    supervisor = normalizar_supervisor(row.get("supervisor", ""))
    if not supervisor:
        supervisor = "FEDERICO GRAMAJO"  # Default MVP

    fecha = normalizar_fecha(row.get("fecha"))
    tipo = normalizar_tipo(row.get("tipo", ""))
    areas = normalizar_areas(row.get("areas", ""))
    calificacion = normalizar_calificacion(row.get("calificacion"))
    codcasos = normalizar_codcasos(row.get("codcasos", ""))
    serial = normalizar_serial(row.get("serial", ""))
    observacion = str(row.get("observacion", "")).strip() if not pd.isna(row.get("observacion")) else None
    motivo = determinar_motivo(row.get("tiene_ot", ""))

    # Hora de inicio de Forms (para dedup)
    hora_inicio = ""
    if "hora_inicio" in row and not pd.isna(row["hora_inicio"]):
        hora_inicio = str(row["hora_inicio"])

    return {
        "tecnico": tecnico,
        "supervisor": supervisor,
        "fecha": fecha,
        "tipo": tipo,
        "motivo": motivo,
        "areas_trabajadas": areas,
        "codcasos_ref": codcasos,
        "serial_ref": serial,
        "corrida_ref": None,  # Se llena después si hay corrida TAU del mismo día
        "observacion": observacion if observacion else None,
        "calificacion": calificacion,
        "registrado_por": supervisor,
        "hora_inicio": hora_inicio,  # Solo para dedup, no se guarda en DB
    }


def insertar_intervencion(conn: sqlite3.Connection, datos: dict) -> bool:
    """Inserta una intervención en la DB. Devuelve True si insertó."""
    try:
        conn.execute(
            """INSERT INTO intervenciones_supervisor
               (tecnico, supervisor, fecha, tipo, motivo, areas_trabajadas,
                codcasos_ref, serial_ref, corrida_ref, observacion,
                calificacion, registrado_por, fecha_registro)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                datos["tecnico"],
                datos["supervisor"],
                datos["fecha"],
                datos["tipo"],
                datos["motivo"],
                datos["areas_trabajadas"],
                datos["codcasos_ref"],
                datos["serial_ref"],
                datos["corrida_ref"],
                datos["observacion"],
                datos["calificacion"],
                datos["registrado_por"],
                datos["hora_inicio"] if datos["hora_inicio"] else datetime.now().isoformat(),
            ),
        )
        return True
    except sqlite3.IntegrityError as e:
        log.warning(f"  ⚠ Constraint error para {datos['tecnico']} {datos['fecha']}: {e}")
        return False


def leer_excel_forms(ruta: str) -> pd.DataFrame:
    """Lee el Excel generado por Microsoft Forms."""
    ruta_path = Path(ruta)

    if not ruta_path.exists():
        log.error(f"❌ Archivo no encontrado: {ruta}")
        log.error("   Verificá que OneDrive sincronizó las respuestas del Forms.")
        sys.exit(1)

    log.info(f"Leyendo: {ruta_path.name}")

    df = pd.read_excel(ruta, engine="openpyxl")
    log.info(f"  {len(df)} respuestas encontradas")
    log.info(f"  Columnas: {list(df.columns)}")

    # Mapear columnas
    df = mapear_columnas(df)

    # Verificar columnas mínimas
    requeridas = {"tecnico", "fecha", "tipo"}
    faltantes = requeridas - set(df.columns)
    if faltantes:
        log.error(f"❌ Columnas faltantes después del mapeo: {faltantes}")
        log.error(f"   Columnas disponibles: {list(df.columns)}")
        sys.exit(1)

    return df


def cargar_desde_forms(ruta: str, test: bool = False, forzar: bool = False) -> dict:
    """Flujo principal: lee Forms Excel → valida → inserta en DB.

    Args:
        ruta: path al Excel generado por Forms
        test: si True, no escribe a DB
        forzar: si True, ignora tracking y reprocesa todo

    Returns:
        dict con contadores de resultado
    """
    resultado = {"nuevas": 0, "duplicadas": 0, "invalidas": 0, "errores": 0}

    df = leer_excel_forms(ruta)
    if df.empty:
        log.info("Sin respuestas para procesar.")
        return resultado

    # Cargar tracking
    tracking = cargar_tracking()
    ids_procesados = set(tracking.get("ids_procesados", []))

    conn = None if test else conectar_db()

    try:
        for idx, row in df.iterrows():
            # Dedup por ID de Forms si está disponible
            id_forms = row.get("id_forms")
            if not forzar and not pd.isna(id_forms) and str(id_forms) in ids_procesados:
                resultado["duplicadas"] += 1
                continue

            # Procesar fila
            datos = procesar_fila(row)
            if datos is None:
                log.warning(f"  ⚠ Fila {idx + 2} inválida (sin técnico), saltando")
                resultado["invalidas"] += 1
                continue

            # Dedup en DB
            if conn and not forzar:
                if existe_en_db(conn, datos["tecnico"], datos["fecha"],
                                datos["tipo"], datos["hora_inicio"]):
                    resultado["duplicadas"] += 1
                    continue

            # Insertar
            if test:
                log.info(
                    f"  [TEST] {datos['fecha']} | {datos['tecnico']} | "
                    f"{datos['tipo']} | cal={datos['calificacion']} | "
                    f"áreas={datos['areas_trabajadas']}"
                )
                resultado["nuevas"] += 1
            else:
                if insertar_intervencion(conn, datos):
                    log.info(
                        f"  ✅ {datos['fecha']} | {datos['tecnico']} | "
                        f"{datos['tipo']} | cal={datos['calificacion']}"
                    )
                    resultado["nuevas"] += 1
                else:
                    resultado["errores"] += 1

            # Trackear ID
            if not pd.isna(id_forms):
                ids_procesados.add(str(id_forms))

        if conn:
            conn.commit()

        # Guardar tracking
        if not test:
            tracking["ids_procesados"] = list(ids_procesados)
            tracking["ultimo_id"] = max(
                (int(i) for i in ids_procesados if str(i).isdigit()), default=0
            )
            guardar_tracking(tracking)

    finally:
        if conn:
            conn.close()

    return resultado


def cargar_seed(ruta: str, test: bool = False) -> dict:
    """Carga seed desde un Excel manual (registros del papel).

    El Excel de seed tiene un formato simplificado:
    | Fecha | Técnico | Tipo | Descripción | Calificación |

    Si tiene más columnas, intenta mapearlas igual que el Forms.
    """
    resultado = {"nuevas": 0, "duplicadas": 0, "invalidas": 0, "errores": 0}

    ruta_path = Path(ruta)
    if not ruta_path.exists():
        log.error(f"❌ Archivo seed no encontrado: {ruta}")
        sys.exit(1)

    log.info(f"Cargando seed desde: {ruta_path.name}")
    df = pd.read_excel(ruta, engine="openpyxl")
    log.info(f"  {len(df)} registros encontrados")

    # Intentar mapear columnas (funciona con ambos formatos)
    df = mapear_columnas(df)

    conn = None if test else conectar_db()

    try:
        for idx, row in df.iterrows():
            datos = procesar_fila(row)
            if datos is None:
                # Intento manual para formato simplificado
                cols = list(df.columns)
                if len(cols) >= 3:
                    datos = {
                        "tecnico": normalizar_tecnico(row.iloc[1] if len(cols) > 1 else ""),
                        "supervisor": "FEDERICO GRAMAJO",
                        "fecha": normalizar_fecha(row.iloc[0] if len(cols) > 0 else None),
                        "tipo": normalizar_tipo(str(row.iloc[2]) if len(cols) > 2 else "observacion"),
                        "motivo": "Seed - registro histórico del papel",
                        "areas_trabajadas": "[]",
                        "codcasos_ref": None,
                        "serial_ref": None,
                        "corrida_ref": None,
                        "observacion": str(row.iloc[3]).strip() if len(cols) > 3 and not pd.isna(row.iloc[3]) else None,
                        "calificacion": normalizar_calificacion(row.iloc[4] if len(cols) > 4 else None),
                        "registrado_por": "FEDERICO GRAMAJO",
                        "hora_inicio": "",
                    }

                if not datos or not datos.get("tecnico"):
                    log.warning(f"  ⚠ Fila {idx + 2} inválida, saltando")
                    resultado["invalidas"] += 1
                    continue

            # Marcar como seed
            datos["motivo"] = datos.get("motivo", "") or "Seed - registro histórico del papel"

            if conn:
                if existe_en_db(conn, datos["tecnico"], datos["fecha"],
                                datos["tipo"], ""):
                    resultado["duplicadas"] += 1
                    continue

            if test:
                log.info(
                    f"  [TEST] {datos['fecha']} | {datos['tecnico']} | "
                    f"{datos['tipo']} | cal={datos['calificacion']} | "
                    f"obs={datos.get('observacion', '')[:50]}"
                )
                resultado["nuevas"] += 1
            else:
                if insertar_intervencion(conn, datos):
                    log.info(
                        f"  ✅ {datos['fecha']} | {datos['tecnico']} | "
                        f"{datos['tipo']} | cal={datos['calificacion']}"
                    )
                    resultado["nuevas"] += 1
                else:
                    resultado["errores"] += 1

        if conn:
            conn.commit()

    finally:
        if conn:
            conn.close()

    return resultado


def mostrar_resumen() -> None:
    """Muestra las intervenciones cargadas en la DB."""
    conn = conectar_db()

    try:
        # Total
        total = conn.execute(
            "SELECT COUNT(*) FROM intervenciones_supervisor"
        ).fetchone()[0]
        log.info(f"\nTotal de intervenciones registradas: {total}")

        if total == 0:
            return

        # Por técnico
        log.info("\nPor técnico:")
        rows = conn.execute(
            """SELECT tecnico, COUNT(*) as n,
                      ROUND(AVG(calificacion), 1) as cal_prom,
                      MIN(fecha) as primera, MAX(fecha) as ultima
               FROM intervenciones_supervisor
               GROUP BY tecnico
               ORDER BY n DESC"""
        ).fetchall()
        for r in rows:
            log.info(
                f"  {r[0]:<20s}  {r[1]:>3} intervenciones  "
                f"cal_prom={r[2]}  ({r[3]} → {r[4]})"
            )

        # Por tipo
        log.info("\nPor tipo:")
        rows = conn.execute(
            """SELECT tipo, COUNT(*) as n
               FROM intervenciones_supervisor
               GROUP BY tipo ORDER BY n DESC"""
        ).fetchall()
        for r in rows:
            log.info(f"  {r[0]:<25s}  {r[1]:>3}")

        # Por área trabajada (top 5)
        log.info("\nÁreas más trabajadas:")
        rows = conn.execute(
            "SELECT areas_trabajadas FROM intervenciones_supervisor"
        ).fetchall()
        conteo_areas = {}
        for r in rows:
            try:
                areas = json.loads(r[0]) if r[0] else []
                for a in areas:
                    conteo_areas[a] = conteo_areas.get(a, 0) + 1
            except (json.JSONDecodeError, TypeError):
                continue
        for area, n in sorted(conteo_areas.items(), key=lambda x: -x[1])[:8]:
            log.info(f"  {area:<50s}  {n:>3}")

        # Impacto evaluado
        evaluados = conn.execute(
            "SELECT COUNT(*) FROM intervenciones_supervisor WHERE impacto_evaluado = 1"
        ).fetchone()[0]
        log.info(f"\nCon impacto evaluado por perfilador: {evaluados}/{total}")

        if evaluados > 0:
            log.info("\nImpacto promedio por calificación:")
            rows = conn.execute(
                """SELECT calificacion,
                          COUNT(*) as n,
                          ROUND(AVG(delta_tasa), 4) as delta_prom
                   FROM intervenciones_supervisor
                   WHERE impacto_evaluado = 1 AND calificacion IS NOT NULL
                   GROUP BY calificacion
                   ORDER BY calificacion"""
            ).fetchall()
            for r in rows:
                delta = r[2] * 100 if r[2] else 0
                signo = "+" if delta > 0 else ""
                log.info(
                    f"  Calificación {r[0]}: {r[1]:>3} casos, "
                    f"delta tasa promedio: {signo}{delta:.1f}%"
                )

    finally:
        conn.close()


# ========= MAIN =========
def main():
    parser = argparse.ArgumentParser(
        description="Carga acompañamientos desde Microsoft Forms a pipeline.db"
    )
    parser.add_argument(
        "--test", action="store_true",
        help="Modo prueba: lee y valida pero no escribe a DB"
    )
    parser.add_argument(
        "--seed", type=str, default=None,
        help="Ruta a Excel manual para carga inicial (registros del papel)"
    )
    parser.add_argument(
        "--resumen", action="store_true",
        help="Muestra resumen de intervenciones cargadas"
    )
    parser.add_argument(
        "--forzar", action="store_true",
        help="Ignora tracking y reprocesa todas las filas"
    )
    parser.add_argument(
        "--ruta", type=str, default=None,
        help="Ruta al Excel de Forms (override de config.json)"
    )
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("Carga de acompañamientos — Pipeline FTTH Tucumán")
    log.info("=" * 60)

    if args.resumen:
        mostrar_resumen()
        return

    if args.seed:
        resultado = cargar_seed(args.seed, test=args.test)
    else:
        # Determinar ruta del Excel de Forms
        ruta = args.ruta
        if not ruta:
            config = cargar_config()
            ruta = config.get("forms_excel")

        if not ruta:
            log.error("❌ No se especificó ruta al Excel de Forms.")
            log.error("   Opciones:")
            log.error("   1. Agregar a config.json: \"acompañamiento\": {\"forms_excel\": \"C:\\\\...\\\\archivo.xlsx\"}")
            log.error("   2. Usar --ruta C:\\ruta\\al\\archivo.xlsx")
            sys.exit(1)

        resultado = cargar_desde_forms(ruta, test=args.test, forzar=args.forzar)

    # Resumen
    log.info("=" * 60)
    if args.test:
        log.info("[MODO TEST — nada se escribió a la DB]")
    log.info(f"  Nuevas:     {resultado['nuevas']}")
    log.info(f"  Duplicadas: {resultado['duplicadas']}")
    log.info(f"  Inválidas:  {resultado['invalidas']}")
    log.info(f"  Errores:    {resultado['errores']}")
    log.info("=" * 60)

    if resultado["nuevas"] > 0 and not args.test:
        log.info("✅ Acompañamientos cargados exitosamente")
    elif resultado["nuevas"] == 0 and resultado["duplicadas"] > 0:
        log.info("Sin novedades — todas las respuestas ya estaban cargadas")
    elif args.test and resultado["nuevas"] > 0:
        log.info("✅ Test OK — datos válidos, listos para cargar sin --test")


if __name__ == "__main__":
    main()
