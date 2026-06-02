"""
pipeline_config.py — Configuración compartida del pipeline FTTH.

Todos los scripts importan desde acá. Un solo lugar para cambiar.

Uso:
    from pipeline_config import cfg, mvp_filtrar, mvp_activo, mvp_supervisor

Ejemplos:
    # Filtrar un DataFrame por supervisor MVP
    df = mvp_filtrar(df, col="supervisor")

    # Verificar si un supervisor está en scope
    if not mvp_activo() or mvp_supervisor_ok("FEDERICO GRAMAJO"):
        procesar(...)

    # Leer cualquier valor del config
    smtp_host = cfg("smtp.host", default="smtp.gmail.com")
"""

import json
import logging
from pathlib import Path

import pandas as pd

# ========= PATHS =========
CONFIG_FILE = Path(r"C:\Dx_db\config.json")

log = logging.getLogger(__name__)

# ========= CARGA =========
_cache: dict | None = None


def _cargar() -> dict:
    global _cache
    if _cache is not None:
        return _cache
    if not CONFIG_FILE.exists():
        log.warning(f"config.json no encontrado en {CONFIG_FILE} — usando defaults")
        _cache = {}
        return _cache
    try:
        with CONFIG_FILE.open(encoding="utf-8") as f:
            _cache = json.load(f)
    except Exception as e:
        log.error(f"Error leyendo config.json: {e}")
        _cache = {}
    return _cache


def recargar():
    """Fuerza recarga del config desde disco (útil en tests)."""
    global _cache
    _cache = None
    return _cargar()


def cfg(clave: str, default=None):
    """Lee un valor del config por clave con notación de punto.

    Ejemplos:
        cfg("smtp.host")           → "smtp.gmail.com"
        cfg("tau.delay", 0.3)      → 0.3
        cfg("mvp.supervisor")      → "FEDERICO GRAMAJO"
        cfg("paths.db")            → "C:\\Dx_db\\pipeline.db"
    """
    data = _cargar()
    partes = clave.split(".")
    val = data
    for p in partes:
        if not isinstance(val, dict):
            return default
        val = val.get(p)
        if val is None:
            return default
    return val


# ========= MVP =========
def mvp_activo() -> bool:
    """True si el modo MVP está activado en config.json."""
    return bool(cfg("mvp.activo", False))


def mvp_supervisor() -> str | None:
    """Nombre del supervisor en scope para el MVP, o None si no hay MVP."""
    if not mvp_activo():
        return None
    sup = cfg("mvp.supervisor", "")
    return sup.strip().upper() if sup else None


def mvp_supervisor_ok(nombre_supervisor: str) -> bool:
    """True si el supervisor dado está en scope (o si MVP no está activo)."""
    if not mvp_activo():
        return True
    sup = mvp_supervisor()
    if not sup:
        return True
    return nombre_supervisor.strip().upper() == sup


def mvp_filtrar(df: pd.DataFrame,
                col: str = "supervisor",
                log_prefix: str = "") -> pd.DataFrame:
    """Filtra un DataFrame al supervisor MVP si está activo.

    Args:
        df:         DataFrame con columna de supervisor.
        col:        Nombre de la columna a filtrar.
        log_prefix: Prefijo para el mensaje de log (ej: "TAU").

    Returns:
        DataFrame filtrado (o el original si MVP no está activo).
    """
    if not mvp_activo():
        return df

    sup = mvp_supervisor()
    if not sup:
        return df

    if col not in df.columns:
        log.warning(f"{log_prefix} MVP activo pero columna '{col}' no existe — sin filtro")
        return df

    total_antes = len(df)
    mask = df[col].astype(str).str.strip().str.upper() == sup
    df_filtrado = df[mask].copy().reset_index(drop=True)

    log.info(
        f"{log_prefix}{'  ' if log_prefix else ''}"
        f"[MVP] Filtro activo → supervisor='{sup}' | "
        f"{len(df_filtrado)}/{total_antes} filas"
    )

    if len(df_filtrado) == 0:
        log.warning(
            f"{log_prefix} [MVP] ⚠ 0 filas tras el filtro. "
            f"Verificá que el supervisor '{sup}' existe en la columna '{col}'."
        )

    return df_filtrado


# ========= SHORTCUTS COMUNES =========
def get_db_path() -> Path:
    return Path(cfg("paths.db", r"C:\Dx_db\pipeline.db"))


def get_datos_dir() -> Path:
    return Path(cfg("paths.datos",
                    r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos"))


def get_scripts_dir() -> Path:
    return Path(cfg("paths.scripts", r"C:\Dx_pipeline"))


def get_smtp() -> dict:
    return {
        "host":     cfg("smtp.host", "smtp.gmail.com"),
        "port":     cfg("smtp.port", 587),
        "user":     cfg("smtp.user", ""),
        "password": cfg("smtp.password", ""),
    }


def get_whatsapp() -> dict:
    return {
        "phone_number_id": cfg("whatsapp.phone_number_id", ""),
        "token":           cfg("whatsapp.token", ""),
        "api_version":     cfg("whatsapp.api_version", "v20.0"),
        "modo_prueba":     cfg("whatsapp.modo_prueba", True),
    }


def get_tau() -> dict:
    return {
        "delay":           cfg("tau.delay", 0.3),
        "delay_lote":      cfg("tau.delay_lote", 3),
        "pausa_entre_onts":cfg("tau.pausa_entre_onts", 0.5),
        "rescate_timeout": cfg("tau.rescate_timeout", 5),
        "rescate_cache_dias": cfg("tau.rescate_cache_dias", 7),
    }


def log_config_resumen():
    """Loguea un resumen del config activo (sin mostrar credenciales)."""
    mvp = mvp_activo()
    sup = mvp_supervisor()
    tau = get_tau()
    log.info("=" * 50)
    log.info("Configuración activa:")
    log.info(f"  DB:       {get_db_path()}")
    log.info(f"  Datos:    {get_datos_dir()}")
    log.info(f"  SMTP:     {get_smtp()['host']}:{get_smtp()['port']}")
    log.info(f"  WA modo:  {'PRUEBA' if get_whatsapp()['modo_prueba'] else 'PRODUCCIÓN'}")
    log.info(f"  TAU delay:{tau['delay']}s | lote:{tau['delay_lote']}s")
    if mvp:
        log.info(f"  MVP:      ✅ ACTIVO → supervisor='{sup}'")
    else:
        log.info(f"  MVP:      ❌ inactivo (todos los supervisores)")
    log.info("=" * 50)
