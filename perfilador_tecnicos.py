#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
perfilador_tecnicos.py — Perfilamiento longitudinal por técnico (post-TAU)
Versión 1.0 — Mayo 2026

Adaptado al schema REAL de pipeline.db:
  ot_intervenciones: sin estado_ot, sin corrida
  tau_lecturas: sin codcaso/tecnico/supervisor/corrida, usa id_ot + fecha_consulta

Corre como etapa 4.5 del orquestador, después de TAU.
Escribe a: perfil_tecnicos, perfil_detalle_ot, alertas_infraestructura,
           clientes_ciclo, alertas_tempranas
Exporta JSON + Excel para alimentar al agente de calidad.
"""

import json
import logging
import os
import sqlite3
import sys
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

# ═══════════════════════════════════════════════════════════════════
# CONFIGURACIÓN
# ═══════════════════════════════════════════════════════════════════

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = Path(r"C:\Dx_db\pipeline.db")
CONFIG_PATH = Path(r"C:\Dx_db\config.json")
EXPORT_DIR = BASE_DIR / "datos" / "perfilador"

ESTADOS_FALLA = {
    "INTERRUPTED",  # LOSi — corte brusco, fibra cortada, daño físico, desconexión abrupta
    "DEGRADED",     # BIP errors > 100 downstream — falla de transmisión aunque rx sea correcto
}
# Excluidos de numerador Y denominador
ESTADOS_EXCLUIR_DENOM = {
    "SWITCHED_OFF",  # Dying Gasp — apagado ordenado, no es incidente de red
    "DESCONOCIDO",   # Bug TAU — no corresponde a estado real
    "UNKNOW",        # Bug TAU — no corresponde a estado real
}
ESTADOS_OK = {"OK"}  # TAU puede enviarlo explícito o como NULL (ambos = sano)
CHECKPOINTS = [1, 7, 14, 21, 30]
TOLERANCIA_DIAS = 3
VENTANAS_DIAS = [30, 60, 90]

# Umbrales de alerta temprana
RX_MARGINAL_MAX = -24.5      # umbral oficial TAU para REDUCED_ROBUSTNESS (rx < -24.5 dBm)
RX_SIN_POTENCIA = -30.0      # sin potencia — falla inminente o ya ocurrida
DIAS_ALERTA_TEMPRANA = 14
MIN_OTS_CICLO = 3
VENTANA_CICLO_DIAS = 60
MIN_TECNICOS_INFRA = 2

CORRIDA = datetime.now().strftime("%Y-%m-%dT%H:%M:%S")
HOY = datetime.now().date()

# ═══════════════════════════════════════════════════════════════════
# LOGGING
# ═══════════════════════════════════════════════════════════════════

log_dir = BASE_DIR / "trash"
log_dir.mkdir(exist_ok=True)
log_file = log_dir / f"perfilador_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.FileHandler(str(log_file), encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger("perfilador")


# ═══════════════════════════════════════════════════════════════════
# CONFIG
# ═══════════════════════════════════════════════════════════════════

def cargar_config():
    """Carga config.json y devuelve supervisor MVP o None si masivo."""
    if not CONFIG_PATH.exists():
        log.warning("⚠ config.json no encontrado, usando defaults (MVP FEDERICO GRAMAJO)")
        return "FEDERICO GRAMAJO"
    try:
        config = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        mvp = config.get("mvp", {})
        if mvp.get("activo", False):
            sup = mvp.get("supervisor", "FEDERICO GRAMAJO")
            log.info(f"Modo MVP — supervisor: {sup}")
            return sup
        log.info("Modo MASIVO — todos los supervisores")
        return None
    except Exception as e:
        log.error(f"❌ Error leyendo config.json: {e}")
        return "FEDERICO GRAMAJO"


# ═══════════════════════════════════════════════════════════════════
# BASE DE DATOS
# ═══════════════════════════════════════════════════════════════════

def conectar_db():
    if not DB_PATH.exists():
        log.error(f"❌ No existe pipeline.db en {DB_PATH}")
        sys.exit(1)
    conn = sqlite3.connect(str(DB_PATH), timeout=30)
    conn.execute("PRAGMA journal_mode=WAL")
    return conn


def crear_tablas(conn):
    """Crea las 5 tablas del perfilador si no existen."""
    stmts = [
        """CREATE TABLE IF NOT EXISTS perfil_tecnicos (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            tecnico         TEXT,
            supervisor      TEXT,
            corrida         TEXT,
            ots_totales     INTEGER,
            ots_services    INTEGER,
            ots_instalacion INTEGER,
            ots_reparacion  INTEGER,
            ots_otras       INTEGER,
            salud_dia_1     REAL,
            salud_dia_7     REAL,
            salud_dia_14    REAL,
            salud_dia_21    REAL,
            salud_dia_30    REAL,
            tasa_falla_30d  REAL,
            tasa_falla_60d  REAL,
            tasa_falla_90d  REAL,
            delta_tasa_30d  REAL,
            aceleracion     REAL,
            tasa_services   REAL,
            tasa_instalacion REAL,
            tasa_reparacion REAL,
            carga_diaria_promedio REAL,
            tasa_falla_carga_baja REAL,
            tasa_falla_carga_media REAL,
            tasa_falla_carga_alta REAL,
            varianza_semanal REAL,
            dias_en_dataset INTEGER,
            tasa_falla_primer_mes REAL,
            onts_riesgo_alto INTEGER DEFAULT 0,
            onts_riesgo_medio INTEGER DEFAULT 0,
            fecha_calculo   TEXT,
            UNIQUE(tecnico, corrida)
        )""",
        """CREATE TABLE IF NOT EXISTS perfil_detalle_ot (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            codcaso         TEXT,
            tecnico         TEXT,
            supervisor      TEXT,
            clasificacion_ot TEXT,
            fecha_cierre    TEXT,
            serial_number   TEXT,
            numero_identificacion TEXT,
            estado_dia_1    TEXT,
            rx_ont_dia_1    REAL,
            estado_dia_7    TEXT,
            rx_ont_dia_7    REAL,
            estado_dia_14   TEXT,
            rx_ont_dia_14   REAL,
            estado_dia_21   TEXT,
            rx_ont_dia_21   REAL,
            estado_dia_30   TEXT,
            rx_ont_dia_30   REAL,
            olt             TEXT,
            slot            TEXT,
            port            TEXT,
            degradacion_progresiva INTEGER DEFAULT 0,
            falla_inmediata INTEGER DEFAULT 0,
            corrida         TEXT,
            UNIQUE(codcaso, corrida)
        )""",
        """CREATE TABLE IF NOT EXISTS alertas_infraestructura (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            olt             TEXT,
            slot            TEXT,
            port            TEXT,
            tecnicos_afectados TEXT,
            cant_tecnicos   INTEGER,
            cant_fallas     INTEGER,
            cant_ots_total  INTEGER,
            tasa_falla_port REAL,
            tasa_falla_olt  REAL,
            corrida         TEXT,
            fecha           TEXT,
            UNIQUE(olt, slot, port, corrida)
        )""",
        """CREATE TABLE IF NOT EXISTS clientes_ciclo (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            numero_identificacion TEXT,
            cant_ots        INTEGER,
            tecnicos_involucrados TEXT,
            codcasos        TEXT,
            patron          TEXT,
            corrida         TEXT,
            fecha           TEXT,
            UNIQUE(numero_identificacion, corrida)
        )""",
        """CREATE TABLE IF NOT EXISTS alertas_tempranas (
            id              INTEGER PRIMARY KEY AUTOINCREMENT,
            serial_number   TEXT,
            codcaso         TEXT,
            tecnico         TEXT,
            supervisor      TEXT,
            fecha_cierre    TEXT,
            dias_desde_cierre INTEGER,
            rx_ont_actual   REAL,
            rx_ont_anterior REAL,
            estado_actual   TEXT,
            riesgo          TEXT,
            motivo_riesgo   TEXT,
            pendiente_rx    REAL,
            olt             TEXT,
            slot            TEXT,
            port            TEXT,
            corrida         TEXT,
            fecha           TEXT,
            UNIQUE(serial_number, corrida)
        )""",
    ]
    for stmt in stmts:
        conn.execute(stmt)
    conn.commit()
    log.info("✅ Tablas del perfilador verificadas")


def _reclasificar_por_rx(row):
    """
    Para OLTs Nokia que no reportan estado (DESCONOCIDO/UNKNOW),
    determina el estado real en base al rx_ont del momento.

    Sin rx_ont → indeterminado, se mantiene DESCONOCIDO (excluido del denominador)
    rx >= -24.5 dBm → OK (señal buena)
    -24.5 > rx >= -30  → REDUCED_ROBUSTNESS (degradación óptica)
    rx < -30 dBm       → INTERRUPTED (sin potencia)
    """
    rx = row["rx_ont"]
    if pd.isna(rx):
        return row["estado_servicio"]  # indeterminado, no tocar
    if rx < RX_SIN_POTENCIA:
        return "INTERRUPTED"
    if rx < RX_MARGINAL_MAX:
        return "REDUCED_ROBUSTNESS"
    return "OK"


# ═══════════════════════════════════════════════════════════════════
# CARGA DE DATOS (schema real)
# ═══════════════════════════════════════════════════════════════════

def cargar_datos(conn, supervisor_filtro):
    """
    Carga OTs y lecturas TAU en DataFrames.
    Schema real:
      ot_intervenciones: id_ot, codcaso, tecnico, supervisor, fecha_cierre,
                         clasificacion_ot, numero_identificacion, serial_number, ...
                         (sin estado_ot, sin corrida)
      tau_lecturas: id_lectura, id_ot, serial_number, fecha_consulta,
                    estado_servicio, rx_ont, olt, slot, port, ...
                    (sin codcaso, sin tecnico, sin supervisor, sin corrida)
    """
    filtro_sup = ""
    params_ot = []
    if supervisor_filtro:
        filtro_sup = " WHERE supervisor = ?"
        params_ot = [supervisor_filtro]

    query_ots = f"""
        SELECT id_ot, codcaso, tecnico, supervisor, fecha_cierre,
               clasificacion_ot, numero_identificacion, serial_number,
               tipo_trabajo, calle, localidad, equipos,
               pod1d, pod_nac
        FROM ot_intervenciones
        {filtro_sup}
    """
    df_ots = pd.read_sql(query_ots, conn, params=params_ot)

    if df_ots.empty:
        return df_ots, pd.DataFrame()

    # Parsear fechas
    df_ots["fecha_cierre_dt"] = pd.to_datetime(df_ots["fecha_cierre"], errors="coerce")
    df_ots = df_ots.dropna(subset=["fecha_cierre_dt"])

    # clasificacion_ot puede ser NULL en la DB actual
    df_ots["clasificacion_ot"] = df_ots["clasificacion_ot"].fillna("Sin clasificar")

    # Cargar lecturas TAU para los seriales relevantes
    seriales = df_ots["serial_number"].dropna().unique().tolist()
    if not seriales:
        log.warning("⚠ Ninguna OT tiene serial_number — no hay lecturas TAU posibles")
        return df_ots, pd.DataFrame()

    # Cargar en batches
    batch_size = 500
    dfs_tau = []
    for i in range(0, len(seriales), batch_size):
        batch = seriales[i : i + batch_size]
        placeholders = ",".join(["?"] * len(batch))
        query_tau = f"""
            SELECT id_lectura, id_ot, serial_number,
                   fecha_consulta, estado_servicio, rx_ont,
                   olt, slot, port
            FROM tau_lecturas
            WHERE serial_number IN ({placeholders})
        """
        df_batch = pd.read_sql(query_tau, conn, params=batch)
        dfs_tau.append(df_batch)

    df_tau = pd.concat(dfs_tau, ignore_index=True) if dfs_tau else pd.DataFrame()

    if not df_tau.empty:
        df_tau["fecha_consulta_dt"] = pd.to_datetime(df_tau["fecha_consulta"], errors="coerce")
        df_tau["rx_ont"] = pd.to_numeric(df_tau["rx_ont"], errors="coerce")

        # NULL en estado_servicio = ONT funcionando bien (TAU solo marca las problemáticas)
        # TAU también puede enviar "OK" explícito — ambos son el mismo estado
        df_tau["estado_servicio"] = df_tau["estado_servicio"].fillna("OK")

        # OLTs Nokia no reportan estado — DESCONOCIDO/UNKNOW se reclasifica por rx_ont
        # Con rx disponible: asignamos el estado real basado en potencia óptica
        # Sin rx: genuinamente indeterminado → se excluye del denominador
        mask_desc = df_tau["estado_servicio"].isin({"DESCONOCIDO", "UNKNOW"})
        if mask_desc.any():
            df_tau.loc[mask_desc, "estado_servicio"] = df_tau[mask_desc].apply(
                _reclasificar_por_rx, axis=1
            )
            reclasificados = (~df_tau.loc[mask_desc, "estado_servicio"].isin({"DESCONOCIDO", "UNKNOW"})).sum()
            log.info(f"   Reclasificados por rx_ont: {reclasificados} DESCONOCIDO/UNKNOW → estado real")

        # Enriquecer tau_lecturas con tecnico/supervisor via JOIN con ot_intervenciones
        ot_map = df_ots[["id_ot", "tecnico", "supervisor", "codcaso"]].drop_duplicates(subset=["id_ot"])
        df_tau = df_tau.merge(ot_map, on="id_ot", how="left")

    # Excluir ONTs en ont_excluidas
    try:
        df_excl = pd.read_sql("SELECT serial_number FROM ont_excluidas", conn)
        excluidos = set(df_excl["serial_number"].tolist())
        if excluidos:
            n_antes = len(df_ots)
            df_ots = df_ots[~df_ots["serial_number"].isin(excluidos)]
            if not df_tau.empty:
                df_tau = df_tau[~df_tau["serial_number"].isin(excluidos)]
            n_excl = n_antes - len(df_ots)
            if n_excl > 0:
                log.info(f"   Excluidas {n_excl} OTs por ont_excluidas")
    except Exception:
        pass

    log.info(f"✅ Datos: {len(df_ots)} OTs, {len(df_tau)} lecturas TAU, {len(seriales)} seriales")
    return df_ots, df_tau


# ═══════════════════════════════════════════════════════════════════
# UTILIDADES
# ═══════════════════════════════════════════════════════════════════

def _lectura_en_checkpoint(df_tau_serial, fecha_cierre_dt, dia_checkpoint):
    """
    Encuentra la lectura TAU más cercana al checkpoint (fecha_cierre + N días).
    Devuelve (estado_servicio, rx_ont) o (None, None).
    """
    if df_tau_serial.empty:
        return None, None

    target = fecha_cierre_dt + timedelta(days=dia_checkpoint)
    df = df_tau_serial.copy()
    df["_delta"] = (df["fecha_consulta_dt"] - target).abs()
    df = df[df["_delta"] <= timedelta(days=TOLERANCIA_DIAS)]

    if df.empty:
        return None, None

    best = df.loc[df["_delta"].idxmin()]
    return best.get("estado_servicio"), best.get("rx_ont")


def _tasa_falla(estados):
    """Calcula tasa de falla excluyendo SWITCHED_OFF del denominador."""
    if not estados:
        return None
    total = sum(1 for e in estados if e and e not in ESTADOS_EXCLUIR_DENOM)
    if total == 0:
        return None
    fallas = sum(1 for e in estados if e in ESTADOS_FALLA)
    return round(fallas / total, 4)


def _ultimo_estado_serial(df_tau, serial):
    """Devuelve la última lectura TAU (fila completa) para un serial."""
    df = df_tau[df_tau["serial_number"] == serial].copy()
    if df.empty:
        return None
    df = df.sort_values("fecha_consulta_dt", ascending=False)
    return df.iloc[0]


# ═══════════════════════════════════════════════════════════════════
# DIM 1 — DETALLE POR OT + CURVA DE SALUD
# ═══════════════════════════════════════════════════════════════════

def generar_detalle_ot(df_ots, df_tau):
    """
    Para cada OT con serial, busca lecturas TAU en checkpoints post-cierre.
    """
    rows = []
    ots_con_serial = df_ots[df_ots["serial_number"].notna()].copy()

    if df_tau.empty:
        log.info("   Sin lecturas TAU — detalle OT vacío")
        return pd.DataFrame()

    for _, ot in ots_con_serial.iterrows():
        serial = ot["serial_number"]
        fcierre = ot["fecha_cierre_dt"]

        # Lecturas TAU para este serial, desde ~1 día antes del cierre
        tau_s = df_tau[
            (df_tau["serial_number"] == serial)
            & (df_tau["fecha_consulta_dt"] >= fcierre - timedelta(days=1))
        ].copy()

        row = {
            "codcaso": ot.get("codcaso") or ot.get("id_ot"),
            "tecnico": ot["tecnico"],
            "supervisor": ot["supervisor"],
            "clasificacion_ot": ot.get("clasificacion_ot"),
            "fecha_cierre": ot["fecha_cierre"],
            "serial_number": serial,
            "numero_identificacion": ot.get("numero_identificacion"),
            "olt": None,
            "slot": None,
            "port": None,
            "degradacion_progresiva": 0,
            "falla_inmediata": 0,
            "corrida": CORRIDA,
        }

        # Ubicación de red (de la lectura más reciente)
        if not tau_s.empty:
            ultima = tau_s.sort_values("fecha_consulta_dt", ascending=False).iloc[0]
            row["olt"] = ultima.get("olt")
            row["slot"] = ultima.get("slot")
            row["port"] = ultima.get("port")

        # Checkpoints
        prev_ok = None
        for dia in CHECKPOINTS:
            estado, rx = _lectura_en_checkpoint(tau_s, fcierre, dia)
            row[f"estado_dia_{dia}"] = estado
            row[f"rx_ont_dia_{dia}"] = rx

            if dia == 1 and estado in ESTADOS_FALLA:
                row["falla_inmediata"] = 1
            if prev_ok and estado in ESTADOS_FALLA:
                row["degradacion_progresiva"] = 1
            if estado == "OK":
                prev_ok = True

        rows.append(row)

    df = pd.DataFrame(rows)
    log.info(f"✅ Detalle OT: {len(df)} OTs con checkpoints")
    return df


def calcular_curva_salud_tecnico(df_detalle, tecnico):
    """Calcula % OK en cada checkpoint para un técnico."""
    dt = df_detalle[df_detalle["tecnico"] == tecnico]
    curva = {}
    for dia in CHECKPOINTS:
        col = f"estado_dia_{dia}"
        if col not in dt.columns:
            curva[f"salud_dia_{dia}"] = None
            continue
        estados = dt[col].dropna()
        if len(estados) == 0:
            curva[f"salud_dia_{dia}"] = None
        else:
            ok = (estados == "OK").sum()
            excl = (estados == "SWITCHED_OFF").sum()
            denom = len(estados) - excl
            curva[f"salud_dia_{dia}"] = round(ok / denom, 4) if denom > 0 else None
    return curva


# ═══════════════════════════════════════════════════════════════════
# DIM 2 — TASA DE FALLA + TENDENCIA
# ═══════════════════════════════════════════════════════════════════

def calcular_tasas_falla(df_ots, df_tau, tecnico):
    """Tasa de falla en ventanas de 30, 60 y 90 días."""
    ots_tec = df_ots[df_ots["tecnico"] == tecnico].copy()
    tasas = {}

    for ventana in VENTANAS_DIAS:
        corte = HOY - timedelta(days=ventana)
        ots_ventana = ots_tec[
            (ots_tec["fecha_cierre_dt"].dt.date >= corte)
            & (ots_tec["serial_number"].notna())
        ]

        estados_ultimos = []
        for _, ot in ots_ventana.iterrows():
            ultimo = _ultimo_estado_serial(df_tau, ot["serial_number"])
            if ultimo is not None and ultimo.get("estado_servicio"):
                estados_ultimos.append(ultimo["estado_servicio"])

        tasas[f"tasa_falla_{ventana}d"] = _tasa_falla(estados_ultimos)

    t30 = tasas.get("tasa_falla_30d")
    t60 = tasas.get("tasa_falla_60d")
    tasas["delta_tasa_30d"] = round(t30 - t60, 4) if t30 is not None and t60 is not None else None

    return tasas


def calcular_tasas_por_tipo(df_ots, df_tau, tecnico):
    """Tasa de falla por clasificacion_ot."""
    ots_tec = df_ots[
        (df_ots["tecnico"] == tecnico)
        & (df_ots["serial_number"].notna())
    ]
    tasas = {}
    for tipo, col in [("Services", "tasa_services"), ("Instalacion", "tasa_instalacion"), ("Reparacion", "tasa_reparacion")]:
        ots_tipo = ots_tec[ots_tec["clasificacion_ot"] == tipo]
        estados = []
        for _, ot in ots_tipo.iterrows():
            ultimo = _ultimo_estado_serial(df_tau, ot["serial_number"])
            if ultimo is not None and ultimo.get("estado_servicio"):
                estados.append(ultimo["estado_servicio"])
        tasas[col] = _tasa_falla(estados)
    return tasas


# ═══════════════════════════════════════════════════════════════════
# DIM 3 — INFRAESTRUCTURA
# ═══════════════════════════════════════════════════════════════════

def detectar_infraestructura(df_tau, df_ots):
    """
    Detecta OLT/slot/port con fallas de 2+ técnicos distintos.
    """
    if df_tau.empty:
        return pd.DataFrame()

    # Últimas lecturas por serial
    ultimas = df_tau.sort_values("fecha_consulta_dt").groupby("serial_number").last().reset_index()
    ultimas = ultimas[
        ultimas["olt"].notna()
        & ultimas["slot"].notna()
        & ultimas["port"].notna()
    ].copy()

    if ultimas.empty:
        return pd.DataFrame()

    ultimas["es_falla"] = ultimas["estado_servicio"].isin(ESTADOS_FALLA).astype(int)
    ultimas["no_excluido"] = (~ultimas["estado_servicio"].isin(ESTADOS_EXCLUIR_DENOM)).astype(int)

    rows = []
    for (olt, slot, port), grp in ultimas.groupby(["olt", "slot", "port"]):
        fallas = grp[grp["es_falla"] == 1]
        tecnicos_falla = fallas["tecnico"].dropna().unique().tolist()

        if len(tecnicos_falla) < MIN_TECNICOS_INFRA:
            continue

        total_no_excl = grp["no_excluido"].sum()
        cant_fallas = grp["es_falla"].sum()
        tasa_port = round(cant_fallas / total_no_excl, 4) if total_no_excl > 0 else 0

        olt_grp = ultimas[ultimas["olt"] == olt]
        olt_no_excl = olt_grp["no_excluido"].sum()
        olt_fallas = olt_grp["es_falla"].sum()
        tasa_olt = round(olt_fallas / olt_no_excl, 4) if olt_no_excl > 0 else 0

        rows.append({
            "olt": olt,
            "slot": slot,
            "port": port,
            "tecnicos_afectados": json.dumps(tecnicos_falla, ensure_ascii=False),
            "cant_tecnicos": len(tecnicos_falla),
            "cant_fallas": int(cant_fallas),
            "cant_ots_total": len(grp),
            "tasa_falla_port": tasa_port,
            "tasa_falla_olt": tasa_olt,
            "corrida": CORRIDA,
            "fecha": HOY.isoformat(),
        })

    df = pd.DataFrame(rows)
    if not df.empty:
        log.info(f"✅ Infraestructura: {len(df)} ports con fallas multi-técnico")
    else:
        log.info("   Sin alertas de infraestructura")
    return df


# ═══════════════════════════════════════════════════════════════════
# CLIENTES EN CICLO
# ═══════════════════════════════════════════════════════════════════

def detectar_clientes_ciclo(df_ots, df_tau):
    """DNIs con 3+ OTs en 60 días."""
    corte = HOY - timedelta(days=VENTANA_CICLO_DIAS)
    recientes = df_ots[
        (df_ots["fecha_cierre_dt"].dt.date >= corte)
        & (df_ots["numero_identificacion"].notna())
        & (df_ots["numero_identificacion"] != "")
    ].copy()

    rows = []
    for dni, grp in recientes.groupby("numero_identificacion"):
        if len(grp) < MIN_OTS_CICLO:
            continue

        grp_sorted = grp.sort_values("fecha_cierre_dt")
        tecnicos = grp_sorted["tecnico"].dropna().unique().tolist()
        codcasos = grp_sorted.apply(
            lambda r: r["codcaso"] if pd.notna(r.get("codcaso")) else r["id_ot"], axis=1
        ).tolist()

        patron = _clasificar_patron_ciclo(grp_sorted, df_tau)

        rows.append({
            "numero_identificacion": dni,
            "cant_ots": len(grp),
            "tecnicos_involucrados": json.dumps(tecnicos, ensure_ascii=False),
            "codcasos": json.dumps(codcasos, ensure_ascii=False),
            "patron": patron,
            "corrida": CORRIDA,
            "fecha": HOY.isoformat(),
        })

    df = pd.DataFrame(rows)
    if not df.empty:
        log.info(f"✅ Clientes en ciclo: {len(df)} DNIs con {MIN_OTS_CICLO}+ OTs en {VENTANA_CICLO_DIAS}d")
    else:
        log.info("   Sin clientes en ciclo")
    return df


def _clasificar_patron_ciclo(grp_sorted, df_tau):
    """Clasifica patrón del ciclo."""
    fallas_inmediatas = 0
    degradaciones = 0
    total_con_tau = 0

    for _, ot in grp_sorted.iterrows():
        if pd.isna(ot.get("serial_number")):
            continue
        ultimo = _ultimo_estado_serial(df_tau, ot["serial_number"])
        if ultimo is None:
            continue
        total_con_tau += 1
        estado = ultimo.get("estado_servicio", "")
        if estado in ESTADOS_FALLA:
            fallas_inmediatas += 1
        elif estado == "REDUCED_ROBUSTNESS":
            degradaciones += 1

    if total_con_tau == 0:
        return "mixto"
    if fallas_inmediatas == total_con_tau:
        return "falla_inmediata_repetida"
    if degradaciones > 0 or fallas_inmediatas < total_con_tau:
        return "ok_luego_degrada"
    return "mixto"


# ═══════════════════════════════════════════════════════════════════
# ALERTAS TEMPRANAS
# ═══════════════════════════════════════════════════════════════════

def detectar_alertas_tempranas(df_ots, df_tau):
    """
    ONTs de OTs cerradas en últimos 14 días con señales de degradación.
    """
    if df_tau.empty:
        return pd.DataFrame()

    corte = HOY - timedelta(days=DIAS_ALERTA_TEMPRANA)
    recientes = df_ots[
        (df_ots["fecha_cierre_dt"].dt.date >= corte)
        & (df_ots["serial_number"].notna())
    ].copy()

    # Dedup por serial — quedarse con la OT más reciente
    recientes = recientes.sort_values("fecha_cierre_dt", ascending=False).drop_duplicates(
        subset=["serial_number"], keep="first"
    )

    rows = []
    for _, ot in recientes.iterrows():
        serial = ot["serial_number"]
        fcierre = ot["fecha_cierre_dt"]

        tau_s = df_tau[df_tau["serial_number"] == serial].sort_values("fecha_consulta_dt")
        if tau_s.empty:
            continue

        ultima = tau_s.iloc[-1]
        estado_actual = ultima.get("estado_servicio", "")
        rx_actual = ultima.get("rx_ont")

        # Lectura anterior
        rx_anterior = None
        if len(tau_s) >= 2:
            rx_anterior = tau_s.iloc[-2].get("rx_ont")

        # Pendiente (dBm/día)
        pendiente = None
        if rx_actual is not None and rx_anterior is not None and len(tau_s) >= 2:
            t_actual = ultima.get("fecha_consulta_dt")
            t_anterior = tau_s.iloc[-2].get("fecha_consulta_dt")
            if pd.notna(t_actual) and pd.notna(t_anterior):
                dias_diff = (t_actual - t_anterior).total_seconds() / 86400
                if dias_diff > 0:
                    pendiente = round((rx_actual - rx_anterior) / dias_diff, 4)

        riesgo, motivo = _clasificar_riesgo(estado_actual, rx_actual, rx_anterior, pendiente, tau_s)

        if riesgo is None:
            continue

        dias_desde = (HOY - fcierre.date()).days

        rows.append({
            "serial_number": serial,
            "codcaso": ot.get("codcaso") or ot.get("id_ot"),
            "tecnico": ot["tecnico"],
            "supervisor": ot["supervisor"],
            "fecha_cierre": ot["fecha_cierre"],
            "dias_desde_cierre": dias_desde,
            "rx_ont_actual": rx_actual,
            "rx_ont_anterior": rx_anterior,
            "estado_actual": estado_actual,
            "riesgo": riesgo,
            "motivo_riesgo": motivo,
            "pendiente_rx": pendiente,
            "olt": ultima.get("olt"),
            "slot": ultima.get("slot"),
            "port": ultima.get("port"),
            "corrida": CORRIDA,
            "fecha": HOY.isoformat(),
        })

    df = pd.DataFrame(rows)
    if not df.empty:
        n_alto = (df["riesgo"] == "alto").sum()
        n_medio = (df["riesgo"] == "medio").sum()
        log.info(f"✅ Alertas tempranas: {n_alto} alto, {n_medio} medio, {len(df) - n_alto - n_medio} bajo")
    else:
        log.info("   Sin alertas tempranas")
    return df




def detectar_degradacion_vs_paf(df_ots: pd.DataFrame, df_tau: pd.DataFrame) -> pd.DataFrame:
    """
    Detecta ONTs que degradaron vs su referencia PAF (pod1d).

    Antes, TAU solo exponía rxOnt para ONTs en falla → las ONTs OK eran invisibles.
    Ahora TAU expone rxOnt para TODAS las ONTs (via tau_universo.py).
    
    Cruza:
      - tau_rxOnt actual (de tau_lecturas, última lectura del universo)
      - pod1d (potencia PAF del día previo, de ot_intervenciones)

    Si tau_rxOnt está significativamente peor que pod1d → degradación activa
    aunque el estado TAU siga siendo "OK". Estos casos son invisibles para el 
    sistema actual y son los que más riesgo tienen de generar reclamo.

    Umbrales:
      delta > 5 dBm → riesgo ALTO  (caída brusca, falla inminente)
      delta > 3 dBm → riesgo MEDIO (degradación activa, monitorear)
      delta 2-3 dBm → riesgo BAJO  (posible ruido, solo loguear)
    """
    if df_tau.empty or "pod1d" not in df_ots.columns:
        return pd.DataFrame()

    # Solo OTs de los últimos 30 días con serial y pod1d válidos
    corte = HOY - timedelta(days=30)
    df_ots_paf = df_ots[
        (df_ots["fecha_cierre_dt"].dt.date >= corte)
        & (df_ots["serial_number"].notna())
        & (df_ots["pod1d"].notna())
        & (pd.to_numeric(df_ots["pod1d"], errors="coerce") < 0)  # valor negativo válido
        & (pd.to_numeric(df_ots["pod1d"], errors="coerce") > -40)
    ].copy()

    df_ots_paf["pod1d_num"] = pd.to_numeric(df_ots_paf["pod1d"], errors="coerce")

    # Para cada serial, última lectura TAU disponible
    tau_reciente = (
        df_tau[df_tau["rx_ont"].notna()]
        .sort_values("fecha_consulta_dt")
        .groupby("serial_number")
        .last()
        .reset_index()[["serial_number", "rx_ont", "estado_servicio", "olt", "slot", "port", "fecha_consulta_dt"]]
    )

    # Cruzar
    df_merge = df_ots_paf.merge(tau_reciente, on="serial_number", how="inner")
    if df_merge.empty:
        log.info("   Sin datos para cruce TAU vs PAF (esperando tau_universo.py)")
        return pd.DataFrame()

    # Calcular delta: positivo = ONT está PEOR que ayer (rxOnt más negativo que pod1d)
    df_merge["delta_paf"] = df_merge["pod1d_num"] - df_merge["rx_ont"]

    # Filtrar solo los que degradaron significativamente (>2 dBm)
    degradados = df_merge[df_merge["delta_paf"] > 2.0].copy()
    if degradados.empty:
        log.info("   Sin degradaciones TAU vs PAF > 2 dBm")
        return pd.DataFrame()

    rows = []
    for _, row in degradados.iterrows():
        delta = row["delta_paf"]
        rx_actual = row["rx_ont"]
        pod1d = row["pod1d_num"]

        if delta > 5:
            riesgo = "alto"
        elif delta > 3:
            riesgo = "medio"
        else:
            riesgo = "bajo"

        motivo = "rx_vs_paf_cayendo"
        dias_desde = (HOY - row["fecha_cierre_dt"].date()).days

        rows.append({
            "serial_number":   row["serial_number"],
            "codcaso":         row.get("codcaso") or row.get("id_ot"),
            "tecnico":         row["tecnico"],
            "supervisor":      row["supervisor"],
            "fecha_cierre":    row["fecha_cierre"],
            "dias_desde_cierre": dias_desde,
            "rx_ont_actual":   rx_actual,
            "rx_ont_anterior": pod1d,   # pod1d como referencia "anterior"
            "estado_actual":   row.get("estado_servicio", "OK"),
            "riesgo":          riesgo,
            "motivo_riesgo":   motivo,
            "pendiente_rx":    round(-delta, 4),  # negativo = empeorando
            "olt":             row.get("olt"),
            "slot":            row.get("slot"),
            "port":            row.get("port"),
            "corrida":         CORRIDA,
            "fecha":           HOY.isoformat(),
        })

    df_result = pd.DataFrame(rows)
    n_alto  = (df_result["riesgo"] == "alto").sum()
    n_medio = (df_result["riesgo"] == "medio").sum()
    n_bajo  = (df_result["riesgo"] == "bajo").sum()
    log.info(f"✅ Degradación TAU vs PAF: {n_alto} alto, {n_medio} medio, {n_bajo} bajo "
             f"(delta >5/{n_alto} | >3/{n_medio} | >2/{n_bajo})")
    return df_result

def _clasificar_riesgo(estado, rx_actual, rx_anterior, pendiente, tau_serial):
    """
    Clasifica riesgo de una ONT según estados oficiales TAU.

    Estados TAU:
      INTERRUPTED       → LOSi, corte brusco (fibra, daño físico, desconexión)
      DEGRADED          → BIP errors > 100 downstream, falla de transmisión
      REDUCED_ROBUSTNESS→ rx < -24.5 dBm + BIP < 100, degradación óptica activa
      SWITCHED_OFF      → Dying Gasp, apagado ordenado — NO es incidente
      DESCONOCIDO/UNKNOW→ bug TAU, no corresponde a estado real

    Umbrales rx_ont:
      > -24.5 dBm  → señal buena
      -24.5 a -30  → zona de degradación (alineado con umbral TAU)
      < -30 dBm    → sin potencia
    """
    # Fallas reales — corte brusco o error de transmisión
    if estado in ("INTERRUPTED", "DEGRADED"):
        return "alto", "estado_falla"

    # REDUCED_ROBUSTNESS — TAU confirma degradación óptica (rx < -24.5 + BIP < 100)
    if estado == "REDUCED_ROBUSTNESS":
        if rx_actual is not None and rx_actual < RX_SIN_POTENCIA:
            return "alto", "sin_potencia"
        return "medio", "degradacion_optica"

    # DESCONOCIDO/UNKNOW que llegan acá = Nokia OLT sin rx_ont disponible
    # No se puede determinar estado — monitorear sin atribuir al técnico
    if estado in ("DESCONOCIDO", "UNKNOW"):
        consultas_desc = tau_serial[
            tau_serial["estado_servicio"].isin({"DESCONOCIDO", "UNKNOW"})
        ]["fecha_consulta"].nunique()
        if consultas_desc >= 2:
            return "medio", "sin_rx_persistente"
        return "bajo", "sin_rx_indeterminado"

    # ONT con estado OK o NULL pero rx_ont en zona de degradación
    # Caso crítico de calidad de reparación: técnico cerró bien pero señal degradada
    if rx_actual is not None and rx_actual < RX_SIN_POTENCIA:
        return "alto", "sin_potencia"

    if rx_actual is not None and rx_actual < RX_MARGINAL_MAX:
        return "bajo", "degradacion_silenciosa"

    # rx cayendo aunque todavía en rango aceptable
    if pendiente is not None and pendiente < -0.5:
        return "medio", "rx_cayendo"

    return None, None


# ═══════════════════════════════════════════════════════════════════
# PERFIL CONSOLIDADO POR TÉCNICO
# ═══════════════════════════════════════════════════════════════════

def calcular_perfil_tecnicos(conn, df_ots, df_tau, df_detalle, df_alertas_temp):
    """Genera una fila por técnico con todas las métricas."""
    tecnicos = df_ots["tecnico"].dropna().unique()
    rows = []

    for tecnico in sorted(tecnicos):
        ots_tec = df_ots[df_ots["tecnico"] == tecnico]
        supervisor = ots_tec["supervisor"].iloc[0] if not ots_tec.empty else None

        # Volumen
        n_total = len(ots_tec)
        n_services = (ots_tec["clasificacion_ot"] == "Services").sum()
        n_instalacion = (ots_tec["clasificacion_ot"] == "Instalacion").sum()
        n_reparacion = (ots_tec["clasificacion_ot"] == "Reparacion").sum()
        n_otras = n_total - n_services - n_instalacion - n_reparacion

        # Curva de salud
        curva = {}
        if not df_detalle.empty:
            curva = calcular_curva_salud_tecnico(df_detalle, tecnico)
        else:
            curva = {f"salud_dia_{d}": None for d in CHECKPOINTS}

        # Tasas de falla
        if not df_tau.empty:
            tasas = calcular_tasas_falla(df_ots, df_tau, tecnico)
            tasas_tipo = calcular_tasas_por_tipo(df_ots, df_tau, tecnico)
        else:
            tasas = {f"tasa_falla_{v}d": None for v in VENTANAS_DIAS}
            tasas["delta_tasa_30d"] = None
            tasas_tipo = {"tasa_services": None, "tasa_instalacion": None, "tasa_reparacion": None}

        # Aceleración
        aceleracion = None
        delta_actual = tasas.get("delta_tasa_30d")
        try:
            prev = pd.read_sql(
                """SELECT delta_tasa_30d FROM perfil_tecnicos
                   WHERE tecnico = ? AND corrida < ?
                   ORDER BY corrida DESC LIMIT 1""",
                conn, params=[tecnico, CORRIDA],
            )
            if not prev.empty and prev.iloc[0]["delta_tasa_30d"] is not None and delta_actual is not None:
                aceleracion = round(delta_actual - prev.iloc[0]["delta_tasa_30d"], 4)
        except Exception:
            pass

        # Días en dataset
        dias_en_dataset = 0
        if not ots_tec.empty:
            primer_dia = ots_tec["fecha_cierre_dt"].min().date()
            dias_en_dataset = (HOY - primer_dia).days

        carga = round(n_total / dias_en_dataset, 2) if dias_en_dataset > 0 else None

        # Alertas tempranas
        onts_alto = 0
        onts_medio = 0
        if not df_alertas_temp.empty:
            at_tec = df_alertas_temp[df_alertas_temp["tecnico"] == tecnico]
            onts_alto = int((at_tec["riesgo"] == "alto").sum())
            onts_medio = int((at_tec["riesgo"] == "medio").sum())

        row = {
            "tecnico": tecnico,
            "supervisor": supervisor,
            "corrida": CORRIDA,
            "ots_totales": int(n_total),
            "ots_services": int(n_services),
            "ots_instalacion": int(n_instalacion),
            "ots_reparacion": int(n_reparacion),
            "ots_otras": int(n_otras),
            **curva,
            **tasas,
            **tasas_tipo,
            "aceleracion": aceleracion,
            "carga_diaria_promedio": carga,
            "tasa_falla_carga_baja": None,
            "tasa_falla_carga_media": None,
            "tasa_falla_carga_alta": None,
            "varianza_semanal": None,
            "dias_en_dataset": dias_en_dataset,
            "tasa_falla_primer_mes": None,
            "onts_riesgo_alto": onts_alto,
            "onts_riesgo_medio": onts_medio,
            "fecha_calculo": HOY.isoformat(),
        }
        rows.append(row)

    df = pd.DataFrame(rows)
    log.info(f"✅ Perfil: {len(df)} técnicos procesados")
    return df


# ═══════════════════════════════════════════════════════════════════
# GUARDADO EN DB
# ═══════════════════════════════════════════════════════════════════

def guardar_resultados(conn, df_perfil, df_detalle, df_infra, df_ciclo, df_alertas):
    """Escribe DataFrames a sus tablas con INSERT OR REPLACE."""

    def _guardar(df, tabla):
        if df.empty:
            return
        cols = df.columns.tolist()
        placeholders = ",".join(["?"] * len(cols))
        col_names = ",".join(cols)
        sql = f"INSERT OR REPLACE INTO {tabla} ({col_names}) VALUES ({placeholders})"
        data = [tuple(None if pd.isna(v) else v for v in row) for row in df.values]
        conn.executemany(sql, data)
        conn.commit()
        log.info(f"   ✅ {tabla}: {len(data)} filas → DB")

    _guardar(df_perfil, "perfil_tecnicos")
    _guardar(df_detalle, "perfil_detalle_ot")
    _guardar(df_infra, "alertas_infraestructura")
    _guardar(df_ciclo, "clientes_ciclo")
    _guardar(df_alertas, "alertas_tempranas")


# ═══════════════════════════════════════════════════════════════════
# EXPORTACIÓN JSON
# ═══════════════════════════════════════════════════════════════════

def exportar_json(df_perfil, df_alertas, df_infra, df_ciclo, supervisor_filtro):
    """JSON estructurado para el agente de calidad."""
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    fecha_str = datetime.now().strftime("%Y%m%d")

    output = {
        "corrida": CORRIDA,
        "supervisor": supervisor_filtro or "TODOS",
        "fecha_generacion": HOY.isoformat(),
        "resumen": {
            "total_tecnicos": len(df_perfil),
            "total_ots_analizadas": int(df_perfil["ots_totales"].sum()) if not df_perfil.empty else 0,
            "alertas_tempranas_alto": int((df_alertas["riesgo"] == "alto").sum()) if not df_alertas.empty else 0,
            "alertas_tempranas_medio": int((df_alertas["riesgo"] == "medio").sum()) if not df_alertas.empty else 0,
            "ports_infraestructura": len(df_infra),
            "clientes_en_ciclo": len(df_ciclo),
        },
        "tecnicos": [],
        "alertas_tempranas": [],
        "alertas_infraestructura": [],
        "clientes_ciclo": [],
    }

    # Técnicos
    if not df_perfil.empty:
        for _, row in df_perfil.iterrows():
            tec = {
                "tecnico": row["tecnico"],
                "ots_totales": int(row["ots_totales"]),
                "curva_salud": {f"dia_{d}": row.get(f"salud_dia_{d}") for d in CHECKPOINTS},
                "tasa_falla": {f"{v}d": row.get(f"tasa_falla_{v}d") for v in VENTANAS_DIAS},
                "delta_tasa_30d": row.get("delta_tasa_30d"),
                "aceleracion": row.get("aceleracion"),
                "desglose_tipo": {
                    "services": row.get("tasa_services"),
                    "instalacion": row.get("tasa_instalacion"),
                    "reparacion": row.get("tasa_reparacion"),
                },
                "onts_riesgo_alto": int(row.get("onts_riesgo_alto", 0)),
                "onts_riesgo_medio": int(row.get("onts_riesgo_medio", 0)),
            }
            output["tecnicos"].append(tec)

    # Alertas tempranas
    if not df_alertas.empty:
        for _, row in df_alertas.iterrows():
            output["alertas_tempranas"].append({
                "serial_number": row["serial_number"],
                "codcaso": row["codcaso"],
                "tecnico": row["tecnico"],
                "fecha_cierre": row["fecha_cierre"],
                "dias_desde_cierre": int(row["dias_desde_cierre"]),
                "rx_ont_actual": row.get("rx_ont_actual"),
                "rx_ont_anterior": row.get("rx_ont_anterior"),
                "estado_actual": row["estado_actual"],
                "riesgo": row["riesgo"],
                "motivo_riesgo": row["motivo_riesgo"],
                "pendiente_rx": row.get("pendiente_rx"),
                "olt": row.get("olt"),
                "slot": row.get("slot"),
                "port": row.get("port"),
            })

    # Infraestructura
    if not df_infra.empty:
        for _, row in df_infra.iterrows():
            output["alertas_infraestructura"].append({
                "olt": row["olt"],
                "slot": row.get("slot"),
                "port": row.get("port"),
                "tecnicos_afectados": json.loads(row["tecnicos_afectados"]),
                "cant_tecnicos": int(row["cant_tecnicos"]),
                "cant_fallas": int(row["cant_fallas"]),
                "tasa_falla_port": row["tasa_falla_port"],
                "tasa_falla_olt": row["tasa_falla_olt"],
            })

    # Clientes en ciclo
    if not df_ciclo.empty:
        for _, row in df_ciclo.iterrows():
            output["clientes_ciclo"].append({
                "dni": row["numero_identificacion"],
                "cant_ots": int(row["cant_ots"]),
                "tecnicos": json.loads(row["tecnicos_involucrados"]),
                "patron": row["patron"],
            })

    path = EXPORT_DIR / f"perfil_{fecha_str}.json"
    path.write_text(json.dumps(output, ensure_ascii=False, indent=2), encoding="utf-8")
    log.info(f"✅ JSON exportado: {path}")
    return path


# ═══════════════════════════════════════════════════════════════════
# EXPORTACIÓN EXCEL
# ═══════════════════════════════════════════════════════════════════

def exportar_excel(df_perfil, df_detalle, df_alertas, df_infra, df_ciclo):
    """Excel con múltiples hojas."""
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)
    fecha_str = datetime.now().strftime("%Y%m%d")
    path = EXPORT_DIR / f"perfil_{fecha_str}.xlsx"

    with pd.ExcelWriter(str(path), engine="openpyxl") as writer:
        if not df_perfil.empty:
            cols_perfil = [
                "tecnico", "ots_totales", "ots_services", "ots_instalacion",
                "ots_reparacion", "salud_dia_1", "salud_dia_7", "salud_dia_14",
                "salud_dia_21", "salud_dia_30", "tasa_falla_30d", "tasa_falla_60d",
                "tasa_falla_90d", "delta_tasa_30d", "aceleracion",
                "tasa_services", "tasa_instalacion", "tasa_reparacion",
                "onts_riesgo_alto", "onts_riesgo_medio",
            ]
            cols_disp = [c for c in cols_perfil if c in df_perfil.columns]
            df_perfil[cols_disp].to_excel(writer, sheet_name="Perfil_Tecnicos", index=False)

        if not df_alertas.empty:
            cols_alertas = [
                "serial_number", "codcaso", "tecnico", "fecha_cierre",
                "dias_desde_cierre", "rx_ont_actual", "rx_ont_anterior",
                "estado_actual", "riesgo", "motivo_riesgo", "pendiente_rx",
                "olt", "slot", "port",
            ]
            cols_disp = [c for c in cols_alertas if c in df_alertas.columns]
            df_alertas[cols_disp].to_excel(writer, sheet_name="Alertas_Tempranas", index=False)

        if not df_infra.empty:
            df_infra.drop(columns=["corrida", "fecha"], errors="ignore").to_excel(
                writer, sheet_name="Infraestructura", index=False
            )

        if not df_ciclo.empty:
            df_ciclo.drop(columns=["corrida", "fecha"], errors="ignore").to_excel(
                writer, sheet_name="Clientes_Ciclo", index=False
            )

        if not df_detalle.empty:
            cols_det = [
                "codcaso", "tecnico", "clasificacion_ot", "fecha_cierre",
                "serial_number", "estado_dia_1", "rx_ont_dia_1",
                "estado_dia_7", "estado_dia_14", "estado_dia_30",
                "olt", "slot", "port", "degradacion_progresiva", "falla_inmediata",
            ]
            cols_disp = [c for c in cols_det if c in df_detalle.columns]
            df_detalle[cols_disp].to_excel(writer, sheet_name="Detalle_OT", index=False)

    log.info(f"✅ Excel exportado: {path}")
    return path


# ═══════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════

def main():
    log.info("═" * 60)
    log.info("PERFILADOR DE TÉCNICOS v1.0")
    log.info(f"Corrida: {CORRIDA}")
    log.info("═" * 60)

    supervisor_filtro = cargar_config()
    conn = conectar_db()
    crear_tablas(conn)

    log.info("── Cargando datos ──")
    df_ots, df_tau = cargar_datos(conn, supervisor_filtro)

    if df_ots.empty:
        log.warning("⚠ Sin OTs para procesar — abortando")
        conn.close()
        return

    if df_tau.empty:
        log.warning("⚠ Sin lecturas TAU — solo se generará estructura parcial")

    log.info("── Calculando checkpoints por OT ──")
    df_detalle = generar_detalle_ot(df_ots, df_tau)

    log.info("── Detectando alertas tempranas ──")
    df_alertas = detectar_alertas_tempranas(df_ots, df_tau)

    log.info("── Detectando degradación TAU vs PAF ──")
    df_alertas_paf = detectar_degradacion_vs_paf(df_ots, df_tau)
    if not df_alertas_paf.empty:
        # Mergear: las alertas PAF complementan las existentes
        # No duplicar seriales que ya tienen alerta de mayor riesgo
        seriales_ya_alertados = set(df_alertas["serial_number"].tolist()) if not df_alertas.empty else set()
        df_alertas_paf_nuevas = df_alertas_paf[
            ~df_alertas_paf["serial_number"].isin(seriales_ya_alertados)
        ]
        if not df_alertas_paf_nuevas.empty:
            df_alertas = pd.concat([df_alertas, df_alertas_paf_nuevas], ignore_index=True)
            log.info(f"   +{len(df_alertas_paf_nuevas)} alertas nuevas por degradación vs PAF")

    log.info("── Analizando infraestructura ──")
    df_infra = detectar_infraestructura(df_tau, df_ots)

    log.info("── Detectando clientes en ciclo ──")
    df_ciclo = detectar_clientes_ciclo(df_ots, df_tau)

    log.info("── Calculando perfil por técnico ──")
    df_perfil = calcular_perfil_tecnicos(conn, df_ots, df_tau, df_detalle, df_alertas)

    log.info("── Guardando en DB ──")
    guardar_resultados(conn, df_perfil, df_detalle, df_infra, df_ciclo, df_alertas)

    log.info("── Exportando ──")
    json_path = exportar_json(df_perfil, df_alertas, df_infra, df_ciclo, supervisor_filtro)
    excel_path = exportar_excel(df_perfil, df_detalle, df_alertas, df_infra, df_ciclo)

    log.info("═" * 60)
    log.info("RESUMEN")
    log.info(f"  Técnicos:         {len(df_perfil)}")
    log.info(f"  OTs detalladas:   {len(df_detalle)}")
    log.info(f"  Alertas tempra:   {len(df_alertas)}")
    log.info(f"  Infra (ports):    {len(df_infra)}")
    log.info(f"  Clientes ciclo:   {len(df_ciclo)}")
    log.info(f"  JSON: {json_path}")
    log.info(f"  Excel: {excel_path}")
    log.info("═" * 60)
    log.info("✅ Perfilador completado")

    conn.close()


if __name__ == "__main__":
    main()
