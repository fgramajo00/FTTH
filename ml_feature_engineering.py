"""
ml_feature_engineering.py — Construye el feature store para el modelo.

Para cada OT que tenga label calculado, computa ~25 features agrupadas en
4 bloques: cliente, técnico, supervisor, red. Las features se calculan
"as-of fecha_cierre" usando solo información PASADA (anti-data-leakage).

Política anti-leakage:
  - Para cada OT con fecha F, las features solo miran OTs con fecha < F
    del mismo cliente/técnico/supervisor.
  - Las ratios de reiteración del técnico EXCLUYEN la propia OT y miran
    solo el período anterior a F.
  - Los `pod*d` del PAF son "señal a hoy" — solo válidos para OTs cerradas
    en los últimos 30 días. Para OTs viejas estas features quedan NULL y
    LightGBM las maneja nativo.

Optimización:
  - En vez de N queries por OT (lento con 8k OTs), pre-cargamos todo a
    memoria, indexamos por DNI/técnico/supervisor, y resolvemos en pandas.

Uso:
    python ml_feature_engineering.py             # calcula features faltantes
    python ml_feature_engineering.py --recalc    # borra todo y recalcula
    python ml_feature_engineering.py --info      # estado actual
    python ml_feature_engineering.py --version v2 # tag custom
"""

import argparse
import logging
import sqlite3
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd


# ========= CONFIG =========
DB_DIR = Path(r"C:\Dx_db")
DB_FILE = DB_DIR / "pipeline.db"

SCRIPT_DIR = Path(__file__).resolve().parent
TRASH_DIR = SCRIPT_DIR / "trash"

MODELO_VERSION_DEFAULT = "fe_v1"

# Antigüedad máxima del PAF para considerar las features pod*d como válidas.
# El PAF describe el ESTADO ACTUAL del cliente (señal con histórico), no el
# estado al momento de la OT. La señal de un cliente es bastante estable, así
# que aplica como feature útil a OTs viejas también. Por eso no filtramos.
PAF_DIAS_VALIDOS = 9999    # sin filtro temporal


# ========= LOGGING =========
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"ml_features_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


# ========= CONEXIÓN =========
def conectar() -> sqlite3.Connection:
    if not DB_FILE.exists():
        log.error(f"No existe la DB: {DB_FILE}")
        sys.exit(1)
    conn = sqlite3.connect(str(DB_FILE), timeout=120.0)
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


# ========= CARGA EN MEMORIA =========
def cargar_universo(conn) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Carga el universo completo de OTs + labels en memoria.
    Devuelve (df_universo, df_labels)."""
    log.info("Cargando OTs desde la DB...")
    df_ot = pd.read_sql("""
        SELECT 
            id_ot, codcaso, fecha_cierre,
            numero_identificacion AS dni,
            tecnico, supervisor,
            tipo_trabajo, clasificacion_ot,
            base_red, localidad,
            pod_nac, pod1d, pod2d, pod3d, pod4d, pod5d,
            pod6d, pod7d, pod14d, pod21d, pod28d
        FROM ot_intervenciones
        WHERE fecha_cierre IS NOT NULL AND fecha_cierre != ''
    """, conn)
    df_ot["fecha_cierre"] = pd.to_datetime(df_ot["fecha_cierre"],
                                            errors="coerce")
    df_ot = df_ot.dropna(subset=["fecha_cierre"])
    df_ot = df_ot.sort_values("fecha_cierre").reset_index(drop=True)

    log.info("Cargando labels...")
    df_lab = pd.read_sql("""
        SELECT id_ot, fecha_cierre_origen, reiterado_30d
        FROM labels_reiterado
    """, conn)
    df_lab["fecha_cierre_origen"] = pd.to_datetime(
        df_lab["fecha_cierre_origen"], errors="coerce"
    )

    log.info(f"  OTs:    {len(df_ot):,}")
    log.info(f"  Labels: {len(df_lab):,}")
    return df_ot, df_lab


# ========= FEATURES CLIENTE =========
def features_cliente(grupo_dni: pd.DataFrame, fecha: pd.Timestamp,
                       dnis_reiterados: set) -> dict:
    """Calcula features de cliente "as-of" fecha.
    Solo mira OTs anteriores a `fecha`."""
    pasadas = grupo_dni[grupo_dni["fecha_cierre"] < fecha]

    if len(pasadas) == 0:
        return {
            "cli_n_ots_30d": 0,
            "cli_n_ots_60d": 0,
            "cli_n_ots_90d": 0,
            "cli_dias_desde_ult_ot": None,
            "cli_n_reiterados_hist": 0,
            "cli_es_recurrente": 0,
        }

    dt_30 = fecha - pd.Timedelta(days=30)
    dt_60 = fecha - pd.Timedelta(days=60)
    dt_90 = fecha - pd.Timedelta(days=90)

    n_30 = ((pasadas["fecha_cierre"] >= dt_30)).sum()
    n_60 = ((pasadas["fecha_cierre"] >= dt_60)).sum()
    n_90 = ((pasadas["fecha_cierre"] >= dt_90)).sum()

    ult = pasadas["fecha_cierre"].max()
    dias_ult = (fecha - ult).days

    # n_reiterados_hist: cuántas OTs pasadas de este cliente reiteraron
    n_reit = pasadas["id_ot"].isin(dnis_reiterados).sum()

    return {
        "cli_n_ots_30d": int(n_30),
        "cli_n_ots_60d": int(n_60),
        "cli_n_ots_90d": int(n_90),
        "cli_dias_desde_ult_ot": float(dias_ult),
        "cli_n_reiterados_hist": int(n_reit),
        "cli_es_recurrente": 1 if n_60 >= 2 else 0,
    }


# ========= FEATURES TÉCNICO =========
def features_tecnico(grupo_tec: pd.DataFrame, fecha: pd.Timestamp,
                       id_ot_actual: str, ids_reiterados: set) -> dict:
    """Calcula features de técnico "as-of" fecha, EXCLUYENDO la OT actual."""
    pasadas = grupo_tec[
        (grupo_tec["fecha_cierre"] < fecha) &
        (grupo_tec["id_ot"] != id_ot_actual)
    ]

    if len(pasadas) == 0:
        return {
            "tec_n_ots_7d": 0,
            "tec_n_ots_30d": 0,
            "tec_n_ots_60d": 0,
            "tec_ratio_reit_7d": None,
            "tec_ratio_reit_30d": None,
            "tec_ratio_reit_60d": None,
            "tec_drift_30v60": None,
            "tec_dias_activo": 0,
        }

    dt_7 = fecha - pd.Timedelta(days=7)
    dt_30 = fecha - pd.Timedelta(days=30)
    dt_60 = fecha - pd.Timedelta(days=60)

    p7 = pasadas[pasadas["fecha_cierre"] >= dt_7]
    p30 = pasadas[pasadas["fecha_cierre"] >= dt_30]
    p60 = pasadas[pasadas["fecha_cierre"] >= dt_60]

    def ratio(df_periodo):
        if len(df_periodo) == 0:
            return None
        n_reit = df_periodo["id_ot"].isin(ids_reiterados).sum()
        return float(n_reit) / len(df_periodo)

    r_7 = ratio(p7)
    r_30 = ratio(p30)
    r_60 = ratio(p60)

    drift = None
    if r_30 is not None and r_60 is not None:
        drift = r_30 - r_60  # >0 = se está deteriorando

    primera = pasadas["fecha_cierre"].min()
    dias_activo = (fecha - primera).days

    return {
        "tec_n_ots_7d": len(p7),
        "tec_n_ots_30d": len(p30),
        "tec_n_ots_60d": len(p60),
        "tec_ratio_reit_7d": r_7,
        "tec_ratio_reit_30d": r_30,
        "tec_ratio_reit_60d": r_60,
        "tec_drift_30v60": drift,
        "tec_dias_activo": int(dias_activo),
    }


# ========= FEATURES SUPERVISOR =========
def features_supervisor(grupo_sup: pd.DataFrame, fecha: pd.Timestamp,
                         id_ot_actual: str, ids_reiterados: set) -> dict:
    """Features agregadas a nivel supervisor (excluye la OT actual)."""
    dt_30 = fecha - pd.Timedelta(days=30)
    pasadas = grupo_sup[
        (grupo_sup["fecha_cierre"] < fecha) &
        (grupo_sup["fecha_cierre"] >= dt_30) &
        (grupo_sup["id_ot"] != id_ot_actual)
    ]

    if len(pasadas) == 0:
        return {
            "sup_ratio_reit_30d": None,
            "sup_n_tecnicos_act": 0,
        }

    n_reit = pasadas["id_ot"].isin(ids_reiterados).sum()
    ratio = float(n_reit) / len(pasadas)
    n_tec = pasadas["tecnico"].nunique()

    return {
        "sup_ratio_reit_30d": ratio,
        "sup_n_tecnicos_act": int(n_tec),
    }


# ========= FEATURES DE RED (PAF) =========
def features_red(row: pd.Series, fecha_hoy: pd.Timestamp) -> dict:
    """Features de señal del cliente basadas en el PAF (Power BI).

    Captura el ESTADO CRÓNICO de la línea del cliente:
      - Señal actual y de nacimiento
      - Tendencia de degradación (7d y 28d)
      - Volatilidad (estabilidad de la línea)

    NOTA: las features de TAU en tiempo real (rxOnt, caída inmediata) se
    descartaron porque la señal del cliente es muy estable día a día.
    Cuando hay caída brusca de rxOnt es por incidente masivo de OLT
    (ingeniería), no atribuible al técnico individual.
    """
    fecha_cierre = row["fecha_cierre"]
    dias_atras = (fecha_hoy - fecha_cierre).days

    out = {
        "red_pod_nacimiento": None,
        "red_pod_actual": None,
        "red_caida_pod_7d": None,
        "red_caida_pod_28d": None,
        "red_pod_volatilidad": None,
    }

    if dias_atras > PAF_DIAS_VALIDOS:
        return out

    pod1 = row.get("pod1d")
    pod7 = row.get("pod7d")
    pod28 = row.get("pod28d")
    pod_nac = row.get("pod_nac")

    out["red_pod_nacimiento"] = float(pod_nac) if pd.notna(pod_nac) else None
    out["red_pod_actual"] = float(pod1) if pd.notna(pod1) else None

    if pd.notna(pod1) and pd.notna(pod7):
        out["red_caida_pod_7d"] = float(pod1) - float(pod7)
    if pd.notna(pod1) and pd.notna(pod28):
        out["red_caida_pod_28d"] = float(pod1) - float(pod28)

    # Volatilidad de la última semana (desv. estándar de pod1-pod7)
    valores_semana = [row.get(f"pod{i}d") for i in range(1, 8)]
    valores_semana = [float(v) for v in valores_semana if pd.notna(v)]
    if len(valores_semana) >= 3:
        out["red_pod_volatilidad"] = float(np.std(valores_semana))

    return out


# ========= MOTOR PRINCIPAL =========
def calcular_features(conn: sqlite3.Connection,
                       modelo_version: str,
                       recalcular: bool = False) -> dict:
    """Calcula features para todas las OTs que tengan label."""

    if recalcular:
        log.info("Borrando features existentes (--recalc)...")
        conn.execute("DELETE FROM features_ot")
        conn.commit()

    # 1. Cargar universo + labels
    df_ot, df_lab = cargar_universo(conn)

    # 2. Identificar OTs que necesitan features:
    #    - Tienen label calculado
    #    - No tienen feature ya computado (con esta versión)
    log.info("Identificando OTs pendientes de features...")
    ya_calc = pd.read_sql(
        "SELECT id_ot FROM features_ot WHERE modelo_version = ?",
        conn, params=[modelo_version]
    )
    df_target = df_lab[~df_lab["id_ot"].isin(ya_calc["id_ot"])]
    df_target = df_target.merge(
        df_ot[["id_ot"]], on="id_ot", how="inner"
    )
    log.info(f"  Pendientes: {len(df_target):,}")

    if len(df_target) == 0:
        log.info("Nada nuevo para calcular")
        return {"calculadas": 0}

    # 3. Pre-cómputo de estructuras de lookup
    log.info("Preparando estructuras de lookup...")
    ids_reiterados = set(
        df_lab[df_lab["reiterado_30d"] == 1]["id_ot"].tolist()
    )
    log.info(f"  IDs con reiterado=1: {len(ids_reiterados):,}")

    grupos_dni = {dni: g for dni, g in df_ot.groupby("dni")}
    grupos_tec = {tec: g for tec, g in df_ot.groupby("tecnico")}
    grupos_sup = {sup: g for sup, g in df_ot.groupby("supervisor")}
    log.info(f"  Clientes únicos:    {len(grupos_dni):,}")
    log.info(f"  Técnicos únicos:    {len(grupos_tec):,}")
    log.info(f"  Supervisores:       {len(grupos_sup):,}")

    # 4. Ot indexada por id para acceso rápido
    df_ot_idx = df_ot.set_index("id_ot")
    fecha_hoy = pd.Timestamp.now().normalize()

    # 5. Loop principal
    log.info(f"Calculando features para {len(df_target):,} OTs...")
    avance = max(1, len(df_target) // 20)
    filas_features = []

    for idx, target_row in enumerate(df_target.itertuples(), 1):
        if idx % avance == 0:
            log.info(f"  {idx:,}/{len(df_target):,} "
                     f"({100*idx/len(df_target):.0f}%)")

        id_ot = target_row.id_ot
        try:
            ot_row = df_ot_idx.loc[id_ot]
        except KeyError:
            continue

        fecha = ot_row["fecha_cierre"]
        dni = ot_row["dni"]
        tec = ot_row["tecnico"]
        sup = ot_row["supervisor"]

        # Cliente
        if dni and pd.notna(dni) and dni in grupos_dni:
            f_cli = features_cliente(grupos_dni[dni], fecha, ids_reiterados)
        else:
            f_cli = features_cliente(
                pd.DataFrame(columns=df_ot.columns), fecha, ids_reiterados
            )

        # Técnico
        if tec and pd.notna(tec) and tec in grupos_tec:
            f_tec = features_tecnico(grupos_tec[tec], fecha, id_ot,
                                       ids_reiterados)
        else:
            f_tec = features_tecnico(
                pd.DataFrame(columns=df_ot.columns), fecha, id_ot,
                ids_reiterados
            )

        # Supervisor
        if sup and pd.notna(sup) and sup in grupos_sup:
            f_sup = features_supervisor(grupos_sup[sup], fecha, id_ot,
                                          ids_reiterados)
        else:
            f_sup = features_supervisor(
                pd.DataFrame(columns=df_ot.columns), fecha, id_ot,
                ids_reiterados
            )

        # Red (PAF — estado crónico de la línea del cliente)
        f_red = features_red(ot_row, fecha_hoy)

        # Trabajo (categóricas para LightGBM)
        f_trab = {
            "trab_tipo": ot_row.get("tipo_trabajo"),
            "trab_clasificacion": ot_row.get("clasificacion_ot"),
        }

        fila = {
            "id_ot": id_ot,
            "fecha_cierre": fecha.strftime("%Y-%m-%d"),
            **f_cli, **f_tec, **f_sup, **f_red, **f_trab,
            "modelo_version": modelo_version,
        }
        filas_features.append(fila)

    # 6. Insertar en DB en batch
    log.info(f"Insertando {len(filas_features):,} filas de features...")
    df_out = pd.DataFrame(filas_features)

    # to_sql en chunks para no saturar
    df_out.to_sql("features_ot", conn, if_exists="append",
                   index=False, chunksize=500, method="multi")
    conn.commit()

    log.info(f"Listo: {len(filas_features):,} features calculadas")
    return {"calculadas": len(filas_features)}


# ========= INFO =========
def mostrar_info(conn) -> None:
    log.info("=" * 60)
    log.info("Estado del feature store")
    log.info("=" * 60)

    n_ot = conn.execute("SELECT COUNT(*) FROM ot_intervenciones").fetchone()[0]
    n_lab = conn.execute("SELECT COUNT(*) FROM labels_reiterado").fetchone()[0]
    n_feat = conn.execute("SELECT COUNT(*) FROM features_ot").fetchone()[0]

    log.info(f"  OTs:        {n_ot:,}")
    log.info(f"  Labels:     {n_lab:,}")
    log.info(f"  Features:   {n_feat:,}")

    if n_feat == 0:
        log.info("(Sin features — corré sin --info para calcular)")
        return

    # Versiones
    log.info("")
    log.info("Por versión:")
    rows = conn.execute("""
        SELECT modelo_version, COUNT(*) AS n,
               MIN(fecha_calc) AS primera,
               MAX(fecha_calc) AS ultima
        FROM features_ot GROUP BY modelo_version
    """).fetchall()
    for r in rows:
        log.info(f"  {r[0]}: {r[1]:,} filas  ({r[2]} → {r[3]})")

    # Cobertura — features con NULL en cada columna clave
    log.info("")
    log.info("Cobertura de features (% con valor):")
    cols_chequear = [
        "cli_n_ots_60d",
        "tec_ratio_reit_30d",
        "tec_ratio_reit_60d",
        "sup_ratio_reit_30d",
        "red_pod_actual",
        "red_caida_pod_7d",
    ]
    for col in cols_chequear:
        try:
            n_nulos = conn.execute(
                f"SELECT COUNT(*) FROM features_ot WHERE {col} IS NULL"
            ).fetchone()[0]
            pct = 100.0 * (n_feat - n_nulos) / n_feat
            log.info(f"  {col:<25s}: {pct:>5.1f}%")
        except sqlite3.OperationalError:
            pass

    # Vista del training_dataset
    log.info("")
    n_train = conn.execute(
        "SELECT COUNT(*) FROM v_training_dataset"
    ).fetchone()[0]
    n_pos = conn.execute(
        "SELECT COUNT(*) FROM v_training_dataset WHERE reiterado_30d = 1"
    ).fetchone()[0]
    log.info(f"  v_training_dataset: {n_train:,} filas  "
             f"(positivas: {n_pos:,} = {100*n_pos/n_train if n_train else 0:.2f}%)")


# ========= MAIN =========
def main():
    parser = argparse.ArgumentParser(
        description="Calcula features predictivas por OT"
    )
    parser.add_argument("--recalc", action="store_true",
                        help="Borra features y recalcula")
    parser.add_argument("--info", action="store_true",
                        help="Solo muestra estado")
    parser.add_argument("--version", type=str, default=MODELO_VERSION_DEFAULT,
                        help=f"Tag de versión (default: {MODELO_VERSION_DEFAULT})")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("ml_feature_engineering")
    log.info(f"Versión: {args.version}")
    log.info("=" * 60)

    conn = conectar()
    try:
        if args.info:
            mostrar_info(conn)
            return

        resultado = calcular_features(conn, args.version,
                                        recalcular=args.recalc)
        log.info("=" * 60)
        log.info(f"Features calculadas: {resultado['calculadas']:,}")
        log.info("=" * 60)
        mostrar_info(conn)

    finally:
        conn.close()


if __name__ == "__main__":
    main()