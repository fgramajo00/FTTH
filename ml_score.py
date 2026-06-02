"""
ml_score.py — Aplica el modelo entrenado a OTs nuevas y guarda predicciones.

Flujo:
  1. Carga el último modelo entrenado (o uno específico con --modelo)
  2. Identifica OTs a scorear:
     - Por defecto: OTs cerradas en los últimos N días (--dias, default 7)
     - Que NO tengan ya predicción de este modelo (idempotente)
  3. Para cada OT, calcula features as-of su fecha_cierre
     (re-usa la lógica de ml_feature_engineering pero in-memory)
  4. Predice probabilidad calibrada
  5. Aplica el motor de decisión (BAJO/MEDIO/ALTO + acción)
  6. Guarda en tabla `predicciones` con snapshot de features

Casos de uso:
  - Scoring nocturno: corre cada 24h sobre OTs del día anterior
  - Scoring on-demand: ej. después de cargar nuevos cierres de Salesforce

Uso:
    python ml_score.py                       # OTs últimos 7 días
    python ml_score.py --dias 30             # OTs últimos 30 días
    python ml_score.py --id-ot OT123         # una OT específica
    python ml_score.py --modelo model_xxx.pkl
    python ml_score.py --rescoring           # forza re-scoring (borra previos)
    python ml_score.py --info                # estado de predicciones
"""

import argparse
import json
import logging
import pickle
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
MODELS_DIR = SCRIPT_DIR / "models"
TRASH_DIR = SCRIPT_DIR / "trash"

DIAS_SCORING_DEFAULT = 7

# Importar lógica del motor de decisión
sys.path.insert(0, str(SCRIPT_DIR))
try:
    from ml_decision_engine import decidir, explicar_decision
except ImportError:
    print("ERROR: no se pudo importar ml_decision_engine.py — "
          "tiene que estar al lado del script")
    sys.exit(1)


# ========= LOGGING =========
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"ml_score_{datetime.now():%Y%m%d_%H%M%S}.log",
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
    conn = sqlite3.connect(str(DB_FILE), timeout=60.0)
    conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


# ========= CARGA DEL MODELO =========
def cargar_ultimo_modelo() -> tuple[Path, dict]:
    """Encuentra el .pkl más reciente y lo carga."""
    if not MODELS_DIR.exists():
        log.error(f"No existe {MODELS_DIR}")
        sys.exit(1)
    pkls = sorted(MODELS_DIR.glob("*.pkl"),
                   key=lambda p: p.stat().st_mtime, reverse=True)
    if not pkls:
        log.error(f"No hay modelos en {MODELS_DIR}")
        log.error("Corré primero: python ml_train_v2.py")
        sys.exit(1)
    ruta = pkls[0]
    return ruta, cargar_modelo(ruta)


def cargar_modelo(ruta: Path) -> dict:
    with ruta.open("rb") as f:
        return pickle.load(f)


# ========= CÁLCULO DE FEATURES IN-MEMORY =========
# Esta lógica replica ml_feature_engineering.py pero en memoria, para
# no tener que tocar la tabla features_ot durante el scoring.
# La diferencia clave: scoring puede correr sobre OTs que aún NO tienen
# label (recientes, dentro de los 30 días).

def cargar_universo_para_scoring(conn) -> tuple[pd.DataFrame, set]:
    """Carga TODAS las OTs históricas + el set de IDs reiterados.

    Necesitamos el universo completo porque las features de técnico/
    cliente se calculan mirando el historial."""
    log.info("Cargando universo histórico de OTs...")
    df_ot = pd.read_sql("""
        SELECT id_ot, fecha_cierre,
               numero_identificacion AS dni,
               tecnico, supervisor,
               tipo_trabajo, clasificacion_ot,
               pod_nac, pod1d, pod2d, pod3d, pod4d, pod5d,
               pod6d, pod7d, pod14d, pod21d, pod28d
        FROM ot_intervenciones
        WHERE fecha_cierre IS NOT NULL AND fecha_cierre != ''
    """, conn)
    df_ot["fecha_cierre"] = pd.to_datetime(df_ot["fecha_cierre"], errors="coerce")
    df_ot = df_ot.dropna(subset=["fecha_cierre"]).reset_index(drop=True)

    # IDs con reiterado conocido
    ids_reit = pd.read_sql(
        "SELECT id_ot FROM labels_reiterado WHERE reiterado_30d = 1",
        conn
    )["id_ot"].tolist()
    log.info(f"  Universo: {len(df_ot):,} OTs  |  Reiterados conocidos: "
             f"{len(ids_reit):,}")
    return df_ot, set(ids_reit)


def calcular_features_para(ot_row: pd.Series,
                             grupos_dni: dict,
                             grupos_tec: dict,
                             grupos_sup: dict,
                             ids_reit: set) -> dict:
    """Calcula features para UNA OT. Replica la lógica del feature
    engineering, in-memory."""
    fecha = ot_row["fecha_cierre"]
    id_ot = ot_row["id_ot"]
    dni = ot_row.get("dni")
    tec = ot_row.get("tecnico")
    sup = ot_row.get("supervisor")

    out = {}

    # ===== Cliente =====
    grupo_dni = grupos_dni.get(dni, pd.DataFrame())
    pasadas_cli = grupo_dni[grupo_dni["fecha_cierre"] < fecha] \
        if len(grupo_dni) else pd.DataFrame()

    if len(pasadas_cli) == 0:
        out.update({
            "cli_n_ots_30d": 0, "cli_n_ots_60d": 0, "cli_n_ots_90d": 0,
            "cli_dias_desde_ult_ot": None,
            "cli_n_reiterados_hist": 0, "cli_es_recurrente": 0,
        })
    else:
        dt_30 = fecha - pd.Timedelta(days=30)
        dt_60 = fecha - pd.Timedelta(days=60)
        dt_90 = fecha - pd.Timedelta(days=90)
        n_30 = (pasadas_cli["fecha_cierre"] >= dt_30).sum()
        n_60 = (pasadas_cli["fecha_cierre"] >= dt_60).sum()
        n_90 = (pasadas_cli["fecha_cierre"] >= dt_90).sum()
        ult = pasadas_cli["fecha_cierre"].max()
        n_reit_hist = pasadas_cli["id_ot"].isin(ids_reit).sum()
        out.update({
            "cli_n_ots_30d": int(n_30),
            "cli_n_ots_60d": int(n_60),
            "cli_n_ots_90d": int(n_90),
            "cli_dias_desde_ult_ot": float((fecha - ult).days),
            "cli_n_reiterados_hist": int(n_reit_hist),
            "cli_es_recurrente": 1 if n_60 >= 2 else 0,
        })

    # ===== Técnico (excluye la OT actual) =====
    grupo_tec = grupos_tec.get(tec, pd.DataFrame())
    pasadas_tec = grupo_tec[
        (grupo_tec["fecha_cierre"] < fecha) &
        (grupo_tec["id_ot"] != id_ot)
    ] if len(grupo_tec) else pd.DataFrame()

    if len(pasadas_tec) == 0:
        out.update({
            "tec_n_ots_7d": 0, "tec_n_ots_30d": 0, "tec_n_ots_60d": 0,
            "tec_ratio_reit_7d": None, "tec_ratio_reit_30d": None,
            "tec_ratio_reit_60d": None, "tec_drift_30v60": None,
            "tec_dias_activo": 0,
        })
    else:
        dt_7 = fecha - pd.Timedelta(days=7)
        dt_30 = fecha - pd.Timedelta(days=30)
        dt_60 = fecha - pd.Timedelta(days=60)
        p7 = pasadas_tec[pasadas_tec["fecha_cierre"] >= dt_7]
        p30 = pasadas_tec[pasadas_tec["fecha_cierre"] >= dt_30]
        p60 = pasadas_tec[pasadas_tec["fecha_cierre"] >= dt_60]

        def ratio(df_p):
            if len(df_p) == 0:
                return None
            return float(df_p["id_ot"].isin(ids_reit).sum() / len(df_p))

        r_7, r_30, r_60 = ratio(p7), ratio(p30), ratio(p60)
        drift = (r_30 - r_60) if (r_30 is not None and r_60 is not None) else None
        primera = pasadas_tec["fecha_cierre"].min()
        out.update({
            "tec_n_ots_7d": len(p7),
            "tec_n_ots_30d": len(p30),
            "tec_n_ots_60d": len(p60),
            "tec_ratio_reit_7d": r_7,
            "tec_ratio_reit_30d": r_30,
            "tec_ratio_reit_60d": r_60,
            "tec_drift_30v60": drift,
            "tec_dias_activo": int((fecha - primera).days),
        })

    # ===== Supervisor =====
    grupo_sup = grupos_sup.get(sup, pd.DataFrame())
    dt_30 = fecha - pd.Timedelta(days=30)
    pasadas_sup = grupo_sup[
        (grupo_sup["fecha_cierre"] < fecha) &
        (grupo_sup["fecha_cierre"] >= dt_30) &
        (grupo_sup["id_ot"] != id_ot)
    ] if len(grupo_sup) else pd.DataFrame()

    if len(pasadas_sup) == 0:
        out.update({"sup_ratio_reit_30d": None, "sup_n_tecnicos_act": 0})
    else:
        n_reit = pasadas_sup["id_ot"].isin(ids_reit).sum()
        out["sup_ratio_reit_30d"] = float(n_reit / len(pasadas_sup))
        out["sup_n_tecnicos_act"] = int(pasadas_sup["tecnico"].nunique())

    # ===== Red (PAF — estado crónico de la línea del cliente) =====
    # NOTA: las features TAU (rxOnt, caída inmediata, etc.) se descartaron
    # porque no aportaban señal: la potencia de un cliente residencial es
    # muy estable día a día, y cuando hay caída brusca es por incidente
    # masivo de OLT — no atribuible al técnico individual.
    pod1 = ot_row.get("pod1d")
    pod7 = ot_row.get("pod7d")
    pod28 = ot_row.get("pod28d")
    pod_nac = ot_row.get("pod_nac")
    out["red_pod_nacimiento"] = float(pod_nac) if pd.notna(pod_nac) else None
    out["red_pod_actual"] = float(pod1) if pd.notna(pod1) else None
    out["red_caida_pod_7d"] = (
        float(pod1) - float(pod7)
        if pd.notna(pod1) and pd.notna(pod7) else None
    )
    out["red_caida_pod_28d"] = (
        float(pod1) - float(pod28)
        if pd.notna(pod1) and pd.notna(pod28) else None
    )
    valores_semana = [ot_row.get(f"pod{i}d") for i in range(1, 8)]
    valores_semana = [float(v) for v in valores_semana if pd.notna(v)]
    out["red_pod_volatilidad"] = (
        float(np.std(valores_semana)) if len(valores_semana) >= 3 else None
    )

    # ===== Trabajo =====
    out["trab_tipo"] = ot_row.get("tipo_trabajo")
    out["trab_clasificacion"] = ot_row.get("clasificacion_ot")

    return out


# ========= SCORING PRINCIPAL =========
def scorear(conn, ruta_modelo: Path, modelo_bundle: dict,
             dias: int = DIAS_SCORING_DEFAULT,
             id_ot_unico: str | None = None,
             rescoring: bool = False) -> dict:
    """Aplica el modelo a las OTs target. Devuelve métricas de la corrida."""

    version_modelo = modelo_bundle["version"]
    feature_columns = modelo_bundle["feature_columns"]
    cat_columns = modelo_bundle["categorical_columns"]
    thresholds = modelo_bundle["thresholds"]
    model = modelo_bundle["model"]
    calibrador = modelo_bundle["calibrador"]

    log.info(f"Modelo: {version_modelo}")
    log.info(f"  Threshold ALTO: {thresholds['threshold_alto']:.4f}")
    log.info(f"  Threshold MEDIO: {thresholds['threshold_medio']:.4f}")

    # 1. Identificar OTs a scorear
    if id_ot_unico:
        df_target = pd.read_sql(
            "SELECT * FROM ot_intervenciones WHERE id_ot = ?",
            conn, params=[id_ot_unico]
        )
    else:
        sql = """
            SELECT ot.* FROM ot_intervenciones ot
            WHERE ot.fecha_cierre IS NOT NULL
              AND ot.fecha_cierre != ''
              AND date(ot.fecha_cierre) >= date('now', ?)
        """
        params = [f"-{dias} days"]

        if not rescoring:
            # Filtrar las que ya tienen predicción de este modelo
            sql += """
              AND ot.id_ot NOT IN (
                  SELECT id_ot FROM predicciones
                  WHERE modelo_version = ?
              )
            """
            params.append(version_modelo)

        df_target = pd.read_sql(sql, conn, params=params)

    log.info(f"OTs a scorear: {len(df_target):,}")
    if len(df_target) == 0:
        log.info("Nada para scorear")
        return {"scoreadas": 0, "alto": 0, "medio": 0, "bajo": 0}

    df_target["fecha_cierre"] = pd.to_datetime(df_target["fecha_cierre"],
                                                 errors="coerce")
    df_target = df_target.dropna(subset=["fecha_cierre"])

    # Normalizar nombre de columna para que coincida con el universo
    if "numero_identificacion" in df_target.columns and "dni" not in df_target.columns:
        df_target = df_target.rename(columns={"numero_identificacion": "dni"})

    # 2. Cargar universo + grupos para lookup
    df_universo, ids_reit = cargar_universo_para_scoring(conn)
    log.info("Indexando lookup tables...")
    grupos_dni = {dni: g for dni, g in df_universo.groupby("dni")}
    grupos_tec = {tec: g for tec, g in df_universo.groupby("tecnico")}
    grupos_sup = {sup: g for sup, g in df_universo.groupby("supervisor")}

    # 3. Calcular features para cada target
    log.info("Calculando features...")
    feature_rows = []
    for _, ot in df_target.iterrows():
        feats = calcular_features_para(ot, grupos_dni, grupos_tec,
                                          grupos_sup, ids_reit)
        feats["id_ot"] = ot["id_ot"]
        feature_rows.append(feats)

    df_feat = pd.DataFrame(feature_rows)

    # 4. Construir X en el mismo orden que el modelo espera
    X = pd.DataFrame()
    for col in feature_columns:
        if col in df_feat.columns:
            X[col] = df_feat[col]
        else:
            X[col] = None

    # Tipos correctos
    for c in feature_columns:
        if c in cat_columns:
            X[c] = X[c].astype("category")
        else:
            X[c] = pd.to_numeric(X[c], errors="coerce")

    # 5. Predict
    log.info("Aplicando modelo...")
    prob_raw = model.predict(X, num_iteration=model.best_iteration)
    prob = calibrador.transform(prob_raw)

    # 6. Decisiones — usa ranking relativo si los thresholds están comprimidos
    log.info("Aplicando motor de decisión...")
    from ml_decision_engine import categorizar_por_ranking
    categorias = categorizar_por_ranking(list(prob), thresholds)

    decisiones = []
    for i, (p, cat) in enumerate(zip(prob, categorias)):
        feats = feature_rows[i]
        _, dec = decidir(float(p), thresholds, feats)
        # Overridear la categoría con la del ranking
        if cat == "ALTO":
            dec = "NOTIFICAR"
        elif cat == "MEDIO":
            dec = "SEGUIR"
        else:
            dec = "IGNORAR"
        decisiones.append({"prob": float(p), "categoria": cat, "decision": dec})

    # 7. Persistir predicciones
    log.info("Guardando predicciones en la DB...")
    cur = conn.cursor()
    fecha_pred = datetime.now().isoformat(timespec="seconds")

    if rescoring:
        # Borrar previas para re-insertar
        ids_str = ",".join([f"'{i}'" for i in df_target["id_ot"].tolist()])
        if ids_str:
            cur.execute(
                f"DELETE FROM predicciones WHERE modelo_version = ? "
                f"AND id_ot IN ({ids_str})",
                [version_modelo]
            )

    for i, ot in enumerate(df_target.itertuples()):
        d = decisiones[i]
        # Snapshot de features en JSON (útil para auditoría)
        snapshot = {k: (None if (isinstance(v, float) and np.isnan(v)) else v)
                    for k, v in feature_rows[i].items()
                    if k != "id_ot"}
        snapshot_json = json.dumps(snapshot, default=str, ensure_ascii=False)

        cur.execute("""
            INSERT INTO predicciones
            (id_ot, fecha_pred, modelo_version, prob_reincidencia,
             riesgo_categoria, decision, threshold_alto, threshold_medio,
             features_snapshot)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            ot.id_ot, fecha_pred, version_modelo,
            d["prob"], d["categoria"], d["decision"],
            thresholds["threshold_alto"], thresholds["threshold_medio"],
            snapshot_json,
        ))

    conn.commit()

    # 8. Resumen
    n_alto = sum(1 for d in decisiones if d["categoria"] == "ALTO")
    n_medio = sum(1 for d in decisiones if d["categoria"] == "MEDIO")
    n_bajo = sum(1 for d in decisiones if d["categoria"] == "BAJO")

    log.info("=" * 60)
    log.info(f"Scoreadas: {len(decisiones):,}")
    log.info(f"  🔴 ALTO:   {n_alto:>4,}  → NOTIFICAR al supervisor")
    log.info(f"  🟡 MEDIO:  {n_medio:>4,}  → seguir en sumario")
    log.info(f"  🟢 BAJO:   {n_bajo:>4,}  → flujo normal")
    log.info("=" * 60)

    # Mostrar TOP 10 ALTOS para revisión rápida
    if n_alto > 0:
        log.info("Top 10 OTs en categoría ALTO (mayor probabilidad):")
        df_decs = pd.DataFrame(decisiones)
        df_decs["id_ot"] = df_target["id_ot"].values
        df_decs["tecnico"] = df_target["tecnico"].values
        df_decs["fecha_cierre"] = df_target["fecha_cierre"].values
        top = df_decs[df_decs["categoria"] == "ALTO"] \
            .sort_values("prob", ascending=False).head(10)
        for _, r in top.iterrows():
            fc = pd.to_datetime(r["fecha_cierre"]).strftime("%Y-%m-%d") \
                if pd.notna(r["fecha_cierre"]) else "—"
            log.info(f"  {r['prob']:.1%}  {r['id_ot']:<14s}  {fc}  {r['tecnico']}")

    return {
        "scoreadas": len(decisiones),
        "alto": n_alto,
        "medio": n_medio,
        "bajo": n_bajo,
    }


# ========= INFO =========
def mostrar_info(conn) -> None:
    log.info("=" * 60)
    log.info("Estado de predicciones")
    log.info("=" * 60)

    n = conn.execute("SELECT COUNT(*) FROM predicciones").fetchone()[0]
    log.info(f"Predicciones totales: {n:,}")
    if n == 0:
        log.info("(Sin predicciones — corré sin --info para scorear)")
        return

    # Por modelo
    log.info("\nPor versión de modelo:")
    rows = conn.execute("""
        SELECT modelo_version, COUNT(*) AS n,
               MIN(fecha_pred) AS primera,
               MAX(fecha_pred) AS ultima
        FROM predicciones GROUP BY modelo_version
        ORDER BY ultima DESC
    """).fetchall()
    for r in rows:
        log.info(f"  {r[0]}: {r[1]:,}  ({r[2]} → {r[3]})")

    # Por categoría
    log.info("\nDistribución por categoría:")
    rows = conn.execute("""
        SELECT riesgo_categoria, COUNT(*) AS n
        FROM predicciones GROUP BY riesgo_categoria
        ORDER BY CASE riesgo_categoria
            WHEN 'ALTO' THEN 1 WHEN 'MEDIO' THEN 2 ELSE 3 END
    """).fetchall()
    for r in rows:
        log.info(f"  {r[0]}: {r[1]:,}")

    # Predicciones de los últimos 7 días
    n_7d = conn.execute("""
        SELECT COUNT(*) FROM predicciones
        WHERE date(fecha_pred) >= date('now', '-7 days')
    """).fetchone()[0]
    log.info(f"\nPredicciones últimos 7 días: {n_7d:,}")

    # Top 5 más recientes con riesgo ALTO
    log.info("\nÚltimas 5 ALTO:")
    rows = conn.execute("""
        SELECT p.fecha_pred, p.id_ot, p.prob_reincidencia,
               ot.tecnico, ot.supervisor, ot.codcaso
        FROM predicciones p
        INNER JOIN ot_intervenciones ot ON p.id_ot = ot.id_ot
        WHERE p.riesgo_categoria = 'ALTO'
        ORDER BY p.fecha_pred DESC LIMIT 5
    """).fetchall()
    for r in rows:
        log.info(f"  {r[0][:10]} | {r[2]:.1%} | {r[1]:<12s} | "
                 f"{(r[3] or '—')[:25]:<25s} | {r[5] or '—'}")


# ========= MAIN =========
def main():
    parser = argparse.ArgumentParser(description="Scoring de OTs con modelo entrenado")
    parser.add_argument("--dias", type=int, default=DIAS_SCORING_DEFAULT,
                        help=f"OTs cerradas en los últimos N días (default {DIAS_SCORING_DEFAULT})")
    parser.add_argument("--id-ot", type=str, default=None,
                        help="Scorear una OT específica")
    parser.add_argument("--modelo", type=str, default=None,
                        help="Ruta a un .pkl específico (default: el último)")
    parser.add_argument("--rescoring", action="store_true",
                        help="Re-scorear OTs ya scoreadas")
    parser.add_argument("--info", action="store_true",
                        help="Solo muestra estado de predicciones")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("ml_score — scoring de OTs")
    log.info("=" * 60)

    conn = conectar()
    try:
        if args.info:
            mostrar_info(conn)
            return

        # Cargar modelo
        if args.modelo:
            ruta = Path(args.modelo)
            if not ruta.exists():
                log.error(f"No existe: {ruta}")
                sys.exit(1)
            bundle = cargar_modelo(ruta)
        else:
            ruta, bundle = cargar_ultimo_modelo()

        log.info(f"Modelo cargado: {ruta.name}")

        # Scorear
        resultado = scorear(
            conn, ruta, bundle,
            dias=args.dias,
            id_ot_unico=args.id_ot,
            rescoring=args.rescoring,
        )

        log.info("Listo")

    finally:
        conn.close()


if __name__ == "__main__":
    main()

# import sqlite3, json, pandas as pd
# conn = sqlite3.connect(r"C:\Dx_db\pipeline.db")
# rows = conn.execute("""
#     SELECT features_snapshot FROM predicciones 
#     WHERE features_snapshot IS NOT NULL
#     ORDER BY fecha_pred DESC LIMIT 1000
# """).fetchall()
# feats = [json.loads(r[0]) for r in rows]
# df = pd.DataFrame(feats)
# for col in ["cli_n_reiterados_hist", "cli_n_ots_30d", "cli_n_ots_60d", "cli_es_recurrente"]:
#     if col in df.columns:
#         print(f"{col}: mean={df[col].mean():.3f}  max={df[col].max()}")
# conn.close()