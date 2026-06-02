"""
ml_train.py — Entrena modelo de predicción de reincidencia (reiterado_30d).

Estrategia:
  - Split TEMPORAL (no random): train con OTs viejas, validation con OTs
    intermedias, test con las más recientes. Esto refleja el escenario
    real: en producción, el modelo aprende del pasado y predice el futuro.
  - LightGBM (gradient boosting) con manejo nativo de NaN y categóricas.
  - Métricas correctas para desbalance: PR-AUC (no ROC-AUC).
  - Métricas de negocio: precision@top-k para evaluar el ranking.
  - Calibración isotónica: hace que las probabilidades sean realistas
    (prob 0.7 → realmente reitera el ~70% del tiempo).
  - Persistencia: guarda modelo .pkl + metadata + thresholds en la DB.

Uso:
    python ml_train.py                    # entrena con configuración default
    python ml_train.py --version v2       # tag custom para feature_store
    python ml_train.py --report           # genera reporte HTML extra
    python ml_train.py --info             # muestra modelos entrenados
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
TRASH_DIR = SCRIPT_DIR / "trash"
MODELS_DIR = SCRIPT_DIR / "models"
REPORTS_DIR = SCRIPT_DIR / "reports"

# Split temporal: porcentajes
PCT_TRAIN = 0.70   # 70% más viejo
PCT_VAL = 0.15     # 15% intermedio
PCT_TEST = 0.15    # 15% más reciente

# Hiperparámetros LightGBM v2 — ajustados para extraer más señal
LGB_PARAMS = {
    "objective": "binary",
    "metric": "average_precision",   # cambio: PR-AUC directo (mejor que logloss)
    "boosting_type": "gbdt",
    "num_leaves": 15,                # menos hojas → menos overfit (era 31)
    "learning_rate": 0.02,           # más bajo (era 0.05)
    "feature_fraction": 0.7,         # menos features por árbol (era 0.85)
    "bagging_fraction": 0.7,         # menos muestras por árbol (era 0.85)
    "bagging_freq": 5,
    "min_child_samples": 30,         # ramas más conservadoras (era 20)
    "lambda_l2": 1.0,                # regularización L2 (era 0)
    "min_split_gain": 0.001,         # ganancia mínima para splittear
    "scale_pos_weight": 13.3,        # cambio: ratio neg/pos = 7183/539 ≈ 13
    # OJO: scale_pos_weight reemplaza a is_unbalance. Es más estable.
    "verbose": -1,
    "random_state": 42,
}
LGB_NUM_BOOST_ROUND = 2000          # más rounds (era 500)
LGB_EARLY_STOPPING = 100            # más paciencia (era 50)

# Columnas a EXCLUIR de las features (identificadores / metadatos)
COLS_EXCLUIR = {
    "id_ot", "fecha_cierre", "modelo_version", "fecha_calc",
    "reiterado_30d", "dias_a_reiterado",
}
# Columnas categóricas (LightGBM las maneja nativo)
COLS_CATEGORICAS = {"trab_tipo", "trab_clasificacion"}


# ========= LOGGING =========
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"ml_train_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


# ========= IMPORTS DEL ECOSISTEMA ML =========
def importar_dependencias():
    """Importa scikit-learn, lightgbm, etc. Si falta algo, da mensaje claro."""
    faltantes = []
    try:
        import sklearn  # noqa
    except ImportError:
        faltantes.append("scikit-learn")
    try:
        import lightgbm  # noqa
    except ImportError:
        faltantes.append("lightgbm")

    if faltantes:
        log.error(f"Faltan dependencias: {faltantes}")
        log.error(f"Instalá con: pip install {' '.join(faltantes)}")
        sys.exit(1)


# ========= DB =========
def conectar() -> sqlite3.Connection:
    if not DB_FILE.exists():
        log.error(f"No existe la DB: {DB_FILE}")
        sys.exit(1)
    conn = sqlite3.connect(str(DB_FILE), timeout=60.0)
    conn.execute("PRAGMA journal_mode = WAL")
    return conn


def cargar_dataset(conn, modelo_version: str) -> pd.DataFrame:
    """Carga el dataset completo (features + label) de una versión específica."""
    df = pd.read_sql("""
        SELECT f.*, l.reiterado_30d
        FROM features_ot f
        INNER JOIN labels_reiterado l ON f.id_ot = l.id_ot
        WHERE f.modelo_version = ?
        ORDER BY f.fecha_cierre
    """, conn, params=[modelo_version])
    df["fecha_cierre"] = pd.to_datetime(df["fecha_cierre"], errors="coerce")
    return df


# ========= SPLIT TEMPORAL =========
def split_temporal(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Split por fecha: train (70% más viejo), val (15%), test (15% más reciente)."""
    df = df.sort_values("fecha_cierre").reset_index(drop=True)
    n = len(df)
    n_train = int(n * PCT_TRAIN)
    n_val = int(n * PCT_VAL)

    df_train = df.iloc[:n_train].copy()
    df_val = df.iloc[n_train:n_train + n_val].copy()
    df_test = df.iloc[n_train + n_val:].copy()

    log.info("Split temporal:")
    log.info(f"  Train: {len(df_train):>5,}  "
             f"({df_train['fecha_cierre'].min().strftime('%Y-%m-%d')} → "
             f"{df_train['fecha_cierre'].max().strftime('%Y-%m-%d')})  "
             f"pos={df_train['reiterado_30d'].sum()}")
    log.info(f"  Val:   {len(df_val):>5,}  "
             f"({df_val['fecha_cierre'].min().strftime('%Y-%m-%d')} → "
             f"{df_val['fecha_cierre'].max().strftime('%Y-%m-%d')})  "
             f"pos={df_val['reiterado_30d'].sum()}")
    log.info(f"  Test:  {len(df_test):>5,}  "
             f"({df_test['fecha_cierre'].min().strftime('%Y-%m-%d')} → "
             f"{df_test['fecha_cierre'].max().strftime('%Y-%m-%d')})  "
             f"pos={df_test['reiterado_30d'].sum()}")
    return df_train, df_val, df_test


# ========= PREP FEATURES =========
def preparar_X_y(df: pd.DataFrame) -> tuple[pd.DataFrame, pd.Series, list]:
    """Separa features de label, devuelve también la lista de columnas categóricas."""
    cols_feat = [c for c in df.columns
                 if c not in COLS_EXCLUIR and c != "reiterado_30d"]
    X = df[cols_feat].copy()
    y = df["reiterado_30d"].astype(int)

    # Convertir categóricas
    cat_cols = [c for c in cols_feat if c in COLS_CATEGORICAS]
    for c in cat_cols:
        X[c] = X[c].astype("category")

    # Forzar tipo numérico en el resto. Cuando una columna viene de SQLite con
    # mayoría de NULLs, pandas la lee como 'object' y LightGBM la rechaza.
    # pd.to_numeric con errors='coerce' convierte los strings/None a NaN, que
    # LightGBM sí maneja nativo.
    for c in cols_feat:
        if c in cat_cols:
            continue
        if X[c].dtype == "object":
            X[c] = pd.to_numeric(X[c], errors="coerce")

    return X, y, cat_cols


# ========= ENTRENAMIENTO =========
def entrenar_modelo(X_train, y_train, X_val, y_val, cat_cols):
    """Entrena LightGBM con early stopping en validation."""
    import lightgbm as lgb

    train_data = lgb.Dataset(X_train, label=y_train,
                              categorical_feature=cat_cols)
    val_data = lgb.Dataset(X_val, label=y_val,
                            categorical_feature=cat_cols,
                            reference=train_data)

    log.info(f"Entrenando LightGBM (max {LGB_NUM_BOOST_ROUND} rounds, "
             f"early stop @ {LGB_EARLY_STOPPING})...")

    model = lgb.train(
        LGB_PARAMS,
        train_data,
        num_boost_round=LGB_NUM_BOOST_ROUND,
        valid_sets=[train_data, val_data],
        valid_names=["train", "val"],
        callbacks=[
            lgb.early_stopping(stopping_rounds=LGB_EARLY_STOPPING, verbose=False),
            lgb.log_evaluation(period=50),
        ],
    )
    log.info(f"Entrenamiento finalizado. Best iter: {model.best_iteration}")
    return model


# ========= CALIBRACIÓN =========
def calibrar_probas(probs_val: np.ndarray,
                     y_val: np.ndarray) -> "IsotonicRegression":
    """Ajusta una calibración isotónica para que prob=0.7 → 70% reitera."""
    from sklearn.isotonic import IsotonicRegression
    cal = IsotonicRegression(out_of_bounds="clip")
    cal.fit(probs_val, y_val)
    return cal


# ========= MÉTRICAS =========
def calcular_metricas(y_true, y_prob) -> dict:
    """Calcula métricas relevantes para clasificación con desbalance."""
    from sklearn.metrics import (roc_auc_score, average_precision_score,
                                  precision_score, recall_score, f1_score,
                                  confusion_matrix, brier_score_loss)
    out = {}
    out["n"] = int(len(y_true))
    out["n_positivos"] = int(y_true.sum())
    out["tasa_base"] = float(y_true.mean())

    if y_true.sum() == 0 or y_true.sum() == len(y_true):
        log.warning("y_true sin diversidad — métricas no aplicables")
        return out

    out["roc_auc"] = float(roc_auc_score(y_true, y_prob))
    out["pr_auc"] = float(average_precision_score(y_true, y_prob))
    out["brier"] = float(brier_score_loss(y_true, y_prob))

    # Métricas de negocio: precision@top-k
    for top_pct in [5, 10, 20]:
        k = max(1, int(len(y_true) * top_pct / 100))
        idx_top = np.argsort(y_prob)[-k:]
        precision_topk = float(y_true.iloc[idx_top].mean()) \
            if hasattr(y_true, "iloc") else float(y_true[idx_top].mean())
        recall_topk = float(y_true.iloc[idx_top].sum() / y_true.sum()) \
            if hasattr(y_true, "iloc") else float(y_true[idx_top].sum() / y_true.sum())
        # Lift = cuánto mejor que random
        lift = precision_topk / out["tasa_base"] if out["tasa_base"] > 0 else 0
        out[f"precision_top{top_pct}"] = precision_topk
        out[f"recall_top{top_pct}"] = recall_topk
        out[f"lift_top{top_pct}"] = lift

    # Threshold @ 0.5 (referencia)
    y_pred_05 = (y_prob >= 0.5).astype(int)
    if y_pred_05.sum() > 0:
        out["precision_at_05"] = float(precision_score(y_true, y_pred_05, zero_division=0))
        out["recall_at_05"] = float(recall_score(y_true, y_pred_05, zero_division=0))
        out["f1_at_05"] = float(f1_score(y_true, y_pred_05, zero_division=0))
        cm = confusion_matrix(y_true, y_pred_05)
        out["confusion_at_05"] = {
            "tn": int(cm[0][0]), "fp": int(cm[0][1]),
            "fn": int(cm[1][0]), "tp": int(cm[1][1]),
        }

    return out


# ========= THRESHOLDS DE NEGOCIO =========
def calcular_thresholds(y_val, y_prob_val) -> dict:
    """Define los puntos de corte BAJO/MEDIO/ALTO para el motor de decisión.

    Estrategia: percentiles sobre la distribución real de probabilidades en
    validation. Siempre devuelve thresholds que produzcan proporciones
    operacionalmente útiles:
      - ALTO:  top 5%  de OTs por probabilidad → auditoría inmediata
      - MEDIO: top 20% (excluye ALTO) → seguimiento

    Si las probabilidades están muy comprimidas (diferencia < 0.005),
    se usa un mínimo de separación para evitar que todo caiga en MEDIO.
    """
    import numpy as np

    # Ordenar probabilidades
    probs = np.sort(y_prob_val)

    # p95 = umbral ALTO (top 5%)
    p_alto = float(np.percentile(probs, 95))
    # p80 = umbral MEDIO (top 20%)
    p_medio = float(np.percentile(probs, 80))

    # Si están muy cerca (calibración aplastó la distribución), forzar separación
    if p_alto - p_medio < 0.002:
        p_medio = p_alto - 0.002
    if p_medio <= 0:
        p_medio = p_alto / 2

    # Mínimo absoluto: ALTO debe ser >= 0.08 para que sea accionable
    if p_alto < 0.08:
        p_alto = 0.08
    if p_medio < 0.05:
        p_medio = 0.05

    return {
        "threshold_alto": round(p_alto, 4),
        "threshold_medio": round(p_medio, 4),
    }


# ========= REPORTE HTML =========
def generar_reporte_html(version_id: str,
                          metrics: dict,
                          feat_imp: pd.DataFrame,
                          thresholds: dict,
                          info_split: dict,
                          out_path: Path) -> None:
    """Genera un reporte HTML con todas las métricas, importancias y un
    summary del split. Para que vos veas si el modelo es decente."""

    def fmt(v, d=3):
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return "—"
        if isinstance(v, float):
            return f"{v:.{d}f}"
        return str(v)

    def tabla_metricas(name, m):
        if not m:
            return ""
        cm = m.get("confusion_at_05", {})
        return f"""
        <h3>{name}</h3>
        <table>
          <tr><th>Métrica</th><th>Valor</th></tr>
          <tr><td>n</td><td>{m.get('n', 0):,}</td></tr>
          <tr><td>positivos</td><td>{m.get('n_positivos', 0):,}</td></tr>
          <tr><td>tasa base</td><td>{fmt(m.get('tasa_base'))}</td></tr>
          <tr><td><b>PR-AUC</b></td><td><b>{fmt(m.get('pr_auc'))}</b></td></tr>
          <tr><td>ROC-AUC</td><td>{fmt(m.get('roc_auc'))}</td></tr>
          <tr><td>Brier score</td><td>{fmt(m.get('brier'))}</td></tr>
          <tr><td colspan='2' style='background:#eef'><b>Métricas de ranking</b></td></tr>
          <tr><td>precision @ top-5%</td><td>{fmt(m.get('precision_top5'))} (lift {fmt(m.get('lift_top5'),2)}x)</td></tr>
          <tr><td>precision @ top-10%</td><td>{fmt(m.get('precision_top10'))} (lift {fmt(m.get('lift_top10'),2)}x)</td></tr>
          <tr><td>precision @ top-20%</td><td>{fmt(m.get('precision_top20'))} (lift {fmt(m.get('lift_top20'),2)}x)</td></tr>
          <tr><td>recall @ top-10%</td><td>{fmt(m.get('recall_top10'))}</td></tr>
          <tr><td colspan='2' style='background:#eef'><b>Threshold 0.5</b></td></tr>
          <tr><td>precision @ 0.5</td><td>{fmt(m.get('precision_at_05'))}</td></tr>
          <tr><td>recall @ 0.5</td><td>{fmt(m.get('recall_at_05'))}</td></tr>
          <tr><td>F1 @ 0.5</td><td>{fmt(m.get('f1_at_05'))}</td></tr>
          <tr><td>TN / FP / FN / TP</td>
              <td>{cm.get('tn',0)} / {cm.get('fp',0)} / {cm.get('fn',0)} / {cm.get('tp',0)}</td></tr>
        </table>
        """

    rows_imp = "".join(
        f"<tr><td>{r['feature']}</td><td>{r['importance']}</td>"
        f"<td><div style='background:#3498db;width:{min(300, r['importance']/feat_imp['importance'].max()*300):.0f}px;height:14px;'></div></td></tr>"
        for _, r in feat_imp.iterrows()
    )

    html = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<title>Reporte modelo {version_id}</title>
<style>
  body {{ font-family: Arial, sans-serif; max-width: 1100px; margin: 30px auto;
          padding: 20px; color: #333; }}
  h1 {{ color: #2c3e50; border-bottom: 3px solid #3498db; padding-bottom: 8px; }}
  h2 {{ color: #34495e; margin-top: 30px; }}
  h3 {{ color: #2980b9; }}
  table {{ border-collapse: collapse; margin: 10px 0; min-width: 500px; }}
  th, td {{ border: 1px solid #ccc; padding: 6px 12px; text-align: left; }}
  th {{ background: #34495e; color: white; }}
  tr:nth-child(even) {{ background: #f7f7f7; }}
  .grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }}
  .info {{ background: #e8f4f8; border-left: 4px solid #3498db; padding: 12px; }}
  code {{ background: #f4f4f4; padding: 2px 6px; border-radius: 3px; }}
</style>
</head>
<body>
<h1>📊 Reporte de modelo: {version_id}</h1>
<div class="info">
  <b>Fecha entrenamiento:</b> {datetime.now():%Y-%m-%d %H:%M:%S}<br>
  <b>Algoritmo:</b> LightGBM (binary classification)<br>
  <b>Variable objetivo:</b> reiterado_30d
</div>

<h2>Split temporal</h2>
<table>
  <tr><th>Conjunto</th><th>n</th><th>Positivos</th><th>Rango fechas</th></tr>
  <tr><td>Train</td><td>{info_split['n_train']:,}</td>
      <td>{info_split['pos_train']}</td>
      <td>{info_split['rng_train']}</td></tr>
  <tr><td>Val</td><td>{info_split['n_val']:,}</td>
      <td>{info_split['pos_val']}</td>
      <td>{info_split['rng_val']}</td></tr>
  <tr><td>Test</td><td>{info_split['n_test']:,}</td>
      <td>{info_split['pos_test']}</td>
      <td>{info_split['rng_test']}</td></tr>
</table>

<h2>Métricas</h2>
<div class="grid">
  <div>{tabla_metricas("Validation", metrics.get('val', {}))}</div>
  <div>{tabla_metricas("Test", metrics.get('test', {}))}</div>
</div>

<h2>Thresholds (decisión)</h2>
<table>
  <tr><th>Categoría</th><th>Threshold</th><th>Acción sugerida</th></tr>
  <tr><td>ALTO</td><td>≥ {fmt(thresholds['threshold_alto'])}</td>
      <td>Notificar al supervisor para auditoría</td></tr>
  <tr><td>MEDIO</td><td>≥ {fmt(thresholds['threshold_medio'])}</td>
      <td>Seguimiento operativo (revisión)</td></tr>
  <tr><td>BAJO</td><td>&lt; {fmt(thresholds['threshold_medio'])}</td>
      <td>Flujo normal, sin intervención</td></tr>
</table>

<h2>Top features (importance)</h2>
<table>
  <tr><th>Feature</th><th>Importance</th><th></th></tr>
  {rows_imp}
</table>

<p style="color:#888; font-size:11px; margin-top:30px;">
  PR-AUC: precisión vs recall area-under-curve (mejor que ROC para desbalance).<br>
  Lift @ top-K: cuánto mejor que predecir random. Lift 3x = 3 veces más certero.<br>
  Brier score: mide calibración. Más bajo = mejor (perfecto = 0).
</p>
</body>
</html>
"""
    out_path.write_text(html, encoding="utf-8")
    log.info(f"Reporte HTML: {out_path}")


# ========= PERSISTENCIA =========
def guardar_modelo(model, calibrador, cols_feat, cat_cols,
                    metrics, thresholds, version_id) -> Path:
    """Serializa todo lo necesario para hacer scoring después."""
    MODELS_DIR.mkdir(exist_ok=True)
    out_path = MODELS_DIR / f"{version_id}.pkl"
    bundle = {
        "version": version_id,
        "fecha_entrenamiento": datetime.now().isoformat(),
        "model": model,
        "calibrador": calibrador,
        "feature_columns": cols_feat,
        "categorical_columns": cat_cols,
        "metrics": metrics,
        "thresholds": thresholds,
    }
    with out_path.open("wb") as f:
        pickle.dump(bundle, f)
    log.info(f"Modelo guardado: {out_path}")
    return out_path


def registrar_en_db(conn, version_id, metrics, thresholds,
                     n_train, n_val, ruta_pkl, notas="") -> None:
    """Inserta el registro en modelo_versiones."""
    metrics_val = metrics.get("val", {})
    conn.execute("""
        INSERT OR REPLACE INTO modelo_versiones
        (modelo_version, fecha_entrenamiento, n_muestras_train, n_muestras_val,
         pr_auc, roc_auc, precision_top10, recall_top10,
         threshold_alto, threshold_medio, ruta_pkl, notas)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        version_id,
        datetime.now().isoformat(timespec="seconds"),
        n_train, n_val,
        metrics_val.get("pr_auc"),
        metrics_val.get("roc_auc"),
        metrics_val.get("precision_top10"),
        metrics_val.get("recall_top10"),
        thresholds["threshold_alto"],
        thresholds["threshold_medio"],
        str(ruta_pkl),
        notas,
    ))
    conn.commit()


# ========= MAIN =========
def main():
    parser = argparse.ArgumentParser(description="Entrena modelo de reincidencia")
    parser.add_argument("--version", type=str, default=None,
                        help="Tag para el feature_store (default fe_v1)")
    parser.add_argument("--report", action="store_true",
                        help="Genera reporte HTML")
    parser.add_argument("--info", action="store_true",
                        help="Lista modelos entrenados")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("ml_train — Entrenamiento de modelo de reincidencia")
    log.info("=" * 60)

    importar_dependencias()

    conn = conectar()
    try:
        if args.info:
            df = pd.read_sql(
                "SELECT * FROM modelo_versiones ORDER BY fecha_entrenamiento DESC",
                conn
            )
            if len(df) == 0:
                log.info("No hay modelos entrenados")
            else:
                print(df.to_string(index=False))
            return

        feature_version = args.version or "fe_v1"
        log.info(f"Versión de features: {feature_version}")

        # 1. Cargar dataset
        df = cargar_dataset(conn, feature_version)
        if len(df) < 200:
            log.error(f"Dataset demasiado chico ({len(df)} filas) para entrenar.")
            sys.exit(1)
        log.info(f"Dataset cargado: {len(df):,} filas, "
                 f"{df['reiterado_30d'].sum()} positivos "
                 f"({df['reiterado_30d'].mean()*100:.2f}%)")

        # 2. Split temporal
        df_train, df_val, df_test = split_temporal(df)

        # 3. Preparar X/y
        X_train, y_train, cat_cols = preparar_X_y(df_train)
        X_val, y_val, _ = preparar_X_y(df_val)
        X_test, y_test, _ = preparar_X_y(df_test)

        log.info(f"Features: {len(X_train.columns)}  "
                 f"(categóricas: {len(cat_cols)})")

        # 4. Entrenar
        model = entrenar_modelo(X_train, y_train, X_val, y_val, cat_cols)

        # 5. Predict en val + test
        prob_val_raw = model.predict(X_val, num_iteration=model.best_iteration)
        prob_test_raw = model.predict(X_test, num_iteration=model.best_iteration)

        # 6. Calibrar con val
        log.info("Calibrando probabilidades (isotonic)...")
        calibrador = calibrar_probas(prob_val_raw, y_val.values)
        prob_val = calibrador.transform(prob_val_raw)
        prob_test = calibrador.transform(prob_test_raw)

        # 7. Métricas
        log.info("Calculando métricas...")
        metrics = {
            "val": calcular_metricas(y_val, prob_val),
            "test": calcular_metricas(y_test, prob_test),
        }

        log.info("=" * 60)
        log.info("MÉTRICAS — VALIDATION")
        log.info("=" * 60)
        for k, v in metrics["val"].items():
            if isinstance(v, dict):
                log.info(f"  {k}: {v}")
            elif isinstance(v, float):
                log.info(f"  {k}: {v:.4f}")
            else:
                log.info(f"  {k}: {v}")

        log.info("=" * 60)
        log.info("MÉTRICAS — TEST (out-of-time)")
        log.info("=" * 60)
        for k, v in metrics["test"].items():
            if isinstance(v, dict):
                log.info(f"  {k}: {v}")
            elif isinstance(v, float):
                log.info(f"  {k}: {v:.4f}")
            else:
                log.info(f"  {k}: {v}")

        # 8. Thresholds
        thresholds = calcular_thresholds(y_val.values, prob_val)
        log.info(f"Thresholds: {thresholds}")

        # 9. Feature importance
        feat_imp = pd.DataFrame({
            "feature": X_train.columns,
            "importance": model.feature_importance(importance_type="gain"),
        }).sort_values("importance", ascending=False).reset_index(drop=True)

        log.info("=" * 60)
        log.info("TOP 15 FEATURES (gain)")
        log.info("=" * 60)
        for _, r in feat_imp.head(15).iterrows():
            log.info(f"  {r['feature']:<30s} {r['importance']:>10.0f}")

        # 9b. DIAGNÓSTICO EXTRA: distribución de las probabilidades en TEST
        log.info("=" * 60)
        log.info("DIAGNÓSTICO — Distribución de probabilidades en TEST")
        log.info("=" * 60)
        import numpy as _np
        log.info(f"  min:    {_np.min(prob_test):.4f}")
        log.info(f"  p10:    {_np.percentile(prob_test, 10):.4f}")
        log.info(f"  p25:    {_np.percentile(prob_test, 25):.4f}")
        log.info(f"  p50:    {_np.percentile(prob_test, 50):.4f}")
        log.info(f"  p75:    {_np.percentile(prob_test, 75):.4f}")
        log.info(f"  p90:    {_np.percentile(prob_test, 90):.4f}")
        log.info(f"  p95:    {_np.percentile(prob_test, 95):.4f}")
        log.info(f"  p99:    {_np.percentile(prob_test, 99):.4f}")
        log.info(f"  max:    {_np.max(prob_test):.4f}")
        log.info("  → Si min ≈ max, el modelo no diferencia (pred constante)")
        log.info(f"  → Std: {_np.std(prob_test):.4f} (mayor = mejor diferenciación)")

        # 9c. BASELINE — comparar contra "predecir = ratio histórico del técnico"
        # Si el modelo no le gana al baseline simple, no aporta valor
        log.info("=" * 60)
        log.info("DIAGNÓSTICO — Baseline (ratio histórico del técnico)")
        log.info("=" * 60)
        if "tec_ratio_reit_60d" in X_test.columns:
            baseline_prob = X_test["tec_ratio_reit_60d"].fillna(
                df_test["reiterado_30d"].mean()
            ).values
            from sklearn.metrics import (average_precision_score,
                                          roc_auc_score)
            try:
                base_pr = average_precision_score(y_test.values, baseline_prob)
                base_roc = roc_auc_score(y_test.values, baseline_prob)
                log.info(f"  Baseline PR-AUC:  {base_pr:.4f}")
                log.info(f"  Baseline ROC-AUC: {base_roc:.4f}")
                model_pr = metrics["test"]["pr_auc"]
                model_roc = metrics["test"]["roc_auc"]
                delta_pr = model_pr - base_pr
                log.info(f"  Modelo vs Baseline (PR-AUC): "
                         f"{model_pr:.4f} - {base_pr:.4f} = "
                         f"{delta_pr:+.4f}")
                if delta_pr > 0.02:
                    log.info("  ✅ El modelo SÍ aporta valor sobre el baseline")
                elif delta_pr > -0.02:
                    log.info("  ⚠️  Modelo ≈ Baseline. El valor del modelo es marginal.")
                else:
                    log.info("  ❌ El modelo es PEOR que el baseline. Algo está mal.")
            except Exception as e:
                log.warning(f"  No se pudo calcular baseline: {e}")

        # 10. Guardar
        version_id = f"model_{datetime.now():%Y%m%d_%H%M%S}"
        ruta_pkl = guardar_modelo(model, calibrador, list(X_train.columns),
                                    cat_cols, metrics, thresholds, version_id)
        registrar_en_db(conn, version_id, metrics, thresholds,
                         len(df_train), len(df_val), ruta_pkl,
                         notas=f"feature_version={feature_version}")

        # 11. Reporte HTML opcional
        if args.report:
            REPORTS_DIR.mkdir(exist_ok=True)
            info_split = {
                "n_train": len(df_train),
                "n_val": len(df_val),
                "n_test": len(df_test),
                "pos_train": int(y_train.sum()),
                "pos_val": int(y_val.sum()),
                "pos_test": int(y_test.sum()),
                "rng_train": f"{df_train['fecha_cierre'].min().strftime('%Y-%m-%d')} → "
                              f"{df_train['fecha_cierre'].max().strftime('%Y-%m-%d')}",
                "rng_val": f"{df_val['fecha_cierre'].min().strftime('%Y-%m-%d')} → "
                            f"{df_val['fecha_cierre'].max().strftime('%Y-%m-%d')}",
                "rng_test": f"{df_test['fecha_cierre'].min().strftime('%Y-%m-%d')} → "
                             f"{df_test['fecha_cierre'].max().strftime('%Y-%m-%d')}",
            }
            ruta_html = REPORTS_DIR / f"{version_id}.html"
            generar_reporte_html(version_id, metrics, feat_imp,
                                  thresholds, info_split, ruta_html)

        log.info("=" * 60)
        log.info(f"✓ Modelo entrenado: {version_id}")
        log.info(f"  PKL:  {ruta_pkl}")
        if args.report:
            log.info(f"  HTML: {REPORTS_DIR}/{version_id}.html")
        log.info("=" * 60)

    finally:
        conn.close()


if __name__ == "__main__":
    main()
