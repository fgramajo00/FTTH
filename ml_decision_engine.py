"""
ml_decision_engine.py — Motor de decisión: probabilidad → acción operativa.

Convierte la salida del modelo (prob_reincidencia 0-1) en:
  - riesgo_categoria: BAJO / MEDIO / ALTO
  - decision: IGNORAR / SEGUIR / NOTIFICAR

Reglas de negocio:
  - prob >= threshold_alto    → ALTO    → NOTIFICAR (mail al supervisor)
  - prob >= threshold_medio   → MEDIO   → SEGUIR (revisar en sumario semanal)
  - prob <  threshold_medio   → BAJO    → IGNORAR (flujo normal)

Los thresholds vienen del modelo entrenado (calculados sobre validation
en ml_train.py para capturar top-5% como ALTO y top-20% como MEDIO).

Hooks de override (para experimentación o ajuste manual):
  - Las features `red_*` con caída pronunciada pueden empujar de MEDIO a ALTO
  - Las OT de clientes recurrentes pueden bajar la decisión (no es del técnico)

Uso como módulo:
    from ml_decision_engine import decidir
    cat, decision = decidir(prob, thresholds, features=row)

Uso CLI (debug):
    python ml_decision_engine.py --probs 0.05 0.10 0.20 --thresholds modelo.pkl
"""

import argparse
import logging
import pickle
import sys
from pathlib import Path
from typing import Tuple


SCRIPT_DIR = Path(__file__).resolve().parent
MODELS_DIR = SCRIPT_DIR / "models"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
log = logging.getLogger(__name__)


# ========= DECISIÓN BASE =========
def categorizar(prob: float, thresholds: dict) -> str:
    """prob → BAJO / MEDIO / ALTO usando thresholds del modelo."""
    if prob >= thresholds["threshold_alto"]:
        return "ALTO"
    if prob >= thresholds["threshold_medio"]:
        return "MEDIO"
    return "BAJO"


def categorizar_por_ranking(probs: list[float], thresholds: dict) -> list[str]:
    """Categoriza un lote de probabilidades usando ranking estricto por posición.

    Siempre produce proporciones fijas:
      - Top 5%  por probabilidad → ALTO    (~5% del lote)
      - Top 20% por probabilidad → MEDIO   (~15% del lote)
      - Resto                   → BAJO    (~80% del lote)

    Funciona correctamente incluso cuando muchas OTs tienen la misma
    probabilidad (empate), porque asigna por posición en el ranking,
    no por valor absoluto del threshold.
    """
    import numpy as np

    n = len(probs)
    if n == 0:
        return []

    # Índices ordenados de mayor a menor probabilidad
    orden = np.argsort(probs)[::-1]

    n_alto = max(1, int(np.ceil(n * 0.05)))
    n_medio = max(1, int(np.ceil(n * 0.20))) - n_alto

    cats = ["BAJO"] * n
    for rank, idx in enumerate(orden):
        if rank < n_alto:
            cats[idx] = "ALTO"
        elif rank < n_alto + n_medio:
            cats[idx] = "MEDIO"
        # else: ya es "BAJO"

    return cats


def accion_base(categoria: str) -> str:
    """Mapeo simple categoría → acción."""
    return {
        "ALTO": "NOTIFICAR",
        "MEDIO": "SEGUIR",
        "BAJO": "IGNORAR",
    }.get(categoria, "IGNORAR")


# ========= REGLAS DE OVERRIDE =========
# Estas son reglas de negocio que pueden modificar la decisión base.
# Las separo para que sean fáciles de ajustar/desactivar sin tocar el core.

def red_critica(features: dict) -> bool:
    """¿La señal está crítica? (señal degradada importante).

    Si pod1d <= -30 dBm O caída de 7d > 3 dBm → red en mal estado.
    En esos casos, aunque la prob sea media, escalamos.
    """
    pod_actual = features.get("red_pod_actual")
    caida_7d = features.get("red_caida_pod_7d")

    if pod_actual is not None and pod_actual <= -30:
        return True
    if caida_7d is not None and caida_7d <= -3:
        return True
    return False


def cliente_muy_recurrente(features: dict) -> bool:
    """¿Es un cliente que reitera muy seguido?

    Si tiene >=4 OTs en 60 días, el problema es estructural del cliente
    (no del técnico). Decisión: igual notificamos pero con flag distinto.
    """
    n = features.get("cli_n_ots_60d") or 0
    return n >= 4


# ========= API PRINCIPAL =========
def decidir(prob: float,
             thresholds: dict,
             features: dict | None = None,
             aplicar_overrides: bool = True) -> Tuple[str, str]:
    """Devuelve (categoria, decision) para una probabilidad dada.

    Args:
        prob: probabilidad calibrada del modelo (0-1)
        thresholds: dict con threshold_alto y threshold_medio
        features: dict con features de la OT (para overrides)
        aplicar_overrides: si False, solo aplica la lógica base

    Returns:
        (categoria, decision)
    """
    categoria = categorizar(prob, thresholds)
    decision = accion_base(categoria)

    if not aplicar_overrides or features is None:
        return categoria, decision

    # Override 1: red en estado crítico → escalar MEDIO a ALTO
    if categoria == "MEDIO" and red_critica(features):
        categoria = "ALTO"
        decision = "NOTIFICAR"

    # Override 2: cliente muy recurrente → bajar prioridad de notificación
    # (no es falla del técnico, es del cliente o de la red estructural)
    # NOTA: lo dejamos como NOTIFICAR pero podríamos cambiar a SEGUIR.
    # Por ahora informativo, no cambia decision.

    return categoria, decision


# ========= UTILIDADES =========
def cargar_thresholds_de_modelo(ruta_pkl: Path) -> dict:
    """Lee el bundle del modelo y extrae los thresholds."""
    with ruta_pkl.open("rb") as f:
        bundle = pickle.load(f)
    return bundle["thresholds"]


def explicar_decision(prob: float,
                       categoria: str,
                       decision: str,
                       thresholds: dict,
                       features: dict | None = None) -> str:
    """Genera texto humano-legible explicando por qué se tomó esta decisión.
    Útil para mostrarle al supervisor."""
    explicacion = []
    explicacion.append(
        f"Probabilidad de reincidencia: {prob:.1%} "
        f"(base: prob ≥ {thresholds['threshold_alto']:.1%} = ALTO)"
    )

    if features:
        if red_critica(features):
            pod = features.get("red_pod_actual")
            cd7 = features.get("red_caida_pod_7d")
            if pod and pod <= -30:
                explicacion.append(f"⚠ Señal crítica: rxOnt = {pod:.1f} dBm")
            if cd7 and cd7 <= -3:
                explicacion.append(f"⚠ Caída de señal de 7 días: {cd7:.1f} dB")

        if cliente_muy_recurrente(features):
            n = features.get("cli_n_ots_60d", 0)
            explicacion.append(
                f"ℹ Cliente recurrente: {n} OTs en últimos 60 días"
            )

        ratio = features.get("tec_ratio_reit_30d")
        if ratio is not None and ratio > 0.10:
            explicacion.append(
                f"⚠ Técnico con tasa elevada: {ratio:.1%} en 30d"
            )

        drift = features.get("tec_drift_30v60")
        if drift is not None and drift > 0.03:
            explicacion.append(
                f"⚠ Técnico en deterioro: drift +{drift:.1%}"
            )

    return " | ".join(explicacion)


# ========= MAIN (modo CLI debug) =========
def main():
    parser = argparse.ArgumentParser(description="Test del motor de decisión")
    parser.add_argument("--probs", type=float, nargs="+", required=True,
                        help="Probabilidades a evaluar")
    parser.add_argument("--modelo", type=str,
                        help="Ruta a un .pkl del modelo (sino usa el último)")
    args = parser.parse_args()

    if args.modelo:
        ruta = Path(args.modelo)
    else:
        pkls = sorted(MODELS_DIR.glob("*.pkl"),
                       key=lambda p: p.stat().st_mtime, reverse=True)
        if not pkls:
            log.error("No hay modelos en " + str(MODELS_DIR))
            sys.exit(1)
        ruta = pkls[0]
        log.info(f"Usando último modelo: {ruta.name}")

    thresholds = cargar_thresholds_de_modelo(ruta)
    log.info(f"Thresholds del modelo: {thresholds}")
    log.info("")
    log.info(f"{'Prob':>8s} | {'Categoría':<10s} | {'Decisión':<12s}")
    log.info("-" * 40)
    for p in args.probs:
        cat, dec = decidir(p, thresholds)
        log.info(f"{p:>8.4f} | {cat:<10s} | {dec:<12s}")


if __name__ == "__main__":
    main()
