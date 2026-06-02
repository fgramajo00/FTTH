"""
dashboard.py - Dashboard web del pipeline FTTH
Telecom Argentina - Region Tucuman

Uso:
    Ejecutar: python dashboard.py
    Abrir: http://localhost:5000
"""

import json
import os
import re
import sqlite3
import subprocess
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Optional

from flask import Flask, Response, jsonify, render_template, request, send_file
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.cron import CronTrigger
import urllib3

from kpi_reiterados import kpi_bp

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ========= CONFIG =========
SCRIPT_DIR  = Path(__file__).resolve().parent
CONFIG_FILE = Path(r"C:\Dx_db\config.json")
TRASH_DIR   = SCRIPT_DIR / "trash"
TRASH_DIR.mkdir(exist_ok=True)

app = Flask(__name__)
app.secret_key = "ftth_pipeline_2026"
app.register_blueprint(kpi_bp)

# Estado global del pipeline
_pipeline_lock    = threading.Lock()
_pipeline_proc    = None
_pipeline_running = False
_corrida_id       = None


# ========= SCHEDULER =========
def _correr_tau_automatico():
    global _pipeline_running
    if _pipeline_running:
        print("[SCHEDULER] Pipeline ya corriendo — skip corrida automática 15:00")
        return
    print(f"[SCHEDULER] Iniciando corrida automática TAU — {datetime.now():%d/%m/%Y %H:%M}")
    try:
        cmd = [sys.executable, str(SCRIPT_DIR / "orquestador.py"), "--desde=4"]
        proc = subprocess.Popen(cmd, cwd=str(SCRIPT_DIR))
        _pipeline_running = True

        def monitor():
            global _pipeline_running
            proc.wait()
            _pipeline_running = False
            print(f"[SCHEDULER] Corrida automática finalizada — {datetime.now():%H:%M}")

        threading.Thread(target=monitor, daemon=True).start()
    except Exception as e:
        print(f"[SCHEDULER] Error: {e}")


scheduler = BackgroundScheduler(timezone="America/Argentina/Tucuman")
scheduler.add_job(
    _correr_tau_automatico,
    trigger=CronTrigger(hour=15, minute=0),
    id="corrida_tau_15h",
    name="TAU + Alertas + Notificación (15:00)",
    replace_existing=True,
)
scheduler.start()


# ========= HELPERS =========
def cargar_config() -> dict:
    if not CONFIG_FILE.exists():
        return {}
    try:
        with CONFIG_FILE.open(encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def conectar_db() -> sqlite3.Connection:
    config = cargar_config()
    db_path = Path(config.get("paths", {}).get("db", r"C:\Dx_db\pipeline.db"))
    conn = sqlite3.connect(str(db_path), timeout=30)
    conn.row_factory = sqlite3.Row
    return conn


def datos_dir() -> Path:
    """Resuelve el directorio de datos con multiples fallbacks."""
    config = cargar_config()
    cfg_path = config.get("paths", {}).get("datos")
    if cfg_path and Path(cfg_path).exists():
        return Path(cfg_path)
    onedrive = Path(r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos")
    if onedrive.exists():
        return onedrive
    rel = SCRIPT_DIR / "datos"
    if rel.exists():
        return rel
    return onedrive


def ultimo_archivo(patron: str) -> Optional[Path]:
    """Busca el archivo mas reciente que coincida con el patron glob (recursivo)."""
    base = datos_dir()
    if not base.exists():
        return None
    try:
        archivos = sorted(base.rglob(patron), key=lambda p: p.stat().st_mtime, reverse=True)
        return archivos[0] if archivos else None
    except Exception:
        return None


# ========= API: ESTADO =========
@app.route("/api/estado")
def api_estado():
    global _pipeline_running, _corrida_id
    try:
        conn = conectar_db()
        rows = conn.execute("""
            SELECT etapa, etapa_nombre, estado, mensaje, inicio, fin, duracion_seg
            FROM pipeline_estado
            WHERE corrida_id = (
                SELECT corrida_id FROM pipeline_estado
                ORDER BY id DESC LIMIT 1
            )
            ORDER BY etapa
        """).fetchall()
        conn.close()
        etapas = [dict(r) for r in rows]
        return jsonify({
            "corriendo":  _pipeline_running,
            "corrida_id": _corrida_id,
            "etapas":     etapas,
        })
    except Exception as e:
        return jsonify({"error": str(e), "corriendo": _pipeline_running, "etapas": []})


# ========= API: METRICAS =========
@app.route("/api/metricas")
def api_metricas():
    try:
        conn    = conectar_db()
        config  = cargar_config()
        mvp     = config.get("mvp", {})
        mvp_activo     = mvp.get("activo", False)
        mvp_supervisor = mvp.get("supervisor", "").strip().upper()

        if mvp_activo and mvp_supervisor:
            row = conn.execute("""
                SELECT ot_totales, ot_ok, ot_reduced, ot_degraded,
                       ot_interrumpidas, ot_switched_off, ot_unknow,
                       ot_desconocidas, ot_revision_manual, fecha_corrida
                FROM tau_corrida_resumen
                WHERE UPPER(supervisor) = ?
                ORDER BY id DESC LIMIT 1
            """, (mvp_supervisor,)).fetchone()
            if not row:
                row = conn.execute("""
                    SELECT ot_totales, ot_ok, ot_reduced, ot_degraded,
                           ot_interrumpidas, ot_switched_off, ot_unknow,
                           ot_desconocidas, ot_revision_manual, fecha_corrida
                    FROM tau_corrida_resumen WHERE supervisor = '_GLOBAL_'
                    ORDER BY id DESC LIMIT 1
                """).fetchone()
        else:
            row = conn.execute("""
                SELECT ot_totales, ot_ok, ot_reduced, ot_degraded,
                       ot_interrumpidas, ot_switched_off, ot_unknow,
                       ot_desconocidas, ot_revision_manual, fecha_corrida
                FROM tau_corrida_resumen WHERE supervisor = '_GLOBAL_'
                ORDER BY id DESC LIMIT 1
            """).fetchone()

        if mvp_activo and mvp_supervisor:
            r2 = conn.execute("""
                SELECT COUNT(DISTINCT tecnico) as tecnicos,
                       COUNT(DISTINCT supervisor) as supervisores
                FROM ot_intervenciones
                WHERE date(fecha_cierre) >= date('now', '-30 days')
                  AND UPPER(supervisor) = ?
            """, (mvp_supervisor,)).fetchone()
        else:
            r2 = conn.execute("""
                SELECT COUNT(DISTINCT tecnico) as tecnicos,
                       COUNT(DISTINCT supervisor) as supervisores
                FROM ot_intervenciones
                WHERE date(fecha_cierre) >= date('now', '-30 days')
            """).fetchone()

        r3 = conn.execute("""
            SELECT ROUND(100.0 * SUM(reiterado_30d) / COUNT(*), 1) as tasa
            FROM labels_reiterado
        """).fetchone()

        conn.close()

        if not row:
            return jsonify({
                "total": 0, "ok": 0, "reduced": 0, "interrupted": 0,
                "switched": 0, "unknow": 0, "desconocido": 0,
                "tecnicos": r2["tecnicos"] or 0,
                "supervisores": r2["supervisores"] or 0,
                "tasa_reiteracion": r3["tasa"] or 0.0,
                "ultima_consulta": None,
                "mvp": mvp_supervisor if mvp_activo else None,
            })

        return jsonify({
            "total":            row["ot_totales"] or 0,
            "ok":               row["ot_ok"] or 0,
            "reduced":          row["ot_reduced"] or 0,
            "interrupted":      row["ot_interrumpidas"] or 0,
            "switched":         row["ot_switched_off"] or 0,
            "unknow":           row["ot_unknow"] or 0,
            "desconocido":      row["ot_desconocidas"] or 0,
            "tecnicos":         r2["tecnicos"] or 0,
            "supervisores":     r2["supervisores"] or 0,
            "tasa_reiteracion": r3["tasa"] or 0.0,
            "ultima_consulta":  row["fecha_corrida"],
            "mvp":              mvp_supervisor if mvp_activo else None,
        })
    except Exception as e:
        return jsonify({"error": str(e)})


# ========= API: ML READINESS =========
@app.route("/api/ml_readiness")
def api_ml_readiness():
    try:
        conn = conectar_db()
        row  = conn.execute("""
            SELECT listo, pct_completado, dias_tau,
                   positivos_con_tau, ots_con_rxont, mensaje, fecha
            FROM ml_readiness ORDER BY id DESC LIMIT 1
        """).fetchone()
        conn.close()

        if not row:
            return jsonify({
                "listo": False, "pct_completado": 0,
                "mensaje": "Sin datos — corré db_loader.py primero",
            })
        return jsonify({
            "listo":            bool(row["listo"]),
            "pct_completado":   row["pct_completado"],
            "dias_tau":         row["dias_tau"],
            "positivos_con_tau":row["positivos_con_tau"],
            "ots_con_rxont":    row["ots_con_rxont"],
            "mensaje":          row["mensaje"],
            "fecha":            row["fecha"],
        })
    except Exception as e:
        return jsonify({"listo": False, "pct_completado": 0, "error": str(e)})


# ========= API: ONTs EXCLUIDAS =========
@app.route("/api/ont_excluidas", methods=["GET"])
def api_ont_excluidas_get():
    try:
        conn = conectar_db()
        rows = conn.execute("""
            SELECT id, serial_number, supervisor, tecnico,
                   motivo, fecha_exclusion, excluido_por
            FROM ont_excluidas ORDER BY fecha_exclusion DESC
        """).fetchall()
        conn.close()
        return jsonify({"ont_excluidas": [dict(r) for r in rows]})
    except Exception as e:
        return jsonify({"ont_excluidas": [], "error": str(e)})


@app.route("/api/ont_excluidas", methods=["POST"])
def api_ont_excluidas_post():
    try:
        data   = request.json
        serial = (data.get("serial_number") or "").strip().upper()
        motivo = (data.get("motivo") or "").strip()
        if not serial:
            return jsonify({"ok": False, "error": "serial_number requerido"}), 400
        if not motivo:
            return jsonify({"ok": False, "error": "motivo requerido"}), 400

        conn = conectar_db()
        info = conn.execute("""
            SELECT tl.id_ot, oi.tecnico, oi.supervisor
            FROM tau_lecturas tl
            LEFT JOIN ot_intervenciones oi ON tl.id_ot = oi.id_ot
            WHERE tl.serial_number = ?
            ORDER BY tl.fecha_consulta DESC LIMIT 1
        """, (serial,)).fetchone()

        conn.execute("""
            INSERT INTO ont_excluidas
            (serial_number, supervisor, tecnico, id_ot, motivo, excluido_por)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (
            serial,
            info["supervisor"] if info else data.get("supervisor", ""),
            info["tecnico"]    if info else data.get("tecnico", ""),
            info["id_ot"]      if info else None,
            motivo, "dashboard"
        ))
        conn.commit()
        conn.close()
        return jsonify({"ok": True, "serial": serial})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/ont_excluidas/<int:exclusion_id>", methods=["DELETE"])
def api_ont_excluidas_delete(exclusion_id):
    try:
        conn = conectar_db()
        conn.execute("DELETE FROM ont_excluidas WHERE id = ?", (exclusion_id,))
        conn.commit()
        conn.close()
        return jsonify({"ok": True})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


# ========= API: DESCARGAR ARCHIVOS =========
PATRONES_DESCARGA = {
    "tau":      "final_con_tau_v3_*.xlsx",
    "informe":  "informe_*.xlsx",
    "analisis": "analisis_*.xlsx",
    "whatsapp": "whatsapp_*.xlsx",
}

@app.route("/api/descargar/debug")
def api_descargar_debug():
    """Endpoint de diagnostico — muestra rutas y archivos encontrados."""
    base = datos_dir()
    resultado = {"datos_dir": str(base), "existe": base.exists(), "archivos": {}}
    for tipo, patron in PATRONES_DESCARGA.items():
        archivo = ultimo_archivo(patron)
        resultado["archivos"][tipo] = str(archivo) if archivo else "NO ENCONTRADO"
    return jsonify(resultado)


@app.route("/api/descargar/<tipo>")
def api_descargar(tipo):
    patron = PATRONES_DESCARGA.get(tipo)
    if not patron:
        return jsonify({"error": "Tipo no válido"}), 400

    archivo = ultimo_archivo(patron)
    if not archivo or not archivo.exists():
        return jsonify({"error": f"No se encontró archivo para '{tipo}'"}), 404

    return send_file(
        str(archivo),
        as_attachment=True,
        download_name=archivo.name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ========= API: EJECUTAR PIPELINE =========
@app.route("/api/ejecutar", methods=["POST"])
def api_ejecutar():
    global _pipeline_proc, _pipeline_running, _corrida_id
    with _pipeline_lock:
        if _pipeline_running:
            return jsonify({"ok": False, "error": "Pipeline ya está corriendo"})

        data    = request.json or {}
        desde   = data.get("desde", 1)
        dry_run = data.get("dry_run", False)

        cmd = [sys.executable, str(SCRIPT_DIR / "orquestador.py"), f"--desde={desde}"]
        if dry_run:
            cmd.append("--dry-run")

        try:
            _pipeline_proc    = subprocess.Popen(cmd, cwd=str(SCRIPT_DIR))
            _pipeline_running = True
            _corrida_id       = datetime.now().strftime("%Y%m%d_%H%M%S")

            def monitor():
                global _pipeline_running
                _pipeline_proc.wait()
                _pipeline_running = False

            threading.Thread(target=monitor, daemon=True).start()
            return jsonify({"ok": True, "corrida_id": _corrida_id})
        except Exception as e:
            _pipeline_running = False
            return jsonify({"ok": False, "error": str(e)})


@app.route("/api/detener", methods=["POST"])
def api_detener():
    global _pipeline_proc, _pipeline_running
    with _pipeline_lock:
        if _pipeline_proc and _pipeline_running:
            _pipeline_proc.terminate()
            _pipeline_running = False
            return jsonify({"ok": True})
        return jsonify({"ok": False, "error": "No hay pipeline corriendo"})


# ========= API: SCHEDULE =========
@app.route("/api/schedule")
def api_schedule():
    jobs = []
    for job in scheduler.get_jobs():
        next_run = job.next_run_time
        jobs.append({
            "id":     job.id,
            "nombre": job.name,
            "proximo": next_run.strftime("%d/%m/%Y %H:%M") if next_run else "—",
        })
    return jsonify({"jobs": jobs})


# ========= INDEX =========
@app.route("/")
def index():
    return render_template("index.html")


# ========= MAIN =========
if __name__ == "__main__":
    print("=" * 55)
    print("Dashboard FTTH — Telecom Argentina")
    print("Abrí http://localhost:5000")
    print("Corrida automática TAU: todos los días a las 15:00")
    print("Ctrl+C para detener")
    print("=" * 55)
    try:
        app.run(host="0.0.0.0", port=5000, debug=False, threaded=True)
    finally:
        scheduler.shutdown(wait=False)
