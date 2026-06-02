# kpi_reiterados.py
# Blueprint Flask para el KPI de Reiterados FTTH
# Ubicar en: C:\Dx_pipeline\kpi_reiterados.py

from flask import Blueprint, jsonify
import sqlite3
import json
from datetime import date, datetime, timedelta
from pathlib import Path
import calendar

kpi_bp = Blueprint('kpi', __name__)

# ── Ruta a la DB ──────────────────────────────────────────────────────────────
def _get_db_path() -> str:
    config_file = Path(r"C:\Dx_db\config.json")
    try:
        if config_file.exists():
            with config_file.open(encoding="utf-8") as f:
                cfg = json.load(f)
            return cfg.get("paths", {}).get("db", r"C:\Dx_db\pipeline.db")
    except Exception:
        pass
    return r"C:\Dx_db\pipeline.db"

SUPERVISOR_MVP = 'FEDERICO GRAMAJO'


# ── Helpers ───────────────────────────────────────────────────────────────────

def get_db():
    conn = sqlite3.connect(_get_db_path(), timeout=30)
    conn.row_factory = sqlite3.Row
    return conn


def estado_periodo(periodo_str: str) -> str:
    """
    Soporta formatos: '2026-05-01', '2026-05', '202605', '05/2026'
    Abierto = dentro de los 30 dias posteriores al cierre del mes
    Cerrado = supero esos 30 dias
    """
    try:
        hoy = date.today()
        p   = (periodo_str or "").strip()

        # Formato '2026-05-01' o '2026-05-31' (fecha completa YYYY-MM-DD)
        if len(p) == 10 and p[4] == '-' and p[7] == '-':
            anio, mes = int(p[:4]), int(p[5:7])
        # Formato '2026-05'
        elif len(p) == 7 and p[4] == '-':
            anio, mes = int(p[:4]), int(p[5:])
        # Formato '05/2026'
        elif len(p) == 7 and p[2] == '/':
            mes, anio = int(p[:2]), int(p[3:])
        # Formato '202605'
        elif len(p) == 6 and p.isdigit():
            anio, mes = int(p[:4]), int(p[4:])
        else:
            return 'N/D'

        ultimo_dia = calendar.monthrange(anio, mes)[1]
        cierre     = date(anio, mes, ultimo_dia)
        limite     = cierre + timedelta(days=30)
        return 'ABIERTO' if hoy <= limite else 'CERRADO'
    except Exception:
        return 'N/D'


def fmt_periodo(periodo_str: str) -> str:
    """Convierte '2026-05-01' → 'MAY 2026' para mostrar."""
    meses = ['ENE','FEB','MAR','ABR','MAY','JUN','JUL','AGO','SEP','OCT','NOV','DIC']
    try:
        p = (periodo_str or "").strip()
        if len(p) >= 7 and p[4] == '-':
            anio, mes = int(p[:4]), int(p[5:7])
            return f"{meses[mes-1]} {anio}"
    except Exception:
        pass
    return periodo_str


# ── Endpoint principal ────────────────────────────────────────────────────────

@kpi_bp.route('/api/kpi/reiterados')
def api_kpi_reiterados():
    try:
        conn = get_db()

        # ── 1. KPI por periodo (ultimos 6) ─────────────────────────────────
        # clasificacion_ot es NULL en la DB — los datos ya estan pre-filtrados
        rows_periodos = conn.execute("""
            SELECT
                o.periodo,
                COUNT(DISTINCT o.id_ot)               AS total_services,
                COALESCE(SUM(l.reiterado_30d), 0)     AS q_reiterados
            FROM  ot_intervenciones o
            LEFT JOIN labels_reiterado l ON o.id_ot = l.id_ot
            WHERE o.supervisor = ?
            GROUP BY o.periodo
            ORDER BY o.periodo DESC
            LIMIT 6
        """, (SUPERVISOR_MVP,)).fetchall()

        periodos = []
        for row in rows_periodos:
            r   = dict(row)
            tot = r['total_services']
            rei = r['q_reiterados']
            r['pct_reiterados'] = round(rei * 100.0 / tot, 2) if tot else 0
            r['estado']         = estado_periodo(r['periodo'])
            r['periodo_fmt']    = fmt_periodo(r['periodo'])
            periodos.append(r)

        # ── 2. KPI por tecnico — periodo mas reciente, medicion > 30 OTs ───
        periodo_actual     = periodos[0]['periodo']     if periodos else None
        periodo_actual_fmt = periodos[0]['periodo_fmt'] if periodos else None
        tecnicos = []

        if periodo_actual:
            rows_tec = conn.execute("""
                SELECT
                    o.tecnico,
                    COUNT(DISTINCT o.id_ot)           AS total_services,
                    COALESCE(SUM(l.reiterado_30d), 0) AS q_reiterados
                FROM  ot_intervenciones o
                LEFT JOIN labels_reiterado l ON o.id_ot = l.id_ot
                WHERE o.supervisor = ?
                  AND o.periodo    = ?
                GROUP BY o.tecnico
                HAVING COUNT(DISTINCT o.id_ot) > 30
                ORDER BY
                    CAST(COALESCE(SUM(l.reiterado_30d), 0) AS REAL)
                    / NULLIF(COUNT(DISTINCT o.id_ot), 0) DESC
            """, (SUPERVISOR_MVP, periodo_actual)).fetchall()

            for row in rows_tec:
                t   = dict(row)
                tot = t['total_services']
                rei = t['q_reiterados']
                t['pct_reiterados'] = round(rei * 100.0 / tot, 2) if tot else 0
                tecnicos.append(t)

        # ── 3. Detalle OTs reiteradas — periodo actual ──────────────────────
        detalle = []
        if periodo_actual:
            rows_det = conn.execute("""
                SELECT
                    l.id_ot,
                    l.id_ot_reiterado,
                    o.tecnico,
                    o.numero_identificacion,
                    o.calle,
                    o.localidad,
                    o.fecha_cierre       AS fecha_origen,
                    l.fecha_reiterado,
                    l.dias_a_reiterado
                FROM  labels_reiterado l
                JOIN  ot_intervenciones o ON l.id_ot = o.id_ot
                WHERE l.reiterado_30d = 1
                  AND o.supervisor    = ?
                  AND o.periodo       = ?
                ORDER BY l.dias_a_reiterado ASC
            """, (SUPERVISOR_MVP, periodo_actual)).fetchall()

            for row in rows_det:
                detalle.append(dict(row))

        conn.close()

        return jsonify({
            'periodos':           periodos,
            'tecnicos':           tecnicos,
            'detalle':            detalle,
            'periodo_actual':     periodo_actual,
            'periodo_actual_fmt': periodo_actual_fmt,
            'updated_at':         datetime.now().strftime('%d/%m/%Y %H:%M'),
        })

    except Exception as e:
        return jsonify({
            'error':    str(e),
            'periodos': [],
            'tecnicos': [],
            'detalle':  [],
            'periodo_actual': None,
            'updated_at': datetime.now().strftime('%d/%m/%Y %H:%M'),
        }), 500


# ── Debug ─────────────────────────────────────────────────────────────────────

@kpi_bp.route('/api/kpi/debug')
def api_kpi_debug():
    try:
        conn = get_db()
        supervisores   = [dict(r) for r in conn.execute(
            "SELECT DISTINCT supervisor, COUNT(*) as n FROM ot_intervenciones GROUP BY supervisor ORDER BY n DESC LIMIT 10"
        ).fetchall()]
        clasificaciones = [dict(r) for r in conn.execute(
            "SELECT DISTINCT clasificacion_ot, COUNT(*) as n FROM ot_intervenciones GROUP BY clasificacion_ot"
        ).fetchall()]
        periodos = [dict(r) for r in conn.execute(
            "SELECT DISTINCT periodo FROM ot_intervenciones ORDER BY periodo DESC LIMIT 6"
        ).fetchall()]
        labels = dict(conn.execute(
            "SELECT COUNT(*) as total, SUM(reiterado_30d) as positivos FROM labels_reiterado"
        ).fetchone())
        conn.close()
        return jsonify({
            'supervisores': supervisores,
            'clasificaciones': clasificaciones,
            'periodos': periodos,
            'labels': labels,
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500
