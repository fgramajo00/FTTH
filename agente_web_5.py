# -*- coding: utf-8 -*-
"""
agente_web.py — Agente de Inteligencia de Calidad FTTH
Puerto: 5001 (separado del dashboard en 5000)
"""

import os
import json
import sqlite3
import requests
import urllib3
from datetime import datetime
from flask import Flask, render_template, request, jsonify, session

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ── Configuración ─────────────────────────────────────────────
BASE_DIR    = r'C:\Dx_pipeline'
CONFIG_PATH = r'C:\Dx_db\config.json'
DB_PATH     = r'C:\Dx_db\pipeline.db'
TEMPLATE_DIR = os.path.join(BASE_DIR, 'templates')

with open(CONFIG_PATH, encoding='utf-8') as f:
    CONFIG = json.load(f)

API_KEY = CONFIG.get('anthropic', {}).get('api_key', '')
API_URL = 'https://api.anthropic.com/v1/messages'
MODEL   = 'claude-sonnet-4-6'
MAX_TOKENS_CHAT = 8192     # ← FIX: era 2048, se cortaban las respuestas

SUPERVISORES = [
    'FEDERICO GRAMAJO',
    'CLAUDIO MACIEL MEDINA',
    'LUCAS EZEQUIEL FEMENIAS',
    'AMADO HORACIO SILVA',
    'MARIA CECILIA DIAZ FALCAO',
]

# ── System prompt del agente ──────────────────────────────────
# Busca v5 primero, después sin versión como fallback
_PROMPT_CANDIDATOS = [
    os.path.join(BASE_DIR, 'README', 'PROMPT_AGENTE_CALIDAD_v5.md'),
    os.path.join(BASE_DIR, 'PROMPT_AGENTE_CALIDAD_v5.md'),
    os.path.join(BASE_DIR, 'README', 'PROMPT_AGENTE_CALIDAD.md'),
    os.path.join(BASE_DIR, 'PROMPT_AGENTE_CALIDAD.md'),
]

SYSTEM_PROMPT = None
for _path in _PROMPT_CANDIDATOS:
    if os.path.exists(_path):
        with open(_path, encoding='utf-8') as _f:
            SYSTEM_PROMPT = _f.read()
        print(f"✅ System prompt cargado desde {_path} ({len(SYSTEM_PROMPT)} chars)")
        break

if SYSTEM_PROMPT is None:
    # Fallback mínimo si no encuentra ningún archivo
    SYSTEM_PROMPT = """Sos un agente de inteligencia de calidad técnica FTTH para Telecom Argentina, región Tucumán.
Trabajás con supervisores técnicos como un par de ingeniería. Tu trabajo no es mostrar datos — es interpretar patrones, detectar degradación y recomendar acciones concretas.

FORMATO DE DATOS: tasa_falla y curva_salud son DECIMALES, no porcentajes. 0.25 = 25%. Siempre multiplicar por 100 al reportar.
DESCONOCIDO con rxOnt > -25 dBm es bug de TAU, NO es falla real. No reportar como problema.
SWITCHED_OFF no es falla. No imputable al técnico.

Respondé con: 1) Alertas tempranas, 2) Técnicos con anomalía + curva ASCII + acción, 3) Infra vs técnico, 4) Sin anomalía, 5) Resumen ejecutivo."""
    print(f"⚠ No se encontró PROMPT_AGENTE_CALIDAD_v5.md — usando prompt mínimo")

# ── Paths de informes ────────────────────────────────────────
DATOS_DIR = CONFIG.get('paths', {}).get('datos', os.path.join(BASE_DIR, 'datos'))
PERFILADOR_DIR = os.path.join(BASE_DIR, 'datos', 'perfilador')


# ── App Flask ─────────────────────────────────────────────────
app = Flask(__name__, template_folder=TEMPLATE_DIR)
app.secret_key = 'dx_agente_calidad_2026'


# ── Helpers de DB ─────────────────────────────────────────────
def query_db(sql, params=()):
    """Ejecuta una query y retorna lista de dicts. Retorna [] si la tabla no existe."""
    try:
        con = sqlite3.connect(DB_PATH)
        con.row_factory = sqlite3.Row
        cur = con.execute(sql, params)
        rows = [dict(r) for r in cur.fetchall()]
        con.close()
        return rows
    except Exception:
        return []


def tabla_existe(nombre):
    rows = query_db(
        "SELECT name FROM sqlite_master WHERE type='table' AND name=?",
        (nombre,)
    )
    return len(rows) > 0


# ── Constructor de contexto ───────────────────────────────────
def build_context(supervisor: str) -> str:
    """
    Arma el contexto operativo del supervisor desde pipeline.db.
    Consulta solo las tablas que existen — maneja gracefully las que aún no están.
    """
    lines = []
    ahora = datetime.now().strftime('%d/%m/%Y %H:%M')
    lines.append(f"=== CONTEXTO OPERATIVO — {supervisor} — {ahora} ===\n")

    # ── 1. Técnicos bajo este supervisor ──────────────────────
    tecnicos = query_db(
        "SELECT tecnico, mail, whatsapp FROM tecnicos_contactos WHERE UPPER(supervisor)=? AND activo=1 ORDER BY tecnico",
        (supervisor,)
    )
    if tecnicos:
        lines.append(f"TÉCNICOS BAJO SUPERVISIÓN ({len(tecnicos)}):")
        for t in tecnicos:
            lines.append(f"  - {t['tecnico']}")
        lines.append("")

    # ── 2. Métricas de la última corrida ──────────────────────
    ultima = query_db(
        """SELECT corrida, total_ots, ok, interrupted, degraded, reduced_robustness,
                  switched_off, desconocido, unknow, sin_serial, fecha
           FROM tau_corrida_resumen
           WHERE UPPER(supervisor)=?
           ORDER BY fecha DESC LIMIT 1""",
        (supervisor,)
    )
    if ultima:
        u = ultima[0]
        lines.append(f"ÚLTIMA CORRIDA TAU ({u.get('fecha','?')[:16]}):")
        lines.append(f"  OTs analizadas: {u.get('total_ots', 0)}")
        lines.append(f"  OK:             {u.get('ok', 0)}")
        lines.append(f"  INTERRUPTED:    {u.get('interrupted', 0)}")
        lines.append(f"  DEGRADED:       {u.get('degraded', 0)}")
        lines.append(f"  REDUCED_ROB.:   {u.get('reduced_robustness', 0)}")
        lines.append(f"  SWITCHED_OFF:   {u.get('switched_off', 0)}")
        lines.append(f"  DESCONOCIDO:    {u.get('desconocido', 0)}")
        lines.append(f"  Sin serial:     {u.get('sin_serial', 0)}")
        lines.append("")

    # ── 3. Tasas por técnico (últimos 30 días) ─────────────────
    nombres_tecnicos = [t['tecnico'] for t in tecnicos] if tecnicos else []
    if nombres_tecnicos:
        placeholders = ','.join('?' * len(nombres_tecnicos))
        stats = query_db(
            f"""SELECT oi.tecnico,
                       COUNT(DISTINCT oi.codcaso) as ots_total,
                       SUM(CASE WHEN ultimo.estado_servicio IN ('INTERRUPTED','DEGRADED') THEN 1 ELSE 0 END) as problemas,
                       ROUND(100.0 * SUM(CASE WHEN ultimo.estado_servicio IN ('INTERRUPTED','DEGRADED') THEN 1 ELSE 0 END)
                             / NULLIF(SUM(CASE WHEN ultimo.estado_servicio NOT IN ('SWITCHED_OFF','DESCONOCIDO','UNKNOW') OR ultimo.estado_servicio IS NULL THEN 1 ELSE 0 END), 0), 1) as tasa_pct
                FROM ot_intervenciones oi
                LEFT JOIN (
                    SELECT serial_number, estado_servicio,
                           ROW_NUMBER() OVER (PARTITION BY serial_number ORDER BY fecha_consulta DESC) as rn
                    FROM tau_lecturas
                ) ultimo ON ultimo.serial_number = oi.serial_number AND ultimo.rn = 1
                WHERE oi.tecnico IN ({placeholders})
                  AND date(oi.fecha_cierre) >= date('now', '-30 days')
                GROUP BY oi.tecnico
                ORDER BY tasa_pct DESC""",
            nombres_tecnicos
        )
        if stats:
            lines.append("TASAS DE FALLA POR TÉCNICO (últimos 30d):")
            for s in stats:
                tasa = s.get('tasa_pct') or 0
                flag = " ⚠" if tasa >= 8 else (" ▲" if tasa >= 5 else "")
                lines.append(f"  {s['tecnico']:<30} {s.get('ots_total',0):>4} OTs  |  {tasa:>5.1f}% falla{flag}")
            lines.append("")

    # ── 4. Perfil de técnicos (si el perfilador ya corrió) ────
    if tabla_existe('perfil_tecnicos'):
        perfiles = query_db(
            """SELECT tecnico, tasa_falla_30d, tasa_falla_60d, tasa_falla_90d,
                      delta_tasa_30d,
                      salud_dia_1, salud_dia_7, salud_dia_14, salud_dia_21, salud_dia_30,
                      ots_totales, onts_riesgo_alto, onts_riesgo_medio
               FROM perfil_tecnicos
               WHERE UPPER(supervisor)=?
               ORDER BY corrida DESC""",
            (supervisor,)
        )
        # Deduplica por técnico (más reciente)
        vistos = set()
        perfiles_uniq = []
        for p in perfiles:
            if p['tecnico'] not in vistos:
                perfiles_uniq.append(p)
                vistos.add(p['tecnico'])

        if perfiles_uniq:
            lines.append("PERFIL LONGITUDINAL DE TÉCNICOS:")
            for p in perfiles_uniq:
                tendencia = ""
                delta = p.get('delta_tasa_30d') or 0
                if delta > 0.05:
                    tendencia = " → EMPEORANDO"
                elif delta < -0.05:
                    tendencia = " → MEJORANDO"
                t30 = (p.get('tasa_falla_30d') or 0) * 100
                t60 = (p.get('tasa_falla_60d') or 0) * 100
                t90 = (p.get('tasa_falla_90d') or 0) * 100
                s1  = (p.get('salud_dia_1')  or 0) * 100
                s7  = (p.get('salud_dia_7')  or 0) * 100
                s14 = (p.get('salud_dia_14') or 0) * 100
                s21 = (p.get('salud_dia_21') or 0) * 100
                s30 = (p.get('salud_dia_30') or 0) * 100
                lines.append(
                    f"  {p['tecnico']:<30} "
                    f"30d:{t30:.1f}%  60d:{t60:.1f}%  90d:{t90:.1f}%  "
                    f"Salud D1:{s1:.0f}% D7:{s7:.0f}% D14:{s14:.0f}% D21:{s21:.0f}% D30:{s30:.0f}%"
                    f"{tendencia}"
                )
            lines.append("")

    # ── 5. Alertas tempranas (si existen) ─────────────────────
    if tabla_existe('alertas_tempranas'):
        alertas = query_db(
            """SELECT serial_number, tecnico, dias_desde_cierre,
                      rx_ont_actual, rx_ont_anterior, estado_actual,
                      riesgo, motivo_riesgo, olt, slot, port
               FROM alertas_tempranas
               WHERE corrida = (SELECT MAX(corrida) FROM alertas_tempranas)
                 AND riesgo != 'bajo'
                 AND (UPPER(supervisor)=? OR tecnico IN (
                     SELECT tecnico FROM tecnicos_contactos WHERE UPPER(supervisor)=?
                 ))
               ORDER BY CASE riesgo WHEN 'alto' THEN 1 WHEN 'medio' THEN 2 ELSE 3 END
               LIMIT 20""",
            (supervisor, supervisor)
        )
        if alertas:
            lines.append(f"ALERTAS TEMPRANAS — ONTs EN DEGRADACIÓN ({len(alertas)}):")
            for a in alertas:
                lines.append(
                    f"  [{a.get('riesgo','?').upper()}] {a['serial_number']} "
                    f"| {a['tecnico']} | día {a.get('dias_desde_cierre','?')} post-cierre "
                    f"| rxOnt: {a.get('rx_ont_actual','?')} dBm "
                    f"| {a.get('estado_actual','?')} "
                    f"| {a.get('olt','?')}/{a.get('slot','?')}/{a.get('port','?')}"
                )
            lines.append("")

    # ── 6. Infraestructura problemática ───────────────────────
    if tabla_existe('alertas_infraestructura'):
        infra = query_db(
            """SELECT olt, slot, port, cant_tecnicos, cant_fallas,
                      tasa_falla_port, tasa_falla_olt, tecnicos_afectados
               FROM alertas_infraestructura
               WHERE corrida = (SELECT MAX(corrida) FROM alertas_infraestructura)
               ORDER BY cant_fallas DESC
               LIMIT 5"""
        )
        if infra:
            lines.append("PUNTOS DE RED CON FALLAS MULTI-TÉCNICO:")
            for i in infra:
                ratio = (i.get('tasa_falla_port') or 0) / max(i.get('tasa_falla_olt') or 1, 0.01)
                lines.append(
                    f"  {i['olt']}/{i['slot']}/{i['port']} "
                    f"| {i.get('cant_tecnicos','?')} técnicos afectados "
                    f"| {i.get('cant_fallas','?')} fallas "
                    f"| tasa port: {i.get('tasa_falla_port') or 0:.1f}% "
                    f"({ratio:.1f}x la OLT)"
                )
            lines.append("")

    # ── 7. ONTs problemáticas recientes (última corrida) ──────
    if nombres_tecnicos:
        placeholders = ','.join('?' * len(nombres_tecnicos))
        problemas = query_db(
            f"""SELECT tl.serial_number, oi.tecnico, tl.estado_servicio,
                       tl.rx_ont, tl.olt, tl.slot, tl.port,
                       oi.fecha_cierre, oi.numero_identificacion
                FROM tau_lecturas tl
                JOIN ot_intervenciones oi ON oi.serial_number = tl.serial_number
                WHERE oi.tecnico IN ({placeholders})
                  AND tl.estado_servicio IN ('INTERRUPTED','DEGRADED','REDUCED_ROBUSTNESS')
                  AND tl.fecha_consulta = (SELECT MAX(fecha_consulta) FROM tau_lecturas)
                GROUP BY tl.serial_number
                ORDER BY tl.estado_servicio, oi.tecnico
                LIMIT 30""",
            nombres_tecnicos
        )
        if problemas:
            lines.append(f"ONTs CON PROBLEMA EN ÚLTIMA CORRIDA ({len(problemas)}):")
            for p in problemas:
                lines.append(
                    f"  {p['estado_servicio']:<20} {p['tecnico']:<30} "
                    f"SN:{p['serial_number']} "
                    f"rxOnt:{p.get('rx_ont','null')} "
                    f"cierre:{str(p.get('fecha_cierre','?'))[:10]}"
                )
            lines.append("")

    # ── 8. Intervenciones recientes (si existen) ──────────────
    if tabla_existe('intervenciones_supervisor'):
        intervenciones = query_db(
            """SELECT tecnico, fecha, tipo, areas_trabajadas,
                      calificacion, tasa_pre_30d, tasa_post_30d,
                      delta_tasa, impacto_evaluado, observacion
               FROM intervenciones_supervisor
               WHERE date(fecha) >= date('now', '-90 days')
               ORDER BY fecha DESC
               LIMIT 20"""
        )
        if intervenciones:
            lines.append(f"HISTORIAL DE INTERVENCIONES ({len(intervenciones)}):")
            for iv in intervenciones:
                cal = iv.get('calificacion', '?')
                eval_ok = iv.get('impacto_evaluado', 0)
                if eval_ok:
                    pre  = (iv.get('tasa_pre_30d') or 0) * 100
                    post = (iv.get('tasa_post_30d') or 0) * 100
                    delta = (iv.get('delta_tasa') or 0) * 100
                    signo = "+" if delta > 0 else ""
                    impacto = f"pre={pre:.1f}% → post={post:.1f}% (Δ{signo}{delta:.1f}pp)"
                else:
                    impacto = "pendiente T+30"
                lines.append(
                    f"  {iv.get('fecha','?')} | {iv['tecnico']} | {iv.get('tipo','?')} "
                    f"| cal={cal} | {impacto}"
                )
            lines.append("")

    if len(lines) <= 3:
        lines.append("No hay datos suficientes en pipeline.db para este supervisor.")
        lines.append("Podés compartirme directamente el output del pipeline y lo analizo.")

    return "\n".join(lines)


# ── Rutas Flask ───────────────────────────────────────────────
@app.route('/')
def index():
    return render_template('agente.html', supervisores=SUPERVISORES)


@app.route('/api/iniciar', methods=['POST'])
def iniciar():
    """Inicia sesión con el supervisor seleccionado."""
    data = request.get_json()
    supervisor = data.get('supervisor', '').upper().strip()

    if supervisor not in SUPERVISORES:
        return jsonify({'error': 'Supervisor no válido'}), 400

    session['supervisor'] = supervisor
    session['historia'] = []

    ctx = build_context(supervisor)
    session['contexto'] = ctx

    return jsonify({'ok': True, 'supervisor': supervisor})


@app.route('/api/chat', methods=['POST'])
def chat():
    """Procesa un mensaje del supervisor y retorna la respuesta del agente."""
    if 'supervisor' not in session:
        return jsonify({'error': 'Sesión no iniciada'}), 401

    data = request.get_json()
    mensaje = data.get('mensaje', '').strip()
    if not mensaje:
        return jsonify({'error': 'Mensaje vacío'}), 400

    supervisor = session['supervisor']
    historia   = session.get('historia', [])
    contexto   = session.get('contexto', '')

    # System prompt con contexto operativo embebido
    system = f"{SYSTEM_PROMPT}\n\n{contexto}"

    # Agregar mensaje del usuario a la historia
    historia.append({'role': 'user', 'content': mensaje})

    # Llamada a la API de Anthropic
    try:
        resp = requests.post(
            API_URL,
            headers={
                'x-api-key': API_KEY,
                'anthropic-version': '2023-06-01',
                'content-type': 'application/json',
            },
            json={
                'model': MODEL,
                'max_tokens': MAX_TOKENS_CHAT,   # ← FIX: era 2048
                'system': system,
                'messages': historia,
            },
            verify=False,
            timeout=180,                          # ← FIX: era 60, con prompt v5 largo necesita más
        )
        if not resp.ok:
            detalle = resp.text[:300]
            return jsonify({'error': f'API {resp.status_code}: {detalle}'}), 500

        resp_data = resp.json()

        # FIX: concatenar TODOS los bloques de texto (no solo content[0])
        respuesta = "".join(
            bloque.get("text", "")
            for bloque in resp_data.get("content", [])
            if bloque.get("type") == "text"
        )

        # Log si se cortó por max_tokens
        stop = resp_data.get("stop_reason", "")
        if stop == "max_tokens":
            respuesta += "\n\n⚠ _[Respuesta cortada por límite de tokens — repetí la pregunta para que continúe]_"

    except requests.exceptions.Timeout:
        return jsonify({'error': 'Timeout al conectar con la API (180s). Intentá de nuevo.'}), 504
    except Exception as e:
        return jsonify({'error': f'Error de API: {str(e)}'}), 500

    # Agregar respuesta a la historia
    historia.append({'role': 'assistant', 'content': respuesta})

    # Limitar historia a últimas 20 interacciones para no exceder contexto
    if len(historia) > 20:
        historia = historia[-20:]

    session['historia'] = historia

    return jsonify({'respuesta': respuesta, 'supervisor': supervisor})


@app.route('/api/limpiar', methods=['POST'])
def limpiar():
    """Limpia la historia de la conversación pero mantiene el supervisor."""
    supervisor = session.get('supervisor', '')
    session['historia'] = []
    if supervisor:
        session['contexto'] = build_context(supervisor)
    return jsonify({'ok': True})


@app.route('/api/contexto', methods=['GET'])
def ver_contexto():
    """Retorna el contexto actual (para debug)."""
    return jsonify({'contexto': session.get('contexto', 'Sin contexto')})


@app.route('/api/descargas', methods=['GET'])
def listar_descargas():
    """Lista SOLO el informe Excel del supervisor de la última corrida."""
    archivos = []
    supervisor = request.args.get('supervisor', '').strip().upper()

    informes_dir = os.path.join(DATOS_DIR, 'informes')
    if not os.path.exists(informes_dir):
        return jsonify({'archivos': []})

    # Carpeta más reciente por fecha de modificación
    carpetas = [
        d for d in os.listdir(informes_dir)
        if os.path.isdir(os.path.join(informes_dir, d))
    ]
    if not carpetas:
        return jsonify({'archivos': []})

    carpeta = max(
        carpetas,
        key=lambda d: os.path.getmtime(os.path.join(informes_dir, d))
    )
    carpeta_path = os.path.join(informes_dir, carpeta)

    for f in sorted(os.listdir(carpeta_path)):
        if not f.endswith('.xlsx'):
            continue
        # Filtrar por supervisor si está disponible
        if supervisor:
            palabras_sup = supervisor.split()
            es_del_sup = any(p in f.upper() for p in palabras_sup)
            if not es_del_sup:
                continue
        fecha_str = carpeta.replace('informe_', '').replace('_', ' ')
        archivos.append({
            'nombre': f,
            'tipo': 'informe',
            'fecha': fecha_str,
            'ruta': f'informe/{carpeta}/{f}'
        })

    return jsonify({'archivos': archivos})


@app.route('/api/alertas_count')
def alertas_count():
    """Devuelve cantidad de alertas activas para el badge del botón."""
    try:
        # Alertas tempranas alto/medio de la última corrida
        r1 = query_db("""
            SELECT COUNT(*) as n FROM alertas_tempranas
            WHERE riesgo IN ('alto', 'medio')
              AND corrida = (SELECT MAX(corrida) FROM alertas_tempranas)
        """)
        count_temp = r1[0]['n'] if r1 else 0

        # Técnicos con delta_tasa positivo significativo (>10pp)
        r2 = query_db("""
            SELECT COUNT(DISTINCT tecnico) as n FROM perfil_tecnicos
            WHERE corrida = (SELECT MAX(corrida) FROM perfil_tecnicos)
              AND delta_tasa_30d > 0.10
        """)
        count_tec = r2[0]['n'] if r2 else 0

        total = count_temp + count_tec
        return jsonify({'count': total, 'temp': count_temp, 'tecnicos': count_tec})
    except Exception as e:
        return jsonify({'count': 0, 'error': str(e)})


@app.route('/api/descargar/<path:ruta>')
def descargar(ruta):
    """Descarga un archivo del pipeline."""
    from flask import send_file

    # Mapear rutas seguras
    partes = ruta.split('/', 1)
    tipo = partes[0]
    nombre = partes[1] if len(partes) > 1 else ''

    rutas_permitidas = {
        'perfil': PERFILADOR_DIR,
        'informe': os.path.join(DATOS_DIR, 'informes'),
        'analisis': os.path.join(DATOS_DIR, 'por_supervisor'),
        'tau': DATOS_DIR,
    }

    base = rutas_permitidas.get(tipo)
    if not base:
        return jsonify({'error': 'Tipo de archivo no válido'}), 400

    filepath = os.path.join(base, nombre)
    filepath = os.path.normpath(filepath)

    # Seguridad: verificar que no salga del directorio permitido
    if not filepath.startswith(os.path.normpath(base)):
        return jsonify({'error': 'Ruta no permitida'}), 403

    if not os.path.exists(filepath):
        return jsonify({'error': f'Archivo no encontrado: {nombre}'}), 404

    ext = os.path.splitext(filepath)[1].lower()
    MIMETYPES = {
        '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        '.xls':  'application/vnd.ms-excel',
        '.json': 'application/json',
        '.txt':  'text/plain',
        '.csv':  'text/csv',
    }
    mimetype = MIMETYPES.get(ext, 'application/octet-stream')
    return send_file(filepath, as_attachment=True, mimetype=mimetype,
                     download_name=os.path.basename(filepath))


# ── Entry point ───────────────────────────────────────────────
if __name__ == '__main__':
    print("✅ Agente de Calidad FTTH arrancando en http://localhost:5001")
    print(f"   DB: {DB_PATH}")
    print(f"   API key configurada: {'Sí' if API_KEY else 'NO — falta en config.json'}")
    print(f"   Max tokens chat: {MAX_TOKENS_CHAT}")
    app.run(host='0.0.0.0', port=5001, debug=False)
