"""
enviar_resumen_gerencial.py — Envía un mail gerencial consolidado con todos
los informes ejecutivos de cada supervisor como adjuntos.

Destinatarios fijos:
  To:  HJAcuna@teco.com.ar
  CC:  FGramajo@teco.com.ar, AHSilva@personal.com.ar,
       LEFemenias@personal.com.ar, CMMedina@personal.com.ar

Uso:
    python enviar_resumen_gerencial.py
    python enviar_resumen_gerencial.py --dry-run
"""

import argparse
import logging
import sqlite3
import sys
from datetime import datetime
from pathlib import Path

DATOS_DIR  = Path(
    r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos"
)
DB_FILE    = Path(r"C:\Dx_db\pipeline.db")
SCRIPT_DIR = Path(__file__).resolve().parent
TRASH_DIR  = SCRIPT_DIR / "trash"
TRASH_DIR.mkdir(exist_ok=True)

# ── DESTINATARIOS ─────────────────────────────────────────────────────────────
import json as _json
_CONFIG_FILE = Path(r"C:\Dx_db\config.json")

def _cargar_destinatarios():
    """Lee destinatarios desde config.json respetando modo MVP."""
    try:
        if _CONFIG_FILE.exists():
            cfg = _json.loads(_CONFIG_FILE.read_text(encoding="utf-8"))
            mvp = cfg.get("mvp", {})
            if mvp.get("activo"):
                # MVP activo: solo al supervisor en cuestión, sin CC a otros supervisores
                sup = mvp.get("supervisor", "")
                mail_sup = cfg.get("supervisores_mail", {}).get(sup, "")
                to = cfg.get("mail_gerencial_to", "FGramajo@teco.com.ar")
                cc = mail_sup if mail_sup else ""
                return to, cc
            else:
                to = cfg.get("mail_gerencial_to", "FGramajo@teco.com.ar")
                cc = ",".join(cfg.get("mail_gerencial_cc", []))
                return to, cc
    except Exception:
        pass
    return  "FGramajo@teco.com.ar"

MAIL_TO, MAIL_CC = _cargar_destinatarios()
MESES_ES = {
    "January": "enero", "February": "febrero", "March": "marzo",
    "April": "abril", "May": "mayo", "June": "junio",
    "July": "julio", "August": "agosto", "September": "septiembre",
    "October": "octubre", "November": "noviembre", "December": "diciembre"
}

def fecha_es(dt: datetime) -> str:
    """Devuelve la fecha en español: '30 de abril de 2026'."""
    mes_en = dt.strftime("%B")
    return f"{dt.day} de {MESES_ES.get(mes_en, mes_en)} de {dt.year}"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"resumen_gerencial_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


def buscar_informes() -> list[Path]:
    """Busca los informes ejecutivos de la última corrida."""
    carpeta_informes = DATOS_DIR / "informes"
    if not carpeta_informes.exists():
        log.error(f"No existe la carpeta: {carpeta_informes}")
        sys.exit(1)

    # Carpeta más reciente
    subcarpetas = sorted(
        [d for d in carpeta_informes.iterdir() if d.is_dir()],
        key=lambda d: d.stat().st_mtime, reverse=True
    )
    if not subcarpetas:
        log.error("No hay informes generados en informes/")
        sys.exit(1)

    carpeta_ultima = subcarpetas[0]
    log.info(f"Carpeta de informes: {carpeta_ultima.name}")

    informes = sorted(carpeta_ultima.glob("informe_*.xlsx"))
    if not informes:
        log.error(f"No hay archivos .xlsx en {carpeta_ultima}")
        sys.exit(1)

    log.info(f"Informes encontrados: {len(informes)}")
    for inf in informes:
        log.info(f"  {inf.name}")

    return informes


def cargar_metricas_globales() -> dict:
    """Lee métricas globales de la DB para el cuerpo del mail."""
    metricas = {
        "total_ots": 0, "total_tecnicos": 0,
        "interrumpidas": 0, "degraded": 0,
        "reduced_robustness": 0, "switched_off": 0,
        "alto_ml": 0, "tasa_reiteracion": 0.0,
    }
    if not DB_FILE.exists():
        return metricas

    try:
        conn = sqlite3.connect(str(DB_FILE), timeout=30)

        row = conn.execute("""
            SELECT COUNT(*) as total_ots,
                   COUNT(DISTINCT tecnico) as total_tecnicos
            FROM ot_intervenciones
            WHERE date(fecha_cierre) >= date('now', '-30 days')
        """).fetchone()
        metricas["total_ots"]      = row[0] or 0
        metricas["total_tecnicos"] = row[1] or 0

        row2 = conn.execute("""
            SELECT
                SUM(CASE WHEN estado_servicio = 'INTERRUPTED'        THEN 1 ELSE 0 END),
                SUM(CASE WHEN estado_servicio = 'DEGRADED'           THEN 1 ELSE 0 END),
                SUM(CASE WHEN estado_servicio = 'REDUCED_ROBUSTNESS' THEN 1 ELSE 0 END),
                SUM(CASE WHEN estado_servicio = 'SWITCHED_OFF'       THEN 1 ELSE 0 END)
            FROM tau_lecturas
        """).fetchone()
        metricas["interrumpidas"]       = int(row2[0] or 0)
        metricas["degraded"]            = int(row2[1] or 0)
        metricas["reduced_robustness"]  = int(row2[2] or 0)
        metricas["switched_off"]        = int(row2[3] or 0)

        row3 = conn.execute("""
            SELECT COUNT(DISTINCT p.id_ot)
            FROM predicciones p
            WHERE p.riesgo_categoria = 'ALTO'
        """).fetchone()
        metricas["alto_ml"] = int(row3[0] or 0)

        row4 = conn.execute("""
            SELECT ROUND(AVG(CASE WHEN reiterado_30d = 1 THEN 1.0 ELSE 0.0 END) * 100, 1)
            FROM labels_reiterado
        """).fetchone()
        metricas["tasa_reiteracion"] = row4[0] or 0.0

        conn.close()
    except Exception as e:
        log.warning(f"Error leyendo DB: {e}")

    return metricas


def leer_analisis_agente() -> str:
    """Lee el análisis generado por agente_claude.py del día de hoy.
    Devuelve el texto del análisis sin encabezado, o "" si no existe.
    """
    nombre = f"analisis_agente_{datetime.now():%Y%m%d}.txt"
    ruta = DATOS_DIR / nombre
    if not ruta.exists():
        return ""
    try:
        texto = ruta.read_text(encoding="utf-8")
        separador = "=" * 70
        if separador in texto:
            idx = texto.find(separador)
            return texto[idx + len(separador):].strip()
        return texto.strip()
    except Exception as e:
        log.warning(f"No se pudo leer análisis del agente: {e}")
        return ""


def analisis_a_html(texto: str) -> str:
    """Convierte el texto markdown del análisis a HTML para el mail."""
    import re
    if not texto:
        return ""
    partes = []
    for linea in texto.split("\n"):
        s = linea.rstrip()
        if s.startswith("#### "):
            partes.append(f"<h4 style='color:#2F5496;margin:10px 0 3px;font-size:13px;'>{s[5:]}</h4>")
        elif s.startswith("### "):
            partes.append(f"<h3 style='color:#1F3864;margin:12px 0 4px;font-size:14px;'>{s[4:]}</h3>")
        elif s.startswith("## "):
            partes.append(f"<h3 style='color:#1F3864;border-bottom:1px solid #DDD;padding-bottom:3px;margin:14px 0 5px;font-size:14px;'>{s[3:]}</h3>")
        elif s.startswith("# "):
            partes.append(f"<h2 style='color:#1F3864;margin:16px 0 8px;font-size:15px;'>{s[2:]}</h2>")
        elif s.startswith("---"):
            partes.append("<hr style='border:none;border-top:1px solid #EEE;margin:6px 0;'>")
        elif s == "":
            partes.append("<br>")
        else:
            s = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', s)
            s = re.sub(r'`(.+?)`', r'<code style="background:#F0F0F0;padding:1px 4px;border-radius:3px;font-size:11px;">\1</code>', s)
            partes.append(f"<p style='margin:2px 0;font-size:13px;line-height:1.5;'>{s}</p>")
    return "\n".join(partes)

def armar_cuerpo_html(informes: list[Path], metricas: dict) -> str:
    """Arma el cuerpo HTML del mail gerencial."""
    fecha_str          = fecha_es(datetime.now())
    hora_str           = datetime.now().strftime("%H:%M")
    total_tecnicos     = int(metricas.get("total_tecnicos", 0))
    total_ots          = int(metricas.get("total_ots", 0))
    interrumpidas      = int(metricas.get("interrumpidas", 0))
    degraded           = int(metricas.get("degraded", 0))
    reduced_robustness = int(metricas.get("reduced_robustness", 0))
    switched_off       = int(metricas.get("switched_off", 0))
    alto_ml            = int(metricas.get("alto_ml", 0))
    tasa_reiteracion   = metricas.get("tasa_reiteracion", 0.0)
    criticos           = interrumpidas + degraded
    bg_criticos        = "#FADBD8" if criticos > 0 else "#D5F5E3"
    color_criticos     = "#C0392B" if criticos > 0 else "#1E8449"
    bg_ml              = "#E8DAEF" if alto_ml > 0 else "#D5F5E3"
    color_ml           = "#6C3483" if alto_ml > 0 else "#1E8449"
    lista_informes     = "".join(
        "<li style='margin:4px 0;'><b>"
        + inf.stem.replace("informe_", "").replace("_", " ")
        + "</b></li>"
        for inf in informes
    )
    html = (
        "<!DOCTYPE html><html><head><meta charset='utf-8'></head>"
        "<body style='font-family:Calibri,Arial,sans-serif;color:#333;"
        "max-width:700px;margin:0 auto;padding:20px;'>"
        "<div style='background:#1F3864;padding:20px;border-radius:6px 6px 0 0;'>"
        "<h1 style='color:white;margin:0;font-size:20px;'>Analisis de Calidad Tecnica FTTH</h1>"
        f"<p style='color:#CCCCCC;margin:6px 0 0;font-size:13px;'>Reporte automatizado — {fecha_str} a las {hora_str} hs</p>"
        "</div>"
        "<div style='background:#F8F9FA;padding:16px;border-left:4px solid #2F5496;"
        "margin:16px 0;border-radius:0 4px 4px 0;'>"
        "<p style='margin:0;font-size:14px;'>Se adjuntan los informes ejecutivos de calidad tecnica FTTH. "
        "El informe integra datos de senal ONT de <b>TAU</b> y predicciones del "
        "<b>modelo de Machine Learning</b> de reincidencia.</p></div>"
        "<h2 style='color:#1F3864;border-bottom:2px solid #2F5496;padding-bottom:6px;font-size:16px;'>"
        "Resumen ejecutivo</h2>"
        "<table width='100%' cellspacing='8' cellpadding='0' style='margin-bottom:16px;'><tr>"
        f"<td width='25%' style='text-align:center;background:#EBF5FB;padding:14px;border-radius:6px;'>"
        f"<div style='font-size:28px;font-weight:bold;color:#2F5496;'>{total_tecnicos}</div>"
        "<div style='font-size:11px;color:#555;margin-top:4px;'>TECNICOS</div></td>"
        f"<td width='25%' style='text-align:center;background:#EBF5FB;padding:14px;border-radius:6px;'>"
        f"<div style='font-size:28px;font-weight:bold;color:#2F5496;'>{total_ots:,}</div>"
        "<div style='font-size:11px;color:#555;margin-top:4px;'>OTs ANALIZADAS</div></td>"
        f"<td width='25%' style='text-align:center;background:{bg_criticos};padding:14px;border-radius:6px;'>"
        f"<div style='font-size:28px;font-weight:bold;color:{color_criticos};'>{criticos}</div>"
        "<div style='font-size:11px;color:#555;margin-top:4px;'>FALLAS TAU</div></td>"
        f"<td width='25%' style='text-align:center;background:{bg_ml};padding:14px;border-radius:6px;'>"
        f"<div style='font-size:28px;font-weight:bold;color:{color_ml};'>{alto_ml}</div>"
        "<div style='font-size:11px;color:#555;margin-top:4px;'>RIESGO ML</div></td>"
        "</tr></table>"
        "<h2 style='color:#1F3864;border-bottom:2px solid #2F5496;padding-bottom:6px;font-size:16px;'>"
        "Estado de senal ONT</h2>"
        "<table width='100%' cellspacing='0' cellpadding='8' style='border-collapse:collapse;margin-bottom:16px;font-size:13px;'>"
        "<tr style='background:#1F3864;color:white;'>"
        "<th align='left' style='padding:8px 12px;'>Estado</th>"
        "<th align='center' style='padding:8px 12px;'>Cantidad</th>"
        "<th align='left' style='padding:8px 12px;'>Descripcion</th></tr>"
        f"<tr style='background:#FADBD8;'><td style='padding:8px 12px;font-weight:bold;color:#C0392B;'>INTERRUPTED</td>"
        f"<td style='padding:8px 12px;text-align:center;font-weight:bold;color:#C0392B;'>{interrumpidas}</td>"
        "<td style='padding:8px 12px;color:#555;'>ONT sin senal — verificacion inmediata</td></tr>"
        f"<tr style='background:#FADBD8;'><td style='padding:8px 12px;font-weight:bold;color:#C0392B;'>DEGRADED</td>"
        f"<td style='padding:8px 12px;text-align:center;font-weight:bold;color:#C0392B;'>{degraded}</td>"
        "<td style='padding:8px 12px;color:#555;'>Senal por debajo del umbral minimo</td></tr>"
        f"<tr style='background:#FDEBD0;'><td style='padding:8px 12px;font-weight:bold;color:#CA6F1E;'>REDUCED ROBUSTNESS</td>"
        f"<td style='padding:8px 12px;text-align:center;font-weight:bold;color:#CA6F1E;'>{reduced_robustness}</td>"
        "<td style='padding:8px 12px;color:#555;'>Senal degradada leve — monitorear</td></tr>"
        f"<tr style='background:#F8F9FA;'><td style='padding:8px 12px;color:#555;'>SWITCHED OFF</td>"
        f"<td style='padding:8px 12px;text-align:center;'>{switched_off}</td>"
        "<td style='padding:8px 12px;color:#555;'>Cliente apago el equipo — no imputable</td></tr>"
        "</table>"
        "<div style='background:#EBF5FB;padding:14px;border-radius:6px;margin-bottom:16px;border-left:4px solid #2F5496;'>"
        "<b style='color:#1F3864;'>Tasa de reiteracion acumulada:</b>"
        f"<span style='font-size:20px;font-weight:bold;color:#2F5496;margin-left:10px;'>{tasa_reiteracion}%</span>"
        "<span style='font-size:12px;color:#555;margin-left:8px;'>"
        "(clientes que requirieron una segunda visita dentro de los 30 dias)</span></div>"
        "<h2 style='color:#1F3864;border-bottom:2px solid #2F5496;padding-bottom:6px;font-size:16px;'>Informes adjuntos</h2>"
        "<p style='font-size:13px;color:#555;margin-bottom:8px;'>Se adjunta un informe por supervisor:</p>"
        f"<ul style='font-size:13px;color:#333;padding-left:20px;'>{lista_informes}</ul>"
        "<div style='background:#F8F9FA;padding:14px;border-radius:6px;margin-top:16px;"
        "font-size:12px;color:#777;border-top:3px solid #CCCCCC;'>"
        "<b>Nota metodologica:</b> Datos TAU via GPON. Modelo LightGBM (PR-AUC 0.151, Lift 2.74x). "
        "Casos ML son alertas preventivas.</div>"
        "<p style='font-size:11px;color:#AAAAAA;margin-top:20px;text-align:center;'>"
        "Generado automaticamente — Telecom Argentina | Federico Gramajo</p>"
        "</body></html>"
    )

    # Insertar análisis del agente Claude si existe
    analisis_texto = leer_analisis_agente()
    if analisis_texto:
        analisis_html = analisis_a_html(analisis_texto)
        seccion_agente = (
            "<div style='margin-top:24px;border-top:3px solid #2F5496;padding-top:16px;'>"
            "<h2 style='color:#1F3864;font-size:16px;margin-bottom:12px;'>"
            "Analisis de Calidad — Agente Inteligencia FTTH</h2>"
            "<div style='background:#FAFAFA;border:1px solid #E0E0E0;border-radius:6px;"
            "padding:16px;font-family:Calibri,Arial,sans-serif;'>"
            + analisis_html +
            "</div></div>"
        )
        # Insertar antes del cierre del body
        html = html.replace("</body></html>", seccion_agente + "</body></html>")

    return html


def enviar_resumen(informes: list[Path], metricas: dict,
                   dry_run: bool = False) -> bool:
    """Envía el mail gerencial con todos los informes adjuntos."""
    try:
        import win32com.client
    except ImportError:
        log.error("Falta pywin32. Instalá con: pip install pywin32")
        sys.exit(1)

    asunto = (
        f"[Calidad FTTH] Resumen ejecutivo — "
        f"{datetime.now():%d/%m/%Y} — "
        f"{metricas['interrumpidas'] + metricas['degraded']} fallas TAU | "
        f"{metricas['alto_ml']} riesgo ML"
    )
    cuerpo = armar_cuerpo_html(informes, metricas)

    if dry_run:
        log.info("[DRY-RUN] Mail gerencial:")
        log.info(f"  To:      {MAIL_TO}")
        log.info(f"  CC:      {MAIL_CC}")
        log.info(f"  Asunto:  {asunto}")
        log.info(f"  Adjuntos ({len(informes)}):")
        for inf in informes:
            log.info(f"    {inf.name}")
        return True

    try:
        # Conectar a Outlook aquí (no antes) para evitar RPC timeout
        # si la generación del cuerpo tardó mucho
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)

        def agregar_dest(mail_item, direccion, tipo=1):
            for addr in direccion.split(","):
                addr = addr.strip()
                if not addr:
                    continue
                r = mail_item.Recipients.Add(addr)
                r.Type = tipo
                try:
                    r.PropertyAccessor.SetProperty(
                        "http://schemas.microsoft.com/mapi/proptag/0x39FE001E",
                        addr
                    )
                except Exception:
                    pass

        agregar_dest(mail, MAIL_TO, tipo=1)
        agregar_dest(mail, MAIL_CC, tipo=2)

        mail.Subject  = asunto
        mail.HTMLBody = cuerpo

        for inf in informes:
            mail.Attachments.Add(str(inf))

        if not mail.Recipients.ResolveAll():
            sin_resolver = []
            for i in range(1, mail.Recipients.Count + 1):
                r = mail.Recipients.Item(i)
                if not r.Resolved:
                    sin_resolver.append(r.Name)
            log.error(f"Destinatarios sin resolver: {sin_resolver}")
            return False

        mail.Send()
        # Forzar sync inmediato con Exchange
        outlook.GetNamespace("MAPI").SendAndReceive(False)
        log.info(f"✅ Mail gerencial enviado → {MAIL_TO}")
        log.info(f"   CC: {MAIL_CC}")
        log.info(f"   Adjuntos: {len(informes)}")
        return True

    except Exception as e:
        log.error(f"❌ Error enviando mail gerencial: {e}")
        return False


def main():
    parser = argparse.ArgumentParser(
        description="Envía resumen gerencial con informes ejecutivos adjuntos"
    )
    parser.add_argument("--dry-run", action="store_true",
                        help="Simula sin enviar")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("Resumen gerencial FTTH")
    log.info("=" * 60)

    informes  = buscar_informes()
    metricas  = cargar_metricas_globales()

    log.info(f"Métricas globales:")
    log.info(f"  Técnicos: {metricas['total_tecnicos']} | OTs: {metricas['total_ots']}")
    log.info(f"  Fallas TAU: INTERRUPTED={metricas['interrumpidas']} "
             f"DEGRADED={metricas['degraded']} ROB={metricas['reduced_robustness']}")
    log.info(f"  ML ALTO: {metricas['alto_ml']} | Tasa reit.: {metricas['tasa_reiteracion']}%")

    enviar_resumen(informes, metricas, dry_run=args.dry_run)

    log.info("=" * 60)


if __name__ == "__main__":
    main()
