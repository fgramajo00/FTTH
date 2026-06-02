"""
Notificación de clientes desfasados a técnicos y supervisor.

Lee el último final_con_tau_v2_*.xlsx generado por tau_pipeline_v2.py
y produce:

  1. Un Excel con un mensaje pre-armado y un link wa.me por técnico,
     listo para copiar/clickear y enviar manualmente.
  2. Un .eml con el resumen para el supervisor + Excel adjunto, que
     se abre en Outlook listo para enviar.
  3. Un historial JSON para tracking incremental — un mismo caso no
     se notifica dos veces aunque vuelva a aparecer en corridas posteriores.

Requisitos:
    pip install pandas openpyxl

Uso:
    python notificar_desfasados.py
    python notificar_desfasados.py --reset    # limpia el historial
    python notificar_desfasados.py --archivo "C:\\ruta\\final_con_tau_v2_xxx.xlsx"
"""

import argparse
import base64
import json
import logging
import re
import sqlite3
import sys
import unicodedata
from datetime import datetime
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
from urllib.parse import quote

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# ========= CONFIG =========
SCRIPT_DIR = Path(__file__).resolve().parent
DATOS_DIR = Path(r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos")

# Outputs
NOTIF_DIR = DATOS_DIR / "notificaciones"
HISTORIAL_FILE = DATOS_DIR / "historial_notificaciones.json"
TECNICOS_CONTACTOS = DATOS_DIR / "tecnicos_contactos.xlsx"

# Logs
TRASH_DIR = SCRIPT_DIR / "trash"

# Patrón para localizar el último análisis — soporta v2 y v3
PATRON_ANALISIS_V2 = "final_con_tau_v2_*.xlsx"
PATRON_ANALISIS_V3 = "final_con_tau_v3_*.xlsx"

# Base de datos del sistema ML (de donde leemos las predicciones)
DB_FILE = Path(r"C:\Dx_db\pipeline.db")

# ¿Cuántos días atrás considerar predicciones del modelo? Solo OTs recientes
# tienen sentido para alertar.
ML_DIAS_VENTANA = 7      # solo OTs de los últimos 7 días (no 14)
ML_MAX_CASOS = 20        # máximo de casos ML a incluir (top por probabilidad)

# Datos del supervisor (solo Federico por ahora)
SUPERVISOR_NOMBRE = "FEDERICO GRAMAJO"
SUPERVISOR_MAIL = "fgramajo@teco.com.ar"   # fallback si el supervisor no está en la tabla

# Tabla de destinatarios por supervisor.
# "to"  → destinatario principal (el coordinador del grupo)
# "cc"  → con copia (tu jefe directo + gerencia)
DESTINATARIOS_POR_SUPERVISOR = {
    "CLAUDIO MACIEL MEDINA": {
        "to": "CMMedina@teco.com.ar",
        "cc": "FGramajo@teco.com.ar,HJAcuna@teco.com.ar",
    },
    "LUCAS EZEQUIEL FEMENIAS": {
        "to": "LEFemenias@teco.com.ar",
        "cc": "FGramajo@teco.com.ar,HJAcuna@teco.com.ar",
    },
    "FEDERICO GRAMAJO": {
        "to": "FGramajo@teco.com.ar",
        "cc": "HJAcuna@teco.com.ar",
    },
    "VICTOR OSVALDO CASARES": {
        "to": "VOCasares@teco.com.ar",
        "cc": "FGramajo@teco.com.ar,HJAcuna@teco.com.ar",
    },
    "AMADO HORACIO SILVA": {
        "to": "AHSilva@personal.com.ar",
        "cc": "FGramajo@personal.com.ar,HJAcuna@teco.com.ar",
    },
    # Bug fix: faltaba Diaz Falcao — sus mails iban al fallback de Federico
    "MARIA CECILIA DIAZ FALCAO": {
        "to": "MCDiazFalcao@personal.com.ar",
        "cc": "FGramajo@personal.com.ar,HJAcuna@teco.com.ar",
    },
}
REMITENTE_MAIL = "fgramajo@teco.com.ar"

# Estados que se incluyen en el mensaje al técnico
ESTADOS_NOTIFICAR = {"DEGRADED", "INTERRUPTED"}

# Formato teléfono Argentina (54 + 9 + área + número, sin espacios ni guiones)
PREFIJO_PAIS = "54"
PREFIJO_CELULAR = "9"


# ========= LOGGING =========
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"notificar_desfasados_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


# ========= UTILS =========
def normalizar_telefono(tel) -> str | None:
    """Convierte cualquier formato (0381-155-50001, 381 5550001, etc.) a 549<area><nro>."""
    if pd.isna(tel) or not str(tel).strip():
        return None
    # Solo dígitos
    digitos = re.sub(r"\D", "", str(tel))
    if not digitos:
        return None

    # Si ya viene con 54 al principio, lo respetamos
    if digitos.startswith("54"):
        digitos = digitos[2:]

    # Sacar 0 inicial (cód. interurbano nacional)
    if digitos.startswith("0"):
        digitos = digitos[1:]

    # Sacar 15 después del área (formato viejo de móvil AR)
    # Heurística: si tiene 11+ dígitos y aparece un 15 entre los 3-4 primeros
    # Ej: 381 15 5550001 → 381 5550001
    m = re.match(r"^(\d{2,4})15(\d{6,8})$", digitos)
    if m:
        digitos = m.group(1) + m.group(2)

    # Si no empieza con 9, agregar (móvil internacional desde fuera AR)
    if not digitos.startswith("9"):
        digitos = PREFIJO_CELULAR + digitos

    # Validar largo mínimo razonable (área + número)
    if len(digitos) < 10:
        return None

    return PREFIJO_PAIS + digitos


def normalizar_nombre(s) -> str:
    """Normaliza para matching: mayúsculas, sin acentos, sin espacios extras."""
    if pd.isna(s):
        return ""
    s = str(s).strip().upper()
    s = "".join(c for c in unicodedata.normalize("NFD", s)
                if unicodedata.category(c) != "Mn")
    s = re.sub(r"\s+", " ", s)
    return s


def fmt_dni(dni) -> str:
    if pd.isna(dni):
        return "—"
    s = re.sub(r"\D", "", str(dni))
    if not s:
        return str(dni)
    # Formato 25.123.456
    if 7 <= len(s) <= 8:
        return f"{int(s):,}".replace(",", ".")
    return s


def fmt_fecha(f) -> str:
    if pd.isna(f) or not str(f).strip():
        return "—"
    try:
        if isinstance(f, str):
            f = pd.to_datetime(f, errors="coerce")
        if pd.isna(f):
            return "—"
        return f.strftime("%d/%m/%Y")
    except Exception:
        return str(f)


def fmt_rxont(v) -> str:
    if pd.isna(v) or str(v).strip() == "":
        return "sin lectura"
    s = str(v).strip()
    # Valores que TAU devuelve cuando el ONT no responde (INTERRUPTED/apagado)
    if s in ("--", "0.0", "0", "No-data", "no-data", "Sin ONT"):
        return "sin señal (ONT sin respuesta)"
    try:
        val = float(s)
        if val == 0.0:
            return "sin señal (ONT sin respuesta)"
        return f"{val:.1f} dBm"
    except (ValueError, TypeError):
        return s


def fmt_caida(inicio, duracion) -> str:
    if pd.isna(inicio) or not str(inicio).strip():
        return ""
    try:
        if isinstance(inicio, str):
            d = pd.to_datetime(inicio, errors="coerce")
        else:
            d = inicio
        if pd.isna(d):
            return ""
        fecha = d.strftime("%d/%m %H:%M")
    except Exception:
        return ""
    dur = ""
    if not pd.isna(duracion) and str(duracion).strip():
        dur = f" ({duracion})"
    return f"{fecha}{dur}"


# ========= HISTORIAL =========
def cargar_historial() -> set[str]:
    """Devuelve el set de claves de casos ya notificados."""
    if not HISTORIAL_FILE.exists():
        return set()
    try:
        data = json.loads(HISTORIAL_FILE.read_text(encoding="utf-8"))
        return set(data.get("notificados", []))
    except Exception as e:
        log.warning(f"No se pudo leer historial ({e}), arrancando vacío")
        return set()


def guardar_historial(claves: set[str]) -> None:
    data = {
        "actualizado": datetime.now().isoformat(timespec="seconds"),
        "total": len(claves),
        "notificados": sorted(claves),
    }
    HISTORIAL_FILE.write_text(
        json.dumps(data, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )
    log.info(f"Historial actualizado: {len(claves)} casos notificados acumulados")


def clave_caso(row: dict) -> str:
    """Identificador único del caso para el historial.

    Combina id_ot, codcaso y serial. Si solo viene de ML (sin codcaso),
    igual queda único por id_ot. Si una OT aparece en TAU y luego en ML,
    siguen siendo el mismo caso porque el id_ot es idéntico.
    """
    return (
        f"{row.get('id_ot', '')}|"
        f"{row.get('codcaso', '')}|"
        f"{row.get('Serial Number', '')}"
    )


# ========= CARGA DE DATOS =========
def localizar_ultimo_analisis() -> Path:
    """Busca el último final_con_tau_v2_*.xlsx o final_con_tau_v3_*.xlsx en datos\\."""
    candidatos = []
    for patron in (PATRON_ANALISIS_V3, PATRON_ANALISIS_V2):
        candidatos.extend(DATOS_DIR.glob(patron))
    if not candidatos:
        raise FileNotFoundError(
            f"No hay archivos final_con_tau_v2_*.xlsx ni final_con_tau_v3_*.xlsx "
            f"en {DATOS_DIR}. Corré primero tau_problematicas_v3.py"
        )
    # Ordenar por fecha de modificación — el más reciente primero
    ultimo = sorted(candidatos, key=lambda p: p.stat().st_mtime, reverse=True)[0]
    log.info(f"Último análisis encontrado: {ultimo.name}")
    return ultimo


def cargar_contactos() -> pd.DataFrame:
    """Carga el Excel con tecnico/telefono/mail/supervisor."""
    if not TECNICOS_CONTACTOS.exists():
        log.error(f"No se encontró: {TECNICOS_CONTACTOS}")
        log.error("Necesitás un Excel con columnas: tecnico, telefono, mail, supervisor")
        sys.exit(1)
    df = pd.read_excel(TECNICOS_CONTACTOS, dtype=str)
    columnas_req = {"tecnico", "telefono"}
    if not columnas_req.issubset(set(df.columns)):
        log.error(f"{TECNICOS_CONTACTOS} debe tener al menos: {columnas_req}")
        sys.exit(1)
    df["_tecnico_norm"] = df["tecnico"].apply(normalizar_nombre)
    log.info(f"Contactos cargados: {len(df)} técnicos")
    return df


def buscar_contacto(nombre_tecnico: str, df_contactos: pd.DataFrame) -> dict | None:
    """Match exacto y luego parcial (apellido + nombre)."""
    norm = normalizar_nombre(nombre_tecnico)
    if not norm:
        return None

    # 1) Match exacto
    exact = df_contactos[df_contactos["_tecnico_norm"] == norm]
    if len(exact) >= 1:
        return exact.iloc[0].to_dict()

    # 2) Match parcial: que al menos los 2 primeros tokens estén
    tokens = norm.split()
    if len(tokens) >= 2:
        clave_busq = " ".join(tokens[:2])
        parcial = df_contactos[
            df_contactos["_tecnico_norm"].str.contains(
                re.escape(clave_busq), regex=True, na=False
            )
        ]
        if len(parcial) == 1:
            log.info(f"Match parcial: '{nombre_tecnico}' → '{parcial.iloc[0]['tecnico']}'")
            return parcial.iloc[0].to_dict()
        elif len(parcial) > 1:
            log.warning(f"Match parcial ambiguo para '{nombre_tecnico}' "
                        f"({len(parcial)} candidatos)")

    return None


# ========= ARMADO DE MENSAJES =========
def armar_mensaje_caso(caso: dict) -> str:
    """Bloque de texto para un caso individual dentro del mensaje WhatsApp."""
    lineas = []
    lineas.append("----------------------------------------")

    codcaso = caso.get("codcaso", "—")
    appt = caso.get("Appointmentnumber", "")
    es_nuevo = caso.get("_es_nuevo", True)
    marcador = "" if es_nuevo else "[PERSISTENTE] "

    if appt and not pd.isna(appt):
        lineas.append(f"{marcador}CASO #{codcaso}  |  Appt: {appt}")
    else:
        lineas.append(f"{marcador}CASO #{codcaso}")

    cliente = caso.get("cliente_nombre") or caso.get("Calle", "")  # mejor esfuerzo
    dni = fmt_dni(caso.get("numero_identificacion"))
    if cliente and str(cliente).strip() not in ("", "nan"):
        lineas.append(f"Cliente: {cliente} - DNI {dni}")
    else:
        lineas.append(f"Cliente: DNI {dni}")

    tel = caso.get("Telef_Contacto", "")
    if tel and not pd.isna(tel) and str(tel).strip():
        lineas.append(f"Tel: {tel}")

    dir_partes = []
    if caso.get("Calle") and not pd.isna(caso.get("Calle")):
        dir_partes.append(str(caso["Calle"]).strip())
    if caso.get("Localidad") and not pd.isna(caso.get("Localidad")):
        dir_partes.append(str(caso["Localidad"]).strip())
    if dir_partes:
        lineas.append(f"Dir: {', '.join(dir_partes)}")

    fc = fmt_fecha(caso.get("fecha_cierre"))
    if fc != "—":
        lineas.append(f"Atendido: {fc}")

    lineas.append("")  # separador

    fuente = str(caso.get("fuente", "TAU")).upper()
    estado = str(caso.get("estado_servicio", "")).upper()

    if fuente in ("ML", "TAU+ML"):
        prob = caso.get("prob_reincidencia")
        if pd.notna(prob):
            lineas.append(f"[ML] Riesgo de reincidencia: {float(prob)*100:.0f}%")
        else:
            lineas.append("[ML] Riesgo de reincidencia: ALTO")

        if fuente == "TAU+ML":
            # También aparece en TAU como problemático — sumar contexto
            lineas.append(f"Estado ONT: {estado}")
            lineas.append(f"Señal rxOnt: {fmt_rxont(caso.get('tau_rxOnt'))}")
            caida = fmt_caida(caso.get("ultima_caida_inicio"),
                               caso.get("ultima_caida_duracion"))
            if caida:
                lineas.append(f"Última caída: {caida}")
        # Si es solo ML, no agregamos rxOnt (no aplica)
    else:
        # Caso TAU clásico (DEGRADED / INTERRUPTED)
        lineas.append(f"Estado ONT: {estado}")
        lineas.append(f"Señal rxOnt: {fmt_rxont(caso.get('tau_rxOnt'))}")
        caida = fmt_caida(caso.get("ultima_caida_inicio"),
                           caso.get("ultima_caida_duracion"))
        if caida:
            lineas.append(f"Última caída: {caida}")

    sn = caso.get("Serial Number", "")
    if sn and not pd.isna(sn) and str(sn).strip():
        lineas.append(f"Serial: {sn}")

    return "\n".join(lineas)


def armar_mensaje_tecnico(nombre_tecnico: str, casos: list[dict]) -> str:
    """Mensaje completo para un técnico con N casos."""
    primer_nombre = nombre_tecnico.strip().split()[0].title() \
        if nombre_tecnico.strip() else ""

    # Diferenciar el header según el origen de los casos
    fuentes = {str(c.get("fuente", "TAU")) for c in casos}
    # TAU+ML cuenta como TAU porque tiene falla real validada
    n_con_tau = sum(1 for c in casos
                     if c.get("fuente") in (None, "TAU", "TAU+ML"))
    n_solo_ml = sum(1 for c in casos if c.get("fuente") == "ML")

    nombre = primer_nombre.upper() if primer_nombre else "Técnico"
    plural = "s" if len(casos) != 1 else ""

    if fuentes == {"TAU"}:
        cabecera = (
            f"{nombre}: {len(casos)} cliente{plural} con problemas de señal "
            f"validados por TAU post-tu intervención. "
            f"Contactalos y reagendá visita."
        )
    elif fuentes == {"ML"}:
        cabecera = (
            f"{nombre}: {len(casos)} cliente{plural} con riesgo alto de "
            f"reincidencia detectado por modelo predictivo. "
            f"Contactalos para verificar y prevenir nueva visita."
        )
    else:
        cabecera = (
            f"{nombre}: {len(casos)} cliente{plural} a verificar. "
            f"{n_con_tau} con falla de señal en TAU, {n_solo_ml} con riesgo "
            f"alto detectado por modelo. Contactalos y reagendá si corresponde."
        )

    bloques = [armar_mensaje_caso(c) for c in casos]
    pie = (
        "----------------------------------------\n"
        "Reportá novedades a tu supervisor."
    )

    return cabecera + "\n\n" + "\n\n".join(bloques) + "\n\n" + pie


def link_wa_me(telefono_norm: str, mensaje: str) -> str:
    """Genera el link wa.me con mensaje pre-cargado."""
    return f"https://wa.me/{telefono_norm}?text={quote(mensaje)}"


# ========= EXCEL DE WHATSAPP =========
def generar_excel_whatsapp(ruta_out: Path,
                            registros: list[dict]) -> None:
    """Excel con: tecnico | n_casos | telefono | mensaje | link_wa."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Mensajes_WhatsApp"

    headers = ["tecnico", "n_casos", "fuentes", "telefono", "estado",
               "link_wa", "mensaje"]
    ws.append(headers)

    for r in registros:
        ws.append([
            r["tecnico"],
            r["n_casos"],
            r.get("fuentes", ""),
            r.get("telefono_display", ""),
            r["estado"],
            r.get("link", ""),
            r.get("mensaje", ""),
        ])

    # Formato header
    header_fill = PatternFill("solid", start_color="305496")
    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Anchos
    anchos = {1: 28, 2: 10, 3: 14, 4: 18, 5: 16, 6: 60, 7: 80}
    for col, w in anchos.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    # Hipervínculos en la columna link_wa
    col_link = headers.index("link_wa") + 1
    col_msg = headers.index("mensaje") + 1
    for row in range(2, len(registros) + 2):
        cell_link = ws.cell(row=row, column=col_link)
        if cell_link.value:
            cell_link.hyperlink = cell_link.value
            cell_link.value = "Abrir WhatsApp"
            cell_link.font = Font(color="0563C1", underline="single")
        # Wrap del mensaje
        ws.cell(row=row, column=col_msg).alignment = Alignment(
            wrap_text=True, vertical="top"
        )
        ws.row_dimensions[row].height = 200

    # Coloreo por estado
    col_estado = headers.index("estado") + 1
    colores = {
        "OK": PatternFill("solid", start_color="C6EFCE"),
        "FALTA_TELEFONO": PatternFill("solid", start_color="FFC7CE"),
        "FALTA_CONTACTO": PatternFill("solid", start_color="FFD966"),
    }
    for row in range(2, len(registros) + 2):
        cell = ws.cell(row=row, column=col_estado)
        v = str(cell.value or "").upper()
        if v in colores:
            cell.fill = colores[v]

    ws.freeze_panes = "A2"
    wb.save(ruta_out)


# ========= MAIL AL SUPERVISOR =========
def armar_resumen_supervisor(df_resumen: pd.DataFrame,
                              registros: list[dict],
                              casos_nuevos: int,
                              casos_persistentes: int,
                              archivo_origen: Path,
                              archivo_whatsapp: Path,
                              supervisor_nombre: str = "") -> str:
    """Cuerpo del mail al supervisor en HTML."""
    fecha = datetime.now().strftime("%d/%m/%Y %H:%M")

    # Saludo personalizado por supervisor (bug fix: antes era hardcodeado "Federico,")
    primer_nombre = supervisor_nombre.strip().split()[0].title() \
        if supervisor_nombre.strip() else "Supervisor"
    saludo = f"{primer_nombre},"

    # Top técnicos del resumen del pipeline
    df_top = df_resumen.copy() if df_resumen is not None and len(df_resumen) > 0 \
        else pd.DataFrame()

    filas_top = ""
    if len(df_top) > 0:
        cols_count = ["ot_totales", "ot_degraded", "ot_interrumpidas"]
        cols_count = [c for c in cols_count if c in df_top.columns]
        if cols_count:
            df_top = df_top.sort_values(
                ["ot_interrumpidas", "ot_degraded"]
                if "ot_interrumpidas" in df_top.columns else cols_count,
                ascending=False
            ).head(10)
            for _, r in df_top.iterrows():
                deg = int(r.get("ot_degraded", 0) or 0)
                inter = int(r.get("ot_interrumpidas", 0) or 0)
                if deg + inter == 0:
                    continue
                tot = int(r.get("ot_totales", 0) or 0)
                reit = r.get("%reiterados") or r.get("%REITERADOS") or "—"
                if isinstance(reit, (int, float)) and not pd.isna(reit):
                    reit = f"{float(reit):.1f}%"
                filas_top += (
                    f"<tr>"
                    f"<td style='padding:6px 12px;'>{r.get('tecnico', '—')}</td>"
                    f"<td style='padding:6px 12px;text-align:center;'>{tot}</td>"
                    f"<td style='padding:6px 12px;text-align:center;color:#c00;'>"
                    f"<b>{inter}</b></td>"
                    f"<td style='padding:6px 12px;text-align:center;color:#e67e22;'>"
                    f"<b>{deg}</b></td>"
                    f"<td style='padding:6px 12px;text-align:center;'>{reit}</td>"
                    f"</tr>"
                )

    # Estado de notificaciones (cuántos técnicos quedaron por mandar)
    estados_count = {}
    for r in registros:
        estados_count[r["estado"]] = estados_count.get(r["estado"], 0) + 1

    bloques_estado = ""
    if "OK" in estados_count:
        bloques_estado += (
            f"<li>✅ {estados_count['OK']} técnico(s) listo(s) para notificar "
            f"por WhatsApp</li>"
        )
    if "FALTA_TELEFONO" in estados_count:
        bloques_estado += (
            f"<li>⚠️ {estados_count['FALTA_TELEFONO']} técnico(s) sin teléfono "
            f"válido en <code>tecnicos_contactos.xlsx</code></li>"
        )
    if "FALTA_CONTACTO" in estados_count:
        bloques_estado += (
            f"<li>⚠️ {estados_count['FALTA_CONTACTO']} técnico(s) sin entrada "
            f"en <code>tecnicos_contactos.xlsx</code></li>"
        )

    cuerpo = f"""<html>
<body style="font-family:Calibri,Arial,sans-serif; font-size:11pt; color:#333;">
<p>{saludo}</p>

<p>Resumen de la corrida del <b>{fecha}</b>:</p>

<ul>
  <li>Técnicos desfasados detectados: <b>{len(registros)}</b></li>
  <li>Casos nuevos detectados hoy: <b>{casos_nuevos}</b></li>
  <li>Casos persistentes (no resueltos de días anteriores): <b>{casos_persistentes}</b></li>
</ul>

<p style="font-size:13px;color:#555;">
  <i>Nota: Los casos se siguen notificando mientras la ONT permanezca en estado
  problemático (INTERRUPTED/DEGRADED). Cuando el técnico repare la falla y la
  señal vuelva a niveles normales, el caso desaparece automáticamente
  de los reportes.</i>
</p>

<p><b>Estado de las notificaciones:</b></p>
<ul>{bloques_estado}</ul>

<h3 style="color:#305496;">Top técnicos por OT problemáticas</h3>
<table style="border-collapse:collapse; border:1px solid #ccc;">
  <thead>
    <tr style="background-color:#305496; color:white;">
      <th style="padding:8px 12px;">Técnico</th>
      <th style="padding:8px 12px;">OT totales</th>
      <th style="padding:8px 12px;">INTERRUPTED</th>
      <th style="padding:8px 12px;">DEGRADED</th>
      <th style="padding:8px 12px;">% Reit.</th>
    </tr>
  </thead>
  <tbody>
    {filas_top if filas_top else
     '<tr><td colspan="5" style="padding:12px;text-align:center;">'
     'Sin datos para mostrar</td></tr>'}
  </tbody>
</table>

<p style="margin-top:20px;">
Detalle completo adjunto: <code>{archivo_origen.name}</code><br>
Mensajes individuales por técnico: <code>{archivo_whatsapp.name}</code>
</p>

<p style="color:#888; font-size:9pt; margin-top:30px;">
— Pipeline de calidad técnica FTTH (TUCUMAN/SCL)<br>
Generado automáticamente.
</p>
</body>
</html>"""
    return cuerpo


def generar_eml_supervisor(ruta_out: Path,
                            asunto: str,
                            cuerpo_html: str,
                            adjuntos: list[Path],
                            to: str = None,
                            cc: str = None) -> None:
    """Genera un .eml que se abre en Outlook listo para enviar."""
    msg = MIMEMultipart("mixed")
    msg["From"]    = REMITENTE_MAIL
    msg["To"]      = to or SUPERVISOR_MAIL
    msg["Subject"] = asunto
    if cc:
        msg["Cc"] = cc
    msg["Date"] = datetime.now().strftime("%a, %d %b %Y %H:%M:%S %z") or \
        datetime.now().strftime("%a, %d %b %Y %H:%M:%S +0000")

    cuerpo_alt = MIMEMultipart("alternative")
    cuerpo_alt.attach(MIMEText(cuerpo_html, "html", "utf-8"))
    msg.attach(cuerpo_alt)

    for adj_path in adjuntos:
        if not adj_path.exists():
            log.warning(f"Adjunto no encontrado: {adj_path}")
            continue
        with adj_path.open("rb") as f:
            data = f.read()
        part = MIMEApplication(data, Name=adj_path.name)
        part["Content-Disposition"] = f'attachment; filename="{adj_path.name}"'
        msg.attach(part)

    ruta_out.write_bytes(msg.as_bytes())
    destinatarios = to or SUPERVISOR_MAIL
    if cc:
        destinatarios += f" (cc: {cc})"
    log.info(f"  → {ruta_out.name}  (con {len(adjuntos)} adjunto(s)) → {destinatarios}")


# ========= CORE =========
def cargar_casos_imputables(archivo: Path) -> pd.DataFrame:
    """Lee la hoja TAU_Detalle del análisis y filtra DEGRADED+INTERRUPTED."""
    xl = pd.ExcelFile(archivo)

    # Preferir TAU_Detalle (v2) — fallback a OTs_de_Desfasados (calidad)
    hoja_detalle = None
    for opt in ("TAU_Detalle", "OTs_de_Desfasados"):
        if opt in xl.sheet_names:
            hoja_detalle = opt
            break
    if not hoja_detalle:
        log.info(f"El archivo no tiene 'TAU_Detalle' ni 'OTs_de_Desfasados'. "
                 f"Hojas presentes: {xl.sheet_names}")
        log.info("Esto significa que NO hay ONTs problemáticas en la corrida — "
                 "no se generan notificaciones.")
        return pd.DataFrame()

    df = pd.read_excel(archivo, sheet_name=hoja_detalle, dtype=object)
    log.info(f"Hoja '{hoja_detalle}': {len(df)} filas")

    if "estado_servicio" not in df.columns:
        log.warning("Hoja sin columna 'estado_servicio' — no se puede filtrar")
        return pd.DataFrame()

    mask = df["estado_servicio"].astype(str).str.upper().isin(ESTADOS_NOTIFICAR)
    df_imp = df[mask].copy().reset_index(drop=True)
    log.info(f"Imputables (DEGRADED + INTERRUPTED): {len(df_imp)}")

    return df_imp


def cargar_casos_ml_alto(dias_ventana: int = ML_DIAS_VENTANA) -> pd.DataFrame:
    """Carga casos del modelo ML con riesgo ALTO en los últimos N días.

    Trae las predicciones más recientes (una por id_ot, la más nueva)
    cruzadas con la info de la OT necesaria para notificar al técnico.

    Devuelve un DataFrame compatible con el de cargar_casos_imputables,
    para que el resto del pipeline pueda consumir ambos sin distinción.
    """
    if not DB_FILE.exists():
        log.warning(f"No existe la DB {DB_FILE} — sin casos ML")
        return pd.DataFrame()

    try:
        conn = sqlite3.connect(str(DB_FILE), timeout=30.0)
    except Exception as e:
        log.warning(f"No se pudo conectar a la DB: {e}")
        return pd.DataFrame()

    try:
        # Última predicción por id_ot, filtrada por riesgo ALTO y reciente.
        # Cruzamos con ot_intervenciones para tener todos los datos del cliente.
        sql = f"""
            WITH ult_pred AS (
                SELECT id_ot, MAX(fecha_pred) AS fecha_pred
                FROM predicciones
                WHERE riesgo_categoria = 'ALTO'
                GROUP BY id_ot
            )
            SELECT
                ot.id_ot,
                ot.codcaso,
                ot.fecha_cierre,
                ot.tecnico,
                ot.supervisor,
                ot.numero_identificacion,
                ot.calle,
                ot.localidad,
                ot.telef_contacto,
                ot.serial_number,
                p.prob_reincidencia,
                p.fecha_pred
            FROM ult_pred up
            INNER JOIN predicciones p
                ON p.id_ot = up.id_ot AND p.fecha_pred = up.fecha_pred
            INNER JOIN ot_intervenciones ot ON ot.id_ot = up.id_ot
            WHERE date(p.fecha_pred) >= date('now', ?)
              AND p.riesgo_categoria = 'ALTO'
            ORDER BY p.prob_reincidencia DESC
        """
        df = pd.read_sql(sql, conn, params=[f"-{dias_ventana} days"])
        log.info(f"Casos ML (ALTO, últimos {dias_ventana} días): {len(df)}")

        if len(df) == 0:
            return df

        # Limitar al top N por probabilidad — evitar inundar al supervisor
        # con cientos de casos cuando TAU ya cubre los más críticos
        if len(df) > ML_MAX_CASOS:
            df = df.nlargest(ML_MAX_CASOS, "prob_reincidencia")
            log.info(f"Casos ML limitados al top {ML_MAX_CASOS} por probabilidad")

        if len(df) == 0:
            return df

        # Adaptar nombres de columnas al formato que usa el resto del pipeline.
        # cargar_casos_imputables produce columnas como: id_ot, codcaso, tecnico,
        # supervisor, numero_identificacion, Calle, Localidad, Telef_Contacto,
        # Serial Number, fecha_cierre, estado_servicio, rxOnt, etc.
        df = df.rename(columns={
            "calle": "Calle",
            "localidad": "Localidad",
            "telef_contacto": "Telef_Contacto",
            "serial_number": "Serial Number",
        })
        # Marca de origen para el mensaje
        df["estado_servicio"] = "ML_ALTO"
        # rxOnt no aplica para casos ML — el modelo no lo necesita
        df["rxOnt"] = None
        df["fuente"] = "ML"

        return df

    finally:
        conn.close()


def fusionar_casos(df_tau: pd.DataFrame, df_ml: pd.DataFrame) -> pd.DataFrame:
    """Fusiona casos TAU con casos ML, marcando la fuente de cada uno.

    Los casos que aparecen en ambas fuentes se marcan como 'TAU+ML'
    (priorizan info TAU pero suman la prob del modelo).
    """
    if len(df_tau) == 0 and len(df_ml) == 0:
        return pd.DataFrame()

    if len(df_tau) == 0:
        return df_ml

    # Marca la fuente en df_tau (que viene sin esa columna)
    if "fuente" not in df_tau.columns:
        df_tau = df_tau.copy()
        df_tau["fuente"] = "TAU"

    if len(df_ml) == 0:
        return df_tau

    # IDs en ambas fuentes
    ids_tau = set(df_tau["id_ot"].astype(str))
    ids_ml = set(df_ml["id_ot"].astype(str))
    ids_overlap = ids_tau & ids_ml

    # Marca los TAU que también están en ML como 'TAU+ML' y le pega la prob
    if ids_overlap:
        df_tau = df_tau.copy()
        ml_probs = df_ml.set_index("id_ot")["prob_reincidencia"].to_dict()
        df_tau["prob_reincidencia"] = df_tau["id_ot"].astype(str).map(ml_probs)
        df_tau.loc[df_tau["id_ot"].astype(str).isin(ids_overlap), "fuente"] = "TAU+ML"

    # Solo quedarse con casos ML que NO estén ya en TAU (sino duplicaríamos)
    df_ml_extras = df_ml[~df_ml["id_ot"].astype(str).isin(ids_tau)].copy()

    log.info(f"Fusión de casos:")
    log.info(f"  Solo TAU:    {len(ids_tau - ids_ml)}")
    log.info(f"  Solo ML:     {len(df_ml_extras)}")
    log.info(f"  TAU + ML:    {len(ids_overlap)}")

    return pd.concat([df_tau, df_ml_extras], ignore_index=True)


def cargar_resumen_tecnicos(archivo: Path) -> pd.DataFrame:
    """Carga la hoja con resumen por técnico (para el mail)."""
    xl = pd.ExcelFile(archivo)
    # Preferir Resumen_Global (v2) — fallback a las del pipeline_calidad
    for opt in ("Resumen_Global", "Resumen_por_Tecnico", "Tecnicos_Desfasados"):
        if opt in xl.sheet_names:
            return pd.read_excel(archivo, sheet_name=opt, dtype=object)
    return pd.DataFrame()


def main():
    parser = argparse.ArgumentParser(description="Notifica desfasados a técnicos y supervisor")
    parser.add_argument("--reset", action="store_true",
                        help="Limpia el historial antes de correr")
    parser.add_argument("--archivo", type=str,
                        help="Path al analisis_*.xlsx (sino usa el último)")
    parser.add_argument("--solo-tau", action="store_true",
                        help="No usa predicciones del modelo ML, solo TAU")
    parser.add_argument("--ml-dias", type=int, default=ML_DIAS_VENTANA,
                        help=f"Ventana de días para casos ML ALTO (default {ML_DIAS_VENTANA})")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("Notificación de desfasados — inicio")
    log.info(f"Datos dir: {DATOS_DIR}")
    log.info("=" * 60)

    # Reset historial
    if args.reset:
        if HISTORIAL_FILE.exists():
            HISTORIAL_FILE.unlink()
            log.info("Historial reseteado")

    # 1) Localizar archivo de análisis
    if args.archivo:
        archivo = Path(args.archivo)
        if not archivo.exists():
            log.error(f"No se encontró: {archivo}")
            sys.exit(1)
    else:
        try:
            archivo = localizar_ultimo_analisis()
        except FileNotFoundError as e:
            log.error(str(e))
            sys.exit(1)

    # 2) Cargar contactos de técnicos
    df_contactos = cargar_contactos()

    # 3) Cargar casos imputables (TAU: DEGRADED + INTERRUPTED) + casos ML (ALTO)
    df_casos_tau = cargar_casos_imputables(archivo)
    df_casos_ml = pd.DataFrame()
    if not args.solo_tau:
        df_casos_ml = cargar_casos_ml_alto(dias_ventana=args.ml_dias)

    df_casos = fusionar_casos(df_casos_tau, df_casos_ml)
    if len(df_casos) == 0:
        log.info("No hay casos imputables (ni de TAU ni de ML). Fin.")
        return

    log.info(f"Total casos a procesar: {len(df_casos)}")

    # 4) Cargar historial — usar solo para marcar nuevos vs persistentes
    historial = cargar_historial()
    df_casos["_clave"] = df_casos.apply(
        lambda r: clave_caso(r.to_dict()), axis=1
    )
    mask_nuevo = ~df_casos["_clave"].isin(historial)
    df_casos["_es_nuevo"] = mask_nuevo
    casos_nuevos = int(mask_nuevo.sum())
    casos_persistentes = len(df_casos) - casos_nuevos
    log.info(f"Casos nuevos: {casos_nuevos}  |  Persistentes: {casos_persistentes}")
    log.info("Lógica: se notifican TODOS los casos activos hasta resolución")

    # Procesamos TODOS los casos activos (nuevos + persistentes)
    # Mientras la ONT esté problemática, el supervisor debe seguir viéndolo
    df_nuevos = df_casos.copy()

    # ── FILTRO ONTs EXCLUIDAS ─────────────────────────────────────────────────
    try:
        import sqlite3 as _sq
        _db = str(Path(r"C:\Dx_db\pipeline.db"))
        try:
            from pipeline_config import get_db_path as _gdb
            _db = str(_gdb())
        except ImportError:
            pass
        _c = _sq.connect(_db, timeout=10)
        _excluidas = set(
            r[0].strip().upper()
            for r in _c.execute(
                "SELECT serial_number FROM ont_excluidas"
            ).fetchall()
            if r[0]
        )
        _c.close()
        if _excluidas and "Serial Number" in df_nuevos.columns:
            antes = len(df_nuevos)
            mask = ~df_nuevos["Serial Number"].astype(str).str.strip().str.upper().isin(_excluidas)
            df_nuevos = df_nuevos[mask].copy().reset_index(drop=True)
            log.info(f"[EXCLUIDAS] {antes - len(df_nuevos)} ONTs filtradas de notificaciones")
    except Exception as _e:
        log.warning(f"No se pudo filtrar excluidas: {_e}")

    if len(df_nuevos) == 0:
        log.info("No hay casos activos. Fin.")
        return

    # 5) Agrupar por técnico
    if "tecnico" not in df_nuevos.columns:
        log.error("La hoja no tiene columna 'tecnico'")
        sys.exit(1)

    # Identificar todos los supervisores presentes en los casos
    col_sup = "supervisor"
    if col_sup not in df_nuevos.columns:
        df_nuevos[col_sup] = "SIN_SUPERVISOR"
    df_nuevos[col_sup] = df_nuevos[col_sup].fillna("SIN_SUPERVISOR")
    supervisores_presentes = sorted(df_nuevos[col_sup].unique())

    # ── FILTRO MVP ────────────────────────────────────────────────────────────
    try:
        from pipeline_config import mvp_activo, mvp_supervisor_ok
        if mvp_activo():
            supervisores_presentes = [
                s for s in supervisores_presentes
                if mvp_supervisor_ok(s)
            ]
            log.info(f"[MVP] Notificaciones limitadas a: {supervisores_presentes}")
    except ImportError:
        pass

    NOTIF_DIR.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    claves_a_marcar = set()
    resumen_global = []  # para el log final

    for supervisor_actual in supervisores_presentes:
        df_sup = df_nuevos[df_nuevos[col_sup] == supervisor_actual].copy()
        if len(df_sup) == 0:
            continue

        # Conteos POR supervisor (bug fix: antes eran globales)
        mask_nuevo_sup = df_sup["_es_nuevo"]
        casos_nuevos_sup = int(mask_nuevo_sup.sum())
        casos_persistentes_sup = len(df_sup) - casos_nuevos_sup

        log.info(f"\n{'='*50}")
        log.info(f"Supervisor: {supervisor_actual}  ({len(df_sup)} casos: "
                 f"{casos_nuevos_sup} nuevos, {casos_persistentes_sup} persistentes)")

        registros = []
        for tecnico, grupo in df_sup.groupby("tecnico", dropna=False):
            if pd.isna(tecnico) or not str(tecnico).strip():
                log.warning(f"Grupo sin nombre de técnico ({len(grupo)} casos) — omitido")
                continue

            casos = grupo.to_dict("records")
            contacto = buscar_contacto(str(tecnico), df_contactos)

            fuentes_count = grupo["fuente"].value_counts() \
                if "fuente" in grupo.columns else pd.Series()
            fuentes_str = " + ".join(
                f"{int(n)} {f}" for f, n in fuentes_count.items()
            ) if len(fuentes_count) else ""

            registro = {
                "tecnico": str(tecnico).strip(),
                "n_casos": len(casos),
                "fuentes": fuentes_str,
            }

            if not contacto:
                registro["estado"] = "FALTA_CONTACTO"
                log.warning(f"Sin contacto para '{tecnico}' ({len(casos)} casos)")
            else:
                tel_norm = normalizar_telefono(contacto.get("telefono"))
                registro["telefono_display"] = contacto.get("telefono", "")
                if not tel_norm:
                    registro["estado"] = "FALTA_TELEFONO"
                    log.warning(f"Teléfono inválido para '{tecnico}': "
                                f"{contacto.get('telefono')}")
                else:
                    mensaje = armar_mensaje_tecnico(str(tecnico), casos)
                    registro["estado"] = "OK"
                    registro["mensaje"] = mensaje
                    registro["link"] = link_wa_me(tel_norm, mensaje)
                    for c in casos:
                        claves_a_marcar.add(clave_caso(c))

            registros.append(registro)

        if not registros:
            continue

        # Nombre de archivo con el supervisor
        sup_tag = re.sub(r"[^\w]", "_", supervisor_actual)[:30]

        # Excel WhatsApp por supervisor
        excel_wa = NOTIF_DIR / f"whatsapp_{sup_tag}_{ts}.xlsx"
        generar_excel_whatsapp(excel_wa, registros)
        log.info(f"  → {excel_wa.name}  ({len(registros)} técnicos)")

        # Mail por supervisor
        df_resumen = cargar_resumen_tecnicos(archivo)
        df_resumen_sup = df_resumen[
            df_resumen["supervisor"].fillna("SIN_SUPERVISOR") == supervisor_actual
        ] if "supervisor" in df_resumen.columns else df_resumen

        listos = len([r for r in registros if r["estado"] == "OK"])
        cuerpo = armar_resumen_supervisor(
            df_resumen_sup, registros, casos_nuevos_sup, casos_persistentes_sup,
            archivo, excel_wa, supervisor_actual
        )
        asunto = (f"[Calidad FTTH] Desfasados {datetime.now():%d/%m} — "
                  f"{supervisor_actual} — "
                  f"{listos} técnicos / {len(df_sup)} casos activos")

        dest = DESTINATARIOS_POR_SUPERVISOR.get(supervisor_actual, {})
        if not dest:
            log.warning(f"  ⚠ Supervisor '{supervisor_actual}' no está en "
                        f"DESTINATARIOS_POR_SUPERVISOR — mail irá al fallback "
                        f"{SUPERVISOR_MAIL}. Agregar al dict.")
        # HJAcuna va siempre en copia en todos los mails, sin excepción
        CC_SIEMPRE = "HJAcuna@teco.com.ar"
        cc_dest = dest.get("cc", "")
        if CC_SIEMPRE not in cc_dest:
            cc_final = f"{cc_dest},{CC_SIEMPRE}" if cc_dest else CC_SIEMPRE
        else:
            cc_final = cc_dest

        # Buscar el informe ejecutivo del supervisor (generado por generar_informe.py)
        # El más reciente en informes\informe_*\informe_<SUP>.xlsx
        sup_tag_inf = re.sub(r"[^\w]", "_", supervisor_actual)[:30]
        carpeta_informes = DATOS_DIR / "informes"
        informe_sup = None
        if carpeta_informes.exists():
            candidatos = sorted(
                carpeta_informes.glob(f"informe_*/informe_{sup_tag_inf}.xlsx"),
                key=lambda p: p.stat().st_mtime, reverse=True
            )
            if candidatos:
                informe_sup = candidatos[0]
                log.info(f"  Adjuntando informe ejecutivo: {informe_sup.name}")

        adjuntos = [archivo, excel_wa]
        if informe_sup:
            adjuntos.append(informe_sup)

        eml_path = NOTIF_DIR / f"mail_{sup_tag}_{ts}.eml"
        generar_eml_supervisor(
            eml_path, asunto, cuerpo, adjuntos,
            to=dest.get("to", SUPERVISOR_MAIL),
            cc=cc_final,
        )

        resumen_global.append({
            "supervisor": supervisor_actual,
            "tecnicos": len(registros),
            "casos": len(df_sup),
            "listos": listos,
            "excel": excel_wa.name,
            "mail": eml_path.name,
        })

    # Actualizar historial
    historial.update(claves_a_marcar)
    guardar_historial(historial)

    # Resumen final
    log.info("\n" + "=" * 60)
    log.info(f"Notificaciones generadas en: {NOTIF_DIR}")
    for r in resumen_global:
        log.info(f"  {r['supervisor']}: {r['listos']} técnicos OK / "
                 f"{r['casos']} casos → {r['excel']}")
    log.info(f"  Casos marcados como notificados: {len(claves_a_marcar)}")
    log.info("")
    log.info("PRÓXIMOS PASOS:")
    log.info(f"  1. Correr enviar_mails.py para enviar los .eml generados")
    log.info(f"  2. Los .eml están en: {NOTIF_DIR}")
    log.info("=" * 60)


if __name__ == "__main__":
    main()
