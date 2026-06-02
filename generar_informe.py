"""
generar_informe.py — Genera el informe ejecutivo consolidado TAU + ML.

Reemplaza los informes que generaba tau_problematicas.py en informes/.
Combina:
  - Casos TAU: ONTs con DEGRADED / INTERRUPTED / REDUCED_ROBUSTNESS
  - Casos ML:  predicciones ALTO del modelo (top 20 por probabilidad)

Genera un Excel por supervisor con 5 hojas:
  📊 Dashboard          → KPIs + tabla semáforo por técnico
  🏆 Ranking Técnicos   → del peor al mejor
  🔴 Casos a Verificar  → TAU + ML con columna ORIGEN
  🤖 Predicciones ML    → solo los casos del modelo con probabilidad
  📋 Detalle Completo   → todas las columnas del resumen

Uso:
    python generar_informe.py
    python generar_informe.py --supervisor "FEDERICO GRAMAJO"
"""

import argparse
import logging
import sqlite3
import sys
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ── CONFIG ────────────────────────────────────────────────────────────────────
DATOS_DIR = Path(
    r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos"
)
DB_FILE   = Path(r"C:\Dx_db\pipeline.db")
SCRIPT_DIR = Path(__file__).resolve().parent
TRASH_DIR  = SCRIPT_DIR / "trash"

PATRON_TAU_V2 = "final_con_tau_v2_*.xlsx"
PATRON_TAU_V3 = "final_con_tau_v3_*.xlsx"
ML_MAX_CASOS = 20   # máximo de casos ML por corrida

# ── COLORES ───────────────────────────────────────────────────────────────────
AZUL_OSCURO   = "1F3864"
AZUL_MEDIO    = "2F5496"
AZUL_CLARO    = "D6E4F0"
GRIS_CLARO    = "F2F2F2"
VERDE         = "1E8449"
VERDE_CLARO   = "D5F5E3"
ROJO          = "C0392B"
ROJO_CLARO    = "FADBD8"
NARANJA       = "CA6F1E"
NARANJA_CLARO = "FDEBD0"
LILA          = "6C3483"
LILA_CLARO    = "E8DAEF"
BLANCO        = "FFFFFF"

# ── LOGGING ───────────────────────────────────────────────────────────────────
TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"generar_informe_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


# ── HELPERS DE ESTILO ─────────────────────────────────────────────────────────
def _fill(c):    return PatternFill("solid", fgColor=c)
def _font(bold=False, color="000000", size=10):
    return Font(name="Calibri", bold=bold, color=color, size=size)
def _border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)
def _center(): return Alignment(horizontal="center", vertical="center", wrap_text=True)
def _left():   return Alignment(horizontal="left",   vertical="center", wrap_text=True)
def _cw(ws, col, w): ws.column_dimensions[get_column_letter(col)].width = w

def _hc(ws, row, col, val, bg=AZUL_OSCURO, fg=BLANCO, bold=True, size=10):
    c = ws.cell(row=row, column=col, value=val)
    c.fill = _fill(bg); c.font = _font(bold, fg, size)
    c.alignment = _center(); c.border = _border(); return c

def _dc(ws, row, col, val, bg=BLANCO, fg="000000", bold=False, align="left"):
    c = ws.cell(row=row, column=col, value=val)
    c.fill = _fill(bg); c.font = _font(bold, fg)
    c.alignment = _center() if align == "center" else _left()
    c.border = _border(); return c


# ── CARGA DE DATOS ────────────────────────────────────────────────────────────
def cargar_tau() -> tuple[Path, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Carga el último final_con_tau_v2_*.xlsx o final_con_tau_v3_*.xlsx."""
    candidatos = []
    for patron in (PATRON_TAU_V3, PATRON_TAU_V2):
        candidatos.extend(DATOS_DIR.glob(patron))
    if not candidatos:
        log.error(f"No hay archivos final_con_tau_v2_*.xlsx ni "
                  f"final_con_tau_v3_*.xlsx en {DATOS_DIR}")
        sys.exit(1)
    archivo = sorted(candidatos, key=lambda p: p.stat().st_mtime, reverse=True)[0]
    log.info(f"Leyendo TAU: {archivo.name}")

    xl = pd.ExcelFile(archivo)
    df_resumen  = pd.read_excel(xl, "Resumen_Global") \
        if "Resumen_Global" in xl.sheet_names else pd.DataFrame()
    df_detalle  = pd.read_excel(xl, "TAU_Detalle") \
        if "TAU_Detalle" in xl.sheet_names else pd.DataFrame()
    df_filtrada = pd.read_excel(xl, "Sin_Senal_ONT") \
        if "Sin_Senal_ONT" in xl.sheet_names else pd.DataFrame()

    # TAU_Detalle primero — tiene más columnas (downCause, ONT_Rx, etc.)
    # Sin_Senal_ONT después como fallback para OTs que no llegaron al detalle
    frames = [f for f in [df_detalle, df_filtrada] if len(f) > 0]
    df_ots = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    if "id_ot" in df_ots.columns:
        df_ots = df_ots.drop_duplicates(subset=["id_ot"], keep="first")

    log.info(f"  Resumen: {len(df_resumen)} técnicos | "
             f"OTs TAU imputables: {len(df_ots)}")
    return archivo, df_resumen, df_ots, df_detalle


def cargar_ml_alto(supervisor: str) -> pd.DataFrame:
    """Carga predicciones ALTO del modelo para un supervisor específico."""
    if not DB_FILE.exists():
        log.warning(f"No existe {DB_FILE} — sin datos ML")
        return pd.DataFrame()

    try:
        conn = sqlite3.connect(str(DB_FILE), timeout=30)
        sql = """
            WITH ult_pred AS (
                SELECT id_ot, MAX(fecha_pred) AS fecha_pred
                FROM predicciones
                WHERE riesgo_categoria = 'ALTO'
                GROUP BY id_ot
            )
            SELECT
                ot.id_ot, ot.codcaso, ot.fecha_cierre,
                ot.tecnico, ot.supervisor,
                ot.numero_identificacion,
                ot.calle        AS Calle,
                ot.localidad    AS Localidad,
                ot.telef_contacto AS Telef_Contacto,
                ot.serial_number AS "Serial Number",
                p.prob_reincidencia,
                p.fecha_pred
            FROM ult_pred up
            INNER JOIN predicciones p
                ON p.id_ot = up.id_ot AND p.fecha_pred = up.fecha_pred
            INNER JOIN ot_intervenciones ot ON ot.id_ot = up.id_ot
            WHERE p.riesgo_categoria = 'ALTO'
              AND (ot.supervisor = ? OR ? = '__TODOS__')
            ORDER BY p.prob_reincidencia DESC
        """
        df = pd.read_sql(sql, conn, params=[supervisor, supervisor])
        conn.close()

        if len(df) > ML_MAX_CASOS:
            df = df.nlargest(ML_MAX_CASOS, "prob_reincidencia")
            log.info(f"  ML ALTO limitado al top {ML_MAX_CASOS}")

        log.info(f"  Predicciones ML ALTO para {supervisor}: {len(df)}")
        return df

    except Exception as e:
        log.warning(f"Error cargando ML: {e}")
        return pd.DataFrame()


# ── CONSTRUCCIÓN DEL EXCEL ────────────────────────────────────────────────────
def generar_excel_supervisor(carpeta_out: Path,
                              df_resumen: pd.DataFrame,
                              df_ots_tau: pd.DataFrame,
                              df_ml: pd.DataFrame,
                              supervisor: str) -> Path:

    fecha_str = datetime.now().strftime("%d/%m/%Y")

    # Preparar métricas
    df = df_resumen.copy()
    df["pct_prob"] = (
        (df.get("ot_reduced_robustness", 0) + df.get("ot_interrumpidas", 0) +
         df.get("ot_degraded", 0)) /
        df["ot_totales"].replace(0, np.nan)
    ).fillna(0)

    def urgencia(r):
        if r.get("ot_interrumpidas", 0) > 0:         return "VERIFICAR"
        if r.get("ot_degraded", 0) > 0:              return "VERIFICAR"
        if r.get("ot_reduced_robustness", 0) > 0:    return "MONITOREAR"
        return "OK"

    df["urgencia"] = df.apply(urgencia, axis=1)
    df = df.sort_values(
        ["ot_interrumpidas", "ot_reduced_robustness"], ascending=False
    ).reset_index(drop=True)

    n_tau_casos = len(df_ots_tau)
    n_ml_casos  = len(df_ml)
    n_total     = n_tau_casos + n_ml_casos

    wb = Workbook()
    wb.remove(wb.active)

    # ── HOJA 1: DASHBOARD ─────────────────────────────────────────────────────
    ws1 = wb.create_sheet("📊 Dashboard")
    ws1.sheet_view.showGridLines = False
    ws1.sheet_properties.tabColor = "FF" + AZUL_OSCURO

    ws1.merge_cells("A1:J1")
    ws1.cell(1, 1).value     = f"ANÁLISIS CALIDAD TÉCNICA FTTH — {supervisor}"
    ws1.cell(1, 1).font      = _font(True, BLANCO, 16)
    ws1.cell(1, 1).fill      = _fill(AZUL_OSCURO)
    ws1.cell(1, 1).alignment = _center()
    ws1.row_dimensions[1].height = 36

    ws1.merge_cells("A2:J2")
    ws1.cell(2, 1).value     = f"Período: {fecha_str}   |   Fuente: TAU + Modelo ML"
    ws1.cell(2, 1).font      = Font(name="Calibri", size=9, color="CCCCCC", italic=True)
    ws1.cell(2, 1).fill      = _fill(AZUL_OSCURO)
    ws1.cell(2, 1).alignment = _center()
    ws1.row_dimensions[2].height = 16
    ws1.row_dimensions[3].height = 8
    ws1.row_dimensions[4].height = 50
    ws1.row_dimensions[5].height = 26
    ws1.row_dimensions[6].height = 8

    color_tau = ROJO if n_tau_casos > 0 else VERDE
    color_ml  = LILA if n_ml_casos  > 0 else VERDE

    kpis = [
        (1, 2,  "TÉCNICOS",      str(len(df)),        AZUL_MEDIO),
        (3, 4,  "OTs TOTALES",   str(int(df["ot_totales"].sum())), AZUL_MEDIO),
        (5, 7,  "FALLAS TAU",    str(n_tau_casos),    color_tau),
        (8, 10, "RIESGO ML",     str(n_ml_casos),     color_ml),
    ]
    for c1, c2, titulo, valor, color in kpis:
        ws1.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
        ws1.merge_cells(start_row=5, start_column=c1, end_row=5, end_column=c2)
        ct = ws1.cell(4, c1)
        cv = ws1.cell(5, c1)
        ct.value = titulo; ct.font = _font(True, BLANCO, 9)
        ct.fill = _fill(color); ct.alignment = _center()
        cv.value = valor
        cv.font  = Font(name="Calibri", bold=True, size=22, color=color)
        cv.fill  = _fill(BLANCO); cv.alignment = _center()

    ws1.row_dimensions[7].height = 8
    fila_h = 8
    ws1.row_dimensions[fila_h].height = 28

    hdrs = ["URGENCIA","TÉCNICO","TOTAL OTs","OK","Rob. Reducida",
            "Degraded","Interrumpidas","Apagadas","Desconocidas","Rev. Manual","% Prob."]
    widths = [12, 30, 9, 8, 13, 11, 12, 11, 12, 11, 10]
    for i, (h, w) in enumerate(zip(hdrs, widths), 1):
        _cw(ws1, i, w)
        _hc(ws1, fila_h, i, h, bg=AZUL_MEDIO)

    for i, (_, row) in enumerate(df.iterrows()):
        fila = fila_h + 1 + i
        ws1.row_dimensions[fila].height = 20
        bg = ROJO_CLARO if "VERIFICAR" in row["urgencia"] else \
             NARANJA_CLARO if "MONITOREAR" in row["urgencia"] else \
             (GRIS_CLARO if i % 2 == 0 else BLANCO)
        for ci, val in enumerate([
            row["urgencia"], row["tecnico"], row["ot_totales"],
            row.get("ot_ok", 0), row.get("ot_reduced_robustness", 0),
            row.get("ot_degraded", 0), row.get("ot_interrumpidas", 0),
            row.get("ot_switched_off", 0), row.get("ot_desconocidas", 0),
            row.get("ot_revision_manual", 0), row["pct_prob"],
        ], 1):
            align = "left" if ci == 2 else "center"
            bold  = ci == 1
            c = _dc(ws1, fila, ci, val, bg=bg, bold=bold, align=align)
            if ci == 11: c.number_format = "0.0%"
            if ci == 1:  # URGENCIA — colorear texto
                if val == "VERIFICAR":
                    c.value = "● VERIFICAR"
                    c.font  = _font(True, ROJO)
                elif val == "MONITOREAR":
                    c.value = "● MONITOREAR"
                    c.font  = _font(True, NARANJA)
                else:
                    c.value = "● OK"
                    c.font  = _font(True, VERDE)
            if ci == 7 and val > 0:
                c.fill = _fill(ROJO_CLARO); c.font = _font(True, ROJO)
            if ci == 6 and val > 0:
                c.fill = _fill(ROJO_CLARO); c.font = _font(True, ROJO)
            if ci == 5 and val > 0:
                c.fill = _fill(NARANJA_CLARO); c.font = _font(False, NARANJA)

    fr = fila_h + len(df) + 2
    for txt, color in [
        ("● VERIFICAR: ONT interrumpida o degradada — acción inmediata", ROJO),
        ("● MONITOREAR: Señal con robustez reducida — seguimiento", NARANJA),
        ("● OK: Sin problemas de señal detectados", VERDE),
        ("● RIESGO ML: predicción de reincidencia del modelo", LILA),
    ]:
        ws1.merge_cells(f"A{fr}:F{fr}")
        ws1.cell(fr, 1).value = txt
        ws1.cell(fr, 1).font  = Font(name="Calibri", size=9, color=color)
        fr += 1

    # ── HOJA 2: RANKING ───────────────────────────────────────────────────────
    ws2 = wb.create_sheet("🏆 Ranking Técnicos")
    ws2.sheet_view.showGridLines = False
    ws2.sheet_properties.tabColor = "FF" + AZUL_MEDIO

    ws2.merge_cells("A1:K1")
    ws2.cell(1, 1).value     = f"RANKING — {supervisor} — {fecha_str}"
    ws2.cell(1, 1).font      = _font(True, BLANCO, 14)
    ws2.cell(1, 1).fill      = _fill(AZUL_OSCURO)
    ws2.cell(1, 1).alignment = _center()
    ws2.row_dimensions[1].height = 28

    df_rank = df.copy()
    df_rank["_score"] = (df_rank.get("ot_interrumpidas", 0) * 3 +
                          df_rank.get("ot_degraded", 0) * 3 +
                          df_rank.get("ot_reduced_robustness", 0))
    df_rank = df_rank.sort_values("_score", ascending=False).reset_index(drop=True)

    hdrs2  = ["#","TÉCNICO","TOTAL","OK","Rob. Red.","Degraded","Interrupt.",
              "Apagadas","Desconoc.","Rev. Man.","% Prob.","ESTADO"]
    widths2 = [4, 30, 8, 7, 12, 11, 11, 11, 11, 10, 10, 14]
    for i, (h, w) in enumerate(zip(hdrs2, widths2), 1):
        _cw(ws2, i, w)
        _hc(ws2, 3, i, h, bg=AZUL_OSCURO)
    ws2.row_dimensions[3].height = 26

    for i, (_, row) in enumerate(df_rank.iterrows()):
        fila = 4 + i
        ws2.row_dimensions[fila].height = 20
        bg = ROJO_CLARO if "VERIFICAR" in row["urgencia"] else \
             NARANJA_CLARO if "MONITOREAR" in row["urgencia"] else \
             (GRIS_CLARO if i % 2 == 0 else BLANCO)
        for ci, val in enumerate([
            i+1, row["tecnico"], row["ot_totales"],
            row.get("ot_ok",0), row.get("ot_reduced_robustness",0),
            row.get("ot_degraded",0), row.get("ot_interrumpidas",0),
            row.get("ot_switched_off",0), row.get("ot_desconocidas",0),
            row.get("ot_revision_manual",0),
            row["pct_prob"], row["urgencia"]
        ], 1):
            align = "left" if ci == 2 else "center"
            c = _dc(ws2, fila, ci, val, bg=bg, bold=(ci==1), align=align)
            if ci == 11: c.number_format = "0.0%"
            if ci == 12:  # ESTADO — colorear texto
                if val == "VERIFICAR":
                    c.value = "● VERIFICAR"; c.font = _font(True, ROJO)
                elif val == "MONITOREAR":
                    c.value = "● MONITOREAR"; c.font = _font(True, NARANJA)
                else:
                    c.value = "● OK"; c.font = _font(True, VERDE)

    ft = 4 + len(df_rank)
    ws2.row_dimensions[ft].height = 22
    _dc(ws2, ft, 1, "", bg=AZUL_OSCURO)
    _dc(ws2, ft, 2, "TOTALES", bg=AZUL_OSCURO, fg=BLANCO, bold=True, align="left")
    for ci, val in enumerate([
        int(df_rank["ot_totales"].sum()),
        int(df_rank.get("ot_ok", pd.Series([0])).sum()),
        int(df_rank.get("ot_reduced_robustness", pd.Series([0])).sum()),
        int(df_rank.get("ot_degraded", pd.Series([0])).sum()),
        int(df_rank.get("ot_interrumpidas", pd.Series([0])).sum()),
        int(df_rank.get("ot_switched_off", pd.Series([0])).sum()),
        int(df_rank.get("ot_desconocidas", pd.Series([0])).sum()),
        int(df_rank.get("ot_revision_manual", pd.Series([0])).sum()),
    ], 3):
        _dc(ws2, ft, ci, val, bg=AZUL_OSCURO, fg=BLANCO, bold=True, align="center")

    # ── HOJA 3: CASOS A VERIFICAR (TAU + ML) ─────────────────────────────────
    ws3 = wb.create_sheet("🔴 Casos a Verificar")
    ws3.sheet_view.showGridLines = False
    ws3.sheet_properties.tabColor = "FF" + ROJO

    ws3.merge_cells("A1:N1")
    ws3.cell(1, 1).value     = f"CASOS QUE REQUIEREN VERIFICACIÓN — {fecha_str}"
    ws3.cell(1, 1).font      = _font(True, BLANCO, 14)
    ws3.cell(1, 1).fill      = _fill(ROJO)
    ws3.cell(1, 1).alignment = _center()
    ws3.row_dimensions[1].height = 28

    ws3.merge_cells("A2:N2")
    ws3.cell(2, 1).value = (
        f"Total: {n_total} caso(s)   |   "
        f"🔴 TAU (señal): {n_tau_casos}   |   "
        f"🤖 ML (riesgo): {n_ml_casos}"
    )
    ws3.cell(2, 1).font      = _font(True, BLANCO, 10)
    ws3.cell(2, 1).fill      = _fill(AZUL_MEDIO)
    ws3.cell(2, 1).alignment = _center()
    ws3.row_dimensions[2].height = 16
    ws3.row_dimensions[3].height = 6

    cols_v = [
        ("ORIGEN",        "origen",                  14),
        ("PRIORIDAD",     "prioridad_label",          13),
        ("TÉCNICO",       "tecnico",                  28),
        ("CASO",          "codcaso",                  14),
        ("FECHA CIERRE",  "fecha_cierre",             16),
        ("DNI",           "numero_identificacion",    13),
        ("TELÉFONO",      "Telef_Contacto",           16),
        ("DIRECCIÓN",     "Calle",                    28),
        ("LOCALIDAD",     "Localidad",                15),
        ("SERIAL",        "Serial Number",            18),
        ("ESTADO ONT",    "estado_servicio",          14),
        ("ONT Rx (dBm)",  "ONT_Rx_actual",            13),
        ("RIESGO ML",     "prob_reincidencia",        11),
        ("CAUSA CAÍDA",   "downCause",                20),
    ]

    for ci, (label, _, width) in enumerate(cols_v, 1):
        _cw(ws3, ci, width)
        bg = ROJO if label in ("ORIGEN","PRIORIDAD") else \
             LILA if label in ("RIESGO ML",) else AZUL_OSCURO
        _hc(ws3, 4, ci, label, bg=bg)
    ws3.row_dimensions[4].height = 28

    # Preparar datos combinados
    rows_combinadas = []

    # TAU
    for _, r in df_ots_tau.iterrows():
        estado = str(r.get("estado_servicio","")).upper()
        es_int = estado == "INTERRUPTED"
        rows_combinadas.append({
            "origen":               "🔴 TAU",
            "prioridad_label":      "🔴 URGENTE" if es_int else "🟡 SEGUIMIENTO",
            "tecnico":              r.get("tecnico",""),
            "codcaso":              r.get("codcaso",""),
            "fecha_cierre":         r.get("fecha_cierre",""),
            "numero_identificacion":r.get("numero_identificacion",""),
            "Telef_Contacto":       r.get("Telef_Contacto",""),
            "Calle":                r.get("Calle",""),
            "Localidad":            r.get("Localidad",""),
            "Serial Number":        r.get("Serial Number",""),
            "estado_servicio":      r.get("estado_servicio",""),
            "ONT_Rx_actual":        r.get("ONT_Rx_actual",""),
            "prob_reincidencia":    None,
            "downCause":            r.get("downCause",""),
            "_bg":                  ROJO_CLARO if es_int else NARANJA_CLARO,
        })

    # ML
    for _, r in df_ml.iterrows():
        rows_combinadas.append({
            "origen":               "🤖 ML",
            "prioridad_label":      f"🤖 {r.get('prob_reincidencia',0)*100:.0f}% riesgo",
            "tecnico":              r.get("tecnico",""),
            "codcaso":              r.get("codcaso",""),
            "fecha_cierre":         r.get("fecha_cierre",""),
            "numero_identificacion":r.get("numero_identificacion",""),
            "Telef_Contacto":       r.get("Telef_Contacto",""),
            "Calle":                r.get("Calle",""),
            "Localidad":            r.get("Localidad",""),
            "Serial Number":        r.get("Serial Number",""),
            "estado_servicio":      "—",
            "ONT_Rx_actual":        "—",
            "prob_reincidencia":    r.get("prob_reincidencia"),
            "downCause":            "—",
            "_bg":                  LILA_CLARO,
        })

    # Ordenar: TAU primero, luego ML
    rows_tau = [r for r in rows_combinadas if r["origen"] == "🔴 TAU"]
    rows_ml  = [r for r in rows_combinadas if r["origen"] == "🤖 ML"]
    rows_combinadas = rows_tau + rows_ml

    if not rows_combinadas:
        ws3.merge_cells("A5:N5")
        ws3.cell(5, 1).value     = "✅ No hay casos a verificar en este período."
        ws3.cell(5, 1).font      = _font(True, VERDE, 12)
        ws3.cell(5, 1).fill      = _fill(VERDE_CLARO)
        ws3.cell(5, 1).alignment = _center()
    else:
        for i, row in enumerate(rows_combinadas):
            fila = 5 + i
            ws3.row_dimensions[fila].height = 22
            bg = row["_bg"]

            for ci, (_, campo, _) in enumerate(cols_v, 1):
                val = row.get(campo, "")
                if val is None or (isinstance(val, float) and np.isnan(val)):
                    val = "—"
                if campo == "fecha_cierre" and hasattr(val, "strftime"):
                    val = val.strftime("%d/%m/%Y %H:%M")
                if campo == "ONT_Rx_actual" and val != "—":
                    try:
                        v = float(val)
                        val = f"{v:.2f}" if v < -0.5 else "Sin señal"
                    except: pass
                if campo == "prob_reincidencia" and val != "—" and val is not None:
                    try:
                        val = f"{float(val)*100:.1f}%"
                    except: pass

                align = "center" if ci in (1,2,4,5,6,11,12,13) else "left"
                bold  = ci in (1, 2)
                c = _dc(ws3, fila, ci, val, bg=bg, bold=bold, align=align)

                if ci == 1:   # origen
                    color_txt = ROJO if "TAU" in str(val) else LILA
                    c.font = _font(True, color_txt)
                if ci == 13 and val != "—":  # riesgo ML
                    c.font = _font(True, LILA)

    # ── HOJA 4: PREDICCIONES ML ───────────────────────────────────────────────
    ws4 = wb.create_sheet("🤖 Predicciones ML")
    ws4.sheet_view.showGridLines = False
    ws4.sheet_properties.tabColor = "FF" + LILA

    ws4.merge_cells("A1:J1")
    ws4.cell(1, 1).value     = f"PREDICCIONES MODELO ML — {supervisor} — {fecha_str}"
    ws4.cell(1, 1).font      = _font(True, BLANCO, 14)
    ws4.cell(1, 1).fill      = _fill(LILA)
    ws4.cell(1, 1).alignment = _center()
    ws4.row_dimensions[1].height = 28

    ws4.merge_cells("A2:J2")
    ws4.cell(2, 1).value = (
        "OTs con mayor probabilidad de reincidencia según el modelo predictivo. "
        "No implica falla actual — es una alerta preventiva."
    )
    ws4.cell(2, 1).font      = Font(name="Calibri", size=9, color="555555", italic=True)
    ws4.cell(2, 1).fill      = _fill(GRIS_CLARO)
    ws4.cell(2, 1).alignment = _center()
    ws4.row_dimensions[2].height = 14

    hdrs4  = ["PROB. REINCID.","TÉCNICO","CASO","FECHA CIERRE",
              "DNI","TELÉFONO","DIRECCIÓN","LOCALIDAD","SERIAL"]
    widths4 = [14, 30, 14, 16, 13, 16, 28, 15, 18]
    for i, (h, w) in enumerate(zip(hdrs4, widths4), 1):
        _cw(ws4, i, w)
        _hc(ws4, 4, i, h, bg=LILA)
    ws4.row_dimensions[4].height = 26

    if len(df_ml) == 0:
        ws4.merge_cells("A5:J5")
        ws4.cell(5, 1).value     = "Sin predicciones ML ALTO para este supervisor."
        ws4.cell(5, 1).font      = _font(False, "555555", 10)
        ws4.cell(5, 1).alignment = _center()
    else:
        for i, (_, row) in enumerate(df_ml.iterrows()):
            fila = 5 + i
            ws4.row_dimensions[fila].height = 20
            bg = LILA_CLARO if i % 2 == 0 else BLANCO
            prob = row.get("prob_reincidencia", 0)
            fecha = row.get("fecha_cierre","")
            if hasattr(fecha, "strftime"):
                fecha = fecha.strftime("%d/%m/%Y %H:%M")
            for ci, val in enumerate([
                f"{prob*100:.1f}%",
                row.get("tecnico",""),
                row.get("codcaso",""),
                fecha,
                row.get("numero_identificacion",""),
                row.get("Telef_Contacto","") or "—",
                row.get("Calle","") or "—",
                row.get("Localidad","") or "—",
                row.get("Serial Number","") or "—",
            ], 1):
                align = "left" if ci == 2 else "center"
                bold  = ci == 1
                c = _dc(ws4, fila, ci, val, bg=bg, bold=bold, align=align)
                if ci == 1:
                    c.font = _font(True, LILA)

    # ── HOJA 5: DETALLE COMPLETO ──────────────────────────────────────────────
    ws5 = wb.create_sheet("📋 Detalle Completo")
    ws5.sheet_view.showGridLines = False
    ws5.sheet_properties.tabColor = "FF" + AZUL_CLARO

    cols_det = [c for c in [
        "tecnico","ot_totales","ot_ok","ot_reduced_robustness",
        "ot_degraded","ot_interrumpidas","ot_switched_off","ot_desconocidas",
        "ot_revision_manual","ot_rxont_validado","seriales_a_verificar"
    ] if c in df_resumen.columns]

    ws5.row_dimensions[1].height = 26
    for ci, col in enumerate(cols_det, 1):
        _cw(ws5, ci, max(14, len(col)+4))
        _hc(ws5, 1, ci, col.replace("_"," ").upper(), bg=AZUL_MEDIO)

    for i, (_, row) in enumerate(df_resumen[cols_det].iterrows()):
        fila = 2 + i
        bg = GRIS_CLARO if i % 2 == 0 else BLANCO
        for ci, col in enumerate(cols_det, 1):
            val = row[col]
            if pd.isna(val): val = ""
            _dc(ws5, fila, ci, val, bg=bg, align="center")

    # Guardar
    carpeta_out.mkdir(parents=True, exist_ok=True)
    tag = re.sub(r"[^\w]", "_", supervisor)[:30]
    ruta = carpeta_out / f"informe_{tag}.xlsx"
    wb.save(ruta)
    return ruta


# ── MAIN ─────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="Genera informe ejecutivo TAU + ML")
    parser.add_argument("--supervisor", type=str, default=None,
                        help="Generar solo para este supervisor")
    args = parser.parse_args()

    import re

    log.info("=" * 60)
    log.info("generar_informe — TAU + ML")
    log.info("=" * 60)

    archivo, df_resumen, df_ots_tau, df_detalle = cargar_tau()

    if len(df_resumen) == 0:
        log.error("Sin datos en Resumen_por_Tecnico")
        sys.exit(1)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    carpeta_inf = DATOS_DIR / "informes" / f"informe_{ts}"
    carpeta_inf.mkdir(parents=True, exist_ok=True)

    # Identificar supervisores
    col_sup = "supervisor"
    if col_sup not in df_resumen.columns:
        df_resumen[col_sup] = "SIN_SUPERVISOR"
    df_resumen[col_sup] = df_resumen[col_sup].fillna("SIN_SUPERVISOR")

    supervisores = [args.supervisor] if args.supervisor else \
        sorted(df_resumen[col_sup].unique())

    # ── FILTRO MVP ────────────────────────────────────────────────────────────
    try:
        from pipeline_config import mvp_activo, mvp_supervisor_ok
        if mvp_activo():
            supervisores = [s for s in supervisores if mvp_supervisor_ok(s)]
            log.info(f"[MVP] Informes limitados a: {supervisores}")
    except ImportError:
        pass

    archivos_generados = []
    for sup in supervisores:
        log.info(f"\nGenerando informe: {sup}")

        df_res_sup = df_resumen[df_resumen[col_sup] == sup]
        if len(df_res_sup) == 0:
            log.info(f"  Sin datos de resumen para {sup} — omitido")
            continue

        # OTs TAU del supervisor
        if col_sup in df_ots_tau.columns:
            df_tau_sup = df_ots_tau[df_ots_tau[col_sup].fillna("SIN_SUPERVISOR") == sup]
        else:
            df_tau_sup = df_ots_tau

        # OTs ML del supervisor
        df_ml_sup = cargar_ml_alto(sup)

        ruta = generar_excel_supervisor(
            carpeta_inf, df_res_sup, df_tau_sup, df_ml_sup, sup
        )
        archivos_generados.append(ruta)
        log.info(f"  → {ruta.name}")

    log.info("\n" + "=" * 60)
    log.info(f"Informes generados: {len(archivos_generados)}")
    log.info(f"Carpeta: {carpeta_inf}")
    log.info("=" * 60)


if __name__ == "__main__":
    import re
    main()