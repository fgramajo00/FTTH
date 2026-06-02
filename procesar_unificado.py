"""
Script unificado para generar final.xlsx:

  Etapa 1 — Abre 'Cumplimiento OT Domiciliarias y BH.xlsx', explota Altas
            (columna C), Services (columna D) y Reinstalaciones (columna G),
            filtra por Subregion_red TUCUMAN Y SCL y guarda intermedio.

  Etapa 2 — Cruza con PAF por DNI normalizado (fuente primaria).
            Para DNI que NO estén en PAF, usa ExpParque como fallback
            (típicamente clientes de baja o B2B con CUIL).
            Para los que igual queden sin SN, cruza con el reporte de
            Salesforce (report.csv) por codcaso.
            Corrige Serial Number desde 'equipos' (solo CM).
            Filtra motivo_bloqueo='Cerrada' + clasificacion_ot en
            ('Services', 'Reinstalacion', 'Altas').
            Guarda datos/final.xlsx.

Insumos de entrada (deben estar previamente descargados en descargas_sop/):
  - Cumplimiento OT Domiciliarias y BH.xlsx              (SOP CUMOTD2020)
  - PAF_-_Salud_de_Red_FTTH_Parque_Activo_FTTH_Tabla.csv (Power BI)
  - ExpParque.csv                                         (SOP)
  - report.csv                                            (Salesforce export)
"""

import re
import time
import tempfile
import unicodedata
import pandas as pd
import win32com.client
from pathlib import Path


# =========================
# CONFIGURACIÓN
# =========================
ARCHIVO_CUMPLIMIENTO = r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\descargas_sop\Cumplimiento OT Domiciliarias y BH.xlsx"
# TMP_DIR fuera de OneDrive para evitar que la sincronización bloquee los SaveAs
# de Excel COM (error -2146827284 / 0x800A03EC). Los archivos son descartables.
TMP_DIR              = Path(tempfile.gettempdir()) / "Dx_tmp_hojas"
ARCHIVO_INTERMEDIO   = r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos\services_reinstalaciones_tucuman_scl.xlsx"

# PAF = fuente primaria. ExpParque = fallback 1. Salesforce report.csv = fallback 2.
DESCARGAS_DIR = Path(r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\descargas_sop")
PAF_PATRONES = ["PAF*Parque*Activo*.csv", "PAF*Parque*Activo*.xlsx"]
# Salesforce exporta con nombres variables (report.csv, report1234.csv, reporte*.csv, etc.)
SALESFORCE_PATRONES = ["report*.csv", "reporte*.csv", "informe*.csv"]
EXPPARQUE_FILE = DESCARGAS_DIR / "ExpParque.csv"

ARCHIVO_FINAL = r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos\final.xlsx"

SUBREGIONES = ["TUCUMAN Y SCL"]

# ── FILTRO POR BASE_RED ───────────────────────────────────────────────────────
# MVP: solo estas bases. Para escalar a toda la región, dejar la lista vacía
# o agregar más bases. Si está vacía, se incluyen TODAS las bases de la subregión.
#
# Bases actuales del MVP:
#   BELLA VISTA, SM DE TUCUMAN, CONCEPCION, ALBERDI, MONTEROS, TAFI VIEJO
#
# Para escalar a toda la región: BASE_RED_FILTRO = []
BASE_RED_FILTRO = [
    "BELLA VISTA",
    "SM DE TUCUMAN",
    "CONCEPCION",
    "ALBERDI",
    "MONTEROS",
    "TAFI VIEJO",
]

# Columnas finales (en este orden)
COLUMNAS_SALIDA = [
    "Periodo", "Base_Red", "supervisor", "tecnico", "fecha_cierre", "codcaso",
    "id_ot", "Appointmentnumber", "tipo_trabajo", "numero_identificacion",
    "Telef_Contacto", "Calle", "Localidad", "equipos", "Serial Number","pod_nac","pod28d","pod21d",'pod14d','pod7d','pod6d','pod5d','pod4d','pod3d',
    "pod2d", "pod1d",
]

PATRON_CM = re.compile(r'^CONSUMO\s*-\s*CM\s*-\s*([^\s|]+)')


# =========================
# ETAPA 1 — EXPLOTAR SERVICES
# =========================
def _safe_filename(name: str) -> str:
    """Limpia un string para usar como nombre de archivo Windows."""
    name = re.sub(r'[<>:"/\\|?*]', '_', str(name))
    name = re.sub(r'\s+', '_', name)
    return name.strip('_').strip() or 'sheet'


def explotar_services():
    print("📂 Abriendo Excel...")
    TMP_DIR.mkdir(parents=True, exist_ok=True)

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = False

    wb = None
    wbs_tmp = []
    rutas_xlsx = []

    try:
        wb = excel.Workbooks.Open(ARCHIVO_CUMPLIMIENTO)
        ws = wb.Sheets("Cumplimiento")

        hojas_antes = [wb.Sheets(i).Name for i in range(1, wb.Sheets.Count + 1)]

        # ESTRATEGIA: la celda de "Total Services" en la tabla dinámica
        # puede ser texto ("Services") en algunos meses o un NÚMERO en otros.
        # Lo único confiable es: ShowDetail solo funciona en celdas que son
        # parte de una tabla dinámica.
        #
        # Plan:
        #  1. Recolectar TODOS los candidatos en columna D (1-200):
        #     - celdas con texto "Services"
        #     - celdas con valor numérico (filas de total)
        #  2. Probar uno por uno desde la fila más alta hacia arriba (la
        #     tabla dinámica está abajo). El primero que acepte ShowDetail
        #     y genere una hoja nueva con datos, gana.
        print("🔎 Buscando celda explotable (tabla dinámica Services)...")
        candidatos = []
        for fila in range(1, 200):
            try:
                valor = ws.Cells(fila, 4).Value
            except Exception:
                continue
            if valor is None:
                continue
            # Es candidato si es la palabra "Services" o si es un número
            es_texto_services = (isinstance(valor, str)
                                 and valor.strip().lower() == "services")
            es_numero = isinstance(valor, (int, float)) and not isinstance(valor, bool)
            if es_texto_services or es_numero:
                candidatos.append((fila, valor))

        if not candidatos:
            raise RuntimeError(
                "No se encontró ninguna celda candidata en columna D "
                "(fila 1-200). Verificá el archivo Cumplimiento."
            )

        # Probar de mayor a menor fila — la tabla dinámica está abajo.
        # Priorizamos los textos "Services" porque son más probables en
        # los archivos donde el script funcionó históricamente.
        candidatos_ordenados = sorted(
            candidatos,
            key=lambda x: (isinstance(x[1], str), x[0]),
            reverse=True
        )
        print(f"   Candidatos ({len(candidatos_ordenados)}): "
              f"{[(f, str(v)[:20]) for f, v in candidatos_ordenados[:8]]}"
              f"{'...' if len(candidatos_ordenados) > 8 else ''}")

        print("🖱️  Buscando la celda que acepta ShowDetail...")
        ws.Activate()
        ultimo_error = None
        explotado = False
        fila_ok = None
        for fila_try, valor_try in candidatos_ordenados:
            try:
                ws.Cells(fila_try, 4).Select()
                excel.ActiveCell.ShowDetail = True
                # Si llegó hasta acá sin excepción, funcionó
                print(f"   OK en D{fila_try} (valor='{valor_try}')")
                fila_ok = fila_try
                explotado = True
                break
            except Exception as e:
                ultimo_error = e
                continue

        if not explotado:
            raise RuntimeError(
                f"Ningún candidato aceptó ShowDetail. "
                f"Probados: {[f for f, _ in candidatos_ordenados]}. "
                f"Último error: {ultimo_error}"
            )

        time.sleep(5)

        # ── ALTAS: explotar también desde columna C ──────────────────
        print("\n🔎 Buscando celda explotable (tabla dinámica Altas, col C)...")
        ws.Activate()
        candidatos_altas = []
        for fila in range(1, 200):
            try:
                valor = ws.Cells(fila, 3).Value  # columna C = 3
            except Exception:
                continue
            if valor is None:
                continue
            es_texto_altas = (isinstance(valor, str)
                              and valor.strip().lower().startswith("alta"))
            es_numero = isinstance(valor, (int, float)) and not isinstance(valor, bool)
            if es_texto_altas or es_numero:
                candidatos_altas.append((fila, valor))

        if candidatos_altas:
            candidatos_altas_ord = sorted(
                candidatos_altas,
                key=lambda x: (isinstance(x[1], str), x[0]),
                reverse=True
            )
            print(f"   Candidatos altas ({len(candidatos_altas_ord)}): "
                  f"{[(f, str(v)[:20]) for f, v in candidatos_altas_ord[:5]]}")

            altas_ok = False
            for fila_try, valor_try in candidatos_altas_ord:
                try:
                    ws.Cells(fila_try, 3).Select()
                    excel.ActiveCell.ShowDetail = True
                    print(f"   OK en C{fila_try} (valor='{valor_try}')")
                    altas_ok = True
                    break
                except Exception:
                    continue

            if altas_ok:
                time.sleep(5)
            else:
                print("   ⚠ Ningún candidato de Altas aceptó ShowDetail")
        else:
            print("   ⚠ No se encontró celda de Altas en columna C")

        # ── REINSTALACIONES: explotar también desde columna G ────────────
        print("\n🔎 Buscando celda explotable (tabla dinámica Reinstalaciones, col G)...")
        ws.Activate()
        candidatos_reinst = []
        for fila in range(1, 200):
            try:
                valor = ws.Cells(fila, 7).Value  # columna G = 7
            except Exception:
                continue
            if valor is None:
                continue
            es_texto_reinst = (isinstance(valor, str)
                               and valor.strip().lower().startswith("reinstal"))
            es_numero = isinstance(valor, (int, float)) and not isinstance(valor, bool)
            if es_texto_reinst or es_numero:
                candidatos_reinst.append((fila, valor))

        if candidatos_reinst:
            candidatos_reinst_ord = sorted(
                candidatos_reinst,
                key=lambda x: (isinstance(x[1], str), x[0]),
                reverse=True
            )
            print(f"   Candidatos reinstalación ({len(candidatos_reinst_ord)}): "
                  f"{[(f, str(v)[:20]) for f, v in candidatos_reinst_ord[:5]]}")

            for fila_try, valor_try in candidatos_reinst_ord:
                try:
                    ws.Cells(fila_try, 7).Select()
                    excel.ActiveCell.ShowDetail = True
                    print(f"   OK en G{fila_try} (valor='{valor_try}')")
                    break
                except Exception:
                    continue

            time.sleep(5)
        else:
            print("   ⚠ No se encontró celda de Reinstalaciones en columna G")

        hojas_despues = [wb.Sheets(i).Name for i in range(1, wb.Sheets.Count + 1)]
        hojas_nuevas  = [h for h in hojas_despues if h not in hojas_antes]
        print(f"   Hojas nuevas: {hojas_nuevas}")

        if not hojas_nuevas:
            raise RuntimeError("No se generó la hoja de Services")

        for nombre in hojas_nuevas:
            ruta = str(TMP_DIR / f"{_safe_filename(nombre)}.xlsx")

            # Si existe de un run anterior, borrarlo (puede tener lock viejo)
            try:
                Path(ruta).unlink(missing_ok=True)
            except Exception:
                pass

            wb_tmp = excel.Workbooks.Add()
            wbs_tmp.append(wb_tmp)
            wb.Sheets(nombre).Copy(Before=wb_tmp.Sheets(1))

            # Retry de SaveAs — OneDrive/antivirus/Excel pueden devolver
            # error transitorio en la primera llamada.
            last_err = None
            for intento in range(3):
                try:
                    wb_tmp.SaveAs(ruta, FileFormat=51)
                    last_err = None
                    break
                except Exception as e:
                    last_err = e
                    print(f"   ⚠️  SaveAs falló (intento {intento+1}/3): {e}")
                    time.sleep(2)
            if last_err is not None:
                raise last_err

            wb_tmp.Close(SaveChanges=False)
            rutas_xlsx.append(ruta)
            print(f"   Exportado: {ruta}")

        wb.Close(SaveChanges=False)
        wb = None

    finally:
        # Cleanup garantizado: cerrar cualquier workbook y matar Excel.
        for wb_tmp in wbs_tmp:
            try:
                wb_tmp.Close(SaveChanges=False)
            except Exception:
                pass
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            excel.Quit()
        except Exception:
            pass

    dfs = []
    for ruta in rutas_xlsx:
        nombre = Path(ruta).stem
        df = pd.read_excel(ruta, dtype=str)
        print(f"   Hoja '{nombre}': {df.shape[0]} filas × {df.shape[1]} cols")

        col_sub = next((c for c in df.columns if "subregion_red" in c.lower()), None)
        if col_sub:
            df_f = df[df[col_sub].str.upper().isin(SUBREGIONES)].copy()
            print(f"      → Filas TUCUMAN/SCL: {len(df_f)}")
        else:
            df_f = df.copy()

        # Filtro por Base_Red (MVP) — si BASE_RED_FILTRO está vacío, incluye todo
        if BASE_RED_FILTRO:
            col_base = next((c for c in df_f.columns if c.lower() == "base_red"), None)
            if col_base:
                antes = len(df_f)
                df_f = df_f[
                    df_f[col_base].str.upper().str.strip().isin(
                        [b.upper() for b in BASE_RED_FILTRO]
                    )
                ].copy()
                print(f"      → Filas tras filtro Base_Red (MVP): {len(df_f)} "
                      f"(excluidas: {antes - len(df_f)})")
            else:
                print("      ⚠ Columna Base_Red no encontrada — filtro omitido")
            dfs.append(df_f)
        else:
            print(f"      ⚠️  No se encontró columna Subregion_red")
            dfs.append(df)

    for ruta in rutas_xlsx:
        Path(ruta).unlink(missing_ok=True)
    try:
        TMP_DIR.rmdir()
    except Exception:
        pass

    if not dfs:
        raise RuntimeError("No hay datos para combinar")

    df_total = pd.concat(dfs, ignore_index=True)
    print(f"\n📊 Total filas filtradas: {len(df_total)}")

    Path(ARCHIVO_INTERMEDIO).parent.mkdir(parents=True, exist_ok=True)
    df_total.to_excel(ARCHIVO_INTERMEDIO, index=False, sheet_name="Total")
    print(f"💾 Intermedio guardado: {ARCHIVO_INTERMEDIO}")


# =========================
# UTILIDADES
# =========================
def normalizar_dni(serie: pd.Series) -> pd.Series:
    s = serie.astype(str).str.strip()
    s = s.apply(lambda x: x[2:10] if pd.notna(x) and len(x) == 11 else x)
    s = s.apply(lambda x: x.zfill(8) if pd.notna(x) and len(x) == 7 else x)
    return s


def extraer_serial_cm(equipos_val):
    if not isinstance(equipos_val, str):
        return None
    m = PATRON_CM.match(equipos_val)
    return m.group(1) if m else None


def aplicar_serial_desde_equipos(df: pd.DataFrame) -> pd.DataFrame:
    if 'equipos' not in df.columns or 'Serial Number' not in df.columns:
        print("   ⚠️  Faltan columnas 'equipos' o 'Serial Number', se omite paso.")
        return df

    seriales_cm = df['equipos'].apply(extraer_serial_cm)
    mask_cm = seriales_cm.notna()
    mask_distintos = mask_cm & (seriales_cm != df['Serial Number'])
    cambios = mask_distintos.sum()
    df.loc[mask_distintos, 'Serial Number'] = seriales_cm[mask_distintos]

    deco_omitidas = df['equipos'].astype(str).str.contains('DECO', na=False).sum()
    print(f"   Seriales CM actualizados   : {cambios}")
    print(f"   Filas DECO omitidas        : {deco_omitidas}")

    if 'Equipo_SRL' in df.columns:
        df = df.drop(columns=['Equipo_SRL'])
        print(f"   Columna 'Equipo_SRL'       : eliminada")

    return df


def filtrar_services_cerrados(df: pd.DataFrame) -> pd.DataFrame:
    for col in ('motivo_bloqueo', 'clasificacion_ot'):
        if col not in df.columns:
            raise KeyError(f"Falta la columna obligatoria: '{col}'")

    total = len(df)
    motivo = df['motivo_bloqueo'].astype(str).str.strip()
    clasif = df['clasificacion_ot'].astype(str).str.strip().str.lower()

    # Services + Reinstalaciones + Altas (case-insensitive, acepta variantes con/sin tilde)
    mask_clasif = (clasif.isin(['services'])
                   | clasif.str.startswith('reinstal')
                   | clasif.str.startswith('alta'))
    mask = (motivo == 'Cerrada') & mask_clasif
    df_filtrado = df[mask].copy()

    # Desglose para el log
    n_services = ((motivo == 'Cerrada') & (clasif == 'services')).sum()
    n_reinst = ((motivo == 'Cerrada') & clasif.str.startswith('reinstal')).sum()
    n_altas = ((motivo == 'Cerrada') & clasif.str.startswith('alta')).sum()
    print(f"   Total original                : {total}")
    print(f"   Cerradas + Services           : {n_services}")
    print(f"   Cerradas + Reinstalaciones    : {n_reinst}")
    print(f"   Cerradas + Altas              : {n_altas}")
    print(f"   Total filtrado                : {len(df_filtrado)}")
    return df_filtrado


def _norm_colname(s: str) -> str:
    """Normaliza nombre de columna: minúsculas, sin tildes, sin espacios extra."""
    s = str(s).strip().lower()
    s = unicodedata.normalize('NFD', s)
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')
    return s


def seleccionar_columnas_finales(df: pd.DataFrame) -> pd.DataFrame:
    """Selecciona COLUMNAS_SALIDA con matching case-insensitive y sin tildes.

    Esto evita que columnas como 'Supervisor' o 'Técnico' en el intermedio
    se caigan del final.xlsx solo por diferencias de capitalización/acentos.
    """
    # Mapa: nombre normalizado -> nombre real en el df
    cols_norm = {_norm_colname(c): c for c in df.columns}

    salida_cols = {}
    faltantes = []
    for col_canon in COLUMNAS_SALIDA:
        real = cols_norm.get(_norm_colname(col_canon))
        if real is not None:
            # Guardamos con el nombre canónico (el que figura en COLUMNAS_SALIDA)
            salida_cols[col_canon] = df[real].values
        else:
            faltantes.append(col_canon)

    if faltantes:
        print(f"   ⚠️  Columnas faltantes (se omiten): {faltantes}")

    return pd.DataFrame(salida_cols)


def construir_resumen_supervisor(df: pd.DataFrame) -> pd.DataFrame | None:
    """Arma un resumen Supervisor → Técnico con cantidad de OTs.

    Devuelve un DataFrame con columnas:
      supervisor, tecnico, cantidad_ot, total_supervisor
    Ordenado por supervisor (alfabético) y dentro de cada supervisor por
    cantidad_ot descendente.
    """
    if 'supervisor' not in df.columns or 'tecnico' not in df.columns:
        print("   ⚠️  Faltan columnas 'supervisor' o 'tecnico' — sin resumen")
        return None

    tmp = df[['supervisor', 'tecnico']].copy()
    tmp['supervisor'] = (tmp['supervisor'].fillna('(sin supervisor)')
                         .astype(str).str.strip()
                         .replace('', '(sin supervisor)'))
    tmp['tecnico'] = (tmp['tecnico'].fillna('(sin técnico)')
                      .astype(str).str.strip()
                      .replace('', '(sin técnico)'))

    resumen = (tmp.groupby(['supervisor', 'tecnico'])
                  .size()
                  .reset_index(name='cantidad_ot'))

    total_por_sup = (tmp.groupby('supervisor').size()
                     .reset_index(name='total_supervisor'))

    resumen = resumen.merge(total_por_sup, on='supervisor', how='left')
    resumen = resumen.sort_values(
        ['total_supervisor', 'supervisor', 'cantidad_ot'],
        ascending=[False, True, False],
    ).reset_index(drop=True)

    return resumen


def detectar_paf() -> Path:
    """Busca el PAF más reciente en la carpeta de descargas (csv o xlsx)."""
    matches = []
    for patron in PAF_PATRONES:
        matches.extend(DESCARGAS_DIR.glob(patron))

    if not matches:
        presentes = list(DESCARGAS_DIR.glob("*PAF*"))
        msg = (f"No se encontró PAF con patrones {PAF_PATRONES} en {DESCARGAS_DIR}\n"
               f"Archivos con 'PAF' encontrados: "
               f"{[p.name for p in presentes] if presentes else 'ninguno'}")
        raise FileNotFoundError(msg)

    paf = max(matches, key=lambda f: f.stat().st_mtime)
    print(f"   PAF detectado: {paf.name}")
    return paf


def detectar_salesforce() -> Path | None:
    """Busca el report CSV de Salesforce más reciente en la carpeta de descargas.

    A diferencia de PAF, acá no es error que no exista — Salesforce es un
    fallback opcional, así que devolvemos None si no hay nada.
    """
    matches = []
    for patron in SALESFORCE_PATRONES:
        matches.extend(DESCARGAS_DIR.glob(patron))

    # Deduplicar (si un mismo archivo matchea múltiples patrones)
    matches = list({p.resolve() for p in matches})

    if not matches:
        print(f"   ⚠️  No se encontró archivo Salesforce "
              f"(patrones: {SALESFORCE_PATRONES})")
        return None

    sf = max(matches, key=lambda f: f.stat().st_mtime)
    if len(matches) > 1:
        print(f"   Salesforce: {len(matches)} candidatos, uso el más reciente")
    print(f"   Salesforce detectado: {sf.name}")
    return sf


def aplicar_merge_salesforce(df_final: pd.DataFrame,
                               archivo_sf: str | Path | None) -> pd.DataFrame:
    """Completa Serial Number usando el reporte de Salesforce (report.csv).

    Lógica:
      - Lee el CSV de Salesforce (separador ';').
      - Filtra filas con Serial Number válido (no vacío).
      - Si un codcaso aparece en múltiples filas, se queda con el Serial de
        la fila más reciente por 'Fecha de finalización'.
      - Hace merge por: final.codcaso == report.'Caso: Número del caso'.
      - Solo completa donde Serial Number del final esté vacío.
    """
    if 'codcaso' not in df_final.columns:
        print("   ⚠️  final no tiene columna 'codcaso' — se omite merge SF")
        return df_final

    if not archivo_sf:
        print("   ⚠️  No se proporcionó report.csv de Salesforce — se omite merge SF")
        return df_final

    sf_path = Path(archivo_sf)
    if not sf_path.exists():
        print(f"   ⚠️  Reporte SF no encontrado: {sf_path}")
        return df_final

    try:
        df_sf = pd.read_csv(sf_path, sep=';', dtype=str, encoding='utf-8')
    except UnicodeDecodeError:
        df_sf = pd.read_csv(sf_path, sep=';', dtype=str, encoding='latin-1')
    except Exception as e:
        print(f"   ⚠️  No se pudo leer {sf_path}: {e}")
        return df_final

    df_sf.columns = [c.strip().lstrip('\ufeff') for c in df_sf.columns]

    # Detectar columnas esperadas
    col_caso = None
    for c in ('Caso: Número del caso', 'Caso: Numero del caso',
              'CaseNumber', 'codcaso'):
        if c in df_sf.columns:
            col_caso = c
            break
    col_sn = None
    for c in ('Serial Number', 'serial_number', 'serial'):
        if c in df_sf.columns:
            col_sn = c
            break
    col_fecha = None
    for c in ('Fecha de finalización', 'Fecha de finalizacion',
              'fecha_cierre', 'CompletedDateTime'):
        if c in df_sf.columns:
            col_fecha = c
            break

    if not col_caso or not col_sn:
        print(f"   ⚠️  report.csv sin columnas esperadas "
              f"(caso={col_caso}, sn={col_sn}). Salteando.")
        return df_final

    print(f"   Usando columnas SF: caso='{col_caso}', sn='{col_sn}', "
          f"fecha='{col_fecha or 'N/A'}'")
    print(f"   Filas totales en report.csv: {len(df_sf)}")

    # Nos quedamos solo con filas que tienen codcaso Y serial
    df_sf_ok = df_sf[df_sf[col_caso].notna() &
                     df_sf[col_caso].astype(str).str.strip().ne('') &
                     df_sf[col_sn].notna() &
                     df_sf[col_sn].astype(str).str.strip().ne('')].copy()
    df_sf_ok[col_caso] = df_sf_ok[col_caso].astype(str).str.strip()
    df_sf_ok[col_sn] = df_sf_ok[col_sn].astype(str).str.strip()
    print(f"   Filas con codcaso + serial válidos: {len(df_sf_ok)}")

    # Si hay duplicados por codcaso, nos quedamos con el más reciente por fecha
    if col_fecha and col_fecha in df_sf_ok.columns:
        # Parsear fecha; si falla, queda NaT y no afecta el orden relativo
        df_sf_ok['_fecha_parsed'] = pd.to_datetime(
            df_sf_ok[col_fecha], errors='coerce', dayfirst=True)
        df_sf_ok = (df_sf_ok
                    .sort_values('_fecha_parsed', ascending=False,
                                 na_position='last')
                    .drop_duplicates(col_caso, keep='first')
                    .drop(columns=['_fecha_parsed']))
    else:
        df_sf_ok = df_sf_ok.drop_duplicates(col_caso, keep='first')

    print(f"   Casos únicos con SN en SF: {len(df_sf_ok)}")

    # Construir lookup codcaso → serial
    lookup = df_sf_ok.set_index(col_caso)[col_sn]

    # Aplicar solo donde Serial Number esté vacío
    mask_vacio = df_final['Serial Number'].isna() | \
                 (df_final['Serial Number'].astype(str).str.strip() == '')
    sin_sn_antes = mask_vacio.sum()

    codcaso_final_norm = df_final['codcaso'].astype(str).str.strip()
    df_final.loc[mask_vacio, 'Serial Number'] = (
        codcaso_final_norm[mask_vacio].map(lookup)
    )

    sin_sn_despues = (df_final['Serial Number'].isna() |
                      (df_final['Serial Number'].astype(str).str.strip() == '')).sum()
    completados = sin_sn_antes - sin_sn_despues

    print(f"   Sin SN antes del merge SF  : {sin_sn_antes}")
    print(f"   Resueltos por Salesforce   : {completados}")
    print(f"   Aún sin SN (revisión manual): {sin_sn_despues}")

    return df_final


# =========================
# ETAPA 2 — CRUCES Y LIMPIEZA
# =========================
def procesar(archivo_services, archivo_paf, archivo_expparque, archivo_sf, salida):

    print("📥 Leyendo archivos...")
    df_svc = pd.read_excel(archivo_services, dtype=str)

    # PAF (fuente primaria)
    paf_path = Path(archivo_paf)
    if paf_path.suffix.lower() in (".xlsx", ".xls"):
        df_paf = pd.read_excel(paf_path, dtype=str)
    else:
        df_paf = pd.read_csv(paf_path, dtype=str, encoding="utf-8-sig",
                             sep=None, engine='python')
    df_paf.columns = [c.strip().lstrip('\ufeff') for c in df_paf.columns]

    print(f"   Services: {len(df_svc)} filas")
    print(f"   PAF:      {len(df_paf)} filas")

    # ExpParque (fallback)
    df_exp = None
    if archivo_expparque and Path(archivo_expparque).exists():
        try:
            df_exp = pd.read_csv(archivo_expparque, dtype=str, encoding="latin-1",
                                 sep=",", on_bad_lines='skip')
            df_exp.columns = [c.strip().lstrip('\ufeff') for c in df_exp.columns]
            print(f"   ExpParque: {len(df_exp)} filas")
        except Exception as e:
            print(f"   ⚠️  No se pudo leer ExpParque: {e}")
            df_exp = None
    else:
        print(f"   ⚠️  ExpParque no encontrado: {archivo_expparque}")

    # PASO 0 — Filtrar casos cerrados (Services + Reinstalaciones)
    print("\n🔎 Filtrando casos cerrados / Services + Reinstalaciones + Altas...")
    df_svc = filtrar_services_cerrados(df_svc)

    # PASO 1 — Cruzar services con PAF por DNI normalizado
    print("\n🔗 Paso 1: Cruce con PAF (fuente primaria, por DNI)...")
    df_paf["dni_norm"] = normalizar_dni(df_paf["dni"])
    df_svc["ni_norm"]  = normalizar_dni(df_svc["numero_identificacion"])

    match_paf = df_svc['ni_norm'].isin(df_paf['dni_norm']).sum()
    print(f"   Match contra PAF: {match_paf}/{len(df_svc)}")

    #cols_paf = (df_paf[["dni_norm", "serial", "pod2d", "pod1d"]]
    cols_paf = (df_paf[["dni_norm", "serial", "pod_nac","pod28d","pod21d",'pod14d','pod7d','pod6d','pod5d','pod4d','pod3d','pod2d', 'pod1d']]
                .dropna(subset=["dni_norm"])
                .drop_duplicates("dni_norm", keep="first")
                .rename(columns={"serial": "Serial Number"}))

    df_final = df_svc.merge(
        cols_paf,
        left_on="ni_norm",
        right_on="dni_norm",
        how="left"
    ).drop(columns=["dni_norm"])

    con_paf = df_final["Serial Number"].notna().sum()
    sin_paf = df_final["Serial Number"].isna().sum()
    print(f"   Resueltos por PAF    : {con_paf}")
    print(f"   Sin SN tras PAF      : {sin_paf}")

    # PASO 2 — Fallback ExpParque para los que no se resolvieron por PAF
    if df_exp is not None and sin_paf > 0:
        print("\n🔗 Paso 2: Fallback ExpParque para los sin SN...")

        # Detectar columna de documento en ExpParque (numero_identificacion típicamente)
        col_doc = None
        for c in ("numero_identificacion", "dni", "documento", "nro_doc"):
            if c in df_exp.columns:
                col_doc = c
                break
        col_serial = None
        for c in ("serial_number", "Serial Number", "serial", "Serial"):
            if c in df_exp.columns:
                col_serial = c
                break

        if not col_doc or not col_serial:
            print(f"   ⚠️  ExpParque no tiene columnas esperadas "
                  f"(doc={col_doc}, serial={col_serial}). Salteando fallback.")
        else:
            print(f"   Usando columnas ExpParque: doc='{col_doc}', serial='{col_serial}'")
            df_exp["dni_norm_exp"] = normalizar_dni(df_exp[col_doc])
            lookup = (df_exp.dropna(subset=[col_serial])
                           .drop_duplicates("dni_norm_exp", keep="first")
                           .set_index("dni_norm_exp")[col_serial])

            mask_vacio = df_final["Serial Number"].isna()
            # Mapear por DNI normalizado
            df_final.loc[mask_vacio, "Serial Number"] = (
                df_final.loc[mask_vacio, "ni_norm"].map(lookup)
            )

            completados = (df_final.loc[mask_vacio, "Serial Number"].notna()).sum()
            restantes = df_final["Serial Number"].isna().sum()
            print(f"   Resueltos por ExpParque : {completados}")
            print(f"   Aún sin SN (no matchean): {restantes}")

    # Limpio columna auxiliar
    df_final = df_final.drop(columns=["ni_norm"], errors="ignore")

    # PASO 3 — Fallback Salesforce (report.csv) por codcaso
    print("\n🔗 Paso 3: Fallback Salesforce report.csv (por codcaso)...")
    df_final = aplicar_merge_salesforce(df_final, archivo_sf)

    # PASO 4 — Corregir Serial Number desde 'equipos' (solo CM)
    print("\n🔍 Paso 4: Corrigiendo Serial Number desde 'equipos' (solo CM)...")
    df_final = aplicar_serial_desde_equipos(df_final)

    # PASO 5 — Seleccionar columnas finales
    print("\n📋 Paso 5: Seleccionando columnas finales...")
    df_final = seleccionar_columnas_finales(df_final)

    # GUARDAR — dos hojas: 'Total' (detalle) + 'Resumen Supervisor' (pivot)
    Path(salida).parent.mkdir(parents=True, exist_ok=True)

    resumen = construir_resumen_supervisor(df_final)

    with pd.ExcelWriter(salida, engine='openpyxl') as writer:
        df_final.to_excel(writer, index=False, sheet_name="Total")
        if resumen is not None:
            resumen.to_excel(writer, index=False, sheet_name="Resumen Supervisor")
            print(f"   📊 Resumen Supervisor: "
                  f"{resumen['supervisor'].nunique()} supervisores, "
                  f"{resumen['tecnico'].nunique()} técnicos, "
                  f"{int(resumen['cantidad_ot'].sum())} OTs totales")

    print(f"\n✅ Guardado: {salida} — {len(df_final)} filas × {len(df_final.columns)} columnas")


# =========================
# MAIN
# =========================
def main():
    print("=" * 60)
    print("ETAPA 1 — Exportar Altas + Services + Reinstalaciones desde Cumplimiento")
    print("=" * 60)
    explotar_services()

    print("\n" + "=" * 60)
    print("ETAPA 2 — Cruzar con PAF + ExpParque + Salesforce")
    print("=" * 60)
    archivo_paf = detectar_paf()
    archivo_sf = detectar_salesforce()
    procesar(
        archivo_services  = ARCHIVO_INTERMEDIO,
        archivo_paf       = str(archivo_paf),
        archivo_expparque = str(EXPPARQUE_FILE) if EXPPARQUE_FILE.exists() else None,
        archivo_sf        = str(archivo_sf) if archivo_sf else None,
        salida            = ARCHIVO_FINAL,
    )

    print("\n🎉 Proceso completado.")


if __name__ == "__main__":
    main()
