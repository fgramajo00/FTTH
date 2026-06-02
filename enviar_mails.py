"""
enviar_mails.py — Envío via Outlook COM (sale desde @teco.com.ar)

Lee los .eml generados por notificar_desfasados.py y los envía usando
Outlook COM. El mail sale desde tu cuenta corporativa, sin filtros
anti-spam externos.

Filtros aplicados (en orden):
  1. Fecha del archivo: solo los del día actual (por NOMBRE del archivo)
  2. MVP: si está activo, solo el del supervisor configurado
  3. Único por supervisor: el más reciente si hay duplicados

Requisitos:
  - Outlook instalado y abierto con la cuenta @teco.com.ar
  - pip install pywin32

Uso:
    venv\\Scripts\\python enviar_mails.py
    venv\\Scripts\\python enviar_mails.py --dry-run
    venv\\Scripts\\python enviar_mails.py --carpeta <path>
    venv\\Scripts\\python enviar_mails.py --todos        (sin filtro fecha)
    venv\\Scripts\\python enviar_mails.py --hoy-y-ayer   (ventana 48h)
"""

import argparse
import email as email_lib
import json
import logging
import re
import sys
import time
from datetime import datetime, timedelta
from email import policy
from pathlib import Path

# ========= PATHS =========
SCRIPT_DIR  = Path(__file__).resolve().parent
CONFIG_FILE = Path(r"C:\Dx_db\config.json")
DATOS_DIR   = Path(
    r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos"
)
NOTIF_DIR   = DATOS_DIR / "notificaciones"
ENVIADOS_DIR = NOTIF_DIR / "enviados"
TRASH_DIR   = SCRIPT_DIR / "trash"
TRASH_DIR.mkdir(exist_ok=True)

# ========= LOGGING =========
log_file = TRASH_DIR / f"enviar_mails_{datetime.now():%Y%m%d_%H%M%S}.log"
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(log_file, encoding="utf-8"),
    ]
)
log = logging.getLogger(__name__)


# ========= CONFIG =========
def cargar_config() -> dict:
    if not CONFIG_FILE.exists():
        return {}
    try:
        with CONFIG_FILE.open(encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def filtro_mvp_activo(config: dict):
    mvp = config.get("mvp", {})
    if not mvp.get("activo"):
        return False, ""
    sup = mvp.get("supervisor", "").strip().upper()
    return bool(sup), sup


# ========= FECHA / SUPERVISOR DESDE NOMBRE DE ARCHIVO =========
RE_FECHA_ARCHIVO = re.compile(r"_(\d{8})_(\d{6})\.eml$")
RE_SUPERVISOR = re.compile(r"^mail_(.+?)_\d{8}_\d{6}\.eml$")


def fecha_del_archivo(eml: Path):
    m = RE_FECHA_ARCHIVO.search(eml.name)
    if not m:
        return None
    try:
        return datetime.strptime(m.group(1) + m.group(2), "%Y%m%d%H%M%S")
    except ValueError:
        return None


def supervisor_del_archivo(eml: Path) -> str:
    m = RE_SUPERVISOR.match(eml.name)
    return m.group(1).replace("_", " ").strip().upper() if m else ""


def es_de_hoy(eml: Path) -> bool:
    f = fecha_del_archivo(eml)
    return bool(f and f.date() == datetime.now().date())


def dentro_de_ventana_horas(eml: Path, horas: int) -> bool:
    f = fecha_del_archivo(eml)
    if not f:
        return False
    return (datetime.now() - f) <= timedelta(hours=horas)


# ========= FILTROS =========
def aplicar_filtros(emls, config, todos, hoy_y_ayer):
    """Aplica filtros en orden: fecha → MVP → único por supervisor."""

    # 1. Filtro por fecha (POR NOMBRE DE ARCHIVO)
    if todos:
        log.info("Sin filtro de fecha (--todos)")
        candidatos = list(emls)
    elif hoy_y_ayer:
        candidatos = [e for e in emls if dentro_de_ventana_horas(e, 48)]
        log.info(f"Filtro fecha 48h: {len(candidatos)}/{len(emls)}")
    else:
        candidatos = [e for e in emls if es_de_hoy(e)]
        log.info(f"Filtro fecha HOY: {len(candidatos)}/{len(emls)} "
                 f"({len(emls)-len(candidatos)} descartados por nombre de archivo)")

    if not candidatos:
        return []

    # 2. Filtro MVP
    mvp_activo, sup_mvp = filtro_mvp_activo(config)
    if mvp_activo:
        antes = len(candidatos)
        candidatos = [e for e in candidatos
                      if supervisor_del_archivo(e) == sup_mvp]
        log.info(f"Filtro MVP ('{sup_mvp}'): {len(candidatos)}/{antes}")

    if not candidatos:
        return []

    # 3. Único por supervisor (el más reciente)
    por_sup = {}
    for e in candidatos:
        sup = supervisor_del_archivo(e) or e.stem
        f = fecha_del_archivo(e)
        if sup not in por_sup:
            por_sup[sup] = e
        else:
            f_actual = fecha_del_archivo(por_sup[sup])
            if f and f_actual and f > f_actual:
                por_sup[sup] = e

    if len(por_sup) < len(candidatos):
        log.info(f"Dedupe: {len(por_sup)}/{len(candidatos)} (más recientes)")

    return sorted(por_sup.values())


# ========= ENVÍO POR OUTLOOK COM =========
def enviar_eml_outlook(eml_path: Path, dry_run: bool = False) -> bool:
    """Lee un .eml y lo envía via Outlook COM creando un MailItem nuevo.

    El mail sale desde la cuenta default de Outlook (@teco.com.ar).
    No queda nada en cola interna: SendAndReceive fuerza sync inmediato.
    """
    try:
        import win32com.client
    except ImportError:
        log.error("Falta pywin32. Instalá con: pip install pywin32")
        return False

    # Parsear el .eml
    try:
        with eml_path.open("rb") as f:
            msg = email_lib.message_from_binary_file(f, policy=policy.default)
    except Exception as e:
        log.error(f"  No se pudo parsear {eml_path.name}: {e}")
        return False

    to_addr = msg.get("To", "")
    cc_addr = msg.get("Cc", "")
    subject = msg.get("Subject", "(sin asunto)")

    # Extraer cuerpo HTML
    body_html = ""
    for part in msg.walk():
        if part.get_content_type() == "text/html":
            body_html = part.get_content()
            break
    if not body_html:
        body_obj = msg.get_body()
        body_html = str(body_obj) if body_obj else ""

    # Extraer adjuntos a archivos temporales
    adjuntos_tmp = []
    for part in msg.iter_attachments():
        nombre = part.get_filename()
        datos = part.get_payload(decode=True)
        if nombre and datos:
            tmp = eml_path.parent / f"_tmp_{nombre}"
            tmp.write_bytes(datos)
            adjuntos_tmp.append(tmp)

    if dry_run:
        log.info(f"  [DRY-RUN] {eml_path.name}")
        log.info(f"    To: {to_addr}")
        log.info(f"    CC: {cc_addr}")
        log.info(f"    Asunto: {subject}")
        log.info(f"    Adjuntos: {len(adjuntos_tmp)}")
        for t in adjuntos_tmp:
            t.unlink(missing_ok=True)
        return True

    # Enviar via Outlook COM
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # 0 = olMailItem

        def agregar_destinatario(mail_item, direccion: str, tipo: int):
            """tipo: 1=To, 2=CC, 3=BCC"""
            for addr in direccion.split(","):
                addr = addr.strip()
                if not addr or "@" not in addr:
                    continue
                r = mail_item.Recipients.Add(addr)
                r.Type = tipo
                # Forzar SMTP para dominios externos
                try:
                    pa = r.PropertyAccessor
                    pa.SetProperty(
                        "http://schemas.microsoft.com/mapi/proptag/0x39FE001E",
                        addr
                    )
                except Exception:
                    pass

        agregar_destinatario(mail, to_addr, tipo=1)
        if cc_addr:
            agregar_destinatario(mail, cc_addr, tipo=2)

        mail.Subject = subject
        mail.HTMLBody = body_html

        for t in adjuntos_tmp:
            mail.Attachments.Add(str(t))

        if not mail.Recipients.ResolveAll():
            sin_resolver = []
            for i in range(1, mail.Recipients.Count + 1):
                r = mail.Recipients.Item(i)
                if not r.Resolved:
                    sin_resolver.append(r.Name)
            log.error(f"  Destinatarios sin resolver: {sin_resolver}")
            return False

        mail.Send()
        # Forzar sync inmediato — clave para que NO quede en cola interna
        try:
            outlook.GetNamespace("MAPI").SendAndReceive(False)
        except Exception:
            pass

        log.info(f"  ✅ Enviado: {eml_path.name}")
        log.info(f"     → {to_addr}")
        if cc_addr:
            log.info(f"     CC: {cc_addr}")
        return True

    except Exception as e:
        log.error(f"  ❌ Error enviando {eml_path.name}: {e}")
        return False
    finally:
        # Limpiar adjuntos temporales
        for t in adjuntos_tmp:
            t.unlink(missing_ok=True)


def mover_a_enviados(eml: Path) -> None:
    ENVIADOS_DIR.mkdir(exist_ok=True)
    destino = ENVIADOS_DIR / eml.name
    if destino.exists():
        sufijo = datetime.now().strftime("_%H%M%S")
        destino = ENVIADOS_DIR / f"{eml.stem}{sufijo}{eml.suffix}"
    try:
        eml.rename(destino)
        log.info(f"     movido a enviados/{destino.name}")
    except Exception as e:
        log.warning(f"     no se pudo mover: {e}")


# ========= MAIN =========
def main():
    parser = argparse.ArgumentParser(
        description="Envía .eml de notificaciones via Outlook COM"
    )
    parser.add_argument("--carpeta", type=str, default=None)
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--todos", action="store_true",
                        help="Sin filtro de fecha")
    parser.add_argument("--hoy-y-ayer", action="store_true",
                        help="Ventana 48h en vez de solo hoy")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("Envío de mails via Outlook COM")
    log.info(f"Fecha hoy: {datetime.now():%d/%m/%Y %H:%M}")
    log.info("=" * 60)

    config = cargar_config()
    mvp_activo, sup_mvp = filtro_mvp_activo(config)
    if mvp_activo:
        log.info(f"MVP activo → supervisor: '{sup_mvp}'")

    # Verificar que Outlook está disponible
    try:
        import win32com.client
        outlook = win32com.client.Dispatch("Outlook.Application")
        ns = outlook.GetNamespace("MAPI")
        cuenta = ns.CurrentUser.Name
        log.info(f"Outlook conectado como: {cuenta}")
    except Exception as e:
        log.error(f"No se pudo conectar con Outlook: {e}")
        log.error("Verificá que Outlook esté instalado y abierto.")
        sys.exit(1)

    carpeta = Path(args.carpeta) if args.carpeta else NOTIF_DIR
    if not carpeta.exists():
        log.error(f"No existe carpeta: {carpeta}")
        sys.exit(1)

    emls_todos = sorted(carpeta.glob("mail_*.eml"))
    log.info(f"Archivos en carpeta: {len(emls_todos)}")
    for e in emls_todos:
        f = fecha_del_archivo(e)
        sup = supervisor_del_archivo(e)
        marca = "HOY" if (f and f.date() == datetime.now().date()) else \
                (f.strftime("%d/%m") if f else "?")
        log.info(f"  [{marca}] {e.name} (sup={sup})")

    if not emls_todos:
        log.info("Nada para enviar.")
        sys.exit(0)

    log.info("")
    emls = aplicar_filtros(emls_todos, config, args.todos, args.hoy_y_ayer)

    if not emls:
        log.info("Nada para enviar después de los filtros.")
        sys.exit(0)

    log.info("")
    log.info(f"A enviar: {len(emls)} archivo(s)")
    for e in emls:
        log.info(f"  → {e.name}")

    if args.dry_run:
        log.info("")
        log.info("*** DRY-RUN ***")

    log.info("")
    enviados = errores = 0
    for eml in emls:
        log.info("")
        log.info(f"Procesando: {eml.name}")
        ok = enviar_eml_outlook(eml, dry_run=args.dry_run)
        if ok:
            enviados += 1
            if not args.dry_run:
                mover_a_enviados(eml)
        else:
            errores += 1

        if not args.dry_run:
            time.sleep(2)  # pausa entre envíos para no saturar Outlook

    log.info("")
    log.info("=" * 60)
    log.info(f"Enviados: {enviados} | Errores: {errores}")
    log.info(f"Log: {log_file}")
    log.info("=" * 60)


if __name__ == "__main__":
    main()
