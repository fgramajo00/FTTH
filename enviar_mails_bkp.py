"""
enviar_mails.py — Envía automáticamente los .eml generados por notificar_desfasados.py.

Usa Outlook COM (win32com) para abrir cada .eml y enviarlo sin intervención manual.
Outlook tiene que estar instalado y configurado con la cuenta de correo de Telecom.

Uso:
    python enviar_mails.py                    # envía los .eml de la última corrida
    python enviar_mails.py --carpeta <path>   # envía .eml de una carpeta específica
    python enviar_mails.py --dry-run          # simula el envío sin mandar nada

Requisito:
    pip install pywin32
"""

import argparse
import logging
import sys
import time
from datetime import datetime
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
DATOS_DIR  = Path(
    r"C:\Users\u178516\OneDrive - Telecom Argentina SA\Desktop\Dx\datos"
)
NOTIF_DIR  = DATOS_DIR / "notificaciones"
TRASH_DIR  = SCRIPT_DIR / "trash"

TRASH_DIR.mkdir(exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(
            TRASH_DIR / f"enviar_mails_{datetime.now():%Y%m%d_%H%M%S}.log",
            encoding="utf-8"
        )
    ]
)
log = logging.getLogger(__name__)


def ultima_carpeta_notificaciones() -> Path | None:
    """Devuelve la carpeta de notificaciones (todos los .eml están ahí)."""
    if not NOTIF_DIR.exists():
        return None
    return NOTIF_DIR


def enviar_eml_con_outlook(ruta_eml: Path, dry_run: bool = False) -> bool:
    """Parsea el .eml y lo envía via Outlook COM creando un MailItem nuevo."""
    try:
        import win32com.client
    except ImportError:
        log.error("Falta pywin32. Instalá con: pip install pywin32")
        sys.exit(1)

    import email as email_lib
    from email import policy

    # Parsear el .eml para extraer campos
    try:
        with ruta_eml.open("rb") as f:
            msg = email_lib.message_from_binary_file(f, policy=policy.default)
    except Exception as e:
        log.error(f"  No se pudo parsear {ruta_eml.name}: {e}")
        return False

    to_addr  = msg.get("To", "")
    cc_addr  = msg.get("Cc", "")
    subject  = msg.get("Subject", "(sin asunto)")

    # Extraer cuerpo HTML
    body_html = ""
    for part in msg.walk():
        if part.get_content_type() == "text/html":
            body_html = part.get_content()
            break
    if not body_html:
        body_html = str(msg.get_body())

    # Extraer adjuntos
    adjuntos = []
    for part in msg.iter_attachments():
        nombre = part.get_filename()
        datos  = part.get_payload(decode=True)
        if nombre and datos:
            # Guardar adjunto en temp
            tmp = Path(ruta_eml.parent) / f"_tmp_{nombre}"
            tmp.write_bytes(datos)
            adjuntos.append(tmp)

    if dry_run:
        log.info(f"  [DRY-RUN] {ruta_eml.name}")
        log.info(f"    To:      {to_addr}")
        log.info(f"    CC:      {cc_addr}")
        log.info(f"    Asunto:  {subject}")
        log.info(f"    Adjuntos:{len(adjuntos)}")
        for tmp in adjuntos:
            tmp.unlink(missing_ok=True)
        return True

    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)

        # Usar Recipients con tipo SMTP explícito para evitar
        # "Outlook no reconoce alguno de los nombres" con dominios externos
        def agregar_destinatario(mail_item, direccion, tipo=1):
            """tipo: 1=To, 2=CC, 3=BCC"""
            for addr in direccion.split(","):
                addr = addr.strip()
                if not addr:
                    continue
                r = mail_item.Recipients.Add(addr)
                r.Type = tipo
                try:
                    pa = r.PropertyAccessor
                    pa.SetProperty(
                        "http://schemas.microsoft.com/mapi/proptag/0x39FE001E",
                        addr
                    )
                except Exception:
                    pass

        agregar_destinatario(mail, to_addr, tipo=1)   # To
        if cc_addr:
            agregar_destinatario(mail, cc_addr, tipo=2)  # CC

        mail.Subject  = subject
        mail.HTMLBody = body_html

        for tmp in adjuntos:
            mail.Attachments.Add(str(tmp))

        if not mail.Recipients.ResolveAll():
            sin_resolver = []
            for i in range(1, mail.Recipients.Count + 1):
                r = mail.Recipients.Item(i)
                if not r.Resolved:
                    sin_resolver.append(r.Name)
            log.error(f"  Destinatarios sin resolver: {sin_resolver}")
            return False

        mail.Send()
        # Forzar sync inmediato con Exchange
        outlook.GetNamespace("MAPI").SendAndReceive(False)
        log.info(f"  ✅ Enviado: {ruta_eml.name} → {to_addr}")
        return True

    except Exception as e:
        log.error(f"  ❌ Error enviando {ruta_eml.name}: {e}")
        return False
    finally:
        # Limpiar adjuntos temporales
        for tmp in adjuntos:
            tmp.unlink(missing_ok=True)


def filtrar_emls_mas_recientes(emls: list[Path]) -> list[Path]:
    """De todos los .eml encontrados, devuelve solo el más reciente por supervisor.

    Los nombres tienen formato: mail_NOMBRE_SUPERVISOR_YYYYMMDD_HHMMSS.eml
    Agrupa por supervisor y se queda con el de mtime más reciente.
    """
    import re
    por_supervisor = {}
    for eml in emls:
        # Extraer nombre del supervisor (todo entre 'mail_' y el último _YYYYMMDD_HHMMSS)
        m = re.match(r"^mail_(.+?)_\d{8}_\d{6}\.eml$", eml.name)
        if m:
            supervisor = m.group(1)
        else:
            # Fallback: usar el nombre completo sin extensión
            supervisor = eml.stem

        # Quedarse con el más reciente por supervisor
        if supervisor not in por_supervisor or \
           eml.stat().st_mtime > por_supervisor[supervisor].stat().st_mtime:
            por_supervisor[supervisor] = eml

    return sorted(por_supervisor.values())


def mover_a_enviados(eml: Path, carpeta_base: Path) -> None:
    """Mueve el .eml enviado a una subcarpeta 'enviados/' para no reenviarlo."""
    enviados_dir = carpeta_base / "enviados"
    enviados_dir.mkdir(exist_ok=True)
    destino = enviados_dir / eml.name
    try:
        # Si ya existe en enviados (corrida con mismo timestamp), agregar sufijo
        if destino.exists():
            from datetime import datetime
            sufijo = datetime.now().strftime("_%H%M%S")
            destino = enviados_dir / f"{eml.stem}{sufijo}{eml.suffix}"
        eml.rename(destino)
        log.info(f"  Movido a: enviados/{destino.name}")
    except Exception as e:
        log.warning(f"  No se pudo mover {eml.name} a enviados/: {e}")


def main():
    parser = argparse.ArgumentParser(description="Envía los .eml de notificaciones")
    parser.add_argument("--carpeta", type=str, default=None,
                        help="Carpeta con los .eml (default: última corrida)")
    parser.add_argument("--dry-run", action="store_true",
                        help="Simula sin enviar")
    parser.add_argument("--timestamp", type=str, default=None,
                        help="Filtrar por timestamp (ej: 20260430_003054)")
    parser.add_argument("--todos", action="store_true",
                        help="Enviar TODOS los .eml encontrados (sin filtrar por más reciente)")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("Envío automático de mails de notificación")
    log.info("=" * 60)

    # Localizar .eml
    if args.carpeta:
        carpeta = Path(args.carpeta)
    else:
        carpeta = ultima_carpeta_notificaciones()

    if not carpeta or not carpeta.exists():
        log.error(f"No se encontró la carpeta de notificaciones: {carpeta}")
        sys.exit(1)

    # Buscar .eml — filtrar por timestamp si se especificó
    patron = f"mail_*{args.timestamp}*.eml" if args.timestamp else "mail_*.eml"
    emls_todos = sorted(carpeta.glob(patron))

    if not emls_todos:
        log.info(f"No hay .eml en {carpeta} con patrón '{patron}'")
        sys.exit(0)

    # ── FILTRO POR FECHA: solo .eml de las últimas 4 horas ───────────────────
    # Evita reenviar archivos viejos de corridas anteriores
    if not args.todos and not args.timestamp:
        import time as _time
        ahora = _time.time()
        ventana_seg = 4 * 3600  # 4 horas
        emls_recientes = [
            e for e in emls_todos
            if (ahora - e.stat().st_mtime) <= ventana_seg
        ]
        omitidos_viejos = len(emls_todos) - len(emls_recientes)
        if omitidos_viejos > 0:
            log.info(f"Ignorados {omitidos_viejos} .eml de más de 4 horas "
                     f"(corridas anteriores) — NO se reenvían")
        emls_todos = emls_recientes

    if not emls_todos:
        log.info("Sin .eml recientes para enviar (generados en las últimas 4 horas)")
        sys.exit(0)

    # Filtrar: solo el más reciente por supervisor
    if args.todos or args.timestamp:
        emls = emls_todos
    else:
        emls = filtrar_emls_mas_recientes(emls_todos)
        omitidos = len(emls_todos) - len(emls)
        if omitidos > 0:
            log.info(f"Omitidos {omitidos} .eml duplicados por supervisor")

    # ── FILTRO MVP: solo supervisor activo ────────────────────────────────────
    try:
        from pipeline_config import mvp_activo, mvp_supervisor
        if mvp_activo():
            sup = mvp_supervisor()
            if sup:
                sup_tag = sup.replace(" ", "_")
                antes = len(emls)
                emls = [
                    e for e in emls
                    if sup_tag.upper() in e.name.upper()
                ]
                log.info(f"[MVP] Filtro aplicado: {len(emls)}/{antes} .eml "
                         f"(supervisor='{sup}')")
                if len(emls) == 0:
                    log.warning("[MVP] Sin .eml para enviar tras el filtro")
                    sys.exit(0)
    except ImportError:
        pass

    log.info(f"A enviar: {len(emls)} archivos .eml:")
    for e in emls:
        log.info(f"  {e.name}")

    if args.dry_run:
        log.info("\n[DRY-RUN] No se enviará nada. Simulando...")

    enviados = 0
    errores  = 0

    for eml in emls:
        log.info(f"\nProcesando: {eml.name}")
        ok = enviar_eml_con_outlook(eml, dry_run=args.dry_run)
        if ok:
            enviados += 1
            # Mover a enviados/ después de envío exitoso (no en dry-run)
            if not args.dry_run:
                mover_a_enviados(eml, carpeta)
        else:
            errores += 1
        # Pausa entre envíos para no saturar el servidor de correo
        if not args.dry_run:
            time.sleep(2)

    log.info("=" * 60)
    log.info(f"Enviados: {enviados}  |  Errores: {errores}")
    log.info("=" * 60)


if __name__ == "__main__":
    main()
