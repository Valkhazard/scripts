"""
Recorre Agendar cita, Persona natural, Videoatención y Devoluciones.

No hay citas cuando aparece el aviso
"No se encontraron especialidades relacionadas según los filtros seleccionados."

Hay una posible cita solo si el campo Trámite (el select Servicios) queda
visible y con especialidades reales. El rótulo "Trámite" y el botón Siguiente
no cuentan: siguen en la página aunque el listado venga vacío.
"""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from typing import Literal

from playwright.sync_api import (
    Error as PlaywrightError,
    Page,
    TimeoutError as PlaywrightTimeout,
    sync_playwright,
)

URL = "https://agendamiento.dian.gov.co/"
MSJ_NoCita = (
    "No se encontraron especialidades relacionadas según los filtros seleccionados."
)
# Fragmento estable: el aviso a veces parte el texto y el rótulo completo no coincide.
MSJ_NoCita_CORTO = "No se encontraron especialidades"
TITULO_ALERTA = "POSIBLE CITA DISPONIBLE"
CUERPO_ALERTA = (
    "El campo Trámite tiene especialidades disponibles.\n"
    "Revisar la página de la DIAN."
)
_OPCION_VACIA = {"", "0", "-1", "null", "undefined"}
_OPCION_PLACEHOLDER = {
    "seleccione",
    "seleccionar",
    "seleccione...",
    "seleccione el trámite",
    "seleccione el tramite",
    "trámite",
    "tramite",
    "--",
    "-",
}
MENSAJE_TELEGRAM = (
    "*Posible cita disponible*\n\n"
    "Revisar la página de la DIAN."
)


class TextoNoEncontrado(Exception):
    pass


def log(msg: str) -> None:
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def click_por_texto(
    page: Page, textos: str | list[str], timeout: float = 20_000
) -> Page:
    """click en el 1er texto visible (parcial)."""
    limite = time.monotonic() + timeout / 1_000
    ultimo_error: Exception | None = None
    if isinstance(textos, str):
        textos = [textos]
    while time.monotonic() < limite:
        for frame in page.frames:
            for texto in textos:
                try:
                    locator = frame.get_by_text(texto, exact=False).filter(visible=True).first
                    if locator.is_visible():
                        paginas_antes = page.context.pages.copy()
                        locator.click(
                            timeout=max(1, int((limite - time.monotonic()) * 1_000))
                        )
                        paginas_nuevas = [
                            p for p in page.context.pages if p not in paginas_antes
                        ]
                        if paginas_nuevas:
                            page = paginas_nuevas[-1]
                            try:
                                page.wait_for_load_state(
                                    "domcontentloaded", timeout=10_000
                                )
                            except PlaywrightTimeout:
                                pass
                            log("El portal abrió una pestaña nueva; continuando en ella.")
                        log(f"test de {texto!r}")
                        return page
                except PlaywrightError as exc:
                    if frame.is_detached():
                        log("El portal retiró un frame durante la búsqueda; se reintentará.")
                        break
                    ultimo_error = exc
                except Exception as exc:
                    ultimo_error = exc
        page.wait_for_timeout(100)
    if ultimo_error is not None:
        raise ultimo_error
    raise TextoNoEncontrado(f"sin texto entre {textos!r}")


def esperar_y_click(page: Page, textos: list[str], timeout: float = 20_000) -> Page:
    """probar varios textos posibles."""
    try:
        return click_por_texto(page, textos, timeout=timeout)
    except Exception as exc:  # noqa: BLE001
        log(f"error en {textos!r}: {exc}")
        raise RuntimeError(f"Error del autoclick, revisar el {textos}") from exc


def click_etapa(
    page: Page, textos: list[str], etapa: str, timeout: float
) -> tuple[Page, bool]:
    try:
        return esperar_y_click(page, textos, timeout=timeout), True
    except RuntimeError as exc:
        if isinstance(exc.__cause__, TextoNoEncontrado):
            log(f"No se encontró {etapa}; el flujo quedó incompleto y se reintentará.")
            return page, False
        raise


def hay_modal_sin_especialidades(page: Page, timeout: float = 4_000) -> bool:
    limite = time.monotonic() + timeout / 1_000
    while True:
        for frame in page.frames:
            try:
                aviso = frame.get_by_text(MSJ_NoCita_CORTO, exact=False).filter(
                    visible=True
                ).first
                if aviso.is_visible():
                    return True
            except PlaywrightError:
                continue
        restante = limite - time.monotonic()
        if restante <= 0:
            return False
        page.wait_for_timeout(min(100, max(1, int(restante * 1_000))))


def _es_especialidad(texto: str, valor: str) -> bool:
    """Una opción real del select Trámite. El rótulo y los placeholders no cuentan."""
    texto_limpio = " ".join((texto or "").split()).strip()
    valor_limpio = (valor or "").strip()
    clave = texto_limpio.casefold().rstrip(".")
    if clave in _OPCION_PLACEHOLDER:
        return False
    if (
        "no se encontraron" in clave
        or "sin especialidad" in clave
        or clave.startswith("no hay")
        or "sin resultados" in clave
    ):
        return False
    if not texto_limpio and valor_limpio.casefold() in _OPCION_VACIA:
        return False
    return bool(texto_limpio) or valor_limpio.casefold() not in _OPCION_VACIA


def especialidades_de_tramite(page: Page) -> list[str]:
    """Especialidades del select visible nombre=Servicios. Vacío si el campo no está habilitado."""
    encontradas: list[str] = []
    vistos: set[str] = set()
    for frame in page.frames:
        selects = frame.locator('[nombre="Servicios"] select')
        try:
            total_selects = selects.count()
        except PlaywrightError:
            continue
        for indice in range(total_selects):
            select = selects.nth(indice)
            try:
                if not select.is_visible() or not select.is_enabled():
                    continue
                opciones = select.locator("option")
                total_opciones = opciones.count()
            except PlaywrightError:
                continue
            for j in range(total_opciones):
                opcion = opciones.nth(j)
                try:
                    texto = opcion.text_content() or ""
                    valor = opcion.get_attribute("value") or ""
                except PlaywrightError:
                    continue
                if not _es_especialidad(texto, valor):
                    continue
                nombre = " ".join(texto.split()).strip() or valor.strip()
                if nombre not in vistos:
                    vistos.add(nombre)
                    encontradas.append(nombre)
    return encontradas


def esperar_resultado(
    page: Page, timeout_ms: int
) -> Literal["tramite", "sin_especialidades", "indeterminado"]:
    """El aviso de sin especialidades gana. Trámite solo cuenta si el select trae opciones."""
    limite = time.monotonic() + timeout_ms / 1_000
    candidato_desde: float | None = None
    while True:
        if hay_modal_sin_especialidades(page, timeout=0):
            return "sin_especialidades"

        especialidades = especialidades_de_tramite(page)
        if especialidades:
            if candidato_desde is None:
                candidato_desde = time.monotonic()
                log(
                    "El campo Trámite muestra: "
                    + ", ".join(especialidades[:5])
                    + ". Confirmando que no aparezca el aviso de sin citas…"
                )
            elif time.monotonic() - candidato_desde >= 1.5:
                if hay_modal_sin_especialidades(page, timeout=0):
                    return "sin_especialidades"
                if especialidades_de_tramite(page):
                    return "tramite"
        else:
            candidato_desde = None

        restante = limite - time.monotonic()
        if restante <= 0:
            return "indeterminado"
        page.wait_for_timeout(min(200, max(1, int(restante * 1_000))))


def aceptar_modal(page: Page) -> None:
    """El Aceptar del portal es un div, no un button. Hay copias ocultas en otros modales."""
    cliqueado = False
    for frame in page.frames:
        boton = frame.locator('[nombre="btnAceptar"]').filter(visible=True).first
        try:
            if boton.is_visible():
                boton.click()
                cliqueado = True
                break
        except PlaywrightError:
            continue
    if not cliqueado:
        page.get_by_text("Aceptar", exact=True).filter(visible=True).first.click()
    log("Modal: Aceptar")
    try:
        page.get_by_text(MSJ_NoCita_CORTO, exact=False).first.wait_for(
            state="hidden", timeout=10_000
        )
    except PlaywrightTimeout:
        pass


def _beeps_persistentes(segundos: int = 20) -> None:
    """ttesteando sonidito en 2do plano."""
    fin = time.time() + segundos
    try:
        import winsound

        while time.time() < fin:
            winsound.Beep(1200, 350)
            time.sleep(0.12)
            winsound.Beep(900, 350)
            time.sleep(0.25)
    except Exception:  # noqa: BLE001
        while time.time() < fin:
            print("\a", end="", flush=True)
            time.sleep(0.5)


def _toast_windows(titulo: str, cuerpo: str) -> None:
    """n oti de toast de Windows en kla bandeja o en el cosito de notis."""
    # Escapar comillas simples para PowerShell
    t = titulo.replace("'", "''")
    c = cuerpo.replace("'", "''").replace("\n", " ")
    script = f"""
    [Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] | Out-Null
    $template = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent(
        [Windows.UI.Notifications.ToastTemplateType]::ToastText02
    )
    $text = $template.GetElementsByTagName('text')
    $text.Item(0).AppendChild($template.CreateTextNode('{t}')) | Out-Null
    $text.Item(1).AppendChild($template.CreateTextNode('{c}')) | Out-Null
    $toast = [Windows.UI.Notifications.ToastNotification]::new($template)
    [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier('DIAN Citas').Show($toast)
    """
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", script],
            check=False,
            capture_output=True,
            timeout=15,
        )
    except Exception as exc:  # noqa: BLE001
        log(f"Toast no disponible: {exc}")


def _mensaje_siempre_al_frente(titulo: str, cuerpo: str) -> None:
    """
    Cuadro de  modal de Windows que siempre este encima.
    Nota para despuiés: arreglar apara que se qwuede estatico hasta que se de en ACEPTAR
    """
    MB_OK = 0x0
    MB_ICONWARNING = 0x30
    MB_TOPMOST = 0x40000
    MB_SETFOREGROUND = 0x10000
    ctypes.windll.user32.MessageBoxW(
        0,
        cuerpo,
        titulo,
        MB_OK | MB_ICONWARNING | MB_TOPMOST | MB_SETFOREGROUND,
    )


def enviar_telegram(token: str, chat_id: str, texto: str) -> bool:
    """enviar el msj por el bot de la API, deberia devolver true si tele esta ok"""
    url = f"https://api.telegram.org/bot{token}/sendMessage"
    payload = urllib.parse.urlencode(
        {
            "chat_id": chat_id,
            "text": texto,
            "parse_mode": "Markdown",
            "disable_web_page_preview": "true",
        }
    ).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=payload,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        if data.get("ok"):
            log("Telegram: mensaje enviado.")
            return True
        log(f"Telegram: respuesta inesperada: {data}")
        return False
    except urllib.error.HTTPError as exc:
        detalle = exc.read().decode("utf-8", errors="replace")
        log(f"Telegram HTTP {exc.code}: {detalle}")
        return False
    except Exception as exc:  # tratando de arreglar el error noqa: BLE001
        log(f"Telegram error: {exc}")
        return False


def notificar_disponible(
    page: Page | None = None,
    telegram_token: str | None = None,
    telegram_chat_id: str | None = None,
) -> None:
    """
    todo esto pasa si el bot de telegram esta melo
    """
    log("=" * 60)
    log("Posible cita disponible; revisar la página de la DIAN.")
    log("=" * 60)

    threading.Thread(target=_beeps_persistentes, args=(20,), daemon=True).start()

    if telegram_token and telegram_chat_id:
        enviar_telegram(telegram_token, telegram_chat_id, MENSAJE_TELEGRAM)
    else: #para que no se caiga el flujo si no esta configurado ya que soy un tonto y se me olvida aveces ponerlo en el env
        log("Telegram no configurado (falta TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID).")

    if page is not None:
        try:
            page.bring_to_front()
        except Exception:  #otra vez me salke ese hp error BLE011
            pass

    _toast_windows(TITULO_ALERTA, CUERPO_ALERTA)
    _mensaje_siempre_al_frente(TITULO_ALERTA, CUERPO_ALERTA)


def ir_hasta_devoluciones(page: Page) -> tuple[Page, bool]:
    page.goto(URL, wait_until="domcontentloaded", timeout=60_000)
    page.wait_for_timeout(2_000)

    page, encontrado = click_etapa(page, ["Agendar cita"], "Agendar cita", 30_000)
    if not encontrado:
        return page, False
    page.wait_for_timeout(1_500)

    page, encontrado = click_etapa(
        page, ["Persona Natural", "Natural"], "Persona Natural", 20_000
    )
    if not encontrado:
        return page, False
    page.wait_for_timeout(1_200)

    page, encontrado = click_etapa(
        page,
        ["Videoatención", "Videoatencion", "Video atención", "Video atencion"],
        "Videoatención",
        20_000,
    )
    if not encontrado:
        return page, False
    page.wait_for_timeout(1_200)

    if hay_modal_sin_especialidades(page, timeout=1_000):
        log("Apareció el aviso de sin especialidades; no hay citas en este paso.")
        return page, True

    page, encontrado = click_etapa(
        page, ["Devoluciones.", "Devoluciones"], "Devoluciones", 20_000
    )
    if not encontrado:
        if hay_modal_sin_especialidades(page, timeout=2_000):
            log("Apareció el aviso de sin especialidades al buscar Devoluciones.")
            return page, True
        return page, False
    page.wait_for_timeout(800)
    return page, True


def reintentar_devoluciones(page: Page) -> tuple[Page, bool]:
    """Reinicia la navegación desde el portal y empieza por Agendar cita."""
    log("Reiniciando el flujo desde 'Agendar cita'.")
    return ir_hasta_devoluciones(page)


def bucle_monitor(
    espera_segundos: int,
    max_intentos: int | None,
    headless: bool,
    telegram_token: str | None,
    telegram_chat_id: str | None,
) -> None: #en caso tal de que se use chromium, creo que es mejor chrome. test 1
    with sync_playwright() as p:
        browser = p.chromium.launch(
            channel="chrome",
            headless=headless,
            args=["--start-maximized"],
        )
        context = browser.new_context(viewport={"width": 1280, "height": 900})
        page = context.new_page()

        log("Abriendo portal DIAN…")
        page, ruta_confirmada = ir_hasta_devoluciones(page)

        intento = 0
        while True:
            intento += 1
            log(f"Comprobando {intento}…")

            resultado = esperar_resultado(page, espera_segundos * 1_000)
            if resultado == "tramite" and hay_modal_sin_especialidades(page, timeout=0):
                resultado = "sin_especialidades"

            if resultado == "tramite":
                log(
                    "El campo Trámite tiene especialidades; se detiene el ciclo "
                    "sin reiniciar el flujo."
                )
                notificar_disponible(
                    page,
                    telegram_token=telegram_token,
                    telegram_chat_id=telegram_chat_id,
                )
                log("Alerta enviada; presiona Enter para cerrar el script sin reiniciar el flujo.")
                try:
                    input()
                except EOFError:
                    time.sleep(300)
                break
            elif resultado == "sin_especialidades":
                log("aparecio el banner, no hay citas")
                aceptar_modal(page)
                log(f"Esperando {espera_segundos}s antes de volver a comprobar…")
                time.sleep(espera_segundos)
                page, ruta_confirmada = reintentar_devoluciones(page)
            else:
                if not ruta_confirmada:
                    log(
                        "El flujo aún no se confirma; se conservará la página actual "
                        "y se seguirá comprobando sin reiniciar."
                    )
                else:
                    log(
                        "Aún no hay una señal; se seguirá observando esta página "
                        "sin reiniciar el flujo."
                    )

            if max_intentos is not None and intento >= max_intentos:
                log(f"Max de intentos superado ap que no nos baneen xd {max_intentos}.")
                break

        browser.close()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Dispo de videoatecion"
    )
    parser.add_argument(
        "--espera",
        type=int,
        default=5,
        help="segundos de espera entre comprobaciones (mínimo 5)"
    )
    parser.add_argument(
        "--max-intentos",
        type=int,
        default=None,
        help="limt de comprobaciones por si las moscas"
    )
    parser.add_argument(
        "--headless",
        action="store_true",
        help="test para ventana invisible"
    )
    parser.add_argument(
        "--telegram-token",
        default=os.environ.get("TELEGRAM_BOT_TOKEN", ""),
        help="Poner ene ta linea el token del bot, linea 361"
    )
    parser.add_argument(
        "--telegram-chat-id",
        default=os.environ.get("TELEGRAM_CHAT_ID", ""),
        help="aqui va el chat_id del bot, RECORDar que se llama getcitasTest_bot"
    )
    parser.add_argument(
        "--telegram-test",
        action="store_true",
        help="test de prueba a telegram y sale.",
    )
    parser.add_argument(
        "--alerta-test",
        action="store_true",
        help="prueba de los pitidos y msj de telegram"
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    token = (args.telegram_token or "").strip() or None
    chat_id = (args.telegram_chat_id or "").strip() or None

    if args.telegram_test:
        if not token or not chat_id:
            log(
                "Falta configurar Telegram, bobo mk. Linea 384, tengo que hacer eso con botFatrher a ver si funciona"
            )
            return 1
        ok = enviar_telegram(
            token,
            chat_id,
            " mesanje de prueba para ver si el bot esta bbien config"
        )
        return 0 if ok else 1

    if args.alerta_test:
        telegram_ok = True
        if token and chat_id:
            telegram_ok = enviar_telegram(
                token,
                chat_id,
                "Prueba de sonido y Telegram. No es una alerta de cita.",
            )
        else:
            log("Telegram no configurado; se probará solo el sonido.")
        _beeps_persistentes(segundos=4)
        return 0 if telegram_ok else 1

    if token and chat_id:
        log("Telegram check: ya esta configurado, linea 395")#tengo que poner opcion de hacerlo por el pc si me da pereza configurar el bot de telegram
    else:
        log(
            "Telegram NO configurado. Solo avisos en PC"
        )

    log(
        "aqui ya empezamos con el monitor de la web de la Dian"
    )
    try:
        bucle_monitor(
            espera_segundos=max(5, args.espera),
            max_intentos=args.max_intentos,
            headless=args.headless,
            telegram_token=token,
            telegram_chat_id=chat_id,
        )
    except KeyboardInterrupt:
        log("se paro el script")
        return 130
    except Exception as exc:  # noqa: BLE001
        log(f"Error: {exc}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
