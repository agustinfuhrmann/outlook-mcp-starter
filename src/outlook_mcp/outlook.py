"""Outlook (Microsoft 365 / UPV) con Chromium sin pantalla y sesion en Secret Manager.

Flujo:
- `iniciar` abre outlook.cloud.microsoft, entra con el usuario y la contrasena de Secret Manager,
  devuelve el numero de Authenticator para aprobarlo en el movil y, con `continuar=True`, espera la
  aprobacion, marca «Mantener la sesion iniciada» y guarda el `storage_state` (solo dominios de
  Microsoft, empaquetado) como nueva version de un secreto.
- Las demas operaciones cargan ese secreto en un contexto nuevo (el contenedor no tiene estado:
  nada se escribe en disco) y llaman a la API interna de OWA con `fetch` desde la pagina.
- La web nueva (outlook.cloud.microsoft) autentica cada peticion a `/owa/service.svc` con
  `Authorization: Bearer` (token MSAL) y `x-anchormailbox`. Se capturan esas cabeceras de las
  peticiones de la propia pagina al cargar la bandeja y se reutilizan en el `fetch`.

El cerrojo de contrasena rechazada vive en Secret Manager (persistente aunque el contenedor se
reinicie).
"""

from __future__ import annotations

import asyncio
import contextlib
import logging
import re
import sys
import time
from collections.abc import Awaitable, Callable
from datetime import datetime
from typing import Any, Final
from urllib.parse import urlparse

from outlook_mcp import outlook_correo as correo
from outlook_mcp.drive import Adjunto
from outlook_mcp.outlook_correo import InfoAdjunto
from outlook_mcp.outlook_sesion import (
    LIBRE,
    URL_BANDEJA,
    URL_OUTLOOK,
    Acceso,
    ConfigOutlook,
    OutlookBloqueado,
    OutlookError,
    SecretoFaltante,
    SesionCaducada,
    desempaquetar_estado,
    empaquetar_estado,
    es_bandeja,
    es_host_navegable,
    es_login,
)
from outlook_mcp.red import url_publica
from outlook_mcp.secretos import Secretos

log = logging.getLogger("outlook_mcp.outlook")
if not log.handlers:
    _h = logging.StreamHandler(sys.stderr)
    _h.setFormatter(logging.Formatter("%(levelname)s outlook: %(message)s"))
    log.addHandler(_h)
    log.setLevel(logging.WARNING)
    log.propagate = False

# Chrome de escritorio (Windows): Outlook bloquea el user-agent por defecto de HeadlessChrome.
USER_AGENT: Final = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36"
)
ARGS_NAVEGADOR: Final = (
    "--no-sandbox",
    "--disable-dev-shm-usage",
    "--disable-gpu",
    "--disable-blink-features=AutomationControlled",
)
JS_SIN_HUELLA: Final = "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
REFRESCO_S: Final = 6 * 3600  # cada cuanto se renueva la sesion guardada (cookies rotadas)
ESPERA_INICIO_S: Final = 45.0
TIMEOUT_VERIFICAR_S: Final = 90.0  # comprobacion de lectura de iniciar_outlook
ESPERA_FORZAR_S: Final = 30.0  # tras navegar a /mail/inbox
ESPERA_CONTINUAR_S: Final = 60.0

MAX_PETICIONES_LOG: Final = 40
ESPERA_DIAGNOSTICO_S: Final = 3.0
TIMEOUT_TOOL_S: Final = 90.0  # tope total por operacion de correo
ESPERA_CARGA_S: Final = 12.0
ESPERA_CABECERAS_S: Final = 10.0
TIMEOUT_FETCH_MS: Final = 45_000
TIMEOUT_PETICION_S: Final = 270.0  # margen bajo el limite de 300 s de Cloud Run
TIMEOUT_CALENTAR_S: Final = 90.0
MAX_COLA: Final = 4  # peticiones esperando al navegador; mas = error claro
TIMEOUT_ADJUNTO_MS: Final = 60_000
CABECERAS_OWA: Final = (
    "authorization",
    "x-anchormailbox",
    "x-owa-sessionid",
    "x-tenantid",
    "x-client-version",
    "x-req-source",
    "prefer",
)

_JS_SERVICIO: Final = """async ([accion, cuerpo, cab, limite]) => {
  if (!cab || !cab.authorization) return {estado: 0, texto: ''};
  const ctl = new AbortController();
  const t = setTimeout(() => ctl.abort(), limite);
  try {
    const texto = JSON.stringify(cuerpo);
    const h = Object.assign({}, cab, {'content-type': 'application/json; charset=utf-8',
      'action': accion});
    if (texto.length < 3000 && accion !== 'UpdateItem')
      h['x-owa-urlpostdata'] = encodeURIComponent(texto);
    const r = await fetch('/owa/service.svc?action=' + accion + '&app=Mail',
      {method: 'POST', credentials: 'include', headers: h, body: texto, signal: ctl.signal});
    return {estado: r.status, texto: await r.text()};
  } catch (e) {
    return {estado: -1, texto: String((e && e.name) || e)};
  } finally { clearTimeout(t); }
}"""


class _PaginaPW:
    """Adaptador de una pagina de Playwright al protocolo `PaginaLogin`."""

    def __init__(self, pagina: Any, listo: Callable[[], bool]) -> None:  # noqa: ANN401
        self._p = pagina
        self._listo = listo

    async def url(self) -> str:
        return str(self._p.url)

    async def visible(self, selector: str) -> bool:
        try:
            return bool(await self._p.locator(selector).first.is_visible())
        except Exception:  # noqa: BLE001 - pagina navegando
            return False

    async def texto(self, selector: str) -> str:
        return str(await self._p.locator(selector).first.inner_text(timeout=3000))

    async def rellenar(self, selector: str, valor: str) -> None:
        await self._p.locator(selector).first.fill(valor, timeout=8000)

    async def pulsar(self, selector: str) -> None:
        await self._p.locator(selector).first.click(timeout=8000)

    async def pausa(self, segundos: float) -> None:
        await asyncio.sleep(segundos)

    async def sesion_lista(self) -> bool:
        return bool(self._listo())

    async def forzar_bandeja(self) -> None:
        with contextlib.suppress(Exception):
            await self._p.goto(URL_BANDEJA, wait_until="domcontentloaded", timeout=12_000)


class Outlook:
    def __init__(self, secretos: Secretos, config: ConfigOutlook | None = None) -> None:
        self._secretos = secretos
        self.config = config or ConfigOutlook()
        self._pw: Any = None
        self._browser: Any = None
        self._ctx: Any = None
        self._pagina: Any = None
        self._acceso: Acceso | None = None
        self._lock = asyncio.Lock()
        self._calentamiento: asyncio.Task[None] | None = None
        self._en_cola = 0
        self._guardada_en = 0.0
        self._cerrojo_memoria: str | None = None
        self._cabeceras: dict[str, str] = {}
        self._vistas: dict[tuple[str, str, str], int | None] = {}
        self._cab_vistas: set[str] = set()
        self._bloqueadas: dict[str, int] = {}
        self._gal_id: str | None = None
        self._cerrar_al_conectar = True

    # --- Navegador ------------------------------------------------------------------------
    async def _lanzar(self, estado: dict[str, Any] | None) -> None:
        await self.cerrar()
        from playwright.async_api import async_playwright  # type: ignore[import-not-found]

        self._pw = await async_playwright().start()
        try:  # channel=chromium: el modo headless moderno sin huella de HeadlessChrome
            self._browser = await self._pw.chromium.launch(
                channel="chromium", args=list(ARGS_NAVEGADOR)
            )
        except Exception:  # noqa: BLE001
            self._browser = await self._pw.chromium.launch(args=list(ARGS_NAVEGADOR))
        self._ctx = await self._browser.new_context(
            viewport={"width": 1280, "height": 900},
            locale="es-ES",
            timezone_id="Europe/Madrid",
            accept_downloads=False,
            user_agent=USER_AGENT,
            storage_state=estado,
        )

        async def filtro(ruta: Any) -> None:  # noqa: ANN401
            r = ruta.request
            destino = urlparse(r.url).hostname or ""
            navega = r.is_navigation_request() and r.frame.parent_frame is None
            if url_publica(r.url) and (not navega or es_host_navegable(destino)):
                await ruta.continue_()
            else:
                self._bloquear(destino)
                await ruta.abort()

        await self._ctx.add_init_script(JS_SIN_HUELLA)
        await self._ctx.route("**/*", filtro)
        self._pagina = await self._ctx.new_page()
        self._pagina.set_default_timeout(15_000)
        self._cabeceras = {}
        self._vistas = {}
        self._cab_vistas = set()
        self._bloqueadas = {}
        self._pagina.on("request", self._capturar)
        self._pagina.on("response", self._respuesta)

    def _capturar(self, peticion: Any) -> None:  # noqa: ANN401
        """Guarda las cabeceras de autenticacion de las peticiones de la web a OWA."""
        self._anotar(peticion)
        if "/owa/" not in peticion.url or "service.svc" not in peticion.url:
            return
        cab = {str(k).lower(): str(v) for k, v in peticion.headers.items()}
        self._cab_vistas = set(cab)
        if cab.get("authorization"):
            self._cabeceras = {k: cab[k] for k in CABECERAS_OWA if k in cab}

    @staticmethod
    def _clave(url: str, metodo: str) -> tuple[str, str, str]:
        u = urlparse(url)
        primero = next((x for x in u.path.split("/") if x), "")
        return (metodo, u.hostname or "?", "/" + primero)

    def _anotar(self, peticion: Any) -> None:  # noqa: ANN401
        clave = self._clave(str(peticion.url), str(getattr(peticion, "method", "?")))
        if clave not in self._vistas and len(self._vistas) < MAX_PETICIONES_LOG:
            self._vistas[clave] = None

    def _respuesta(self, respuesta: Any) -> None:  # noqa: ANN401
        peticion = respuesta.request
        clave = self._clave(str(peticion.url), str(getattr(peticion, "method", "?")))
        if clave in self._vistas:
            self._vistas[clave] = int(respuesta.status)

    def _bloquear(self, host: str) -> None:
        if host in self._bloqueadas or len(self._bloqueadas) < MAX_PETICIONES_LOG:
            self._bloqueadas[host] = self._bloqueadas.get(host, 0) + 1

    async def _esperar_cabeceras(self, segundos: float) -> bool:
        limite = time.monotonic() + segundos
        while not self._cabeceras and time.monotonic() < limite:
            await asyncio.sleep(0.25)
        return bool(self._cabeceras)

    async def cerrar(self) -> None:
        for obj in (self._ctx, self._browser):
            with contextlib.suppress(Exception):
                if obj is not None:
                    await obj.close()
        if self._pw is not None:
            with contextlib.suppress(Exception):
                await self._pw.stop()
        self._pw = self._browser = self._ctx = self._pagina = None
        self._acceso = None

    async def _ir(self, url: str) -> None:
        with contextlib.suppress(Exception):
            await self._pagina.goto(
                url, wait_until="domcontentloaded", timeout=int(ESPERA_CARGA_S * 1000)
            )
        with contextlib.suppress(Exception):
            await self._pagina.wait_for_load_state("load", timeout=3000)

    # --- Secretos y cerrojo ---------------------------------------------------------------
    async def cerrojo(self) -> str | None:
        """Motivo del cerrojo si lo hay (en Secret Manager o en memoria), o None."""
        if self._cerrojo_memoria:
            return self._cerrojo_memoria
        valor = (await self._secretos.leer(self.config.bloqueo) or "").strip()
        return valor if valor and valor != LIBRE else None

    async def poner_cerrojo(self, motivo: str) -> None:
        self._cerrojo_memoria = f"{motivo} el {datetime.now().strftime('%d-%m-%Y %H:%M')}"
        with contextlib.suppress(Exception):
            await self._secretos.escribir(self.config.bloqueo, self._cerrojo_memoria)

    async def _credenciales(self) -> tuple[str, str]:
        usuario = (await self._secretos.leer(self.config.usuario) or "").strip()
        clave = await self._secretos.leer(self.config.contrasena) or ""
        faltan = [
            n
            for n, v in ((self.config.usuario, usuario), (self.config.contrasena, clave.strip()))
            if not v
        ]
        if faltan:
            raise SecretoFaltante(
                "Faltan secretos en Secret Manager: " + ", ".join(faltan) + ". Crealos en "
                "Google Cloud Secret Manager (usuario: tu correo de Outlook/UPV; contrasena: "
                "la de Microsoft/UPV) y da a la cuenta de servicio del conector secretAccessor "
                "sobre ellos."
            )
        return usuario, clave.rstrip("\r\n")

    async def _guardar_sesion(self) -> None:
        try:  # en memoria: nunca a disco; MSAL guarda tokens en localStorage e IndexedDB
            estado = await self._ctx.storage_state(indexed_db=True)
        except TypeError:
            estado = await self._ctx.storage_state()
        await self._secretos.escribir(self.config.sesion, empaquetar_estado(estado))
        self._guardada_en = time.monotonic()

    # --- Inicio de sesion -----------------------------------------------------------------
    async def iniciar(self, continuar: bool = False) -> dict[str, Any]:
        async with self._lock:
            if continuar:
                if self._acceso is None or self._pagina is None:
                    raise OutlookError(
                        "No hay un inicio de sesion pendiente (el servicio pudo reiniciarse): "
                        "llama a iniciar_outlook sin 'continuar'."
                    )
                acceso, espera = self._acceso, ESPERA_CONTINUAR_S
            else:
                motivo = await self.cerrojo()
                if motivo:
                    raise OutlookBloqueado(
                        f"Hay un cerrojo puesto ({motivo}): no se intenta entrar para no "
                        "bloquear la cuenta. Revisa el secreto de la contrasena en Secret Manager "
                        f"y crea una nueva version con '{LIBRE}' en '{self.config.bloqueo}'."
                    )
                usuario, clave = await self._credenciales()
                await self._lanzar(None)
                await self._ir(URL_OUTLOOK)
                acceso = self._acceso = Acceso(
                    _PaginaPW(self._pagina, lambda: bool(self._cabeceras)),
                    usuario,
                    clave,
                    self.poner_cerrojo,
                )
                espera = ESPERA_INICIO_S
            try:
                avance = await acceso.avanzar(espera, esperar_numero=continuar)
            except OutlookError as e:
                await self._diagnostico(f"iniciar_outlook: {e}"[:300])
                await self.cerrar()
                raise
            except Exception as e:  # noqa: BLE001
                donde = await self._diagnostico(f"iniciar_outlook error inesperado: {e}"[:300])
                await self.cerrar()
                raise OutlookError(
                    f"Error al interactuar con el login de Microsoft ({donde}): "
                    "vuelve a llamar a iniciar_outlook."
                ) from None
            if avance.estado == "conectado":
                try:
                    await asyncio.wait_for(self._verificar_lectura(), TIMEOUT_VERIFICAR_S)
                except TimeoutError:
                    donde = await self._diagnostico("timeout en la comprobacion de lectura")
                    await self.cerrar()
                    raise OutlookError(
                        "El login parecio correcto pero la comprobacion de lectura no respondio "
                        f"en {int(TIMEOUT_VERIFICAR_S)} s ({donde}): no se guarda la sesion."
                    ) from None
                await self._guardar_sesion()
                self._acceso = None
                if self._cerrar_al_conectar:
                    await self.cerrar()
                return {
                    "estado": "conectado",
                    "mensaje": "Sesion de Outlook iniciada, comprobada con una lectura real y "
                    "guardada; ya se puede usar outlook_buscar.",
                }
            if avance.estado == "numero":
                if avance.numero:
                    msg_num = (
                        f"Aprueba el inicio en Microsoft Authenticator con el numero "
                        f"{avance.numero}; despues llama a iniciar_outlook(continuar=true) "
                        "(NO vuelvas a llamar sin continuar=true)."
                    )
                else:
                    msg_num = (
                        "Aprueba la notificacion de inicio de sesion en Microsoft Authenticator; "
                        "despues llama a iniciar_outlook(continuar=true) (NO vuelvas a llamar sin "
                        "continuar=true)."
                    )
                return {
                    "estado": "numero",
                    "numero": avance.numero,
                    "mensaje": msg_num,
                }
            donde = await self._diagnostico(
                f"iniciar_outlook pendiente ({avance.pantalla or 'desconocida'})"
            )
            if avance.pantalla in ("cargando", "kmsi", "omitir"):
                msg_pend = (
                    f"Aprobacion recibida; Outlook aun esta terminando de abrir la bandeja "
                    f"({donde}). Llama de nuevo a iniciar_outlook(continuar=true) para completar."
                )
            elif avance.numero:
                msg_pend = (
                    f"Aun esperando aprobacion en Microsoft Authenticator (numero {avance.numero}, "
                    f"{donde}). Aprueba en el movil y repite iniciar_outlook(continuar=true)."
                )
            else:
                msg_pend = (
                    f"Aun esperando aprobacion en Microsoft Authenticator ({donde}). Aprueba la "
                    "notificacion en el movil y repite iniciar_outlook(continuar=true)."
                )
            return {
                "estado": "pendiente",
                "numero": avance.numero,
                "pantalla": avance.pantalla,
                "mensaje": msg_pend,
            }

    # --- Correo ---------------------------------------------------------------------------
    async def _asegurar_sesion(self) -> None:
        viva = self._ctx is not None and self._pagina is not None and not self._pagina.is_closed()
        if viva and not es_login(str(self._pagina.url)):
            return
        texto = await self._secretos.leer(self.config.sesion)
        if not (texto or "").strip():
            raise SesionCaducada(
                "No hay sesion de Outlook guardada: ejecuta iniciar_outlook y aprueba el acceso "
                "en Microsoft Authenticator."
            )
        await self._lanzar(desempaquetar_estado(texto or ""))
        await self._ir(URL_OUTLOOK)
        if not es_bandeja(str(self._pagina.url)):
            await self.cerrar()
            raise SesionCaducada(
                "La sesion de Outlook ha caducado: ejecuta iniciar_outlook para renovarla."
            )
        await self._forzar_peticion_owa()
        if time.monotonic() - self._guardada_en > REFRESCO_S:
            with contextlib.suppress(Exception):
                await self._guardar_sesion()

    async def _verificar_lectura(self) -> None:
        """Tras el login: carga la bandeja y lee 1 mensaje; si falla, no se da por conectado."""
        if not es_bandeja(str(self._pagina.url)):
            await self._ir(URL_OUTLOOK)
        try:
            await self._forzar_peticion_owa()
            datos = await self._llamar("FindItem", correo.pedir_busqueda("", "recibidos", 1))
            correo.interpretar_busqueda(datos, 1)
        except OutlookError as e:
            if self._pagina is not None:
                await self._diagnostico(f"fallo en la comprobacion de lectura: {e}"[:200])
            await self.cerrar()
            raise

    async def _diagnostico(self, motivo: str = "") -> str:
        """Registra (WARNING, sin datos personales) el estado de la pagina y devuelve su resumen."""
        pagina = self._pagina
        url = titulo = agente = "?"
        if pagina is not None:
            with contextlib.suppress(Exception):
                u = urlparse(str(pagina.url))
                url = f"{u.scheme}://{u.hostname}{u.path}"
            with contextlib.suppress(Exception):
                crudo = await asyncio.wait_for(pagina.title(), ESPERA_DIAGNOSTICO_S)
                partes = [x.strip() for x in str(crudo).split(" - ")]
                titulo = " - ".join([partes[0], partes[-1]] if len(partes) > 2 else partes)[:80]
            with contextlib.suppress(Exception):
                ua = await asyncio.wait_for(
                    pagina.evaluate("navigator.userAgent"), ESPERA_DIAGNOSTICO_S
                )
                agente = str(ua)[:200]
        vistas = " ".join(
            f"{m} {h}{p}={'sin-respuesta' if s is None else s}"
            for (m, h, p), s in list(self._vistas.items())[:MAX_PETICIONES_LOG]
        )
        log.warning(
            "%s | url=%s | titulo=%r | cabeceras_service_svc=%s | autenticada=%s | ua=%s | "
            "peticiones(%d): %s | bloqueadas: %s",
            motivo or "diagnostico",
            url,
            titulo,
            sorted(self._cab_vistas) or "ninguna",
            bool(self._cabeceras),
            agente,
            len(self._vistas),
            vistas or "ninguna",
            " ".join(f"{h}x{n}" for h, n in self._bloqueadas.items()) or "ninguna",
        )
        return f"URL final {url}, titulo '{titulo}'"

    async def _forzar_peticion_owa(self) -> None:
        """Espera a que la web pida OWA; si no, fuerza la carga de la bandeja y vuelve a esperar."""
        if await self._esperar_cabeceras(ESPERA_CABECERAS_S):
            return
        if es_login(str(self._pagina.url)):
            donde = await self._diagnostico("redireccion a login")
            await self.cerrar()
            raise SesionCaducada(
                f"Sesion caducada: Outlook redirige al login ({donde}). "
                "Ejecuta iniciar_outlook para renovarla."
            )
        with contextlib.suppress(Exception):
            await self._pagina.goto(
                URL_BANDEJA, wait_until="domcontentloaded", timeout=int(ESPERA_CARGA_S * 1000)
            )
        if await self._esperar_cabeceras(ESPERA_FORZAR_S):
            return
        for selector in ("text=Bandeja de entrada", "text=Inbox"):
            with contextlib.suppress(Exception):
                await self._pagina.locator(selector).first.click(timeout=3000)
                if await self._esperar_cabeceras(5):
                    return
        donde = await self._diagnostico("sin peticion autenticada a OWA")
        sesion = es_login(str(self._pagina.url))
        await self.cerrar()
        mensaje = (
            "Outlook cargo pero la web no hizo ninguna peticion autenticada a OWA "
            f"(service.svc): {donde}. La sesion guardada probablemente esta incompleta o "
            "caducada: ejecuta iniciar_outlook."
        )
        raise (SesionCaducada if sesion else OutlookError)(mensaje)

    async def _servicio(
        self, accion: str, cuerpo: dict[str, Any], limite_ms: int = TIMEOUT_FETCH_MS
    ) -> Any:  # noqa: ANN401
        await self._asegurar_sesion()
        return await self._llamar(accion, cuerpo, limite_ms)

    async def _llamar(
        self, accion: str, cuerpo: dict[str, Any], limite_ms: int = TIMEOUT_FETCH_MS
    ) -> Any:  # noqa: ANN401
        if not self._cabeceras and not await self._esperar_cabeceras(ESPERA_CABECERAS_S):
            await self.cerrar()
            raise OutlookError("Outlook no ha dado credenciales de pagina (sin peticion OWA).")
        try:
            r = await self._pagina.evaluate(
                _JS_SERVICIO, [accion, cuerpo, self._cabeceras, limite_ms]
            )
            return correo.comprobar_http(int(r["estado"]), str(r["texto"]))
        except SesionCaducada:
            await self.cerrar()
            raise SesionCaducada(
                "La sesion de Outlook ha caducado: ejecuta iniciar_outlook para renovarla."
            ) from None

    def precalentar(self) -> asyncio.Task[None]:
        """Lanza una vez en segundo plano Chromium + bandeja con la sesion guardada."""
        if self._calentamiento is None:
            self._calentamiento = asyncio.create_task(self._calentar())
        return self._calentamiento

    async def _calentar(self) -> None:
        try:
            async with self._lock:
                await asyncio.wait_for(self._asegurar_sesion(), TIMEOUT_CALENTAR_S)
            log.warning("precalentamiento de Outlook listo (cabeceras de OWA capturadas)")
        except Exception as e:  # noqa: BLE001
            motivo = str(e)[:200] or type(e).__name__
            log.warning("precalentamiento de Outlook sin exito: %s", motivo)

    async def _con_limite(self, tarea: Awaitable[Any], limite: float | None = None) -> Any:  # noqa: ANN401
        """Corta una operacion de correo a `limite` s con un error claro."""
        if self._en_cola >= MAX_COLA:
            if hasattr(tarea, "close"):
                tarea.close()
            raise OutlookError(
                "Outlook esta ocupado con otras peticiones (el navegador atiende de una en "
                "una): espera unos segundos y vuelve a intentarlo."
            )
        self._en_cola += 1
        tope = min(TIMEOUT_TOOL_S if limite is None else limite, TIMEOUT_PETICION_S)
        try:
            return await asyncio.wait_for(tarea, tope)
        except TimeoutError:
            donde = await self._diagnostico("timeout de la operacion de correo")
            await self.cerrar()
            raise OutlookError(
                f"Outlook no respondio en {int(tope)} s ({donde}): se cierra el navegador. "
                "Vuelve a intentarlo; si se repite, ejecuta iniciar_outlook."
            ) from None
        finally:
            self._en_cola -= 1

    async def carpetas(self) -> list[dict[str, Any]]:
        """Carpetas del buzon (id, nombre, no_leidos)."""

        async def hacer() -> list[dict[str, Any]]:
            async with self._lock:
                datos = await self._servicio("FindFolder", correo.pedir_carpetas())
            return correo.interpretar_carpetas_detalle(datos)

        return list(await self._con_limite(hacer()))

    async def _buscar_carpeta(self, consulta: str, carpeta: str, maximo: int) -> dict[str, Any]:
        """Busca en UNA carpeta. Se llama con el cerrojo ya tomado."""
        peticion = correo.pedir_busqueda(consulta, carpeta, maximo)
        res = correo.interpretar_busqueda(await self._servicio("FindItem", peticion), maximo)
        if not consulta.strip() or len(res["mensajes"]) >= maximo:
            return res
        reciente = correo.pedir_busqueda("", carpeta, correo.VENTANA_LOCAL, correo.VENTANA_LOCAL)
        datos = await self._servicio("FindItem", reciente)
        recientes = correo.interpretar_busqueda(datos, correo.VENTANA_LOCAL)["mensajes"]
        locales = correo.filtrar_local(recientes, consulta)
        mensajes = correo.unir_sin_duplicados(res["mensajes"], locales)
        res["filtro_local"] = True
        res["encontrados_solo_en_local"] = len(mensajes) - len(res["mensajes"])
        res["mensajes"] = mensajes[:maximo]
        res["total"] = max(int(res["total"]), len(mensajes))
        res["truncated"] = res["total"] > len(res["mensajes"])
        return res

    async def _buscar_una(self, consulta: str, carpeta: str, maximo: int) -> dict[str, Any]:
        async def hacer() -> dict[str, Any]:
            async with self._lock:
                return await self._buscar_carpeta(consulta, carpeta, maximo)

        return dict(await self._con_limite(hacer()))

    async def _buscar_todas(self, consulta: str, maximo: int) -> dict[str, Any]:
        """Busca en todas las carpetas utiles del buzon (Recibidos, Archivo y personalizadas)."""

        async def hacer() -> dict[str, Any]:
            async with self._lock:
                carpetas = correo.interpretar_carpetas(
                    await self._servicio("FindFolder", correo.pedir_carpetas())
                )
                if not carpetas:
                    raise OutlookError("Outlook no devolvio ninguna carpeta del buzon.")
                mensajes: list[dict[str, Any]] = []
                total = 0
                filtro_local = False
                for ident, nombre in carpetas:
                    r = await self._buscar_carpeta(consulta, f"id:{ident}", maximo)
                    total += int(r["total"])
                    filtro_local = filtro_local or bool(r.get("filtro_local"))
                    mensajes += [{**m, "carpeta": nombre} for m in r["mensajes"]]
            mensajes.sort(key=lambda m: str(m.get("fecha") or ""), reverse=True)
            vistos: set[str] = set()
            unicos: list[dict[str, Any]] = []
            for m in mensajes:
                if m["id"] not in vistos:
                    vistos.add(m["id"])
                    unicos.append(m)
            res: dict[str, Any] = {
                "mensajes": unicos[:maximo],
                "total": max(total, len(unicos)),
                "truncated": len(unicos) > maximo or total > len(unicos),
                "carpetas": [n for _, n in carpetas],
            }
            if filtro_local:
                res["filtro_local"] = True
            return res

        return dict(await self._con_limite(hacer(), 120.0))

    async def buscar(self, consulta: str, carpeta: str, maximo: int) -> dict[str, Any]:
        maximo = max(1, min(int(maximo), correo.MAX_RESULTADOS))
        if carpeta.strip().lower() != "todas":
            return await self._buscar_una(consulta, carpeta, maximo)
        try:
            return await self._buscar_todas(consulta, maximo)
        except SesionCaducada:
            raise
        except OutlookError as exc:
            res = await self._buscar_una(consulta, "recibidos", maximo)
            res["aviso"] = f"No se pudieron recorrer las carpetas propias ({exc}); solo Recibidos."
            return res

    async def leer(self, id_mensaje: str) -> dict[str, Any]:
        if not id_mensaje.strip():
            raise ValueError("Falta el id del mensaje (sale de outlook_buscar).")

        async def hacer() -> Any:  # noqa: ANN401
            async with self._lock:
                return await self._servicio("GetItem", correo.pedir_mensaje(id_mensaje.strip()))

        return correo.interpretar_mensaje(await self._con_limite(hacer()))

    async def borrador(
        self,
        para: str,
        asunto: str,
        cuerpo: str,
        responder_a_id: str | None,
        adjuntos: list[Adjunto] | None = None,
        cc: str = "",
        bcc: str = "",
    ) -> str:
        """Crea el borrador (SaveOnly) y le anade los adjuntos con CreateAttachment."""
        original = (responder_a_id or "").strip()
        if not original:
            correo.pedir_borrador(para, asunto, cuerpo, None, cc=cc, bcc=bcc)
        archivos = adjuntos or []

        async def hacer() -> str:
            async with self._lock:
                if original:
                    msg = correo.interpretar_mensaje(
                        await self._servicio("GetItem", correo.pedir_mensaje(original))
                    )
                    peticion = correo.pedir_borrador(
                        para.strip() or msg["de_correo"],
                        correo.asunto_respuesta(asunto, msg["asunto"]),
                        cuerpo,
                        original,
                        msg["change_key"] or None,
                        cc=cc,
                        bcc=bcc,
                    )
                else:
                    peticion = correo.pedir_borrador(para, asunto, cuerpo, None, cc=cc, bcc=bcc)
                id_borrador = correo.interpretar_creacion(
                    await self._servicio("CreateItem", peticion)
                )
                for a in archivos:
                    datos = await self._servicio(
                        "CreateAttachment",
                        correo.pedir_adjunto(id_borrador, a.nombre, a.mime, a.datos),
                        TIMEOUT_ADJUNTO_MS,
                    )
                    correo.interpretar_adjunto(datos)
                return id_borrador

        limite = TIMEOUT_TOOL_S + len(archivos) * TIMEOUT_ADJUNTO_MS / 1000
        return str(await self._con_limite(hacer(), limite))

    async def listar_adjuntos(self, id_mensaje: str) -> list[InfoAdjunto]:
        """Adjuntos de un mensaje recibido (id, nombre, tipo y tamano), sin descargarlos."""

        async def hacer() -> list[InfoAdjunto]:
            async with self._lock:
                datos = await self._servicio("GetItem", correo.pedir_mensaje(id_mensaje))
            return correo.interpretar_adjuntos(datos)

        return list(await self._con_limite(hacer()))

    async def bajar_adjunto(self, id_mensaje: str, adjunto: InfoAdjunto) -> bytes:
        """Contenido de un adjunto con GetAttachment (los bytes no pasan por la IA)."""

        async def hacer() -> bytes:
            async with self._lock:
                datos = await self._servicio(
                    "GetAttachment",
                    correo.pedir_contenido_adjunto(adjunto.id),
                    TIMEOUT_ADJUNTO_MS,
                )
            return correo.interpretar_contenido_adjunto(datos)

        return bytes(await self._con_limite(hacer(), TIMEOUT_TOOL_S + TIMEOUT_ADJUNTO_MS / 1000))

    async def enviar(self, id_borrador: str) -> None:
        """Envia un BORRADOR (comprueba que lo es: no envia mensajes recibidos)."""
        if not id_borrador.strip():
            raise ValueError("Falta el id del borrador (lo devuelve outlook_borrador).")

        async def hacer() -> Any:  # noqa: ANN401
            async with self._lock:
                datos = await self._servicio("GetItem", correo.pedir_mensaje(id_borrador.strip()))
                msg = correo.interpretar_mensaje(datos)
                if not msg["es_borrador"]:
                    raise OutlookError("Ese id no es un borrador: no se envia.")
                operacion = "reply" if re.match(r"(?i)^(re|rv):", msg["asunto"]) else "newMail"
                peticion = correo.pedir_envio(
                    id_borrador.strip(),
                    msg["change_key"],
                    msg["para_correos"],
                    operacion,
                    cc=msg.get("cc_correos") or None,
                    bcc=msg.get("bcc_correos") or None,
                )
                return await self._servicio("UpdateItem", peticion)

        correo.interpretar_envio(await self._con_limite(hacer()))

    async def buscar_persona(self, consulta: str, maximo: int = 10) -> dict[str, Any]:
        """Busca nombre y correo de personas en correspondencia, contactos y directorio."""
        limpia = consulta.strip()
        if len(limpia) < 2:
            raise ValueError("Indica un nombre o parte del correo (minimo 2 caracteres).")
        maximo = max(1, min(int(maximo), correo.MAX_PERSONAS))
        consulta_ascii = correo.normalizar(limpia)

        async def hacer() -> dict[str, Any]:
            candidatos: list[dict[str, Any]] = []
            fuentes_ok: list[str] = []
            fuentes_error: list[str] = []
            ids_detalle: list[str] = []
            vistos_detalle: set[str] = set()

            def encolar_detalle(ids: list[str]) -> None:
                for ident in ids:
                    if len(ids_detalle) >= correo.MAX_DETALLE_MENSAJES:
                        break
                    if ident not in vistos_detalle:
                        vistos_detalle.add(ident)
                        ids_detalle.append(ident)

            async def _intentar(
                nombre_fuente: str,
                accion: str,
                cuerpo: dict[str, Any],
                parser: Callable[[Any], list[dict[str, Any]]],
            ) -> tuple[bool, Any, list[dict[str, Any]]]:
                try:
                    datos = await self._servicio(accion, cuerpo)
                    encontrados = parser(datos)
                    candidatos.extend(encontrados)
                    fuentes_ok.append(nombre_fuente)
                    return True, datos, encontrados
                except SesionCaducada:
                    raise
                except OutlookError:
                    fuentes_error.append(nombre_fuente)
                    return False, None, []

            async def _resolver_gal_id() -> str:
                if self._gal_id:
                    return self._gal_id
                try:
                    datos = await self._servicio(
                        "GetPeopleFilters", correo.pedir_filtros_personas()
                    )
                    gal_id = correo.interpretar_filtros_personas(datos)
                    if gal_id:
                        self._gal_id = gal_id
                        return gal_id
                except SesionCaducada:
                    raise
                except OutlookError:
                    pass
                return "Directory"

            async with self._lock:
                gal_id = await _resolver_gal_id()
                ok_dir, _, res_dir = await _intentar(
                    "directorio",
                    "FindPeople",
                    correo.pedir_personas_directorio(limpia, gal_id, correo.MAX_PERSONAS),
                    lambda d: correo.interpretar_personas(d, origen="directorio"),
                )
                if ok_dir and not res_dir and consulta_ascii != limpia.casefold():
                    await _intentar(
                        "directorio_ascii",
                        "FindPeople",
                        correo.pedir_personas_directorio(
                            consulta_ascii, gal_id, correo.MAX_PERSONAS
                        ),
                        lambda d: correo.interpretar_personas(d, origen="directorio"),
                    )

                ok_con, _, res_con = await _intentar(
                    "contactos",
                    "FindPeople",
                    correo.pedir_personas(limpia, correo.MAX_PERSONAS),
                    correo.interpretar_personas,
                )
                if ok_con and not res_con and consulta_ascii != limpia.casefold():
                    await _intentar(
                        "contactos_ascii",
                        "FindPeople",
                        correo.pedir_personas(consulta_ascii, correo.MAX_PERSONAS),
                        correo.interpretar_personas,
                    )

                for carpeta in correo.CARPETAS_CORRESPONDENCIA:
                    ok, datos, encontrados = await _intentar(
                        f"correspondencia:{carpeta}",
                        "FindItem",
                        correo.pedir_correspondencia(limpia, carpeta, correo.VENTANA_LOCAL),
                        lambda d: correo.extraer_participantes(d, limpia),
                    )
                    if ok:
                        encolar_detalle(
                            correo.extraer_ids_para_detalle(
                                datos, limpia, incluir_todos=(carpeta == "enviados")
                            )
                        )
                    if carpeta == "enviados" or (not encontrados and carpeta == "recibidos"):
                        ok_r, datos_r, _ = await _intentar(
                            f"correspondencia_reciente:{carpeta}",
                            "FindItem",
                            correo.pedir_correspondencia("", carpeta, correo.VENTANA_LOCAL),
                            lambda d: correo.extraer_participantes(d, limpia),
                        )
                        if ok_r:
                            encolar_detalle(
                                correo.extraer_ids_para_detalle(
                                    datos_r,
                                    limpia,
                                    incluir_recientes=(
                                        correo.MAX_RECIENTES_ENVIADOS
                                        if carpeta == "enviados"
                                        else 0
                                    ),
                                )
                            )

                if ids_detalle:
                    await _intentar(
                        "correspondencia:detalle",
                        "GetItem",
                        correo.pedir_destinatarios_mensajes(ids_detalle),
                        lambda d: correo.extraer_participantes_detalle(d, limpia),
                    )

            if not fuentes_ok:
                raise OutlookError(
                    "No se pudo consultar ninguna fuente de contactos ni correspondencia "
                    "en Outlook."
                )
            res = correo.combinar_personas(candidatos, limpia, maximo)
            res["fuentes"] = fuentes_ok
            if fuentes_error:
                res["fuentes_omitidas"] = fuentes_error
            return res

        return dict(await self._con_limite(hacer(), 120.0))
