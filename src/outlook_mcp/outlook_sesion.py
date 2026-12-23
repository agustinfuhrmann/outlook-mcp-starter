"""Sesion de Outlook (Microsoft 365 / UPV) con Playwright y estado en Secret Manager.

Piezas puras, sin Playwright ni red, para poder probarlas con dobles:
- errores y configuracion (nombres de los secretos, configurables por entorno);
- empaquetado del `storage_state` de Playwright: solo dominios de Microsoft, comprimido para
  caber en un secreto (64 KiB) y sin tocar nunca el disco;
- la maquina de estados del inicio de sesion (usuario -> contrasena o CAS -> numero de
  Authenticator -> «Mantener la sesion iniciada» -> bandeja), contra el protocolo `PaginaLogin`.

REGLA DE ORO: la contrasena se envia UNA vez por intento. Si Microsoft la rechaza, o vuelve a
pedirla, se pone el cerrojo persistente y no se reintenta nunca hasta que la persona dueña de la
cuenta lo quite: reintentar contra Entra ID bloquea la cuenta.
"""

from __future__ import annotations

import base64
import gzip
import json
import os
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from typing import Any, Final, Protocol
from urllib.parse import urlparse

from outlook_mcp.errors import SourceError

URL_OUTLOOK: Final = "https://outlook.cloud.microsoft/mail/"
URL_BANDEJA: Final = "https://outlook.cloud.microsoft/mail/inbox"
#: Sufijos de dominio que Outlook y el inicio de sesion de Microsoft usan para navegar.
DOMINIOS_MICROSOFT: Final = (
    "microsoftonline.com",
    "microsoft.com",
    "microsoft365.com",
    "office.com",
    "office.net",
    "office365.com",
    "outlook.com",
    "live.com",
    "cloud.microsoft",
    "msauth.net",
    "msftauth.net",
    "sharepointonline.com",
    "static.microsoft",
    "msauthimages.net",
)
HOSTS_BANDEJA: Final = (
    "outlook.cloud.microsoft",
    "outlook.office.com",
    "outlook.office365.com",
    "outlook.live.com",
)
LIMITE_SECRETO: Final = 60 * 1024  # Secret Manager admite 64 KiB por version
LIBRE: Final = "libre"


class OutlookError(SourceError):
    """Fallo con Outlook."""


class SesionCaducada(OutlookError):
    """No hay sesion valida de Outlook: hay que ejecutar iniciar_outlook."""


class OutlookBloqueado(OutlookError):
    """Hay un cerrojo de login rechazado: no se intenta entrar."""


class SecretoFaltante(OutlookError):
    """Falta un secreto necesario para iniciar sesion."""


@dataclass(frozen=True)
class ConfigOutlook:
    """Nombres de los secretos de Secret Manager (cambiables con variables de entorno)."""

    usuario: str = "outlook-usuario"
    contrasena: str = "outlook-contrasena"
    sesion: str = "outlook-storage-state"
    bloqueo: str = "outlook-bloqueo"

    @classmethod
    def desde_entorno(cls) -> ConfigOutlook:
        e = os.environ
        return cls(
            usuario=e.get("OUTLOOK_SECRETO_USUARIO", cls.usuario),
            contrasena=e.get("OUTLOOK_SECRETO_CONTRASENA", cls.contrasena),
            sesion=e.get("OUTLOOK_SECRETO_SESION", cls.sesion),
            bloqueo=e.get("OUTLOOK_SECRETO_BLOQUEO", cls.bloqueo),
        )


def es_host_microsoft(host: str) -> bool:
    host = host.lower()
    return any(host == d or host.endswith("." + d) for d in DOMINIOS_MICROSOFT)


def es_host_navegable(host: str) -> bool:
    """Hosts permitidos en la navegacion: Microsoft y el CAS federado (p. ej. cas.upv.es)."""
    return es_host_microsoft(host) or (bool(HOST_CAS) and host.lower() == HOST_CAS)


def es_bandeja(url: str) -> bool:
    p = urlparse(url)
    return p.scheme == "https" and (p.hostname or "") in HOSTS_BANDEJA


def es_login(url: str) -> bool:
    return (urlparse(url).hostname or "").startswith("login.")


# --- Estado de sesion ---------------------------------------------------------------------
def filtrar_estado(estado: dict[str, Any]) -> dict[str, Any]:
    """Deja solo cookies y almacenamiento de dominios de Microsoft."""
    cookies = [
        c
        for c in estado.get("cookies", [])
        if es_host_microsoft(str(c.get("domain", "")).lstrip("."))
    ]
    origenes = [
        o
        for o in estado.get("origins", [])
        if es_host_microsoft(urlparse(str(o.get("origin", ""))).hostname or "")
    ]
    return {"cookies": cookies, "origins": origenes}


def _comprimir(estado: dict[str, Any]) -> str:
    crudo = json.dumps(estado, separators=(",", ":")).encode()
    return base64.b64encode(gzip.compress(crudo, 9)).decode()


def _sin_indexeddb(estado: dict[str, Any]) -> dict[str, Any]:
    return {
        "cookies": estado["cookies"],
        "origins": [{k: v for k, v in o.items() if k != "indexedDB"} for o in estado["origins"]],
    }


def empaquetar_estado(estado: dict[str, Any]) -> str:
    """Texto para el secreto: JSON filtrado, en gzip+base64.

    MSAL guarda los tokens en localStorage (e IndexedDB): se conserva lo maximo que quepa, en
    este orden: todo; sin IndexedDB; solo cookies.
    """
    filtrado = filtrar_estado(estado)
    for candidato in (
        filtrado,
        _sin_indexeddb(filtrado),
        {"cookies": filtrado["cookies"], "origins": []},
    ):
        texto = _comprimir(candidato)
        if len(texto) <= LIMITE_SECRETO:
            return texto
    raise OutlookError("La sesion de Outlook no cabe en un secreto (mas de 60 KiB de cookies).")


def desempaquetar_estado(texto: str) -> dict[str, Any]:
    try:
        datos = json.loads(gzip.decompress(base64.b64decode(texto.strip())))
    except (ValueError, OSError, EOFError):
        raise SesionCaducada(
            "El secreto de la sesion de Outlook esta vacio o corrupto: ejecuta iniciar_outlook."
        ) from None
    if not isinstance(datos, dict) or not datos.get("cookies"):
        raise SesionCaducada("La sesion guardada de Outlook no tiene cookies: usa iniciar_outlook.")
    return filtrar_estado(datos)


# --- Inicio de sesion ----------------------------------------------------------------------
class PaginaLogin(Protocol):
    """Lo minimo que necesita el inicio de sesion de una pagina (Playwright o un doble)."""

    async def url(self) -> str: ...
    async def visible(self, selector: str) -> bool: ...
    async def texto(self, selector: str) -> str: ...
    async def rellenar(self, selector: str, valor: str) -> None: ...
    async def pulsar(self, selector: str) -> None: ...
    async def pausa(self, segundos: float) -> None: ...
    async def forzar_bandeja(self) -> None:
        """Navega a la bandeja (/mail/inbox) para que la web dispare sus peticiones."""
        ...

    async def sesion_lista(self) -> bool:
        """True si la bandeja ya hizo una peticion autenticada a OWA (sesion de verdad)."""
        ...


S_USUARIO: Final = "input[name=loginfmt]"
S_CLAVE: Final = "input[name=passwd]"
S_SIGUIENTE: Final = "#idSIButton9"
S_ACEPTAR: Final = "#acceptButton"
S_BOTON_PRIMARIO: Final = 'button[data-testid="primaryButton"]'
S_NUMERO: Final = "#idRichContext_DisplaySign"
S_APROBACION: Final = "#idDiv_SAOTCAS_Title"
S_REENVIAR_MFA: Final = "#idA_SAOTCAS_Resend"
S_KMSI: Final = "#KmsiCheckboxField"
S_KMSI_TEXTO: Final = "#KmsiDescription"  # «Stay signed in?» / «Mantener la sesion iniciada»
S_KMSI_TITULO: Final = "#kmsiTitle"
S_OMITIR: Final = "#idBtn_Skip"
S_OMITIR_ALT: Final = "#iShowSkip"
S_ERROR_USUARIO: Final = "#usernameError"
S_ERROR_CLAVE: Final = "#passwordError"
# Las cuentas de la UPV estan federadas: Microsoft redirige a cas.upv.es/cas/login (usuario y
# clave del CAS). Para Microsoft 365 sin federacion puede vaciarse OUTLOOK_HOST_CAS.
HOST_CAS: Final = os.environ.get("OUTLOOK_HOST_CAS", "cas.upv.es").strip().lower()
S_CAS_USUARIO: Final = "#username"
S_CAS_CLAVE: Final = "#password"
S_CAS_ENVIAR: Final = "button[name=submitBtn]"
ESPERA_TRANSICION_S: Final = 16.0  # tras pulsar «Siguiente», hasta que cambie la pantalla
ESPERA_KMSI_S: Final = 10.0  # margen tras aceptar KMSI antes de reintentar el clic


@dataclass
class Avance:
    """Resultado de `avanzar`: `estado` es conectado, numero o pendiente."""

    estado: str
    numero: str = ""
    pantalla: str = ""


class Acceso:
    """Maquina de estados del login. Una instancia por intento: `clave_enviada` no se reinicia."""

    def __init__(
        self,
        pagina: PaginaLogin,
        usuario: str,
        clave: str,
        poner_cerrojo: Callable[[str], Awaitable[None]],
    ) -> None:
        self._p = pagina
        self._usuario = usuario
        self._clave = clave
        self._cerrojo = poner_cerrojo
        self.clave_enviada = False
        self._usuario_enviado = False
        self._espera_transicion = 0.0
        self._kmsi_enviado = False
        self._espera_kmsi = 0.0
        self._omitir_enviado = False
        self._bandeja_forzada = False

    async def _clasificar(self) -> str:
        p = self._p
        if es_bandeja(await p.url()):
            # La URL de /mail/ aparece antes de que MSAL redirija al login: solo vale la
            # bandeja si la web ya hace peticiones autenticadas a OWA.
            return "bandeja" if await p.sesion_lista() else "cargando"
        # Los elementos de error pueden existir ocultos o con texto de antes: solo cuentan
        # si ya enviamos ese dato (un rechazo falso bloquearia la cuenta o abortaria el login).
        if self.clave_enviada and await p.visible(S_ERROR_CLAVE):
            return "clave_rechazada"
        if self._usuario_enviado and await p.visible(S_ERROR_USUARIO):
            return "usuario_rechazado"
        if await p.visible(S_NUMERO):
            return "numero"
        if await p.visible(S_REENVIAR_MFA):
            return "mfa_caducado"
        if await p.visible(S_APROBACION):
            return "aprobacion"
        if (
            await p.visible(S_KMSI)
            or await p.visible(S_KMSI_TEXTO)
            or await p.visible(S_KMSI_TITULO)
            or await p.visible(S_ACEPTAR)
        ):
            return "kmsi"
        if await p.visible(S_OMITIR) or await p.visible(S_OMITIR_ALT):
            return "omitir"
        if (
            HOST_CAS
            and (urlparse(await p.url()).hostname or "").lower() == HOST_CAS
            and await p.visible(S_CAS_CLAVE)
        ):
            return "cas"
        # Microsoft deja un campo de clave fuera de pantalla (moveOffScreen) que Playwright da
        # por visible junto al del usuario: el usuario va SIEMPRE antes que la clave.
        if await p.visible(S_USUARIO):
            return "usuario"
        if await p.visible(S_CLAVE):
            return "clave"
        return "otra"

    async def _aceptar_kmsi(self) -> None:
        """Pulsa «Si» en «Mantener la sesion iniciada» una sola vez por pantalla."""
        if self._kmsi_enviado:
            self._espera_kmsi += 2.0
            if self._espera_kmsi < ESPERA_KMSI_S:
                return
            self._kmsi_enviado = False
        self._kmsi_enviado = True
        self._espera_kmsi = 0.0
        for selector in (S_ACEPTAR, S_BOTON_PRIMARIO):
            if await self._p.visible(selector):
                await self._p.pulsar(selector)
                return
        await self._p.pulsar(S_SIGUIENTE)

    async def _pulsar_omitir(self) -> None:
        if self._omitir_enviado:
            return
        self._omitir_enviado = True
        selector = S_OMITIR if await self._p.visible(S_OMITIR) else S_OMITIR_ALT
        await self._p.pulsar(selector)

    async def avanzar(self, espera_s: float, esperar_numero: bool) -> Avance:
        """Recorre las pantallas hasta la bandeja o hasta tener que esperar aprobacion en el movil.

        `esperar_numero=False` (primera llamada): al ver el numero o aprobacion lo devuelve.
        `esperar_numero=True` (continuar): espera hasta `espera_s` a que se apruebe en el movil
        y termine de abrirse la bandeja.
        """
        restante = espera_s
        numero = ""
        ultima_pantalla = ""
        cargando = 0
        umbral_forzar = 8 if esperar_numero else 5
        while restante > 0:
            pantalla = await self._clasificar()
            ultima_pantalla = pantalla
            if pantalla != "numero":
                numero = ""
            if pantalla != "kmsi":
                self._kmsi_enviado = False
                self._espera_kmsi = 0.0
            cargando = cargando + 1 if pantalla == "cargando" else 0
            if cargando == umbral_forzar and not self._bandeja_forzada:
                self._bandeja_forzada = True
                await self._p.forzar_bandeja()
            if pantalla == "bandeja":
                return Avance("conectado", "", "bandeja")
            if pantalla in ("clave_rechazada", "usuario_rechazado"):
                await self._rechazo(pantalla)
            elif pantalla == "mfa_caducado":
                raise OutlookError(
                    "La notificacion de Microsoft Authenticator caduco antes de confirmar: "
                    "llama a iniciar_outlook sin 'continuar' para generar una nueva y apruebala "
                    "enseguida."
                )
            elif pantalla == "numero":
                numero = (await self._p.texto(S_NUMERO)).strip()
                if not esperar_numero:
                    return Avance("numero", numero, "numero")
            elif pantalla == "aprobacion":
                if not esperar_numero:
                    return Avance("numero", "", "aprobacion")
            elif pantalla == "kmsi":
                # «Mantener la sesion iniciada»: Si. Permite conservar la sesion durante semanas.
                await self._aceptar_kmsi()
            elif pantalla == "omitir":
                await self._pulsar_omitir()
            elif pantalla in ("clave", "cas"):
                if self.clave_enviada:
                    # Sigue en la pantalla de la clave: dar tiempo a que la pagina avance antes
                    # de darla por rechazada (el rechazo real lo detecta el elemento de error).
                    if self._espera_transicion < ESPERA_TRANSICION_S:
                        self._espera_transicion += 2.0
                    else:
                        await self._rechazo("clave_rechazada")
                else:
                    self.clave_enviada = True
                    self._espera_transicion = 0.0
                    if pantalla == "cas":
                        await self._p.rellenar(S_CAS_USUARIO, self._usuario_cas())
                        await self._p.rellenar(S_CAS_CLAVE, self._clave)
                        await self._p.pulsar(S_CAS_ENVIAR)
                    else:
                        await self._p.rellenar(S_CLAVE, self._clave)
                        await self._p.pulsar(S_SIGUIENTE)
            elif pantalla == "usuario":
                if self._usuario_enviado:
                    # Tras «Siguiente» la pagina tarda en cambiar (GetCredentialType): esperar.
                    if self._espera_transicion < ESPERA_TRANSICION_S:
                        self._espera_transicion += 2.0
                    else:
                        raise OutlookError(
                            "Microsoft vuelve a pedir el usuario tras enviarlo: revisa el "
                            "secreto 'outlook-usuario'. No se ha enviado ninguna contrasena."
                        )
                else:
                    self._usuario_enviado = True
                    self._espera_transicion = 0.0
                    await self._p.rellenar(S_USUARIO, self._usuario)
                    await self._p.pulsar(S_SIGUIENTE)
            await self._p.pausa(2.0)
            restante -= 2.0
        if ultima_pantalla == "numero" and numero:
            return Avance("pendiente", numero, "numero")
        if ultima_pantalla == "aprobacion":
            return Avance("pendiente", "", "aprobacion")
        if esperar_numero and ultima_pantalla in ("cargando", "kmsi", "omitir"):
            return Avance("pendiente", "", ultima_pantalla)
        raise OutlookError(
            "Microsoft pide un paso que no conozco (verificacion distinta de Authenticator con "
            f"numero, o la pagina cambio): {urlparse(await self._p.url()).hostname}. "
            "Revisalo manualmente en el navegador."
        )

    def _usuario_cas(self) -> str:
        """El CAS de la UPV pide el login corto (la parte local del correo)."""
        return self._usuario.split("@", 1)[0]

    async def _rechazo(self, pantalla: str) -> None:
        if pantalla == "usuario_rechazado":
            raise OutlookError(
                "Microsoft no reconoce el usuario: revisa el secreto 'outlook-usuario' "
                "(por ejemplo usuario@upv.edu.es o tu correo institucional). No se ha enviado "
                "ninguna contrasena."
            )
        await self._cerrojo("contrasena rechazada por Microsoft")
        raise OutlookBloqueado(
            "Microsoft rechazo la contrasena. NO se reintenta (bloquearia la cuenta) y queda un "
            "cerrojo puesto: revisa el secreto 'outlook-contrasena', pruebalo manualmente en "
            "outlook.cloud.microsoft y quita el cerrojo creando una nueva version con el texto "
            f"'{LIBRE}' en el secreto del cerrojo."
        )
