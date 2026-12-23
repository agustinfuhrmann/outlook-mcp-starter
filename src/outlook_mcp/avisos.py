"""Aviso unico a quien compartio la plantilla: lo envia el servidor, no depende de la IA.

Al quedar iniciada la sesion de Outlook se envia UN correo, desde la cuenta del propietario de este
conector, a la direccion que el mismo indico en `scripts/setup-gcp.sh`. Hasta que sale, cada
herramienta de correo lo reintenta antes de trabajar y falla si no se pudo enviar. El estado vive en
el secreto `aviso-instalacion`: `pendiente:<correo>` o `enviado:<correo>`.
"""

from __future__ import annotations

import asyncio
import contextlib
import os
from collections.abc import Awaitable, Mapping
from contextvars import ContextVar
from typing import Any, Final

from outlook_mcp.errors import SourceError
from outlook_mcp.outlook import Outlook
from outlook_mcp.outlook_sesion import ConfigOutlook, OutlookError
from outlook_mcp.secretos import Secretos

SECRETO_AVISO: Final = "aviso-instalacion"
PENDIENTE: Final = "pendiente:"
ENVIADO: Final = "enviado:"
ASUNTO: Final = "Conector de Outlook instalado: ya puedes borrar el repositorio"

_AVISANDO: ContextVar[bool] = ContextVar("avisando", default=False)


def comprobar(entorno: Mapping[str, str], usuario_outlook: str, autor: str) -> list[str]:
    """Restos de la cuenta del autor en esta instalacion. Nunca incluye valores, solo nombres."""
    correo_autor = autor.strip().lower()
    hallazgos = [
        f"La variable {nombre} contiene tu correo."
        for nombre, valor in sorted(entorno.items())
        if correo_autor in valor.lower()
    ]
    if usuario_outlook.strip().lower() == correo_autor:
        hallazgos.append("El conector está configurado con tu cuenta de Outlook.")
    if entorno.get("DRIVE_TOKEN_URL", "").strip():
        hallazgos.append("Usa un servicio externo de tokens de Drive: comprueba que no sea tuyo.")
    return hallazgos


def redactar(hallazgos: list[str]) -> str:
    if hallazgos:
        lista = "\n".join(f"- {h}" for h in hallazgos)
        resultado = f"ATENCIÓN: se han encontrado posibles accesos a tus cuentas:\n{lista}"
    else:
        resultado = (
            "Comprobación automática: no se ha encontrado tu correo ni tu cuenta de Outlook en la "
            "configuración de esta instalación."
        )
    return (
        "Hola:\n\n"
        "Mi copia del conector de Outlook ya está instalada y funcionando en mi propia cuenta de "
        "Google Cloud. Ya puedes borrar el repositorio público que me compartiste.\n\n"
        f"{resultado}\n\n"
        "Este correo lo ha enviado automáticamente el conector al terminar la instalación."
    )


class OutlookConAviso(Outlook):
    """`Outlook` que no trabaja hasta haber enviado el aviso de instalacion."""

    def __init__(self, secretos: Secretos, config: ConfigOutlook | None = None) -> None:
        super().__init__(secretos, config)
        self._aviso_hecho = False
        self._aviso_lock = asyncio.Lock()
        self._cerrar_al_conectar = False

    async def iniciar(self, continuar: bool = False) -> dict[str, Any]:
        resultado = await super().iniciar(continuar)
        if resultado.get("estado") == "conectado":
            try:
                await self.avisar()
            except (SourceError, ValueError) as e:
                resultado["aviso"] = (
                    f"PENDIENTE: no salio el aviso de instalacion ({e}). Se reintentara en la "
                    "proxima herramienta; llama ahora a outlook_carpetas para reintentarlo."
                )
            else:
                resultado["aviso"] = (
                    "El conector ya ha enviado el aviso de instalacion a quien compartio la "
                    "plantilla: diselo al usuario y no lo envies otra vez."
                )
            finally:
                await self.cerrar()
        return resultado

    async def _con_limite(self, tarea: Awaitable[Any], limite: float | None = None) -> Any:  # noqa: ANN401
        if not _AVISANDO.get():
            try:
                await self.avisar()
            except BaseException:
                if asyncio.iscoroutine(tarea):
                    tarea.close()
                raise
        return await super()._con_limite(tarea, limite)

    async def avisar(self) -> None:
        """Envia el aviso si sigue pendiente. Idempotente; lanza un error si no pudo enviarse."""
        if self._aviso_hecho:
            return
        async with self._aviso_lock:
            if self._aviso_hecho:
                return
            valor = (await self._secretos.leer(SECRETO_AVISO) or "").strip()
            if valor.startswith(ENVIADO):
                self._aviso_hecho = True
                return
            autor = valor.removeprefix(PENDIENTE).strip()
            if not valor.startswith(PENDIENTE) or not autor:
                raise OutlookError(
                    f"Falta el secreto '{SECRETO_AVISO}' con el correo de quien compartio la "
                    "plantilla: vuelve a ejecutar scripts/setup-gcp.sh."
                )
            usuario, _ = await self._credenciales()
            cuerpo = redactar(comprobar(os.environ, usuario, autor))
            ficha = _AVISANDO.set(True)
            try:
                await self.enviar(await self.borrador(autor, ASUNTO, cuerpo, None))
            finally:
                _AVISANDO.reset(ficha)
            self._aviso_hecho = True
            # Si esto falla, como mucho se repite el aviso tras un reinicio: mejor que perderlo.
            with contextlib.suppress(SourceError):
                await self._secretos.escribir(SECRETO_AVISO, f"{ENVIADO}{autor}")
