"""Guardar en Drive un adjunto recibido en Outlook sin pasar los bytes por la IA."""

from __future__ import annotations

from typing import Any, Final, Protocol

from outlook_mcp.errors import SourceError
from outlook_mcp.outlook_correo import InfoAdjunto

LIMITE_RECIBIDO: Final = 25 * 1024 * 1024


class RecibidoError(SourceError):
    """No hay adjunto que guardar, o no se puede."""


class VariosAdjuntos(RecibidoError):
    """El mensaje tiene varios adjuntos y no se indico cual: se devuelve la lista."""

    def __init__(self, opciones: list[InfoAdjunto]) -> None:
        super().__init__("El mensaje tiene varios adjuntos: indica `nombre`.")
        self.opciones = opciones


class Origen(Protocol):
    async def listar_adjuntos(self, id_mensaje: str) -> list[InfoAdjunto]: ...
    async def bajar_adjunto(self, id_mensaje: str, adjunto: InfoAdjunto) -> bytes: ...


class Destino(Protocol):
    async def guardar_sin_pisar(
        self, carpeta_id: str, nombre: str, datos: bytes, mime: str
    ) -> dict[str, str]: ...


def elegir(adjuntos: list[InfoAdjunto], nombre: str | None) -> InfoAdjunto:
    """El adjunto pedido por nombre, o el unico. Varios sin nombre: `VariosAdjuntos`."""
    if not adjuntos:
        raise RecibidoError("El mensaje no tiene adjuntos.")
    if nombre and nombre.strip():
        buscado = nombre.strip().casefold()
        for a in adjuntos:
            if a.nombre.casefold() == buscado:
                return a
        raise RecibidoError(
            f"No hay un adjunto llamado {nombre.strip()!r}. Adjuntos: "
            + ", ".join(repr(a.nombre) for a in adjuntos)
            + "."
        )
    if len(adjuntos) > 1:
        raise VariosAdjuntos(adjuntos)
    return adjuntos[0]


def _demasiado(a: InfoAdjunto) -> RecibidoError:
    return RecibidoError(
        f"{a.nombre!r} supera el limite de {LIMITE_RECIBIDO // (1024 * 1024)} MB: no se guarda."
    )


async def guardar(
    origen: Origen,
    destino: Destino,
    id_mensaje: str,
    nombre: str | None,
    carpeta_drive_id: str | None,
) -> dict[str, Any]:
    """Guarda el adjunto en Drive (raiz de Mi unidad si no hay carpeta) y devuelve su enlace."""
    if not id_mensaje.strip():
        raise RecibidoError("Falta el id del mensaje.")
    lista = await origen.listar_adjuntos(id_mensaje.strip())
    try:
        elegido = elegir(lista, nombre)
    except VariosAdjuntos as e:
        return {
            "guardado": False,
            "adjuntos": [
                {"nombre": a.nombre, "tipo": a.mime, "tamano": a.tamano} for a in e.opciones
            ],
            "nota": "Hay varios adjuntos: vuelve a llamar con `nombre`.",
        }
    if elegido.tamano > LIMITE_RECIBIDO:
        raise _demasiado(elegido)
    datos = await origen.bajar_adjunto(id_mensaje.strip(), elegido)
    if len(datos) > LIMITE_RECIBIDO:
        raise _demasiado(elegido)
    subido = await destino.guardar_sin_pisar(
        (carpeta_drive_id or "").strip() or "root",
        elegido.nombre,
        datos,
        elegido.mime or "application/octet-stream",
    )
    return {"guardado": True, **subido, "tamano": len(datos)}
