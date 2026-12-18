"""Archivos de Google Drive que se adjuntan a un correo de Outlook, con tope de tamano."""

from __future__ import annotations

from typing import Final, Protocol

from outlook_mcp.drive import Adjunto
from outlook_mcp.errors import SourceError

LIMITE_BYTES: Final = 20 * 1024 * 1024
MAX_ADJUNTOS: Final = 10


class AdjuntoError(SourceError):
    """Adjuntos no validos (vacios, demasiados o demasiado grandes)."""


class ConDrive(Protocol):
    async def adjunto(self, archivo_id: str, maximo: int) -> Adjunto: ...


def validar_ids(ids: list[str] | None) -> list[str]:
    """Ids limpios y sin repetir. Lista vacia o None = sin adjuntos."""
    limpios = list(dict.fromkeys(i.strip() for i in (ids or []) if i and i.strip()))
    if len(limpios) > MAX_ADJUNTOS:
        raise AdjuntoError(f"Demasiados adjuntos (maximo {MAX_ADJUNTOS}).")
    return limpios


async def reunir(drive: ConDrive, ids: list[str] | None) -> list[Adjunto]:
    """Descarga los adjuntos y comprueba el limite total (20 MB). Sin ids devuelve []."""
    restante = LIMITE_BYTES
    salida: list[Adjunto] = []
    for archivo_id in validar_ids(ids):
        adjunto = await drive.adjunto(archivo_id, restante)
        restante -= len(adjunto.datos)
        if restante < 0:
            raise AdjuntoError(_demasiado())
        salida.append(adjunto)
    return salida


def _demasiado() -> str:
    return (
        f"Los adjuntos superan el limite de {LIMITE_BYTES // (1024 * 1024)} MB en total: "
        "adjunta menos archivos o uno mas pequeno."
    )
