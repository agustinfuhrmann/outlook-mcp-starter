"""Adjuntos de Drive para enviar y guardar adjuntos recibidos de Outlook."""

from __future__ import annotations

import base64
from typing import Any

import pytest

from outlook_mcp import adjuntos as a
from outlook_mcp import outlook_correo as c
from outlook_mcp import recibidos as r
from outlook_mcp import server
from outlook_mcp.drive import Adjunto, DriveClient, DriveError, DriveFile, con_sufijo
from outlook_mcp.outlook_correo import InfoAdjunto
from tests.test_outlook import _ok, _outlook


class DriveFalso:
    def __init__(self, archivos: dict[str, Adjunto]) -> None:
        self.archivos = archivos

    async def adjunto(self, archivo_id: str, maximo: int) -> Adjunto:
        f = self.archivos[archivo_id]
        if len(f.datos) > maximo:
            raise DriveError(f"{f.nombre!r} supera el limite de adjuntos.")
        return f


PDF = Adjunto("Documento.pdf", "application/pdf", b"%PDF-1.4 hola")
A = InfoAdjunto("a1", "Resguardo.pdf", "application/pdf", 10)
B = InfoAdjunto("a2", "Notas.xlsx", "application/vnd.ms-excel", 20)


async def test_adjuntos_limites_y_deduplicacion() -> None:
    assert await a.reunir(DriveFalso({}), None) == []
    assert await a.reunir(DriveFalso({"x": PDF}), ["x", "x"]) == [PDF]
    with pytest.raises(a.AdjuntoError, match="Demasiados"):
        await a.reunir(DriveFalso({}), [str(i) for i in range(a.MAX_ADJUNTOS + 1)])
    mitad = Adjunto("m.bin", "application/octet-stream", b"0" * (a.LIMITE_BYTES // 2 + 1))
    with pytest.raises(DriveError, match="limite"):
        await a.reunir(DriveFalso({"a": mitad, "b": mitad}), ["a", "b"])


class Resp:
    def __init__(self, status: int, cuerpo: Any = None, contenido: bytes = b"") -> None:  # noqa: ANN401
        self.status_code, self._c, self.content, self.text = status, cuerpo, contenido, ""

    def json(self) -> Any:  # noqa: ANN401
        return self._c


class HttpDrive:
    def __init__(self) -> None:
        self.llamadas: list[tuple[str, dict[str, str]]] = []

    async def get(self, url: str, **kw: Any) -> Resp:  # noqa: ANN401
        self.llamadas.append((url, kw.get("params", {})))
        google = "application/vnd.google-apps."
        if url.endswith("/export"):
            return Resp(200, contenido=b"%PDF")
        if url.endswith("/doc"):
            return Resp(200, {"name": "Acta", "mimeType": google + "document"})
        if url.endswith("/carpeta"):
            return Resp(200, {"name": "C", "mimeType": google + "folder"})
        return Resp(200, {"name": "grande.zip", "mimeType": "application/zip", "size": "999"})


async def test_drive_exporta_docs_y_respeta_limite() -> None:
    http = HttpDrive()
    d = DriveClient(http=http, _token="t", _caduca=1e18)  # type: ignore[arg-type]
    f = await d.adjunto("doc", 1000)
    assert (f.nombre, f.mime, f.datos) == ("Acta.pdf", "application/pdf", b"%PDF")
    with pytest.raises(DriveError, match="carpeta"):
        await d.adjunto("carpeta", 1000)
    with pytest.raises(DriveError, match="supera el limite"):
        await d.adjunto("zip", 100)


class OrigenFalso:
    def __init__(self, lista: list[InfoAdjunto], datos: bytes = b"%PDF") -> None:
        self.lista, self.datos, self.bajados = lista, datos, 0

    async def listar_adjuntos(self, id_mensaje: str) -> list[InfoAdjunto]:
        return self.lista

    async def bajar_adjunto(self, id_mensaje: str, adjunto: InfoAdjunto) -> bytes:
        self.bajados += 1
        return self.datos


class DestinoFalso:
    def __init__(self) -> None:
        self.subidos: list[tuple[str, str, bytes, str]] = []

    async def guardar_sin_pisar(
        self, carpeta_id: str, nombre: str, datos: bytes, mime: str
    ) -> dict[str, str]:
        self.subidos.append((carpeta_id, nombre, datos, mime))
        return {"id": "d1", "nombre": nombre, "enlace": "https://drive.google.com/file/d/d1/view"}


async def test_recibidos_varios_sin_nombre_lista_y_no_guarda() -> None:
    origen, destino = OrigenFalso([A, B]), DestinoFalso()
    res = await r.guardar(origen, destino, "m1", None, None)
    assert res["guardado"] is False
    assert [x["nombre"] for x in res["adjuntos"]] == ["Resguardo.pdf", "Notas.xlsx"]
    assert origen.bajados == 0 and destino.subidos == []


async def test_recibidos_limite_25_mb() -> None:
    grande = InfoAdjunto("g", "grande.zip", "application/zip", r.LIMITE_RECIBIDO + 1)
    origen = OrigenFalso([grande])
    with pytest.raises(r.RecibidoError, match="25 MB"):
        await r.guardar(origen, DestinoFalso(), "m1", None, None)
    assert origen.bajados == 0


def test_sufijo_y_create_attachment() -> None:
    assert con_sufijo("a.pdf", 2) == "a (2).pdf"
    assert con_sufijo("sin_extension", 2) == "sin_extension (2)"
    p = c.pedir_adjunto("bor1", "Documento.pdf", "application/pdf", b"hola")
    assert p["Body"]["__type"] == "CreateAttachmentRequest:#Exchange"
    assert base64.b64decode(p["Body"]["Attachments"][0]["Content"]) == b"hola"


async def test_drive_nunca_sobrescribe(monkeypatch: pytest.MonkeyPatch) -> None:
    d = DriveClient(http=None, _token="t", _caduca=1e18)  # type: ignore[arg-type]
    existentes = {"Resguardo.pdf", "Resguardo (2).pdf"}
    subidos: list[str] = []

    async def listar(carpeta: str, *, nombre: str | None = None) -> list[DriveFile]:
        return [DriveFile("x", nombre, "", 1)] if nombre in existentes else []

    async def subir(carpeta: str, nombre: str, datos: bytes, mime: str) -> DriveFile:
        subidos.append(nombre)
        return DriveFile("nuevo", nombre, mime, len(datos))

    monkeypatch.setattr(d, "listar", listar)
    monkeypatch.setattr(d, "subir", subir)
    res = await d.guardar_sin_pisar("root", "Resguardo.pdf", b"x", "application/pdf")
    assert subidos == ["Resguardo (3).pdf"] and res["nombre"] == "Resguardo (3).pdf"


async def test_outlook_adjuntos_reales_y_tool_con_drive() -> None:
    ol, pagina = _outlook(
        [
            _ok(
                {
                    "ResponseClass": "Success",
                    "Items": [
                        {
                            "ItemId": {"Id": "m1"},
                            "Attachments": [
                                {
                                    "AttachmentId": {"Id": "a1"},
                                    "Name": "Resguardo.pdf",
                                    "ContentType": "application/pdf",
                                    "Size": 7,
                                }
                            ],
                        }
                    ],
                }
            )
        ]
    )
    lista = await ol.listar_adjuntos("m1")
    assert [x.nombre for x in lista] == ["Resguardo.pdf"]
    assert pagina.llamadas[0][0] == "GetItem"

    outlook_srv = server.construir_outlook(OrigenFalso([A, B]), DestinoFalso())  # type: ignore[arg-type]
    res = await outlook_srv.call_tool("outlook_guardar_adjunto", {"id_mensaje": "m1"})
    assert res.structured_content["guardado"] is False  # type: ignore[union-attr]
    res2 = await outlook_srv.call_tool(
        "outlook_guardar_adjunto", {"id_mensaje": "m1", "nombre": "Notas.xlsx"}
    )
    assert res2.structured_content["nombre"] == "Notas.xlsx"  # type: ignore[union-attr]
