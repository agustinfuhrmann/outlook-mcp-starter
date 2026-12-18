"""Tools MCP de Outlook: registro, esquemas, confirmacion y Drive opcional."""

from __future__ import annotations

from typing import Any

import httpx2
import pytest
from mcp.server.mcpserver import MCPServer
from mcp.server.mcpserver.exceptions import ToolError

from outlook_mcp import server
from outlook_mcp.outlook import Outlook
from outlook_mcp.outlook_sesion import OutlookError, SesionCaducada

OUTLOOK_TOOLS = {
    "iniciar_outlook",
    "outlook_carpetas",
    "outlook_buscar",
    "outlook_buscar_persona",
    "outlook_leer",
    "outlook_borrador",
    "outlook_enviar",
    "outlook_guardar_adjunto",
}


class OutlookFalso:
    def __init__(self) -> None:
        self.enviados: list[str] = []
        self.error: Exception | None = None
        self.mensajes: list[dict[str, Any]] = []
        self.truncado = False

    async def iniciar(self, continuar: bool) -> dict[str, Any]:
        return {"estado": "numero", "numero": "42", "continuar": continuar}

    async def carpetas(self) -> list[dict[str, Any]]:
        return [{"id": "F1", "nombre": "Recibidos", "no_leidos": 2}]

    async def buscar(self, consulta: str, carpeta: str, maximo: int) -> dict[str, Any]:
        if self.error:
            raise self.error
        return {
            "mensajes": self.mensajes,
            "total": len(self.mensajes) + (5 if self.truncado else 0),
            "truncated": self.truncado,
        }

    async def buscar_persona(self, consulta: str, maximo: int = 10) -> dict[str, Any]:
        if self.error:
            raise self.error
        if len(consulta.strip()) < 2:
            raise ValueError("Indica un nombre o parte del correo (minimo 2 caracteres).")
        return {
            "personas": self.mensajes,
            "total": len(self.mensajes) + (4 if self.truncado else 0),
            "truncated": self.truncado,
            "fuentes": ["directorio", "contactos"],
            **({"fuentes_omitidas": ["correspondencia:archivo"]} if self.truncado else {}),
        }

    async def leer(self, id_mensaje: str) -> dict[str, Any]:
        return {
            "id": id_mensaje,
            "texto": "hola",
            "adjuntos": ["a.pdf"],
            "change_key": "CK-INTERNO",
            "de_correo": "a@upv.es",
            "para_correos": ["b@upv.es"],
            "truncated": True,
        }

    async def borrador(
        self,
        para: str,
        asunto: str,
        cuerpo: str,
        responder: str | None,
        adjuntos: list[Any] | None = None,
        cc: str = "",
        bcc: str = "",
    ) -> str:
        if not para:
            raise ValueError("Falta al menos un destinatario en 'para'.")
        return "bor1"

    async def enviar(self, id_borrador: str) -> None:
        self.enviados.append(id_borrador)


async def _web(falso: OutlookFalso | None) -> tuple[MCPServer, httpx2.AsyncClient]:
    http = httpx2.AsyncClient()
    return server.construir_outlook(falso), http  # type: ignore[arg-type]


async def _llamar(web: MCPServer, nombre: str, **args: object) -> dict[str, Any]:
    r = await web.call_tool(nombre, dict(args))
    assert not r.is_error, r  # type: ignore[union-attr]
    return dict(r.structured_content or {})  # type: ignore[union-attr]


async def _falla(web: MCPServer, nombre: str, **args: object) -> str:
    with pytest.raises(ToolError) as exc:
        await web.call_tool(nombre, dict(args))
    return str(exc.value)


async def test_registradas_todas_las_tools_y_redirecciones() -> None:
    web, http = await _web(None)
    async with http:
        tools = {t.name: t.description or "" for t in await web.list_tools()}
    assert set(tools) == OUTLOOK_TOOLS
    assert "iniciar_outlook" in tools["outlook_buscar"]
    assert "outlook_leer" in tools["outlook_buscar"] and "outlook_buscar" in tools["outlook_leer"]
    assert "outlook_borrador" in tools["outlook_buscar_persona"]
    assert "outlook_buscar" in tools["outlook_buscar_persona"]
    assert "outlook_enviar" in tools["outlook_borrador"]
    assert "outlook_borrador" in tools["outlook_enviar"]
    assert "confirmado=true" in tools["outlook_enviar"]


async def test_buscar_carpetas_y_leer() -> None:
    falso = OutlookFalso()
    web, http = await _web(falso)
    async with http:
        c = await _llamar(web, "outlook_carpetas")
        assert c == {
            "carpetas": [{"id": "F1", "nombre": "Recibidos", "no_leidos": 2}],
            "meta": {"total": 1},
        }
        r = await _llamar(web, "outlook_buscar", consulta="beca")
        assert r["mensajes"] == [] and r["meta"]["truncated"] is False
        falso.mensajes, falso.truncado = [{"id": "1"}], True
        r = await _llamar(web, "outlook_buscar")
        assert r["meta"]["truncated"] is True and r["meta"]["total_matching"] == 6
        leido = await _llamar(web, "outlook_leer", id="x")
        assert leido["meta"]["truncated"] is True
        for interno in ("change_key", "de_correo", "para_correos"):
            assert interno not in leido["mensaje"]

        falso.mensajes, falso.truncado = [], False
        pers = await _llamar(web, "outlook_buscar_persona", consulta="Javi")
        assert pers["personas"] == [] and pers["meta"]["truncated"] is False
        assert pers["meta"]["fuentes"] == ["directorio", "contactos"]
        falso.mensajes = [{"nombre": "Javi", "correo": "javi@inf.upv.es"}]
        falso.truncado = True
        pers2 = await _llamar(web, "outlook_buscar_persona", consulta="Javi", max=1)
        assert pers2["meta"]["truncated"] is True and pers2["meta"]["total_matching"] == 5
        assert "correspondencia:archivo" in pers2["meta"]["coverage_note"]
        assert "2 caracteres" in await _falla(web, "outlook_buscar_persona", consulta="a")


async def test_sesion_caducada_llega_como_error_claro() -> None:
    falso = OutlookFalso()
    falso.error = SesionCaducada("La sesion ha caducado: ejecuta iniciar_outlook.")
    web, http = await _web(falso)
    async with http:
        assert "iniciar_outlook" in await _falla(web, "outlook_buscar")


async def test_borrador_no_envia_y_enviar_exige_confirmado() -> None:
    falso = OutlookFalso()
    web, http = await _web(falso)
    async with http:
        r = await _llamar(web, "outlook_borrador", para="a@x.es", asunto="s", cuerpo="c")
        assert r == {"id_borrador": "bor1", "enviado": False, "adjuntos": []}
        assert not falso.enviados
        assert "destinatario" in await _falla(
            web, "outlook_borrador", para="", asunto="s", cuerpo="c"
        )
        assert "confirmado=true" in await _falla(web, "outlook_enviar", id_borrador="bor1")
        await _falla(web, "outlook_enviar", id_borrador="bor1", confirmado=False)
        assert not falso.enviados
        r = await _llamar(web, "outlook_enviar", id_borrador="bor1", confirmado=True)
        assert r["enviado"] is True and falso.enviados == ["bor1"]


async def test_drive_none_da_error_claro_solo_al_usar_adjuntos() -> None:
    falso = OutlookFalso()
    web, http = await _web(falso)
    async with http:
        msg_bor = await _falla(
            web,
            "outlook_borrador",
            para="a@x.es",
            asunto="s",
            cuerpo="c",
            adjuntos_drive=["file1234567890"],
        )
        assert "Google Drive no esta configurado" in msg_bor
        msg_save = await _falla(web, "outlook_guardar_adjunto", id_mensaje="m1")
        assert "Google Drive no esta configurado" in msg_save


async def test_sin_outlook_configurado_avisa() -> None:
    web, http = await _web(None)
    async with http:
        assert "no esta configurado" in await _falla(web, "outlook_buscar")


def test_outlook_real_cumple_la_interfaz_que_usa_el_servidor() -> None:
    for metodo in ("iniciar", "carpetas", "buscar", "buscar_persona", "leer", "borrador", "enviar"):
        assert callable(getattr(Outlook, metodo))
    assert issubclass(SesionCaducada, OutlookError)


@pytest.mark.parametrize("nombre", sorted(OUTLOOK_TOOLS))
async def test_todas_con_esquema(nombre: str) -> None:
    web, http = await _web(None)
    async with http:
        tools = {t.name: t for t in await web.list_tools()}
    assert tools[nombre].input_schema["type"] == "object"
