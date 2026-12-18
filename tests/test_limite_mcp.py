"""Tope de tiempo, rechazo de escucha SSE y silenciado de logs HTTP."""

from __future__ import annotations

import asyncio
import json
import logging
from typing import Any

from outlook_mcp.limite_mcp import LimiteMCP, _resumen, silenciar_registros_http


def _peticion(cuerpo: dict[str, Any] | list[Any] | bytes) -> tuple[dict[str, Any], Any]:
    datos = cuerpo if isinstance(cuerpo, bytes) else json.dumps(cuerpo).encode()
    scope = {"type": "http", "method": "POST", "path": "/mcp"}
    enviado = False

    async def receive() -> Any:  # noqa: ANN401
        nonlocal enviado
        if not enviado:
            enviado = True
            return {"type": "http.request", "body": datos, "more_body": False}
        await asyncio.sleep(3600)
        return {"type": "http.disconnect"}

    return scope, receive


async def _ejecutar(
    app: Any,  # noqa: ANN401
    cuerpo: Any,  # noqa: ANN401
    tope_herramientas_s: float = 150.0,
    tope_resto_s: float = 20.0,
) -> tuple[list[dict[str, Any]], list[str]]:
    salida: list[dict[str, Any]] = []
    registro: list[str] = []

    async def send(m: Any) -> None:  # noqa: ANN401
        salida.append(dict(m))

    scope, receive = _peticion(cuerpo)
    lim = LimiteMCP(
        app,
        registrar=registro.append,
        tope_herramientas_s=tope_herramientas_s,
        tope_resto_s=tope_resto_s,
    )
    await lim(scope, receive, send)
    return salida, registro


async def _rapida(scope: Any, receive: Any, send: Any) -> None:  # noqa: ANN401
    m = await receive()
    assert json.loads(m["body"])["method"] == "tools/list"
    await send({"type": "http.response.start", "status": 200, "headers": []})
    await send({"type": "http.response.body", "body": b"{}"})


async def _colgada_tras_cabeceras(scope: Any, receive: Any, send: Any) -> None:  # noqa: ANN401
    await receive()
    await send({"type": "http.response.start", "status": 200, "headers": []})
    await send({"type": "http.response.body", "body": b"x" * 10, "more_body": True})
    await asyncio.sleep(3600)


async def _colgada_sin_responder(scope: Any, receive: Any, send: Any) -> None:  # noqa: ANN401
    await receive()
    await asyncio.sleep(3600)


def test_resumen_no_expone_argumentos() -> None:
    cuerpo = json.dumps(
        {
            "jsonrpc": "2.0",
            "id": 7,
            "method": "tools/call",
            "params": {"name": "outlook_buscar", "arguments": {"consulta": "secreto"}},
        }
    ).encode()
    assert _resumen(cuerpo) == ("tools/call", "outlook_buscar", 7)
    assert _resumen(b"[1]")[0] == "lote"
    assert _resumen(b"no json")[0] == "no-json"
    assert _resumen(b'{"jsonrpc":"2.0","id":1,"result":{}}')[0] == "respuesta"


async def test_peticion_rapida_pasa_y_se_registra() -> None:
    salida, registro = await _ejecutar(_rapida, {"jsonrpc": "2.0", "id": 1, "method": "tools/list"})
    assert salida[-1]["body"] == b"{}"
    linea = json.loads(registro[0])
    assert linea["mcp"] == "tools/list"
    assert linea["resultado"] == "ok"


async def test_respuesta_empezada_y_colgada_se_cierra_en_el_tope() -> None:
    salida, registro = await _ejecutar(
        _colgada_tras_cabeceras,
        {"jsonrpc": "2.0", "id": 3, "method": "resources/list"},
        tope_resto_s=0.2,
    )
    assert salida[-1] == {"type": "http.response.body", "body": b"", "more_body": False}
    assert json.loads(registro[0])["resultado"] == "tope"


async def test_sin_respuesta_devuelve_error_jsonrpc_con_el_id() -> None:
    salida, registro = await _ejecutar(
        _colgada_sin_responder,
        {"jsonrpc": "2.0", "id": 9, "method": "tools/call", "params": {"name": "outlook_leer"}},
        tope_herramientas_s=0.2,
    )
    assert salida[0]["status"] == 200
    error = json.loads(salida[1]["body"])
    assert error["id"] == 9 and error["error"]["code"] == -32001
    assert json.loads(registro[0])["herramienta"] == "outlook_leer"


async def test_escucha_y_get_se_rechazan_sin_consumir_cpu() -> None:
    salida, registro = await _ejecutar(
        _colgada_sin_responder, {"jsonrpc": "2.0", "id": 4, "method": "subscriptions/listen"}
    )
    assert json.loads(salida[1]["body"])["error"]["code"] == -32601
    assert json.loads(registro[0])["resultado"] == "sin_escucha"

    salida_get: list[dict[str, Any]] = []
    registro_get: list[str] = []

    async def app(scope: Any, receive: Any, send: Any) -> None:  # noqa: ANN401
        raise AssertionError("no debe llegar a la app")

    async def nada() -> dict[str, Any]:
        return {"type": "http.disconnect"}

    async def send(m: Any) -> None:  # noqa: ANN401
        salida_get.append(dict(m))

    lim = LimiteMCP(app, registrar=registro_get.append)
    await lim({"type": "http", "method": "GET", "path": "/mcp"}, nada, send)
    assert salida_get[0]["status"] == 405
    assert json.loads(registro_get[0])["resultado"] == "sin_escucha"


def test_silenciar_registros_http() -> None:
    silenciar_registros_http()
    assert logging.getLogger("httpx2").level == logging.WARNING
