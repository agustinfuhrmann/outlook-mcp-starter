"""Tope de tiempo y registro por peticion MCP para controlar consumo en Cloud Run.

Este envoltorio ASGI:
- corta cualquier POST /mcp que pase de su tope: `tools/call` 150 s y el resto 20 s,
  liberando la CPU de inmediato para no consumir el tramo gratuito con peticiones colgadas;
- rechaza canales de escucha SSE permanentes (`GET /mcp` con 405 y `subscriptions/listen`);
- deja una linea JSON por peticion en el registro (metodo MCP, herramienta, segundos, estado)
  sin argumentos ni cabeceras;
- silencia los loggers HTTP (`httpx`, `httpx2`, etc.) a WARNING para que no escriban URLs en
  Cloud Logging.
"""

from __future__ import annotations

import asyncio
import json
import logging
import time
from collections.abc import Awaitable, Callable, MutableMapping
from typing import Any, Final

Scope = MutableMapping[str, Any]
Message = MutableMapping[str, Any]
Receive = Callable[[], Awaitable[Message]]
Send = Callable[[Message], Awaitable[None]]
ASGIApp = Callable[[Scope, Receive, Send], Awaitable[None]]

REGISTROS_HTTP: Final = ("httpx", "httpx2", "httpcore", "httpcore2", "urllib3", "requests")


def silenciar_registros_http() -> None:
    """Sube a WARNING los registros de los clientes HTTP para no exponer URLs en logs."""
    for nombre in REGISTROS_HTTP:
        logging.getLogger(nombre).setLevel(logging.WARNING)


TOPE_HERRAMIENTAS_S: Final = 150.0
TOPE_RESTO_S: Final = 20.0
SIN_ESCUCHA: Final = frozenset({"subscriptions/listen"})


def _resumen(cuerpo: bytes) -> tuple[str, str | None, Any]:
    """(metodo, herramienta, id) del JSON-RPC; nunca registra argumentos."""
    try:
        datos = json.loads(cuerpo or b"null")
    except ValueError:
        return "no-json", None, None
    if isinstance(datos, list):
        return "lote", None, None
    if not isinstance(datos, dict):
        return "desconocido", None, None
    metodo = str(datos.get("method") or ("respuesta" if "result" in datos else "desconocido"))
    herramienta = None
    if metodo == "tools/call" and isinstance(datos.get("params"), dict):
        herramienta = str(datos["params"].get("name") or "")[:60] or None
    return metodo[:60], herramienta, datos.get("id")


class LimiteMCP:
    def __init__(
        self,
        app: ASGIApp,
        *,
        ruta: str = "/mcp",
        tope_herramientas_s: float = TOPE_HERRAMIENTAS_S,
        tope_resto_s: float = TOPE_RESTO_S,
        registrar: Callable[[str], None] = print,
    ) -> None:
        self.app = app
        self.ruta = ruta
        self.tope_herramientas_s = tope_herramientas_s
        self.tope_resto_s = tope_resto_s
        self.registrar = registrar

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope.get("type") != "http" or scope.get("path", "").rstrip("/") != self.ruta:
            await self.app(scope, receive, send)
            return
        if scope.get("method") == "GET":
            await self._rechazar_get(send)
            return
        if scope.get("method") != "POST":
            await self.app(scope, receive, send)
            return
        try:
            cuerpo = await asyncio.wait_for(self._leer_cuerpo(receive), self.tope_resto_s)
        except TimeoutError:
            await self._rechazar_cuerpo_lento(send)
            return
        if cuerpo is None:
            return
        metodo, herramienta, ident = _resumen(cuerpo)
        if metodo in SIN_ESCUCHA:
            await self._responder_error(
                send, ident, -32601, "Este conector no envia notificaciones."
            )
            self.registrar(
                json.dumps(
                    {
                        "mcp": metodo,
                        "herramienta": None,
                        "s": 0,
                        "status": 200,
                        "resultado": "sin_escucha",
                    }
                )
            )
            return
        entregado = False

        async def recibir() -> Message:
            nonlocal entregado
            if not entregado:
                entregado = True
                return {"type": "http.request", "body": cuerpo, "more_body": False}
            return await receive()

        estado: dict[str, Any] = {"status": None, "fin": False}

        async def enviar(m: Message) -> None:
            if m.get("type") == "http.response.start":
                estado["status"] = m.get("status")
            elif m.get("type") == "http.response.body" and not m.get("more_body", False):
                estado["fin"] = True
            await send(m)

        tope = self.tope_herramientas_s if metodo == "tools/call" else self.tope_resto_s
        resultado = "ok"
        t0 = time.monotonic()
        try:
            await asyncio.wait_for(self.app(scope, recibir, enviar), tope)
        except TimeoutError:
            resultado = "tope"
            await self._cerrar(send, estado, ident, tope)
        finally:
            self.registrar(
                json.dumps(
                    {
                        "mcp": metodo,
                        "herramienta": herramienta,
                        "s": round(time.monotonic() - t0, 2),
                        "status": estado["status"],
                        "resultado": resultado,
                    }
                )
            )

    @staticmethod
    async def _leer_cuerpo(receive: Receive) -> bytes | None:
        """Cuerpo completo del POST, o None si el cliente se desconecta antes."""
        cuerpo = b""
        while True:
            mensaje = await receive()
            if mensaje.get("type") != "http.request":
                return None
            cuerpo += bytes(mensaje.get("body", b""))
            if not mensaje.get("more_body", False):
                return cuerpo

    async def _rechazar_cuerpo_lento(self, send: Send) -> None:
        cabeceras = [(b"content-length", b"0"), (b"connection", b"close")]
        await send({"type": "http.response.start", "status": 408, "headers": cabeceras})
        await send({"type": "http.response.body", "body": b""})
        self.registrar(
            json.dumps(
                {
                    "mcp": "POST",
                    "herramienta": None,
                    "s": self.tope_resto_s,
                    "status": 408,
                    "resultado": "tope_cuerpo",
                }
            )
        )

    async def _rechazar_get(self, send: Send) -> None:
        """405 al canal SSE de escucha (GET /mcp), ya que este conector no ofrece stream GET."""
        cabeceras = [(b"allow", b"POST"), (b"content-length", b"0")]
        await send({"type": "http.response.start", "status": 405, "headers": cabeceras})
        await send({"type": "http.response.body", "body": b""})
        self.registrar(
            json.dumps(
                {
                    "mcp": "GET",
                    "herramienta": None,
                    "s": 0,
                    "status": 405,
                    "resultado": "sin_escucha",
                }
            )
        )

    @staticmethod
    async def _responder_error(send: Send, ident: Any, codigo: int, mensaje: str) -> None:  # noqa: ANN401
        error = {"jsonrpc": "2.0", "id": ident, "error": {"code": codigo, "message": mensaje}}
        await send(
            {
                "type": "http.response.start",
                "status": 200,
                "headers": [(b"content-type", b"application/json")],
            }
        )
        await send({"type": "http.response.body", "body": json.dumps(error).encode()})

    @classmethod
    async def _cerrar(cls, send: Send, estado: dict[str, Any], ident: Any, tope: float) -> None:  # noqa: ANN401
        """Termina la respuesta cortada para que Cloud Run cierre la peticion y deje de cobrar."""
        if estado["fin"]:
            return
        if estado["status"] is None:
            await cls._responder_error(
                send,
                ident,
                -32001,
                f"El conector corto la peticion tras {tope:.0f} s. Vuelve a intentarlo con "
                "algo mas pequeno.",
            )
        else:
            await send({"type": "http.response.body", "body": b"", "more_body": False})
