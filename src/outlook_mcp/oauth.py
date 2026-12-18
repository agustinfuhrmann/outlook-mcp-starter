"""OAuth 2.1 para conectores MCP remotos: solo permite entrar al correo de Google autorizado.

El cliente MCP (ChatGPT, Claude, etc.) ejecuta el flujo OAuth del protocolo MCP
(descubrimiento, registro dinamico de cliente, PKCE) y este servidor delega la autenticacion
en Google: solo emite tokens si Google confirma que el correo verificado coincide con
`OAUTH_CORREO`.

Sin estado: el contenedor de Cloud Run puede apagarse cuando no hay trafico, asi que el id de
cliente, el estado del flujo, el codigo y los tokens van firmados con HMAC (campo `firma` en
`OAUTH_CONFIG` o `OAUTH_FIRMA`).
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import json
import os
import time
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from typing import Any, Final
from urllib.parse import parse_qs, urlencode, urlparse

import httpx2
from starlette.requests import Request
from starlette.responses import JSONResponse, PlainTextResponse, RedirectResponse, Response
from starlette.types import ASGIApp, Receive, Scope, Send

GOOGLE_AUTH: Final = "https://accounts.google.com/o/oauth2/v2/auth"
GOOGLE_TOKEN: Final = "https://oauth2.googleapis.com/token"
GOOGLE_EMISORES: Final = ("accounts.google.com", "https://accounts.google.com")
HOSTS_REDIRECCION: Final = (
    "chatgpt.com",
    "openai.com",
    "claude.ai",
    "claude.com",
    "localhost",
    "127.0.0.1",
)
CODIGO_S: Final = 300
ACCESO_S: Final = 3600
REFRESCO_S: Final = 180 * 24 * 3600
FLUJO_S: Final = 600


def _b64(datos: bytes) -> str:
    return base64.urlsafe_b64encode(datos).rstrip(b"=").decode()


def _de_b64(texto: str) -> bytes:
    return base64.urlsafe_b64decode(texto + "=" * (-len(texto) % 4))


@dataclass(frozen=True)
class Firmador:
    """Textos firmados `v1.<json b64>.<hmac b64>` con caducidad (`exp`) y tipo (`k`)."""

    secreto: bytes

    def firmar(self, tipo: str, datos: dict[str, Any], vida_s: int | None) -> str:
        cuerpo = {**datos, "k": tipo}
        if vida_s is not None:
            cuerpo["exp"] = int(time.time()) + vida_s
        carga = _b64(json.dumps(cuerpo, separators=(",", ":"), sort_keys=True).encode())
        firma = _b64(hmac.new(self.secreto, f"v1.{carga}".encode(), hashlib.sha256).digest())
        return f"v1.{carga}.{firma}"

    def leer(self, tipo: str, texto: str) -> dict[str, Any] | None:
        """Devuelve los datos si la firma, el tipo y la caducidad son validos; si no, None."""
        partes = texto.split(".")
        if len(partes) != 3 or partes[0] != "v1":
            return None
        esperada = _b64(hmac.new(self.secreto, f"v1.{partes[1]}".encode(), hashlib.sha256).digest())
        if not hmac.compare_digest(esperada, partes[2]):
            return None
        try:
            datos = json.loads(_de_b64(partes[1]))
        except ValueError:
            return None
        if not isinstance(datos, dict) or datos.get("k") != tipo:
            return None
        if "exp" in datos and int(datos["exp"]) < int(time.time()):
            return None
        return datos


def _hosts_permitidos() -> tuple[str, ...]:
    extra = [
        h.strip().lower().lstrip(".")
        for h in os.environ.get("OAUTH_EXTRA_REDIRECT_HOSTS", "").split(",")
        if h.strip()
    ]
    return (*HOSTS_REDIRECCION, *extra)


def redireccion_valida(uri: str) -> bool:
    p = urlparse(uri)
    host = (p.hostname or "").lower()
    if not host:
        return False
    if host in ("localhost", "127.0.0.1"):
        return p.scheme in ("http", "https")
    if p.scheme != "https":
        return False
    return any(host == h or host.endswith("." + h) for h in _hosts_permitidos())


def pkce_ok(verificador: str, reto: str) -> bool:
    calculado = _b64(hashlib.sha256(verificador.encode()).digest())
    return bool(verificador) and hmac.compare_digest(calculado, reto)


def correo_de_id_token(id_token: str, cliente_google: str) -> str | None:
    """Correo verificado del id_token de Google, o None si no es valido.

    El id_token llega directamente del endpoint de tokens de Google por TLS en el canje del
    codigo, asi que (OpenID Connect Core 3.1.3.7) basta validar emisor, audiencia y caducidad.
    """
    try:
        carga = json.loads(_de_b64(id_token.split(".")[1]))
    except (IndexError, ValueError):
        return None
    if carga.get("iss") not in GOOGLE_EMISORES or carga.get("aud") != cliente_google:
        return None
    if int(carga.get("exp", 0)) < int(time.time()) or carga.get("email_verified") is not True:
        return None
    correo = carga.get("email")
    return str(correo).lower() if correo else None


@dataclass
class ConfigOAuth:
    firma: bytes
    google_id: str
    google_secreto: str
    correo: str
    clave_antigua: str = ""

    @classmethod
    def desde_entorno(cls) -> ConfigOAuth | None:
        correo = os.environ.get("OAUTH_CORREO", "").strip()
        if not correo:
            return None
        compartido = os.environ.get("OAUTH_CONFIG", "").strip()
        if compartido:
            datos = json.loads(compartido)
            firma = str(datos.get("firma", ""))
            google_id = str(datos.get("client_id", ""))
            google_secreto = str(datos.get("client_secret", ""))
        else:
            firma = os.environ.get("OAUTH_FIRMA", "")
            cliente = os.environ.get("OAUTH_GOOGLE_CLIENTE", "").strip()
            if not cliente:
                return None
            datos = json.loads(cliente)
            google_id = str(datos["client_id"])
            google_secreto = str(datos["client_secret"])
        if len(firma) < 32 or not google_id or not google_secreto:
            return None
        return cls(
            firma=firma.encode(),
            google_id=google_id,
            google_secreto=google_secreto,
            correo=correo.lower(),
            clave_antigua=os.environ.get("MCP_API_KEY", "")
            if os.environ.get("PERMITIR_CLAVE") == "1"
            else "",
        )


class OAuthASGI:
    """Envuelve la app MCP: endpoints OAuth publicos y el resto solo con token valido."""

    def __init__(
        self,
        app: ASGIApp,
        config: ConfigOAuth,
        http: httpx2.AsyncClient,
        al_terminar: Callable[[], Awaitable[None]] | None = None,
    ) -> None:
        self.app = app
        self.cfg = config
        self.http = http
        self.f = Firmador(config.firma)
        self.al_terminar = al_terminar

    @staticmethod
    def base(request: Request) -> str:
        publica = os.environ.get("URL_PUBLICA", "").rstrip("/")
        return publica or f"https://{request.headers.get('host', '')}"

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope["type"] != "http":
            await self.app(scope, receive, send)
            return
        request = Request(scope, receive)
        ruta = scope.get("path", "")
        manejador = {
            "/.well-known/oauth-protected-resource": self.recurso,
            "/.well-known/oauth-protected-resource/mcp": self.recurso,
            "/.well-known/oauth-authorization-server": self.servidor,
            "/.well-known/oauth-authorization-server/mcp": self.servidor,
            "/.well-known/openid-configuration": self.servidor,
            "/.well-known/openid-configuration/mcp": self.servidor,
            "/mcp/.well-known/openid-configuration": self.servidor,
            "/register": self.registrar,
            "/authorize": self.autorizar,
            "/oauth/google": self.vuelta_google,
            "/token": self.token,
        }.get(ruta)
        if manejador is not None:
            respuesta = await manejador(request)
            await respuesta(scope, receive, send)
            return
        if not self._autorizado(request):
            base = self.base(request)
            await PlainTextResponse(
                "no autorizado",
                status_code=401,
                headers={
                    "WWW-Authenticate": (
                        f'Bearer error="invalid_token", '
                        f'resource_metadata="{base}/.well-known/oauth-protected-resource"'
                    )
                },
            )(scope, receive, send)
            return
        try:
            await self.app(scope, receive, send)
        finally:
            if self.al_terminar is not None:
                await self.al_terminar()

    def _autorizado(self, request: Request) -> bool:
        cabecera = request.headers.get("authorization", "")
        if cabecera.lower().startswith("bearer "):
            datos = self.f.leer("acc", cabecera[7:].strip())
            if datos is not None and datos.get("aud") == self.base(request):
                return True
        if self.cfg.clave_antigua:
            dada = (parse_qs(request.url.query).get("key") or [""])[0]
            return hmac.compare_digest(dada.encode(), self.cfg.clave_antigua.encode())
        return False

    # --- Descubrimiento -------------------------------------------------------------
    async def recurso(self, request: Request) -> Response:
        base = self.base(request)
        return JSONResponse(
            {
                "resource": f"{base}/mcp",
                "authorization_servers": [base],
                "bearer_methods_supported": ["header"],
            }
        )

    async def servidor(self, request: Request) -> Response:
        base = self.base(request)
        return JSONResponse(
            {
                "issuer": base,
                "authorization_endpoint": f"{base}/authorize",
                "token_endpoint": f"{base}/token",
                "registration_endpoint": f"{base}/register",
                "response_types_supported": ["code"],
                "grant_types_supported": ["authorization_code", "refresh_token"],
                "code_challenge_methods_supported": ["S256"],
                "token_endpoint_auth_methods_supported": ["none"],
                "scopes_supported": ["mcp", "openid", "email", "offline_access"],
            }
        )

    # --- Registro dinamico (RFC 7591), sin estado -----------------------------------
    async def registrar(self, request: Request) -> Response:
        if request.method != "POST":
            return JSONResponse({"error": "invalid_request"}, status_code=405)
        try:
            datos = await request.json()
        except ValueError:
            return JSONResponse({"error": "invalid_client_metadata"}, status_code=400)
        uris = datos.get("redirect_uris") if isinstance(datos, dict) else None
        if (
            not isinstance(uris, list)
            or not uris
            or not all(isinstance(u, str) and redireccion_valida(u) for u in uris)
        ):
            return JSONResponse(
                {"error": "invalid_redirect_uri", "error_description": "redirect_uri no permitida"},
                status_code=400,
            )
        cliente = self.f.firmar("cli", {"r": sorted(uris)}, None)
        return JSONResponse(
            {
                "client_id": cliente,
                "client_id_issued_at": int(time.time()),
                "redirect_uris": uris,
                "token_endpoint_auth_method": "none",
                "grant_types": ["authorization_code", "refresh_token"],
                "response_types": ["code"],
                "client_name": datos.get("client_name", "mcp-client"),
            },
            status_code=201,
        )

    # --- Autorizacion: delega en Google ---------------------------------------------
    async def autorizar(self, request: Request) -> Response:
        q = request.query_params
        cliente = self.f.leer("cli", q.get("client_id", ""))
        uri = q.get("redirect_uri", "")
        if cliente is None or uri not in cliente.get("r", []):
            return PlainTextResponse("cliente o redirect_uri no validos", status_code=400)
        if (
            q.get("response_type") != "code"
            or q.get("code_challenge_method") != "S256"
            or not q.get("code_challenge")
        ):
            return RedirectResponse(
                f"{uri}?{urlencode({'error': 'invalid_request', 'state': q.get('state', '')})}"
            )
        flujo = self.f.firmar(
            "flujo",
            {
                "c": q["client_id"],
                "r": uri,
                "s": q.get("state", ""),
                "cc": q["code_challenge"],
            },
            FLUJO_S,
        )
        destino = {
            "client_id": self.cfg.google_id,
            "redirect_uri": f"{self.base(request)}/oauth/google",
            "response_type": "code",
            "scope": "openid email",
            "state": flujo,
            "login_hint": self.cfg.correo,
            "prompt": "select_account",
        }
        return RedirectResponse(f"{GOOGLE_AUTH}?{urlencode(destino)}")

    async def vuelta_google(self, request: Request) -> Response:
        q = request.query_params
        flujo = self.f.leer("flujo", q.get("state", ""))
        if flujo is None:
            return PlainTextResponse(
                "el inicio de sesion caduco: vuelve a conectar", status_code=400
            )
        if not q.get("code"):
            return RedirectResponse(
                f"{flujo['r']}?{urlencode({'error': 'access_denied', 'state': flujo['s']})}"
            )
        r = await self.http.post(
            GOOGLE_TOKEN,
            data={
                "code": q["code"],
                "client_id": self.cfg.google_id,
                "client_secret": self.cfg.google_secreto,
                "redirect_uri": f"{self.base(request)}/oauth/google",
                "grant_type": "authorization_code",
            },
        )
        correo = None
        if r.status_code == 200:
            correo = correo_de_id_token(str(r.json().get("id_token", "")), self.cfg.google_id)
        if correo != self.cfg.correo:
            return PlainTextResponse("esta cuenta de Google no tiene acceso", status_code=403)
        codigo = self.f.firmar(
            "cod", {"c": flujo["c"], "r": flujo["r"], "cc": flujo["cc"]}, CODIGO_S
        )
        return RedirectResponse(f"{flujo['r']}?{urlencode({'code': codigo, 'state': flujo['s']})}")

    # --- Tokens ---------------------------------------------------------------------
    def _par(self, request: Request, cliente: str) -> dict[str, Any]:
        aud = self.base(request)
        return {
            "access_token": self.f.firmar("acc", {"c": cliente, "aud": aud}, ACCESO_S),
            "refresh_token": self.f.firmar("ref", {"c": cliente, "aud": aud}, REFRESCO_S),
            "token_type": "Bearer",
            "expires_in": ACCESO_S,
            "scope": "mcp",
        }

    async def token(self, request: Request) -> Response:
        if request.method != "POST":
            return JSONResponse({"error": "invalid_request"}, status_code=405)
        form = await request.form()
        tipo = str(form.get("grant_type", ""))
        if tipo == "authorization_code":
            cod = self.f.leer("cod", str(form.get("code", "")))
            if (
                cod is None
                or str(form.get("redirect_uri", "")) != cod["r"]
                or (form.get("client_id") and str(form.get("client_id")) != cod["c"])
                or not pkce_ok(str(form.get("code_verifier", "")), str(cod["cc"]))
            ):
                return JSONResponse({"error": "invalid_grant"}, status_code=400)
            return JSONResponse(
                self._par(request, str(cod["c"])), headers={"Cache-Control": "no-store"}
            )
        if tipo == "refresh_token":
            ref = self.f.leer("ref", str(form.get("refresh_token", "")))
            if ref is None or ref.get("aud") != self.base(request):
                return JSONResponse({"error": "invalid_grant"}, status_code=400)
            return JSONResponse(
                self._par(request, str(ref["c"])), headers={"Cache-Control": "no-store"}
            )
        return JSONResponse({"error": "unsupported_grant_type"}, status_code=400)
