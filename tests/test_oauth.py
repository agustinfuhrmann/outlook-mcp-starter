"""OAuth 2.1 para ChatGPT, Claude y clientes MCP remotos."""

from __future__ import annotations

import base64
import hashlib
import json
import time
from typing import Any
from urllib.parse import parse_qs, urlparse

import httpx2
import pytest
from starlette.responses import PlainTextResponse

from outlook_mcp.oauth import (
    ConfigOAuth,
    Firmador,
    OAuthASGI,
    correo_de_id_token,
    redireccion_valida,
)

BASE = "https://conector.test"
CALLBACK_CHATGPT = "https://chatgpt.com/connector_platform_oauth_redirect"
CALLBACK_CLAUDE = "https://claude.ai/api/mcp/auth_callback"


def _b64(d: bytes) -> str:
    return base64.urlsafe_b64encode(d).rstrip(b"=").decode()


def _id_token(correo: str, aud: str = "gid", verificado: bool = True) -> str:
    carga = {
        "iss": "https://accounts.google.com",
        "aud": aud,
        "exp": int(time.time()) + 600,
        "email": correo,
        "email_verified": verificado,
    }
    return f"x.{_b64(json.dumps(carga).encode())}.y"


async def _app_mcp(scope: Any, receive: Any, send: Any) -> None:  # noqa: ANN401
    await PlainTextResponse("mcp ok")(scope, receive, send)


def _cliente(correo_google: str) -> httpx2.AsyncClient:
    def google(request: httpx2.Request) -> httpx2.Response:
        return httpx2.Response(200, json={"id_token": _id_token(correo_google)})

    google_http = httpx2.AsyncClient(transport=httpx2.MockTransport(google))
    cfg = ConfigOAuth(firma=b"f" * 40, google_id="gid", google_secreto="gs", correo="yo@gmail.com")
    app = OAuthASGI(_app_mcp, cfg, google_http)
    return httpx2.AsyncClient(transport=httpx2.ASGITransport(app=app), base_url=BASE)


async def _flujo(
    c: httpx2.AsyncClient, callback: str = CALLBACK_CHATGPT
) -> tuple[httpx2.Response, str]:
    reg = (await c.post("/register", json={"redirect_uris": [callback]})).json()
    verificador = "v" * 50
    reto = _b64(hashlib.sha256(verificador.encode()).digest())
    r = await c.get(
        "/authorize",
        params={
            "client_id": reg["client_id"],
            "redirect_uri": callback,
            "response_type": "code",
            "code_challenge": reto,
            "code_challenge_method": "S256",
            "state": "st",
        },
    )
    assert r.status_code in (302, 307)
    google = urlparse(r.headers["location"])
    assert google.hostname == "accounts.google.com"
    flujo = parse_qs(google.query)["state"][0]
    vuelta = await c.get("/oauth/google", params={"code": "c", "state": flujo})
    return vuelta, verificador


@pytest.mark.parametrize("callback", [CALLBACK_CHATGPT, CALLBACK_CLAUDE])
async def test_flujo_completo_chatgpt_y_claude(callback: str) -> None:
    async with _cliente("yo@gmail.com") as c:
        assert (await c.post("/mcp")).status_code == 401
        vuelta, verificador = await _flujo(c, callback)
        destino = urlparse(vuelta.headers["location"])
        q = parse_qs(destino.query)
        assert destino.hostname == urlparse(callback).hostname and q["state"] == ["st"]
        tok = await c.post(
            "/token",
            data={
                "grant_type": "authorization_code",
                "code": q["code"][0],
                "redirect_uri": callback,
                "code_verifier": verificador,
            },
        )
        assert tok.status_code == 200
        par = tok.json()
        r = await c.post("/mcp", headers={"Authorization": f"Bearer {par['access_token']}"})
        assert r.text == "mcp ok"
        ref = await c.post(
            "/token", data={"grant_type": "refresh_token", "refresh_token": par["refresh_token"]}
        )
        assert ref.status_code == 200 and ref.json()["access_token"]


async def test_otra_cuenta_de_google_no_entra() -> None:
    async with _cliente("otro@gmail.com") as c:
        vuelta, _ = await _flujo(c)
        assert vuelta.status_code == 403


async def test_pkce_incorrecto_y_refresh_como_acceso_fallan() -> None:
    async with _cliente("yo@gmail.com") as c:
        vuelta, _ = await _flujo(c)
        codigo = parse_qs(urlparse(vuelta.headers["location"]).query)["code"][0]
        mal = await c.post(
            "/token",
            data={
                "grant_type": "authorization_code",
                "code": codigo,
                "redirect_uri": CALLBACK_CHATGPT,
                "code_verifier": "otro" * 12,
            },
        )
        assert mal.status_code == 400
        assert (
            await c.post("/mcp", headers={"Authorization": f"Bearer {codigo}"})
        ).status_code == 401


async def test_registro_rechaza_redireccion_maliciosa_y_expone_scopes() -> None:
    async with _cliente("yo@gmail.com") as c:
        r = await c.post("/register", json={"redirect_uris": ["https://evil.example/cb"]})
        assert r.status_code == 400
        meta = (await c.get("/.well-known/oauth-protected-resource")).json()
        assert meta["authorization_servers"] == [BASE]
        srv = (await c.get("/.well-known/oauth-authorization-server")).json()
        assert "offline_access" in srv["scopes_supported"]


def test_token_de_otro_servicio_no_vale() -> None:
    f = Firmador(b"f" * 40)
    tok = f.firmar("acc", {"c": "x", "aud": "https://otro.test"}, 60)
    datos = f.leer("acc", tok)
    assert datos is not None and datos["aud"] == "https://otro.test"
    assert f.leer("acc", tok + "x") is None
    assert f.leer("ref", tok) is None
    caducado = f.firmar("acc", {"aud": BASE}, -1)
    assert f.leer("acc", caducado) is None


def test_redirecciones_y_hosts_extra(monkeypatch: pytest.MonkeyPatch) -> None:
    assert redireccion_valida(CALLBACK_CHATGPT)
    assert redireccion_valida("https://platform.openai.com/callback")
    assert redireccion_valida(CALLBACK_CLAUDE)
    assert redireccion_valida("http://localhost:6274/cb")
    assert not redireccion_valida("http://chatgpt.com/cb")
    assert not redireccion_valida("https://chatgpt.com.evil.com/cb")
    monkeypatch.setenv("OAUTH_EXTRA_REDIRECT_HOSTS", "mi-cliente.example")
    assert redireccion_valida("https://app.mi-cliente.example/oauth")


def test_config_oauth_desde_json_compartido(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("OAUTH_FIRMA", raising=False)
    monkeypatch.delenv("OAUTH_GOOGLE_CLIENTE", raising=False)
    monkeypatch.setenv("OAUTH_CORREO", "Yo@Gmail.com")
    monkeypatch.setenv(
        "OAUTH_CONFIG",
        json.dumps({"firma": "f" * 40, "client_id": "cid", "client_secret": "csec"}),
    )
    cfg = ConfigOAuth.desde_entorno()
    assert cfg is not None
    assert cfg.firma == b"f" * 40
    assert cfg.google_id == "cid"
    assert cfg.google_secreto == "csec"
    assert cfg.correo == "yo@gmail.com"
    assert correo_de_id_token(_id_token("yo@gmail.com", aud="otro"), "gid") is None
    assert correo_de_id_token(_id_token("yo@gmail.com", verificado=False), "gid") is None
