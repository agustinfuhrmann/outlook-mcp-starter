"""Secret Manager por REST con dobles (sin red)."""

from __future__ import annotations

import base64
from types import SimpleNamespace
from typing import Any

import pytest

from outlook_mcp.secretos import SecretoError, Secretos, cargar_json_entorno


class FakeHttp:
    def __init__(
        self,
        estado: int = 200,
        token: int = 200,
        dato: str = "hola",
        versiones: list[dict[str, str]] | None = None,
    ) -> None:
        self.estado, self.token = estado, token
        self.dato = dato
        self.versiones = versiones or []
        self.posts: list[dict[str, Any]] = []
        self.urls: list[str] = []

    async def get(self, url: str, headers: dict[str, str] | None = None) -> Any:  # noqa: ANN401
        self.urls.append(url)
        if "metadata.google.internal" in url:
            return SimpleNamespace(status_code=self.token, json=lambda: {"access_token": "t"})
        if url.endswith("/versions"):
            return SimpleNamespace(status_code=200, json=lambda: {"versions": self.versiones})
        dato = base64.b64encode(self.dato.encode()).decode()
        return SimpleNamespace(status_code=self.estado, json=lambda: {"payload": {"data": dato}})

    async def post(self, url: str, headers: dict[str, str], json: dict[str, Any]) -> Any:  # noqa: ANN401
        self.urls.append(url)
        self.posts.append(json)
        if url.endswith(":addVersion"):
            return SimpleNamespace(
                status_code=self.estado,
                json=lambda: {"name": "projects/p/secrets/s/versions/2"},
            )
        return SimpleNamespace(status_code=self.estado)


async def test_leer_devuelve_la_ultima_version() -> None:
    http = FakeHttp()
    assert await Secretos(http, "p").leer("s") == "hola"  # type: ignore[arg-type]
    assert http.urls[-1].endswith("/projects/p/secrets/s/versions/latest:access")


async def test_leer_secreto_inexistente_es_none() -> None:
    assert await Secretos(FakeHttp(404), "p").leer("s") is None  # type: ignore[arg-type]


async def test_leer_error_no_filtra_valores() -> None:
    with pytest.raises(SecretoError, match="secretAccessor"):
        await Secretos(FakeHttp(403), "p").leer("s")  # type: ignore[arg-type]


async def test_escribir_anade_version_y_destruye_anteriores() -> None:
    versiones = [
        {"name": "projects/p/secrets/s/versions/2", "state": "ENABLED"},
        {"name": "projects/p/secrets/s/versions/1", "state": "ENABLED"},
        {"name": "projects/p/secrets/s/versions/0", "state": "DESTROYED"},
    ]
    http = FakeHttp(versiones=versiones)
    await Secretos(http, "p").escribir("s", "valor")  # type: ignore[arg-type]
    assert base64.b64decode(http.posts[0]["payload"]["data"]) == b"valor"
    assert any(u.endswith("/secrets/s:addVersion") for u in http.urls)
    assert any(u.endswith("/projects/p/secrets/s/versions/1:destroy") for u in http.urls)
    assert not any(u.endswith("/versions/2:destroy") for u in http.urls)
    assert not any(u.endswith("/versions/0:destroy") for u in http.urls)


async def test_sin_cuenta_de_servicio_da_error() -> None:
    with pytest.raises(SecretoError, match="cuenta de servicio"):
        await Secretos(FakeHttp(token=500), "p").leer("s")  # type: ignore[arg-type]


def test_cargar_json_entorno(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("MI_SECRETO_TEST", raising=False)
    assert cargar_json_entorno("MI_SECRETO_TEST") == {}
    monkeypatch.setenv("MI_SECRETO_TEST", '{"a": 1}')
    assert cargar_json_entorno("MI_SECRETO_TEST") == {"a": 1}
