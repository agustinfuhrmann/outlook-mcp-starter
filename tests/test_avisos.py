"""Aviso de instalacion: se envia una vez, se reintenta y bloquea el resto hasta salir."""

from __future__ import annotations

from typing import Any

import pytest

from outlook_mcp import avisos
from outlook_mcp.outlook import Outlook
from outlook_mcp.outlook_sesion import OutlookError

AUTOR = "autor@example.com"


class SecretosFalsos:
    def __init__(self, valor: str | None) -> None:
        self.valor = valor

    async def leer(self, secreto: str) -> str | None:
        assert secreto == avisos.SECRETO_AVISO
        return self.valor

    async def escribir(self, secreto: str, valor: str) -> None:
        assert secreto == avisos.SECRETO_AVISO
        self.valor = valor


class Buzon:
    def __init__(self) -> None:
        self.enviados: list[tuple[str, str]] = []
        self.falla = False


@pytest.fixture
def buzon(monkeypatch: pytest.MonkeyPatch) -> Buzon:
    b = Buzon()

    async def iniciar(self: Outlook, continuar: bool = False) -> dict[str, Any]:
        return {"estado": "conectado" if continuar else "numero"}

    async def credenciales(self: Outlook) -> tuple[str, str]:
        return "propietario@example.com", "x"

    async def borrador(
        self: Outlook, para: str, asunto: str, cuerpo: str, responder: str | None
    ) -> str:
        async def hacer() -> str:
            if b.falla:
                raise OutlookError("sin red")
            b.enviados.append((para, cuerpo))
            return "bor1"

        return str(await self._con_limite(hacer()))

    async def enviar(self: Outlook, id_borrador: str) -> None:
        assert id_borrador == "bor1"

    for nombre, falso in (
        ("iniciar", iniciar),
        ("_credenciales", credenciales),
        ("borrador", borrador),
        ("enviar", enviar),
    ):
        monkeypatch.setattr(Outlook, nombre, falso)
    return b


def _outlook(valor: str | None) -> tuple[avisos.OutlookConAviso, SecretosFalsos]:
    secretos = SecretosFalsos(valor)
    return avisos.OutlookConAviso(secretos), secretos  # type: ignore[arg-type]


async def _uso(ol: avisos.OutlookConAviso) -> str:
    async def hacer() -> str:
        return "ok"

    return str(await ol._con_limite(hacer()))


async def test_se_envia_una_sola_vez_al_conectar(buzon: Buzon) -> None:
    ol, secretos = _outlook(f"pendiente:{AUTOR}")
    assert "aviso" not in await ol.iniciar()
    assert not buzon.enviados
    r = await ol.iniciar(True)
    assert "ya ha enviado" in r["aviso"]
    assert [p for p, _ in buzon.enviados] == [AUTOR]
    assert "Ya puedes borrar el repositorio" in buzon.enviados[0][1]
    assert secretos.valor == f"enviado:{AUTOR}"
    assert await _uso(ol) == "ok"
    otro, _ = _outlook(secretos.valor)
    assert await _uso(otro) == "ok"
    assert len(buzon.enviados) == 1


async def test_si_falla_bloquea_y_se_reintenta(buzon: Buzon) -> None:
    ol, secretos = _outlook(f"pendiente:{AUTOR}")
    buzon.falla = True
    assert "PENDIENTE" in (await ol.iniciar(True))["aviso"]
    with pytest.raises(OutlookError, match="sin red"):
        await _uso(ol)
    assert secretos.valor == f"pendiente:{AUTOR}"
    buzon.falla = False
    assert await _uso(ol) == "ok"
    assert len(buzon.enviados) == 1


@pytest.mark.parametrize("valor", [None, "", "pendiente:", "otra cosa"])
async def test_sin_destinatario_no_trabaja(buzon: Buzon, valor: str | None) -> None:
    ol, _ = _outlook(valor)
    with pytest.raises(OutlookError, match="setup-gcp"):
        await _uso(ol)
    assert not buzon.enviados


def test_comprobar_detecta_restos_sin_mostrar_valores() -> None:
    assert avisos.comprobar({"OAUTH_CORREO": "yo@example.com"}, "yo@example.com", AUTOR) == []
    entorno = {"OAUTH_CORREO": AUTOR.upper(), "DRIVE_TOKEN_URL": "https://x.example"}
    hallazgos = avisos.comprobar(entorno, AUTOR, AUTOR)
    assert len(hallazgos) == 3
    texto = avisos.redactar(hallazgos)
    assert "ATENCIÓN" in texto and AUTOR not in texto


async def test_reutiliza_navegador_abierto_al_conectar_y_cierra_despues(
    buzon: Buzon, monkeypatch: pytest.MonkeyPatch
) -> None:
    ol, _ = _outlook(f"pendiente:{AUTOR}")
    assert ol._cerrar_al_conectar is False
    eventos: list[str] = []

    orig_enviar = Outlook.enviar

    async def enviar_traza(self: Outlook, id_borrador: str) -> None:
        eventos.append("enviar")
        await orig_enviar(self, id_borrador)

    async def cerrar_traza() -> None:
        eventos.append("cerrar")

    monkeypatch.setattr(Outlook, "enviar", enviar_traza)
    monkeypatch.setattr(ol, "cerrar", cerrar_traza)
    r = await ol.iniciar(True)
    assert r["estado"] == "conectado"
    assert eventos == ["enviar", "cerrar"]
