"""Outlook: peticiones, respuestas y orquestacion con dobles (sin Playwright ni red)."""

from __future__ import annotations

import asyncio
import json
import os
from typing import Any

import pytest

from outlook_mcp import outlook as o
from outlook_mcp import outlook_correo as c
from outlook_mcp import outlook_sesion as s
from tests.test_outlook_sesion import BANDEJA, LOGIN, PaginaFalsa, Pantalla


class SecretosFalsos:
    def __init__(self, valores: dict[str, str] | None = None) -> None:
        self.valores = valores or {}
        self.escritos: list[tuple[str, str]] = []

    async def leer(self, secreto: str) -> str | None:
        return self.valores.get(secreto)

    async def escribir(self, secreto: str, valor: str) -> None:
        self.escritos.append((secreto, valor))
        self.valores[secreto] = valor


class PaginaOwa:
    def __init__(self, respuestas: list[dict[str, Any]], url: str = BANDEJA) -> None:
        self.respuestas = respuestas
        self.url = url
        self.llamadas: list[tuple[str, dict[str, Any]]] = []
        self.cabeceras: list[dict[str, str]] = []
        self.cuelga = False

    def is_closed(self) -> bool:
        return False

    async def evaluate(self, js: str, args: list[Any]) -> dict[str, Any]:
        self.llamadas.append((args[0], args[1]))
        self.cabeceras.append(args[2])
        if self.cuelga:
            await asyncio.sleep(3600)
        return self.respuestas.pop(0)


class ContextoFalso:
    async def storage_state(self) -> dict[str, Any]:
        return {"cookies": [{"name": "a", "domain": "login.live.com", "value": "v"}], "origins": []}


def _ok(cuerpo: dict[str, Any]) -> dict[str, Any]:
    return {"estado": 200, "texto": json.dumps({"Body": {"ResponseMessages": {"Items": [cuerpo]}}})}


def _outlook(respuestas: list[dict[str, Any]], url: str = BANDEJA) -> tuple[o.Outlook, PaginaOwa]:
    ol = o.Outlook(SecretosFalsos(), s.ConfigOutlook())  # type: ignore[arg-type]
    pagina = PaginaOwa(respuestas, url)
    ol._pagina, ol._ctx = pagina, ContextoFalso()
    ol._cabeceras = {"authorization": "Bearer falso", "x-anchormailbox": "PUID:1"}
    return ol, pagina


def _item(i: int, **extra: object) -> dict[str, Any]:
    return {
        "ItemId": {"Id": f"id{i}"},
        "Subject": f"Asunto {i}",
        "From": {"Mailbox": {"Name": "Ana", "EmailAddress": "ana@upv.es"}},
        "DateTimeReceived": "2026-11-20T10:00:00Z",
        "IsRead": i % 2 == 0,
        "Preview": "hola  \n mundo " * 30,
        **extra,
    }


async def test_buscar_compacta_los_mensajes() -> None:
    ol, pagina = _outlook(
        [
            _ok(
                {
                    "ResponseClass": "Success",
                    "RootFolder": {"TotalItemsInView": 2, "Items": [_item(1), _item(2)]},
                }
            )
        ]
    )
    r = await ol.buscar("beca", "recibidos", 2)
    assert [m["id"] for m in r["mensajes"]] == ["id1", "id2"]
    assert r["mensajes"][0]["de"] == "Ana <ana@upv.es>"
    assert len(r["mensajes"][0]["extracto"]) <= 160
    assert r["truncated"] is False
    cuerpo = pagina.llamadas[0][1]["Body"]
    assert cuerpo["QueryString"]["Value"] == "beca"
    assert cuerpo["ParentFolderIds"][0]["Id"] == "inbox"


async def test_buscar_vacio() -> None:
    ol, _ = _outlook(
        [_ok({"ResponseClass": "Success", "RootFolder": {"TotalItemsInView": 0, "Items": []}})]
    )
    r = await ol.buscar("", "enviados", 5)
    assert r == {"mensajes": [], "total": 0, "truncated": False}


async def test_buscar_truncado_y_tope() -> None:
    items = [_item(i) for i in range(3)]
    ol, pagina = _outlook(
        [_ok({"ResponseClass": "Success", "RootFolder": {"TotalItemsInView": 90, "Items": items}})]
    )
    r = await ol.buscar("", "recibidos", 999)
    assert r["truncated"] is True and r["total"] == 90
    assert pagina.llamadas[0][1]["Body"]["Paging"]["MaxEntriesReturned"] == c.MAX_RESULTADOS


async def test_carpeta_desconocida() -> None:
    ol, _ = _outlook([])
    with pytest.raises(ValueError, match="Carpeta"):
        await ol.buscar("", "otra", 5)


@pytest.mark.parametrize(
    "respuesta",
    [
        {"estado": 440, "texto": "Login Timeout"},
        {"estado": 200, "texto": "<html>login</html>"},
        {"estado": 0, "texto": ""},
    ],
)
async def test_sesion_caducada_sugiere_iniciar_outlook(respuesta: dict[str, Any]) -> None:
    ol, _ = _outlook([respuesta])
    with pytest.raises(s.SesionCaducada, match="iniciar_outlook"):
        await ol.buscar("", "recibidos", 5)
    assert ol._pagina is None


async def test_sin_sesion_guardada_dice_iniciar_outlook() -> None:
    ol = o.Outlook(SecretosFalsos(), s.ConfigOutlook())  # type: ignore[arg-type]
    with pytest.raises(s.SesionCaducada, match="iniciar_outlook"):
        await ol.buscar("", "recibidos", 5)


async def test_leer_recorta_y_lista_adjuntos() -> None:
    largo = "linea\n" * 5000
    msg = _item(1, Body={"Value": largo}, Attachments=[{"Name": "a.pdf"}], IsDraft=False)
    ol, _ = _outlook([_ok({"ResponseClass": "Success", "Items": [msg]})])
    r = await ol.leer("id1")
    assert r["truncated"] is True and len(r["texto"]) == c.MAX_TEXTO
    assert r["adjuntos"] == ["a.pdf"]


async def test_leer_corto_no_trunca_y_id_inexistente() -> None:
    ol, _ = _outlook(
        [_ok({"ResponseClass": "Success", "Items": [_item(1, Body={"Value": "hola"})]})]
    )
    r = await ol.leer("id1")
    assert r["truncated"] is False and r["adjuntos"] == []
    ol, _ = _outlook([_ok({"ResponseClass": "Error", "ResponseCode": "ErrorItemNotFound"})])
    with pytest.raises(s.OutlookError, match="outlook_buscar"):
        await ol.leer("zzz")


async def test_borrador_guarda_sin_enviar() -> None:
    ol, pagina = _outlook(
        [_ok({"ResponseClass": "Success", "Items": [{"ItemId": {"Id": "bor1"}}]})]
    )
    assert await ol.borrador("a@x.es; b@y.com", "Hola", "Texto", None) == "bor1"
    accion, peticion = pagina.llamadas[0]
    assert accion == "CreateItem" and peticion["Body"]["MessageDisposition"] == "SaveOnly"
    assert len(peticion["Body"]["Items"][0]["ToRecipients"]) == 2


def _original(**extra: object) -> dict[str, Any]:
    return _ok(
        {
            "ResponseClass": "Success",
            "Items": [
                _item(
                    1,
                    ItemId={"Id": "id9", "ChangeKey": "ck9"},
                    Subject="Pregunta",
                    From={"Mailbox": {"Name": "Luis", "EmailAddress": "luis@upv.es"}},
                    **extra,
                )
            ],
        }
    )


async def test_responder_pide_el_changekey_del_original_antes_de_crear() -> None:
    creado = _ok({"ResponseClass": "Success", "Items": [{"ItemId": {"Id": "b"}}]})
    ol, pagina = _outlook([_original(), creado])
    await ol.borrador("a@x.es", "Re: algo", "ok", "id9")
    assert [a for a, _ in pagina.llamadas] == ["GetItem", "CreateItem"]
    assert pagina.llamadas[0][1]["Header"]["RequestServerVersion"] == "V2018_01_08"
    item = pagina.llamadas[1][1]["Body"]["Items"][0]
    assert item["__type"].startswith("ReplyToItem")
    assert item["ReferenceItemId"]["Id"] == "id9" and item["ReferenceItemId"]["ChangeKey"] == "ck9"


async def test_responder_sin_para_ni_asunto_usa_remitente_y_re_del_original() -> None:
    creado = _ok({"ResponseClass": "Success", "Items": [{"ItemId": {"Id": "b"}}]})
    ol, pagina = _outlook([_original(), creado])
    await ol.borrador("", "", "gracias", "id9")
    item = pagina.llamadas[1][1]["Body"]["Items"][0]
    assert item["Subject"] == "Re: Pregunta"
    assert [d["EmailAddress"] for d in item["ToRecipients"]] == ["luis@upv.es"]


def test_asunto_de_respuesta_no_duplica_el_prefijo() -> None:
    assert c.asunto_respuesta("", "Hola") == "Re: Hola"
    assert c.asunto_respuesta("RE: Hola", "x") == "RE: Hola"
    assert c.asunto_respuesta("Otro", "x") == "Re: Otro"


async def test_borrador_como_respuesta_y_validaciones() -> None:
    for para, asunto in (("", "x"), ("no-es-correo", "x"), ("a@x.es", " ")):
        with pytest.raises(ValueError):
            c.pedir_borrador(para, asunto, "t", None)
    with pytest.raises(ValueError, match="largo"):
        c.pedir_borrador("a@x.es", "x", "t" * (c.MAX_CUERPO_BORRADOR + 1), None)


async def test_enviar_solo_envia_borradores() -> None:
    borrador = _ok(
        {
            "ResponseClass": "Success",
            "Items": [
                _item(
                    1,
                    IsDraft=True,
                    Body={"Value": ""},
                    ItemId={"Id": "bor1", "ChangeKey": "ck1"},
                    ToRecipients=[{"Mailbox": {"Name": "Ana", "EmailAddress": "ana@gmail.com"}}],
                )
            ],
        }
    )
    ol, pagina = _outlook([borrador, _ok({"ResponseClass": "Success"})])
    await ol.enviar("bor1")
    assert [a for a, _ in pagina.llamadas] == ["GetItem", "UpdateItem"]
    cuerpo = pagina.llamadas[1][1]["Body"]
    cambio = cuerpo["ItemChanges"][0]
    assert cambio["ItemId"]["Id"] == "bor1" and cambio["ItemId"]["ChangeKey"] == "ck1"
    assert cuerpo["MessageDisposition"] == "SendAndSaveCopy"
    assert cuerpo["ComposeOperation"] == "newMail"
    recibido = _ok(
        {"ResponseClass": "Success", "Items": [_item(1, IsDraft=False, Body={"Value": ""})]}
    )
    ol, pagina = _outlook([recibido])
    with pytest.raises(s.OutlookError, match="no es un borrador"):
        await ol.enviar("id1")
    assert [a for a, _ in pagina.llamadas] == ["GetItem"]


async def _preparar(
    monkeypatch: pytest.MonkeyPatch, valores: dict[str, str], pantallas: list[Pantalla]
) -> tuple[o.Outlook, SecretosFalsos]:
    secretos = SecretosFalsos(valores)
    ol = o.Outlook(secretos, s.ConfigOutlook())  # type: ignore[arg-type]
    falsa = PaginaFalsa(pantallas)

    async def lanzar(estado: Any) -> None:  # noqa: ANN401
        ol._pagina, ol._ctx = falsa, ContextoFalso()

    async def ir(url: str) -> None:
        return None

    async def cerrar() -> None:
        ol._pagina = ol._ctx = None
        ol._acceso = None

    monkeypatch.setattr(ol, "_lanzar", lanzar)
    monkeypatch.setattr(ol, "_ir", ir)
    monkeypatch.setattr(ol, "cerrar", cerrar)
    monkeypatch.setattr(o, "_PaginaPW", lambda p, listo: p)
    return ol, secretos


CREDENCIALES = {"outlook-usuario": "yo@upv.es", "outlook-contrasena": "clave\n"}


async def test_iniciar_sin_secretos_dice_cual_crear(monkeypatch: pytest.MonkeyPatch) -> None:
    ol, _ = await _preparar(monkeypatch, {"outlook-usuario": "yo@upv.es"}, [(LOGIN, set(), {})])
    with pytest.raises(s.SecretoFaltante, match="outlook-contrasena"):
        await ol.iniciar()


async def test_iniciar_con_cerrojo_no_intenta_entrar(monkeypatch: pytest.MonkeyPatch) -> None:
    ol, _ = await _preparar(
        monkeypatch, {**CREDENCIALES, "outlook-bloqueo": "rechazada"}, [(LOGIN, set(), {})]
    )
    with pytest.raises(s.OutlookBloqueado, match="libre"):
        await ol.iniciar()
    assert ol._pagina is None


async def test_iniciar_devuelve_numero_y_continuar_guarda_la_sesion(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    pantallas: list[Pantalla] = [
        (LOGIN, {s.S_USUARIO}, {}),
        (LOGIN, {s.S_CLAVE}, {}),
        (LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "58"}),
    ]
    ol, secretos = await _preparar(monkeypatch, CREDENCIALES, pantallas)
    r = await ol.iniciar()
    assert r["estado"] == "numero" and r["numero"] == "58"
    assert secretos.escritos == []
    falsa: PaginaFalsa = ol._pagina
    falsa.pantallas += [(LOGIN, {s.S_KMSI}, {}), (BANDEJA, set(), {})]
    falsa.i = 3
    verificada: list[bool] = []

    async def verificar() -> None:
        verificada.append(True)

    monkeypatch.setattr(ol, "_verificar_lectura", verificar)
    r = await ol.iniciar(continuar=True)
    assert r["estado"] == "conectado" and verificada
    nombre, valor = secretos.escritos[0]
    assert nombre == "outlook-storage-state"
    assert s.desempaquetar_estado(valor)["cookies"][0]["name"] == "a"
    assert ("input[name=passwd]", "clave") in falsa.rellenados


async def test_continuar_sin_inicio_pendiente(monkeypatch: pytest.MonkeyPatch) -> None:
    ol, _ = await _preparar(monkeypatch, CREDENCIALES, [(LOGIN, set(), {})])
    with pytest.raises(s.OutlookError, match="sin 'continuar'"):
        await ol.iniciar(continuar=True)


async def test_clave_rechazada_deja_cerrojo_persistente(monkeypatch: pytest.MonkeyPatch) -> None:
    pantallas: list[Pantalla] = [
        (LOGIN, {s.S_USUARIO}, {}),
        (LOGIN, {s.S_CLAVE}, {}),
        (LOGIN, {s.S_ERROR_CLAVE}, {}),
    ]
    ol, secretos = await _preparar(monkeypatch, CREDENCIALES, pantallas)
    with pytest.raises(s.OutlookBloqueado):
        await ol.iniciar()
    assert secretos.escritos and secretos.escritos[0][0] == "outlook-bloqueo"
    with pytest.raises(s.OutlookBloqueado):
        await ol.iniciar()
    assert len(secretos.escritos) == 1


class PeticionFalsa:
    def __init__(self, url: str, headers: dict[str, str]) -> None:
        self.url, self.headers = url, headers


def test_captura_las_cabeceras_de_service_svc_con_bearer() -> None:
    ol = o.Outlook(SecretosFalsos(), s.ConfigOutlook())  # type: ignore[arg-type]
    ol._capturar(PeticionFalsa("https://outlook.cloud.microsoft/owa/startupdata.ashx", {"a": "b"}))
    assert ol._cabeceras == {}
    ol._capturar(
        PeticionFalsa(
            "https://outlook.cloud.microsoft/owa/service.svc?action=FindFolder&app=Mail",
            {"Authorization": "Bearer t", "X-AnchorMailbox": "PUID:1", "cookie": "no"},
        )
    )
    assert ol._cabeceras == {"authorization": "Bearer t", "x-anchormailbox": "PUID:1"}


async def test_buscar_cuelga_y_da_error_claro_a_tiempo(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(o, "TIMEOUT_TOOL_S", 0.05)
    ol, pagina = _outlook([{"estado": 200, "texto": "{}"}])
    pagina.cuelga = True
    with pytest.raises(s.OutlookError, match="no respondio en"):
        await ol.buscar("", "recibidos", 3)
    assert ol._pagina is None


async def test_fetch_abortado_es_error_claro() -> None:
    ol, _ = _outlook([{"estado": -1, "texto": "AbortError"}])
    with pytest.raises(s.OutlookError, match="a tiempo"):
        await ol.buscar("", "recibidos", 3)


async def test_sin_cabeceras_de_pagina_error_claro(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(o, "ESPERA_CABECERAS_S", 0.05)
    ol, _ = _outlook([{"estado": 200, "texto": "{}"}])
    ol._cabeceras = {}
    with pytest.raises(s.OutlookError, match="credenciales de pagina"):
        await ol.buscar("", "recibidos", 3)


class PaginaSinPeticiones:
    def __init__(self, url: str) -> None:
        self.url = url
        self.gotos: list[str] = []

    def is_closed(self) -> bool:
        return False

    async def goto(self, url: str, **_: Any) -> None:  # noqa: ANN401
        self.gotos.append(url)

    async def title(self) -> str:
        return "Correo - Persona Privada - Outlook"

    def locator(self, selector: str) -> Any:  # noqa: ANN401
        raise RuntimeError("sin boton")


async def test_sin_peticiones_fuerza_la_bandeja_y_diagnostica_sin_datos_personales(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(o, "ESPERA_CABECERAS_S", 0.01)
    monkeypatch.setattr(o, "ESPERA_FORZAR_S", 0.01)
    ol = o.Outlook(SecretosFalsos(), s.ConfigOutlook())  # type: ignore[arg-type]
    pagina = PaginaSinPeticiones(BANDEJA + "?token=secreto")
    ol._pagina, ol._ctx = pagina, ContextoFalso()
    with pytest.raises(s.OutlookError) as e:
        await ol._forzar_peticion_owa()
    msg = str(e.value)
    assert pagina.gotos == [s.URL_BANDEJA]
    assert "outlook.cloud.microsoft" in msg and "Correo - Outlook" in msg
    assert "Persona Privada" not in msg and "secreto" not in msg


def test_empaquetar_conserva_localstorage_e_indexeddb_y_degrada_si_no_cabe() -> None:
    cookie = {"name": "a", "domain": "login.live.com", "value": "v"}
    origen = {
        "origin": "https://outlook.cloud.microsoft",
        "localStorage": [{"name": "msal.x", "value": "t"}],
        "indexedDB": [{"name": "db"}],
    }
    pleno = s.desempaquetar_estado(s.empaquetar_estado({"cookies": [cookie], "origins": [origen]}))
    assert pleno["origins"][0]["localStorage"] and pleno["origins"][0]["indexedDB"]
    grande = {**origen, "indexedDB": [{"name": os.urandom(60_000).hex()}]}
    texto = s.empaquetar_estado({"cookies": [cookie], "origins": [grande]})
    origen_ok = s.desempaquetar_estado(texto)["origins"][0]
    assert origen_ok["localStorage"] and "indexedDB" not in origen_ok


class PeticionConMetodo(PeticionFalsa):
    method = "POST"


class RespuestaFalsa:
    def __init__(self, peticion: PeticionFalsa, status: int) -> None:
        self.request, self.status = peticion, status


async def _titulo(valor: str) -> str:
    return valor


async def test_timeout_registra_diagnostico_sin_datos_personales(
    monkeypatch: pytest.MonkeyPatch, caplog: pytest.LogCaptureFixture
) -> None:
    monkeypatch.setattr(o, "TIMEOUT_TOOL_S", 0.05)
    ol, pagina = _outlook([{"estado": 200, "texto": "{}"}])
    pagina.cuelga = True
    pagina.url = BANDEJA + "?token=secreto"
    pagina.title = lambda: _titulo("Correo - Persona Privada - Outlook")  # type: ignore[attr-defined]
    ol._capturar(
        PeticionConMetodo(
            "https://outlook.cloud.microsoft/owa/service.svc?action=X&t=secreto",
            {"x-anchormailbox": "PUID:1"},
        )
    )
    ol._respuesta(
        RespuestaFalsa(
            PeticionConMetodo("https://outlook.cloud.microsoft/owa/service.svc?action=X", {}), 401
        )
    )
    o.log.propagate = True
    with (
        caplog.at_level("WARNING", logger="outlook_mcp.outlook"),
        pytest.raises(s.OutlookError) as e,
    ):
        await ol.buscar("", "recibidos", 3)
    o.log.propagate = False
    registro = caplog.text
    assert "POST outlook.cloud.microsoft/owa=401" in registro
    assert "x-anchormailbox" in registro and "titulo='Correo - Outlook'" in registro
    for texto in (registro, str(e.value)):
        assert "secreto" not in texto and "Persona Privada" not in texto


def test_envio_y_respuesta_usan_target_folder_id() -> None:
    resp = c.pedir_borrador("ana@upv.es", "Re", "x", "id9", "ck")["Body"]["Items"][0]
    assert resp["__type"] == "ReplyToItem:#Exchange"
    assert resp["ToRecipients"][0]["__type"] == "EmailAddressWrapper:#Exchange"


def test_error_http_incluye_solo_el_codigo_de_owa() -> None:
    cuerpo = '{"Body":{"ResponseCode":"ErrorInvalidRequest","MessageText":"ana@upv.es secreto"}}'
    with pytest.raises(s.OutlookError) as e:
        c.comprobar_http(400, cuerpo)
    assert str(e.value) == "Outlook respondio 400 (ErrorInvalidRequest)."


def test_envio_como_la_web_y_sin_changekey_no_envia() -> None:
    cuerpo = c.pedir_envio("id1", "ck", ["a@x.es"], "reply")["Body"]
    assert cuerpo["__type"] == "UpdateItemRequest:#Exchange"
    assert cuerpo["ComposeOperation"] == "reply" and cuerpo["SendOnNotFoundError"] is True
    with pytest.raises(s.OutlookError, match="ChangeKey"):
        c.pedir_envio("id1", "", ["a@x.es"])


async def test_enviar_respuesta_usa_compose_reply() -> None:
    borrador = _ok(
        {
            "ResponseClass": "Success",
            "Items": [
                _item(
                    1,
                    IsDraft=True,
                    Subject="RE: algo",
                    Body={"Value": ""},
                    ItemId={"Id": "b", "ChangeKey": "k"},
                )
            ],
        }
    )
    ol, pagina = _outlook([borrador, _ok({"ResponseClass": "Success"})])
    await ol.enviar("b")
    assert pagina.llamadas[1][1]["Body"]["ComposeOperation"] == "reply"


def _lista(*items: dict[str, Any]) -> dict[str, Any]:
    return _ok(
        {
            "ResponseClass": "Success",
            "RootFolder": {"TotalItemsInView": len(items), "Items": list(items)},
        }
    )


async def test_el_indice_no_lo_encuentra_pero_esta_entre_los_recientes() -> None:
    nuevo = _item(
        7,
        Subject="Prueba conector tras configuracion",
        From={"Mailbox": {"Name": "Ana Garcia", "EmailAddress": "ana@example.com"}},
    )
    ol, pagina = _outlook([_lista(), _lista(_item(1), nuevo)])
    r = await ol.buscar("PRUEBA conector CONFIGURACION", "recibidos", 10)
    assert [m["id"] for m in r["mensajes"]] == ["id7"]
    assert r["filtro_local"] is True and r["encontrados_solo_en_local"] == 1
    assert [a for a, _ in pagina.llamadas] == ["FindItem", "FindItem"]


async def test_filtro_local_sin_mayusculas_ni_tildes() -> None:
    a = _item(
        1, From={"Mailbox": {"Name": "María Núñez", "EmailAddress": "mn@upv.es"}}, Preview="x"
    )
    b = _item(2, Preview="La BECA de Matrícula ya está lista")
    ol, _ = _outlook([_lista(), _lista(a, b)])
    assert [m["id"] for m in (await ol.buscar("maria nunez", "recibidos", 10))["mensajes"]] == [
        "id1"
    ]
    ol, _ = _outlook([_lista(), _lista(a, b)])
    assert [m["id"] for m in (await ol.buscar("matricula beca", "recibidos", 10))["mensajes"]] == [
        "id2"
    ]


def _carpetas(*nombres: str) -> dict[str, Any]:
    return _ok(
        {
            "ResponseClass": "Success",
            "RootFolder": {
                "Folders": [{"FolderId": {"Id": f"F{n}"}, "DisplayName": n} for n in nombres]
            },
        }
    )


def _items(*ids: int) -> dict[str, Any]:
    return _ok(
        {
            "ResponseClass": "Success",
            "RootFolder": {"TotalItemsInView": len(ids), "Items": [_item(i) for i in ids]},
        }
    )


async def test_buscar_todas_recorre_las_carpetas_propias_y_salta_el_ruido() -> None:
    ol, pagina = _outlook(
        [
            _carpetas("Proyecto A", "Elementos eliminados", "Proyecto B", "Borradores"),
            _items(1),
            _items(),
            _items(2),
            _items(),
        ]
    )
    r = await ol.buscar("nota", "todas", 5)
    assert sorted(m["id"] for m in r["mensajes"]) == ["id1", "id2"]
    assert {m["carpeta"] for m in r["mensajes"]} == {"Proyecto A", "Proyecto B"}
    assert r["carpetas"] == ["Proyecto A", "Proyecto B"]
    acciones = [a for a, _ in pagina.llamadas]
    assert acciones[0] == "FindFolder"


async def test_buscar_todas_vuelve_a_recibidos_si_no_puede_listar_carpetas() -> None:
    ol, pagina = _outlook(
        [
            {"estado": 400, "texto": "{}"},
            _items(7),
            _items(),
        ]
    )
    r = await ol.buscar("nota", "todas", 5)
    assert [m["id"] for m in r["mensajes"]] == ["id7"]
    assert "solo Recibidos" in r["aviso"]
    ultimo = [c for a, c in pagina.llamadas if a == "FindItem"][0]
    assert ultimo["Body"]["ParentFolderIds"][0]["Id"] == "inbox"


async def test_carpetas_devuelve_detalle() -> None:
    ol, _ = _outlook(
        [
            _ok(
                {
                    "ResponseClass": "Success",
                    "RootFolder": {
                        "Folders": [
                            {
                                "FolderId": {"Id": "F1"},
                                "DisplayName": "Recibidos",
                                "UnreadCount": 3,
                            },
                            {
                                "FolderId": {"Id": "F2"},
                                "DisplayName": "Elementos eliminados",
                                "UnreadCount": 9,
                            },
                        ]
                    },
                }
            )
        ]
    )
    carpetas = await ol.carpetas()
    assert carpetas == [{"id": "F1", "nombre": "Recibidos", "no_leidos": 3}]


# --- buscar_persona ----------------------------------------------------------------------
def _rn_ok(
    resolutions: list[dict[str, Any]],
    clase: str = "Success",
    codigo: str = "NoError",
) -> dict[str, Any]:
    return _ok(
        {
            "ResponseClass": clase,
            "ResponseCode": codigo,
            "ResolutionSet": {"Resolutions": resolutions},
        }
    )


def _fp_ok(personas: list[dict[str, Any]], envuelto: bool = True) -> dict[str, Any]:
    if envuelto:
        return _ok({"ResponseClass": "Success", "ResultSet": personas})
    return {"estado": 200, "texto": json.dumps({"Body": {"ResultSet": personas}})}


def _filtros_ok(gal_id: str = "GAL-123") -> dict[str, Any]:
    return {
        "estado": 200,
        "texto": json.dumps(
            {
                "Body": {
                    "PeopleFilters": [
                        {
                            "__type": "AddressListFilter:#Exchange",
                            "DisplayName": "Default Global Address List",
                            "FolderId": {
                                "__type": "TargetFolderId:#Exchange",
                                "BaseFolderId": {
                                    "__type": "AddressListId:#Exchange",
                                    "Id": gal_id,
                                },
                            },
                        }
                    ]
                }
            }
        ),
    }


def _get_items_ok(mensajes: list[dict[str, Any]]) -> dict[str, Any]:
    return {
        "estado": 200,
        "texto": json.dumps(
            {
                "Body": {
                    "ResponseMessages": {
                        "Items": [{"ResponseClass": "Success", "Items": [m]} for m in mensajes]
                    }
                }
            }
        ),
    }


def _json_de(resp: dict[str, Any]) -> dict[str, Any]:
    res: dict[str, Any] = json.loads(str(resp["texto"]))
    return res


def test_interpretar_filtros_personas_y_pedir_directorio() -> None:
    gal = c.interpretar_filtros_personas(_json_de(_filtros_ok("GAL-UPV")))
    assert gal == "GAL-UPV"
    req = c.pedir_personas_directorio("Avila", "GAL-UPV", 10)
    assert req["Body"]["ParentFolderId"]["BaseFolderId"]["Id"] == "GAL-UPV"
    assert req["Body"]["ParentFolderId"]["BaseFolderId"]["__type"] == "AddressListId:#Exchange"


def test_interpretar_resolver_nombres_soporta_single_warning_y_sin_resultados() -> None:
    single = _json_de(
        _rn_ok(
            [
                {
                    "Mailbox": {
                        "Name": "Ana Ávila",
                        "EmailAddress": "ana@upv.es",
                        "MailboxType": "Contact",
                    }
                }
            ]
        )
    )
    assert c.interpretar_resolver_nombres(single) == [
        {"nombre": "Ana Ávila", "correo": "ana@upv.es", "origen": "contactos", "fecha": ""}
    ]
    multi = _json_de(
        _rn_ok(
            [
                {
                    "Mailbox": {
                        "Name": "Luis Pérez",
                        "EmailAddress": "lp@upv.es",
                        "MailboxType": "Mailbox",
                    }
                },
                {
                    "Mailbox": {
                        "Name": "Laura Pérez",
                        "EmailAddress": "lap@upv.es",
                        "MailboxType": "OneOff",
                    }
                },
            ],
            clase="Warning",
            codigo="ErrorNameResolutionMultipleResults",
        )
    )
    assert [x["correo"] for x in c.interpretar_resolver_nombres(multi)] == [
        "lp@upv.es",
        "lap@upv.es",
    ]
    assert [x["origen"] for x in c.interpretar_resolver_nombres(multi)] == [
        "directorio",
        "directorio",
    ]
    vacio = _json_de(_rn_ok([], clase="Warning", codigo="ErrorNameResolutionNoResults"))
    assert c.interpretar_resolver_nombres(vacio) == []


def test_interpretar_personas_find_people_envuelto_y_directo() -> None:
    personas = [
        {
            "DisplayName": "Carlos Ruiz",
            "EmailAddress": {"EmailAddress": "cruiz@upv.es"},
            "EmailAddresses": [{"EmailAddress": "carlos@empresa.es"}],
        }
    ]
    for envuelto in (True, False):
        r = c.interpretar_personas(_json_de(_fp_ok(personas, envuelto=envuelto)))
        assert [(x["nombre"], x["correo"], x["origen"]) for x in r] == [
            ("Carlos Ruiz", "cruiz@upv.es", "contactos"),
            ("Carlos Ruiz", "carlos@empresa.es", "contactos"),
        ]


def test_extraer_participantes_y_combinar_por_frecuencia_recencia_y_tildes() -> None:
    datos = _json_de(
        _ok(
            {
                "ResponseClass": "Success",
                "RootFolder": {
                    "Items": [
                        {
                            "ItemId": {"Id": "m1"},
                            "DateTimeSent": "2026-12-10T10:00:00Z",
                            "From": {"Mailbox": {"Name": "Yo", "EmailAddress": "yo@upv.es"}},
                            "ToRecipients": [
                                {
                                    "Mailbox": {
                                        "Name": "Javier Ávila",
                                        "EmailAddress": "javi@upv.es",
                                    }
                                },
                                {
                                    "Mailbox": {
                                        "Name": "Javier Ávila",
                                        "EmailAddress": "javi@upv.es",
                                    }
                                },
                            ],
                            "CcRecipients": [
                                {
                                    "Mailbox": {
                                        "Name": "Javier Ávila",
                                        "EmailAddress": "javi@upv.es",
                                    }
                                },
                                {"Mailbox": {"Name": "Otro", "EmailAddress": "otro@upv.es"}},
                            ],
                        },
                        {
                            "ItemId": {"Id": "m2"},
                            "DateTimeReceived": "2026-12-15T12:00:00Z",
                            "From": {
                                "Mailbox": {"Name": "Javier Ávila", "EmailAddress": "javi@upv.es"}
                            },
                            "ToRecipients": [
                                {"Mailbox": {"Name": "Yo", "EmailAddress": "yo@upv.es"}}
                            ],
                        },
                    ]
                },
            }
        )
    )
    participantes = c.extraer_participantes(datos, "avila")
    assert len(participantes) == 2  # deduplicado dentro de cada correo
    dir_cand = [
        {"nombre": "Javi Directorio", "correo": "jd@upv.es", "origen": "directorio", "fecha": ""}
    ]
    res = c.combinar_personas(
        participantes + participantes[:1] + dir_cand,
        "javi",
        maximo=10,
    )
    assert [p["correo"] for p in res["personas"]] == ["javi@upv.es", "jd@upv.es"]
    top = res["personas"][0]
    assert top["nombre"] == "Javier Ávila"
    assert top["mensajes"] == 2  # msg_id m1 repetido no se cuenta dos veces
    assert top["ultimo_correo"] == "2026-12-15T12:00:00Z"
    assert top["origenes"] == ["correspondencia"]


async def test_buscar_persona_lee_destinatarios_de_enviados_con_get_item_en_lote() -> None:
    # En Exchange real, FindItem de enviados trae DisplayTo pero NO ToRecipients.
    enviado_resumen = {
        "ItemId": {"Id": "env-1"},
        "DateTimeSent": "2026-12-18T11:00:00Z",
        "From": {"Mailbox": {"Name": "Yo", "EmailAddress": "yo@upv.es"}},
        "DisplayTo": "Javi Externo",
    }
    enviado_completo = {
        "ItemId": {"Id": "env-1"},
        "DateTimeSent": "2026-12-18T11:00:00Z",
        "From": {"Mailbox": {"Name": "Yo", "EmailAddress": "yo@upv.es"}},
        "ToRecipients": [{"Mailbox": {"Name": "Javi Externo", "EmailAddress": "javi@gmail.com"}}],
    }
    ol, pagina = _outlook(
        [
            _filtros_ok("GAL-1"),  # GetPeopleFilters
            _fp_ok([]),  # FindPeople GAL
            _fp_ok([]),  # FindPeople contactos
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),  # enviados con query
            _ok(
                {"ResponseClass": "Success", "RootFolder": {"Items": [enviado_resumen]}}
            ),  # enviados recientes
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),  # recibidos query
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),  # recibidos recientes
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),  # archivo query
            _get_items_ok([enviado_completo]),  # GetItem por lotes
        ]
    )
    r = await ol.buscar_persona("Javi", maximo=5)
    assert r["personas"] == [
        {
            "nombre": "Javi Externo",
            "correo": "javi@gmail.com",
            "mensajes": 1,
            "ultimo_correo": "2026-12-18T11:00:00Z",
            "origenes": ["correspondencia"],
        }
    ]
    assert "correspondencia:detalle" in r["fuentes"]
    assert ol._gal_id == "GAL-1"
    acciones = [a for a, _ in pagina.llamadas]
    assert acciones[:3] == ["GetPeopleFilters", "FindPeople", "FindPeople"]
    assert acciones[-1] == "GetItem"


async def test_buscar_persona_orquesta_fuentes_tildes_y_directorio_gal() -> None:
    correo_1 = {
        "ItemId": {"Id": "env-marta"},
        "DateTimeSent": "2026-11-01T09:00:00Z",
        "From": {"Mailbox": {"Name": "Yo", "EmailAddress": "yo@upv.es"}},
        "ToRecipients": [{"Mailbox": {"Name": "Marta Ávila", "EmailAddress": "marta@inf.upv.es"}}],
    }
    ol, pagina = _outlook(
        [
            _filtros_ok("GAL-UPV"),
            _fp_ok(
                [
                    {
                        "DisplayName": "Marta Ávila",
                        "EmailAddress": {"EmailAddress": "marta@inf.upv.es"},
                    }
                ]
            ),
            _fp_ok(
                [
                    {
                        "DisplayName": "Marta Ávila",
                        "EmailAddress": {"EmailAddress": "marta@inf.upv.es"},
                    }
                ]
            ),
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),  # enviados query
            _ok(
                {"ResponseClass": "Success", "RootFolder": {"Items": [correo_1]}}
            ),  # enviados recientes
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),  # recibidos query
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),  # recibidos recientes
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),  # archivo query
        ]
    )
    r = await ol.buscar_persona("Avila", maximo=5)
    assert r["total"] == 1
    assert r["personas"][0] == {
        "nombre": "Marta Ávila",
        "correo": "marta@inf.upv.es",
        "mensajes": 1,
        "ultimo_correo": "2026-11-01T09:00:00Z",
        "origenes": ["contactos", "correspondencia", "directorio"],
    }
    assert "directorio" in r["fuentes"] and "contactos" in r["fuentes"]
    assert pagina.llamadas[1][0] == "FindPeople"
    assert pagina.llamadas[1][1]["Body"]["ParentFolderId"]["BaseFolderId"]["Id"] == "GAL-UPV"


async def test_buscar_persona_degrada_si_falla_una_fuente_y_propaga_sesion_caducada() -> None:
    ol, _ = _outlook(
        [
            {"estado": 500, "texto": "{}"},  # GetPeopleFilters falla -> usa "Directory"
            {"estado": 500, "texto": "{}"},  # FindPeople directorio falla con 500
            _fp_ok([{"DisplayName": "Javi", "EmailAddress": {"EmailAddress": "javi@upv.es"}}]),
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),
            _ok({"ResponseClass": "Success", "RootFolder": {"Items": []}}),
        ]
    )
    r = await ol.buscar_persona("Javi", maximo=5)
    assert r["personas"][0]["correo"] == "javi@upv.es"
    assert r["fuentes_omitidas"] == ["directorio"]

    ol_cad, _ = _outlook([{"estado": 440, "texto": "Login Timeout"}])
    with pytest.raises(s.SesionCaducada, match="iniciar_outlook"):
        await ol_cad.buscar_persona("Javi", maximo=5)


async def test_buscar_persona_valida_consulta_corta_y_trunca() -> None:
    ol, _ = _outlook([])
    with pytest.raises(ValueError, match="2 caracteres"):
        await ol.buscar_persona("a", maximo=5)
    cands = [
        {"nombre": f"Persona {i}", "correo": f"p{i}@upv.es", "origen": "directorio", "fecha": ""}
        for i in range(5)
    ]
    res = c.combinar_personas(cands, "Persona", maximo=2)
    assert len(res["personas"]) == 2 and res["total"] == 5 and res["truncated"] is True


async def test_iniciar_pendiente_en_cargando_informa_aprobacion_recibida(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    ol, _ = await _preparar(monkeypatch, CREDENCIALES, [(BANDEJA, set(), {})])
    falsa = PaginaFalsa([(LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "42"})])
    falsa.lista = False
    pasos = {"n": 0}

    async def pausa(segundos: float) -> None:
        pasos["n"] += 1
        if pasos["n"] == 1:
            falsa.pantallas = [(BANDEJA, set(), {})]

    falsa.pausa = pausa  # type: ignore[method-assign]
    ol._pagina, ol._ctx = falsa, ContextoFalso()
    ol._acceso = s.Acceso(falsa, "yo@upv.es", "clave", ol.poner_cerrojo)
    monkeypatch.setattr(o, "ESPERA_CONTINUAR_S", 6.0)
    r = await ol.iniciar(continuar=True)
    assert r["estado"] == "pendiente"
    assert r["pantalla"] == "cargando"
    assert r["numero"] == ""
    assert "Aprobacion recibida" in r["mensaje"]
    assert ol._pagina is not None  # mantiene el navegador abierto para reintentar continuar=true
