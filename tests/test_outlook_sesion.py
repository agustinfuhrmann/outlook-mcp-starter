"""Sesion de Outlook: empaquetado del estado y maquina de login con dobles."""

from __future__ import annotations

import pytest

from outlook_mcp import outlook_sesion as s

Pantalla = tuple[str, set[str], dict[str, str]]


class PaginaFalsa:
    """Cada 'pantalla' es (url, selectores visibles, textos). Pulsar avanza a la siguiente."""

    def __init__(self, pantallas: list[Pantalla]) -> None:
        self.pantallas = pantallas
        self.i = 0
        self.rellenados: list[tuple[str, str]] = []
        self.pulsados = 0
        self.lista = True
        self.forzada = 0

    async def url(self) -> str:
        return self.pantallas[self.i][0]

    async def visible(self, selector: str) -> bool:
        return selector in self.pantallas[self.i][1]

    async def texto(self, selector: str) -> str:
        return self.pantallas[self.i][2].get(selector, "")

    async def rellenar(self, selector: str, valor: str) -> None:
        self.rellenados.append((selector, valor))

    async def pulsar(self, selector: str) -> None:
        self.pulsados += 1
        self.i = min(self.i + 1, len(self.pantallas) - 1)

    async def pausa(self, segundos: float) -> None:
        return None

    async def sesion_lista(self) -> bool:
        return self.lista

    async def forzar_bandeja(self) -> None:
        self.forzada += 1


LOGIN = "https://login.microsoftonline.com/x"
BANDEJA = "https://outlook.cloud.microsoft/mail/"


def _acceso(pagina: PaginaFalsa, cerrojos: list[str], usuario: str = "yo@upv.es") -> s.Acceso:
    async def poner(motivo: str) -> None:
        cerrojos.append(motivo)

    return s.Acceso(pagina, usuario, "SECRETA", poner)


async def test_login_completo_devuelve_el_numero_y_luego_conecta() -> None:
    pagina = PaginaFalsa(
        [
            (LOGIN, {s.S_USUARIO}, {}),
            (LOGIN, {s.S_CLAVE}, {}),
            (LOGIN, {s.S_NUMERO}, {s.S_NUMERO: " 47 "}),
        ]
    )
    cerrojos: list[str] = []
    acceso = _acceso(pagina, cerrojos)
    r = await acceso.avanzar(30, esperar_numero=False)
    assert (r.estado, r.numero) == ("numero", "47")
    assert pagina.rellenados == [(s.S_USUARIO, "yo@upv.es"), (s.S_CLAVE, "SECRETA")]
    pagina.pantallas += [(LOGIN, {s.S_KMSI}, {}), (BANDEJA, set(), {})]
    pagina.i = 3
    r = await acceso.avanzar(30, esperar_numero=True)
    assert r.estado == "conectado"
    assert pagina.pulsados == 2 + 1
    assert not cerrojos


async def test_continuar_sin_aprobar_queda_pendiente() -> None:
    pagina = PaginaFalsa([(LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "12"})])
    r = await _acceso(pagina, []).avanzar(6, esperar_numero=True)
    assert (r.estado, r.numero) == ("pendiente", "12")


async def test_contrasena_rechazada_pone_cerrojo_y_no_reintenta() -> None:
    pagina = PaginaFalsa([(LOGIN, {s.S_CLAVE}, {}), (LOGIN, {s.S_CLAVE, s.S_ERROR_CLAVE}, {})])
    cerrojos: list[str] = []
    with pytest.raises(s.OutlookBloqueado, match="NO se reintenta"):
        await _acceso(pagina, cerrojos).avanzar(30, esperar_numero=False)
    assert len(cerrojos) == 1
    assert [v for _, v in pagina.rellenados] == ["SECRETA"], "la clave se envia una sola vez"


async def test_si_vuelve_a_pedir_la_clave_es_rechazo() -> None:
    pagina = PaginaFalsa([(LOGIN, {s.S_CLAVE}, {}), (LOGIN, {s.S_CLAVE}, {})])
    cerrojos: list[str] = []
    with pytest.raises(s.OutlookBloqueado):
        await _acceso(pagina, cerrojos).avanzar(30, esperar_numero=False)
    assert cerrojos and len(pagina.rellenados) == 1


async def test_usuario_rechazado_no_envia_clave_ni_bloquea() -> None:
    pagina = PaginaFalsa(
        [(LOGIN, {s.S_USUARIO}, {}), (LOGIN, {s.S_USUARIO, s.S_ERROR_USUARIO}, {})]
    )
    cerrojos: list[str] = []
    with pytest.raises(s.OutlookError, match="no reconoce"):
        await _acceso(pagina, cerrojos).avanzar(30, esperar_numero=False)
    assert not cerrojos and [r[0] for r in pagina.rellenados] == [s.S_USUARIO]


async def test_pantalla_desconocida_da_error_claro() -> None:
    pagina = PaginaFalsa([(LOGIN, set(), {})])
    with pytest.raises(s.OutlookError, match="paso que no conozco"):
        await _acceso(pagina, []).avanzar(4, esperar_numero=False)


def test_estado_solo_conserva_dominios_de_microsoft() -> None:
    estado = {
        "cookies": [
            {"name": "a", "domain": ".login.microsoftonline.com", "value": "1"},
            {"name": "b", "domain": "otro.ejemplo.es", "value": "2"},
            {"name": "c", "domain": "evil-microsoft.com", "value": "3"},
        ],
        "origins": [
            {"origin": "https://outlook.cloud.microsoft", "localStorage": []},
            {"origin": "https://otra.web", "localStorage": []},
        ],
    }
    ida = s.desempaquetar_estado(s.empaquetar_estado(estado))
    assert [c["name"] for c in ida["cookies"]] == ["a"]
    assert [o["origin"] for o in ida["origins"]] == ["https://outlook.cloud.microsoft"]


def test_estado_grande_pierde_localstorage_y_si_no_cabe_falla() -> None:
    import secrets

    cookie = {"name": "a", "domain": "login.live.com", "value": secrets.token_hex(100)}
    grande = {
        "cookies": [cookie],
        "origins": [
            {
                "origin": "https://outlook.cloud.microsoft",
                "localStorage": [{"name": "x", "value": secrets.token_hex(40_000)}],
            }
        ],
    }
    assert s.desempaquetar_estado(s.empaquetar_estado(grande))["origins"] == []
    relleno = [dict(cookie, name=str(i), value=secrets.token_hex(300)) for i in range(400)]
    muchas = {"cookies": relleno}
    with pytest.raises(s.OutlookError, match="no cabe"):
        s.empaquetar_estado(muchas)


@pytest.mark.parametrize("texto", ["", "no es base64 gzip", "H4sIAAAA"])
def test_estado_corrupto_es_sesion_caducada(texto: str) -> None:
    with pytest.raises(s.SesionCaducada, match="iniciar_outlook"):
        s.desempaquetar_estado(texto)


def test_config_por_entorno(monkeypatch: pytest.MonkeyPatch) -> None:
    assert s.ConfigOutlook.desde_entorno().sesion == "outlook-storage-state"
    monkeypatch.setenv("OUTLOOK_SECRETO_SESION", "otro")
    assert s.ConfigOutlook.desde_entorno().sesion == "otro"


async def test_bandeja_sin_peticion_autenticada_no_es_conectado_y_sigue_al_login() -> None:
    pagina = PaginaFalsa(
        [
            (BANDEJA, set(), {}),
            (LOGIN, {s.S_USUARIO}, {}),
            (LOGIN, {s.S_CLAVE}, {}),
            (LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "17"}),
        ]
    )
    pagina.lista = False

    async def pausa(segundos: float) -> None:
        if pagina.i == 0:
            pagina.i = 1

    pagina.pausa = pausa  # type: ignore[method-assign]
    r = await _acceso(pagina, []).avanzar(20, esperar_numero=False)
    assert (r.estado, r.numero) == ("numero", "17")
    assert ("input[name=loginfmt]", "yo@upv.es") in pagina.rellenados


async def test_bandeja_que_nunca_autentica_da_error_y_no_conecta() -> None:
    pagina = PaginaFalsa([(BANDEJA, set(), {})])
    pagina.lista = False
    with pytest.raises(s.OutlookError, match="paso que no conozco"):
        await _acceso(pagina, []).avanzar(6, esperar_numero=False)


async def test_numero_se_devuelve_en_cuanto_aparece() -> None:
    pagina = PaginaFalsa([(LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "42"})])
    r = await _acceso(pagina, []).avanzar(10, esperar_numero=False)
    assert (r.estado, r.numero) == ("numero", "42")


def test_dominios_de_login_y_cdn_son_microsoft() -> None:
    for h in (
        "aadcdn.msftauth.net",
        "aadcdn.msauth.net",
        "logincdn.msftauth.net",
        "x.msauthimages.net",
        "res.public.onecdn.static.microsoft",
        "outlook.cloud.microsoft",
        "login.microsoftonline.com",
    ):
        assert s.es_host_microsoft(h), h
    assert not s.es_host_microsoft("evil.example.com")
    assert s.es_host_navegable("cas.upv.es") and not s.es_host_navegable("evil.upv.es")
    assert not s.es_host_navegable("evil.example.com")


async def test_bandeja_sin_peticiones_se_empuja_a_inbox_y_kmsi_texto_se_pulsa() -> None:
    pagina = PaginaFalsa([(BANDEJA, set(), {})])
    pagina.lista = False
    with pytest.raises(s.OutlookError):
        await _acceso(pagina, []).avanzar(12, esperar_numero=False)
    assert pagina.forzada == 1

    kmsi = PaginaFalsa([(LOGIN, {s.S_KMSI_TEXTO}, {}), (BANDEJA, set(), {})])
    r = await _acceso(kmsi, []).avanzar(10, esperar_numero=False)
    assert r.estado == "conectado" and kmsi.pulsados == 1


def test_contexto_usa_chrome_de_escritorio_sin_huella_headless() -> None:
    from outlook_mcp import outlook as o

    assert "Windows NT" in o.USER_AGENT and "Headless" not in o.USER_AGENT
    assert "--disable-blink-features=AutomationControlled" in o.ARGS_NAVEGADOR
    assert "webdriver" in o.JS_SIN_HUELLA


async def test_error_de_usuario_oculto_de_antes_no_cuenta_como_rechazo() -> None:
    pagina = PaginaFalsa(
        [
            (LOGIN, {s.S_USUARIO, s.S_CLAVE, s.S_ERROR_USUARIO}, {}),
            (LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "9"}),
        ]
    )
    r = await _acceso(pagina, []).avanzar(10, esperar_numero=False)
    assert r.numero == "9"
    assert [x[0] for x in pagina.rellenados] == [s.S_USUARIO]


async def test_con_usuario_y_clave_visibles_se_envia_primero_el_usuario_nunca_la_clave() -> None:
    pagina = PaginaFalsa(
        [(LOGIN, {s.S_USUARIO, s.S_CLAVE}, {}), (LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "1"})]
    )
    await _acceso(pagina, []).avanzar(10, esperar_numero=False)
    assert ("input[name=passwd]", "SECRETA") not in pagina.rellenados


async def test_tras_enviar_el_usuario_espera_a_que_cambie_la_pagina() -> None:
    usuario: Pantalla = (LOGIN, {s.S_USUARIO}, {})
    pagina = PaginaFalsa([usuario])
    cambios = {"n": 0}

    async def pausa(segundos: float) -> None:
        cambios["n"] += 1
        if cambios["n"] == 4:
            pagina.pantallas = [(LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "5"})]
            pagina.i = 0

    pagina.pausa = pausa  # type: ignore[method-assign]
    r = await _acceso(pagina, []).avanzar(30, esperar_numero=False)
    assert r.numero == "5" and len(pagina.rellenados) == 1


async def test_federado_cas_upv_rellena_usuario_corto_y_clave_en_sus_campos() -> None:
    cas = "https://cas.upv.es/cas/login?service=x"
    pagina = PaginaFalsa(
        [
            (LOGIN, {s.S_USUARIO}, {}),
            (cas, {s.S_CAS_CLAVE}, {}),
            (LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "3"}),
        ]
    )
    r = await _acceso(pagina, [], usuario="usuario@inf.upv.es").avanzar(20, esperar_numero=False)
    assert r.numero == "3"
    assert (s.S_CAS_USUARIO, "usuario") in pagina.rellenados
    assert (s.S_CAS_CLAVE, "SECRETA") in pagina.rellenados
    assert (s.S_CLAVE, "SECRETA") not in pagina.rellenados


async def test_m365_estandar_sin_cas_usa_campos_microsoft() -> None:
    pagina = PaginaFalsa(
        [
            (LOGIN, {s.S_USUARIO}, {}),
            (LOGIN, {s.S_CLAVE}, {}),
            (LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "88"}),
        ]
    )
    r = await _acceso(pagina, [], usuario="persona@empresa.com").avanzar(20, esperar_numero=False)
    assert r.numero == "88"
    assert (s.S_USUARIO, "persona@empresa.com") in pagina.rellenados
    assert (s.S_CLAVE, "SECRETA") in pagina.rellenados


async def test_notificacion_sin_numero_y_mfa_caducado() -> None:
    pagina = PaginaFalsa([(LOGIN, {s.S_APROBACION}, {})])
    r = await _acceso(pagina, []).avanzar(10, esperar_numero=False)
    assert (r.estado, r.numero, r.pantalla) == ("numero", "", "aprobacion")
    r_pend = await _acceso(pagina, []).avanzar(4, esperar_numero=True)
    assert (r_pend.estado, r_pend.numero, r_pend.pantalla) == ("pendiente", "", "aprobacion")

    caducado = PaginaFalsa([(LOGIN, {s.S_REENVIAR_MFA, s.S_APROBACION}, {})])
    with pytest.raises(s.OutlookError, match="caduco"):
        await _acceso(caducado, []).avanzar(6, esperar_numero=True)


async def test_kmsi_moderno_y_omitir_mas_informacion() -> None:
    pagina = PaginaFalsa(
        [
            (LOGIN, {s.S_OMITIR}, {}),
            (LOGIN, {s.S_KMSI_TITULO, s.S_ACEPTAR}, {}),
            ("https://outlook.live.com/mail/", set(), {}),
        ]
    )
    pulsados: list[str] = []

    async def pulsar(selector: str) -> None:
        pulsados.append(selector)
        pagina.pulsados += 1
        pagina.i = min(pagina.i + 1, len(pagina.pantallas) - 1)

    pagina.pulsar = pulsar  # type: ignore[method-assign]
    r = await _acceso(pagina, []).avanzar(20, esperar_numero=True)
    assert r.estado == "conectado"
    assert pulsados == [s.S_OMITIR, s.S_ACEPTAR]


async def test_kmsi_no_hace_doble_clic_mientras_navega() -> None:
    pagina = PaginaFalsa([(LOGIN, {s.S_KMSI}, {})])
    pasos = {"n": 0}

    async def pulsar(selector: str) -> None:
        pagina.pulsados += 1

    async def pausa(segundos: float) -> None:
        pasos["n"] += 1
        if pasos["n"] == 3:
            pagina.pantallas = [(BANDEJA, set(), {})]

    pagina.pulsar = pulsar  # type: ignore[method-assign]
    pagina.pausa = pausa  # type: ignore[method-assign]
    r = await _acceso(pagina, []).avanzar(16, esperar_numero=True)
    assert r.estado == "conectado" and pagina.pulsados == 1


async def test_tras_aprobar_si_bandeja_tarda_no_devuelve_numero_viejo() -> None:
    pagina = PaginaFalsa([(LOGIN, {s.S_NUMERO}, {s.S_NUMERO: "42"})])
    pagina.lista = False
    pasos = {"n": 0}

    async def pausa(segundos: float) -> None:
        pasos["n"] += 1
        if pasos["n"] == 1:
            pagina.pantallas = [(BANDEJA, set(), {})]

    pagina.pausa = pausa  # type: ignore[method-assign]
    r = await _acceso(pagina, []).avanzar(10, esperar_numero=True)
    assert (r.estado, r.numero, r.pantalla) == ("pendiente", "", "cargando")
    assert pagina.forzada == 0  # en continuar espera 16s antes de forzar recarga
