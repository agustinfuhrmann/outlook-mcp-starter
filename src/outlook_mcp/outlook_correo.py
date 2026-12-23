"""Correo de Outlook por la API interna de OWA (`/owa/service.svc`), sin red ni Playwright.

Construye las peticiones JSON de Exchange (EWS/OWA) e interpreta las respuestas. `outlook.py`
ejecuta las llamadas con `fetch` dentro de la pagina autenticada (reutilizando las cabeceras
Bearer MSAL capturadas de la sesion web): FindFolder, FindItem, GetItem, CreateItem,
CreateAttachment, GetAttachment y UpdateItem.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from typing import Any, Final

from outlook_mcp.outlook_sesion import OutlookError, SesionCaducada

MAX_RESULTADOS: Final = 25
MAX_PERSONAS: Final = 25
MAX_DETALLE_MENSAJES: Final = 30
MAX_RECIENTES_ENVIADOS: Final = 15
VENTANA_LOCAL: Final = 50  # recientes que se listan para filtrar en el servidor
MAX_TEXTO: Final = 6000
MAX_CUERPO_BORRADOR: Final = 20000
MAX_DESTINATARIOS: Final = 20
CARPETAS_CORRESPONDENCIA: Final = ("enviados", "recibidos", "archivo")
CARPETAS: Final = {
    "recibidos": "inbox",
    "enviados": "sentitems",
    "borradores": "drafts",
    "eliminados": "deleteditems",
    "spam": "junkemail",
    "archivo": "archive",
}
#: Carpetas que no se recorren al buscar en «todas» (ruido o sin correo util).
IGNORAR_EN_TODAS: Final = (
    "borrador",
    "draft",
    "eliminad",
    "deleted",
    "no deseado",
    "junk",
    "spam",
    "rss",
    "notas",
    "notes",
    "historial",
    "conversation",
    "outbox",
    "bandeja de salida",
    "sync",
    "problemas de sincron",
    "tareas",
    "tasks",
    "contactos",
    "contacts",
    "calendar",
    "files",
    "journal",
    "quick step",
    "yammer",
    "social",
    "suggested",
    "sugerid",
)
MAX_CARPETAS: Final = 30
_EMAIL: Final = re.compile(r"^[^@\s,;<>]+@[^@\s,;<>]+\.[^@\s,;<>]+$")


@dataclass
class InfoAdjunto:
    """Metadatos de un adjunto recibido (sin contenido binario)."""

    id: str
    nombre: str
    mime: str
    tamano: int


def _t(nombre: str, **campos: Any) -> dict[str, Any]:  # noqa: ANN401
    return {"__type": f"{nombre}:#Exchange", **campos}


def sobre(accion: str, cuerpo: dict[str, Any]) -> dict[str, Any]:
    """Envoltorio de una peticion JSON de OWA."""
    return {
        "__type": f"{accion}JsonRequest:#Exchange",
        "Header": _t(
            "JsonRequestHeaders",
            RequestServerVersion="V2018_01_08",
            TimeZoneContext=_t(
                "TimeZoneContext",
                TimeZoneDefinition=_t("TimeZoneDefinitionType", Id="Romance Standard Time"),
            ),
        ),
        "Body": {"__type": f"{accion}Request:#Exchange", **cuerpo},
    }


def _campo(uri: str) -> dict[str, Any]:
    return _t("PropertyUri", FieldURI=uri)


def _destino_carpeta(nombre: str) -> dict[str, Any]:
    """Carpeta de destino como la manda la web de OWA: TargetFolderId envolviendo la carpeta."""
    return _t("TargetFolderId", BaseFolderId=_t("DistinguishedFolderId", Id=nombre))


def _destinatario(correo: str) -> dict[str, Any]:
    """Destinatario como lo manda la web de OWA (EmailAddressWrapper, SMTP, direccion suelta)."""
    return _t(
        "EmailAddressWrapper",
        Name=correo,
        EmailAddress=correo,
        RoutingType="SMTP",
        MailboxType="OneOff",
    )


def carpeta_id(nombre: str) -> str:
    clave = nombre.strip().lower() or "recibidos"
    if clave not in CARPETAS:
        raise ValueError(f"Carpeta '{nombre}' desconocida: usa {', '.join(CARPETAS)}.")
    return CARPETAS[clave]


def _padre(carpeta: str) -> dict[str, Any]:
    """Carpeta donde buscar: una de CARPETAS o, con prefijo «id:», una carpeta propia."""
    if carpeta.startswith("id:"):
        return _t("FolderId", Id=carpeta[3:])
    return _t("DistinguishedFolderId", Id=carpeta_id(carpeta))


def pedir_carpetas() -> dict[str, Any]:
    """Carpetas de primer nivel del buzon (incluidas las carpetas personalizadas)."""
    return sobre(
        "FindFolder",
        {
            "FolderShape": _t(
                "FolderResponseShape",
                BaseShape="IdOnly",
                AdditionalProperties=[
                    _campo("FolderDisplayName"),
                    _campo("FolderClass"),
                    _campo("UnreadCount"),
                ],
            ),
            "Paging": _t(
                "IndexedPageView", BasePoint="Beginning", Offset=0, MaxEntriesReturned=200
            ),
            "ParentFolderIds": [_t("DistinguishedFolderId", Id="msgfolderroot")],
            "ShapeName": "Folder",
            "Traversal": "Shallow",
        },
    )


def interpretar_carpetas(datos: Any) -> list[tuple[str, str]]:  # noqa: ANN401
    """[(id, nombre)] de las carpetas utiles para buscar en «todas»."""
    raiz = _mensaje_respuesta(datos).get("RootFolder") or {}
    salida: list[tuple[str, str]] = []
    for f in raiz.get("Folders") or []:
        nombre = str(f.get("DisplayName") or "")
        ident = str((f.get("FolderId") or {}).get("Id") or "")
        bajo = nombre.lower()
        if ident and not any(x in bajo for x in IGNORAR_EN_TODAS):
            salida.append((ident, nombre))
    return salida[:MAX_CARPETAS]


def interpretar_carpetas_detalle(datos: Any) -> list[dict[str, Any]]:  # noqa: ANN401
    """Lista [{id, nombre, no_leidos}] de carpetas utiles del buzon."""
    raiz = _mensaje_respuesta(datos).get("RootFolder") or {}
    salida: list[dict[str, Any]] = []
    for f in raiz.get("Folders") or []:
        nombre = str(f.get("DisplayName") or "")
        ident = str((f.get("FolderId") or {}).get("Id") or "")
        bajo = nombre.lower()
        if ident and not any(x in bajo for x in IGNORAR_EN_TODAS):
            salida.append(
                {
                    "id": ident,
                    "nombre": nombre,
                    "no_leidos": int(f.get("UnreadCount") or 0),
                }
            )
    return salida[:MAX_CARPETAS]


def pedir_busqueda(
    consulta: str, carpeta: str, maximo: int, tope: int = MAX_RESULTADOS
) -> dict[str, Any]:
    maximo = max(1, min(int(maximo), tope))
    cuerpo: dict[str, Any] = {
        "ItemShape": _t(
            "ItemResponseShape",
            BaseShape="IdOnly",
            AdditionalProperties=[
                _campo(u)
                for u in (
                    "Subject",
                    "From",
                    "DateTimeReceived",
                    "IsRead",
                    "Preview",
                    "HasAttachments",
                )
            ],
        ),
        "ParentFolderIds": [_padre(carpeta)],
        "Traversal": "Shallow",
        "Paging": _t("IndexedPageView", BasePoint="Beginning", Offset=0, MaxEntriesReturned=maximo),
        "SortOrder": [_t("SortResults", Order="Descending", Path=_campo("DateTimeReceived"))],
    }
    if consulta.strip():
        cuerpo["QueryString"] = _t("QueryStringType", Value=consulta.strip()[:300])
    return sobre("FindItem", cuerpo)


def pedir_mensaje(id_mensaje: str) -> dict[str, Any]:
    return sobre(
        "GetItem",
        {
            "ItemShape": _t(
                "ItemResponseShape",
                BaseShape="IdOnly",
                BodyType="Text",
                AdditionalProperties=[
                    _campo(u)
                    for u in (
                        "Subject",
                        "From",
                        "ToRecipients",
                        "CcRecipients",
                        "BccRecipients",
                        "ConversationId",
                        "DateTimeReceived",
                        "IsRead",
                        "IsDraft",
                        "Body",
                        "Attachments",
                    )
                ],
            ),
            "ItemIds": [_t("ItemId", Id=id_mensaje)],
        },
    )


def destinatarios(para: str) -> list[str]:
    lista = [d.strip() for d in re.split(r"[;,]", para) if d.strip()]
    if not lista:
        raise ValueError("Falta al menos un destinatario en 'para'.")
    if len(lista) > MAX_DESTINATARIOS:
        raise ValueError(f"Demasiados destinatarios (maximo {MAX_DESTINATARIOS}).")
    malos = [d for d in lista if not _EMAIL.match(d)]
    if malos:
        raise ValueError(f"Direccion de correo no valida: {malos[0]}")
    return lista


def destinatarios_opcionales(texto: str) -> list[str]:
    return destinatarios(texto) if texto.strip() else []


def asunto_respuesta(asunto: str, original: str) -> str:
    """Asunto de una respuesta: el dado (o el del original) con el prefijo «Re: »."""
    base = asunto.strip() or original.strip() or "(sin asunto)"
    return base if re.match(r"(?i)^(re|rv):", base) else f"Re: {base}"


def pedir_borrador(
    para: str,
    asunto: str,
    cuerpo: str,
    responder_a_id: str | None,
    change_key: str | None = None,
    cc: str = "",
    bcc: str = "",
) -> dict[str, Any]:
    """CreateItem con SaveOnly: deja el mensaje en Borradores y NO lo envia."""
    lista = destinatarios(para)
    cc_lista = destinatarios_opcionales(cc)
    bcc_lista = destinatarios_opcionales(bcc)
    if not asunto.strip():
        raise ValueError("Falta el asunto.")
    if len(cuerpo) > MAX_CUERPO_BORRADOR:
        raise ValueError(f"Cuerpo demasiado largo (maximo {MAX_CUERPO_BORRADOR} caracteres).")
    texto = _t("BodyContentType", BodyType="Text", Value=cuerpo)
    destino = [_destinatario(d) for d in lista]
    extra: dict[str, Any] = {}
    if cc_lista:
        extra["CcRecipients"] = [_destinatario(d) for d in cc_lista]
    if bcc_lista:
        extra["BccRecipients"] = [_destinatario(d) for d in bcc_lista]
    if responder_a_id:
        item = _t(
            "ReplyToItem",
            ReferenceItemId=_t("ItemId", Id=responder_a_id, ChangeKey=change_key),
            NewBodyContent=texto,
            ToRecipients=destino,
            Subject=asunto,
            **extra,
        )
    else:
        item = _t("Message", Subject=asunto, Body=texto, ToRecipients=destino, **extra)
    return sobre(
        "CreateItem",
        {
            "MessageDisposition": "SaveOnly",
            "SavedItemFolderId": _destino_carpeta("drafts"),
            "Items": [item],
        },
    )


def pedir_adjunto(id_borrador: str, nombre: str, mime: str, datos: bytes) -> dict[str, Any]:
    """CreateAttachment: anade un archivo (base64) al borrador `id_borrador`."""
    import base64

    return sobre(
        "CreateAttachment",
        {
            "ParentItemId": _t("ItemId", Id=id_borrador),
            "Attachments": [
                _t(
                    "FileAttachment",
                    Name=nombre,
                    ContentType=mime or "application/octet-stream",
                    Content=base64.b64encode(datos).decode("ascii"),
                    IsInline=False,
                    IsContactPhoto=False,
                )
            ],
            "ClientSupportsIrm": True,
        },
    )


def pedir_envio(
    id_borrador: str,
    change_key: str,
    para: list[str],
    operacion: str = "newMail",
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
) -> dict[str, Any]:
    """Envio como lo hace la web al pulsar Enviar: UpdateItem con SendAndSaveCopy."""
    if not change_key:
        raise OutlookError("Outlook no dio el ChangeKey del borrador: no se envia.")
    updates = [
        _t(
            "SetItemField",
            Path=_campo("ToRecipients"),
            Item=_t("Message", ToRecipients=[_destinatario(d) for d in para]),
        )
    ]
    if cc:
        updates.append(
            _t(
                "SetItemField",
                Path=_campo("CcRecipients"),
                Item=_t("Message", CcRecipients=[_destinatario(d) for d in cc]),
            )
        )
    if bcc:
        updates.append(
            _t(
                "SetItemField",
                Path=_campo("BccRecipients"),
                Item=_t("Message", BccRecipients=[_destinatario(d) for d in bcc]),
            )
        )
    cambio = _t(
        "ItemChange",
        ItemId=_t("ItemId", Id=id_borrador, ChangeKey=change_key),
        Updates=updates,
    )
    return sobre(
        "UpdateItem",
        {
            "ItemChanges": [cambio],
            "ConflictResolution": "AlwaysOverwrite",
            "ClientSupportsIrm": True,
            "SendCalendarInvitationsOrCancellations": "SendToNone",
            "MessageDisposition": "SendAndSaveCopy",
            "SuppressReadReceipts": True,
            "ComposeOperation": operacion,
            "PromoteInlineAttachments": False,
            "SendOnNotFoundError": True,
            "ItemShape": _t(
                "ItemResponseShape",
                BaseShape="IdOnly",
                AdditionalProperties=[_campo("ItemLastModifiedTime")],
            ),
            "OutboundCharset": "AutoDetect",
            "UseGB18030": False,
            "UseISO885915": False,
        },
    )


# --- Respuestas ---------------------------------------------------------------------------
def _mensaje_respuesta(datos: Any) -> dict[str, Any]:  # noqa: ANN401
    try:
        m = datos["Body"]["ResponseMessages"]["Items"][0]
    except (KeyError, IndexError, TypeError):
        raise OutlookError("Outlook devolvio una respuesta con un formato inesperado.") from None
    if m.get("ResponseClass") != "Success":
        codigo = str(m.get("ResponseCode", "desconocido"))
        if codigo in ("ErrorItemNotFound", "ErrorInvalidId"):
            raise OutlookError("Outlook no encuentra ese id: vuelve a buscar con outlook_buscar.")
        raise OutlookError(f"Outlook rechazo la operacion ({codigo}).")
    return dict(m)


_CODIGO_ERROR: Final = re.compile(
    r'"(?:ResponseCode|ErrorCode|code|Code)"\s*:\s*"([A-Za-z][A-Za-z0-9_.]{2,60})"'
)


def _codigos_error(texto: str) -> str:
    """Codigos de error de OWA del cuerpo de una respuesta fallida (solo codigos, sin datos)."""
    vistos = list(dict.fromkeys(_CODIGO_ERROR.findall(texto)))[:3]
    return f" ({', '.join(vistos)})" if vistos else ""


def comprobar_http(estado: int, texto: str) -> Any:  # noqa: ANN401
    """Interpreta la respuesta cruda del fetch: sesion caducada o JSON."""
    import json

    if estado == 0:
        raise SesionCaducada("Outlook no tiene sesion abierta (sin token de pagina).")
    if estado == -1:
        raise OutlookError("Outlook no contesto a la peticion a tiempo (fetch abortado).")
    if estado in (401, 403, 440) or texto.lstrip().startswith("<"):
        raise SesionCaducada("La sesion de Outlook ha caducado.")
    if estado >= 400:
        raise OutlookError(f"Outlook respondio {estado}{_codigos_error(texto)}.")
    try:
        return json.loads(texto)
    except ValueError:
        raise OutlookError("Outlook devolvio una respuesta que no es JSON.") from None


def _remitente(f: Any) -> str:  # noqa: ANN401
    m = (f or {}).get("Mailbox") or {}
    nombre, correo = str(m.get("Name") or ""), str(m.get("EmailAddress") or "")
    return f"{nombre} <{correo}>" if nombre and correo and nombre != correo else nombre or correo


def interpretar_busqueda(datos: Any, maximo: int) -> dict[str, Any]:  # noqa: ANN401
    raiz = _mensaje_respuesta(datos).get("RootFolder") or {}
    items = raiz.get("Items") or []
    total = int(raiz.get("TotalItemsInView") or len(items))
    mensajes = [
        {
            "id": str(i["ItemId"]["Id"]),
            "de": _remitente(i.get("From")),
            "asunto": str(i.get("Subject") or "(sin asunto)"),
            "fecha": str(i.get("DateTimeReceived") or ""),
            "leido": bool(i.get("IsRead")),
            "extracto": " ".join(str(i.get("Preview") or "").split())[:160],
            **({"adjuntos": True} if i.get("HasAttachments") else {}),
        }
        for i in items[:maximo]
    ]
    return {"mensajes": mensajes, "total": total, "truncated": total > len(mensajes)}


def normalizar(texto: str) -> str:
    """Minusculas y sin tildes, para comparar sin distinguir mayusculas ni acentos."""
    base = unicodedata.normalize("NFD", texto.casefold())
    return "".join(ch for ch in base if not unicodedata.combining(ch))


def filtrar_local(mensajes: list[dict[str, Any]], consulta: str) -> list[dict[str, Any]]:
    """Mensajes cuyo asunto, remitente o extracto contienen TODAS las palabras de la consulta."""
    palabras = normalizar(consulta).split()
    if not palabras:
        return []
    salida: list[dict[str, Any]] = []
    for m in mensajes:
        pajar = normalizar(f"{m['asunto']} {m['de']} {m['extracto']}")
        if all(p in pajar for p in palabras):
            salida.append(m)
    return salida


def unir_sin_duplicados(
    primeros: list[dict[str, Any]], otros: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    vistos = {m["id"] for m in primeros}
    return primeros + [m for m in otros if m["id"] not in vistos]


def _direcciones(lista: list[dict[str, Any]] | None) -> list[str]:
    return [
        str((r.get("Mailbox", r)).get("EmailAddress") or "")
        for r in lista or []
        if (r.get("Mailbox", r)).get("EmailAddress")
    ]


def interpretar_mensaje(datos: Any) -> dict[str, Any]:  # noqa: ANN401
    items = _mensaje_respuesta(datos).get("Items") or []
    if not items:
        raise OutlookError("Outlook no devolvio el mensaje.")
    i = items[0]
    cuerpo = str(((i.get("Body") or {}).get("Value")) or "")
    cuerpo = re.sub(r"\n{3,}", "\n\n", cuerpo.replace("\r", "")).strip()
    return {
        "id": str(i["ItemId"]["Id"]),
        "de": _remitente(i.get("From")),
        "para": [_remitente({"Mailbox": r.get("Mailbox", r)}) for r in i.get("ToRecipients") or []],
        "cc": [_remitente({"Mailbox": r.get("Mailbox", r)}) for r in i.get("CcRecipients") or []],
        "asunto": str(i.get("Subject") or "(sin asunto)"),
        "fecha": str(i.get("DateTimeReceived") or ""),
        "leido": bool(i.get("IsRead")),
        "es_borrador": bool(i.get("IsDraft")),
        "conversacion_id": str((i.get("ConversationId") or {}).get("Id") or ""),
        "de_correo": str(((i.get("From") or {}).get("Mailbox") or {}).get("EmailAddress") or ""),
        "change_key": str(i["ItemId"].get("ChangeKey") or ""),
        "para_correos": _direcciones(i.get("ToRecipients")),
        "cc_correos": _direcciones(i.get("CcRecipients")),
        "bcc_correos": _direcciones(i.get("BccRecipients")),
        "texto": cuerpo[:MAX_TEXTO],
        "adjuntos": [str(a.get("Name") or "(sin nombre)") for a in i.get("Attachments") or []],
        "truncated": len(cuerpo) > MAX_TEXTO,
    }


def interpretar_creacion(datos: Any) -> str:  # noqa: ANN401
    items = _mensaje_respuesta(datos).get("Items") or []
    try:
        return str(items[0]["ItemId"]["Id"])
    except (IndexError, KeyError, TypeError):
        raise OutlookError("Outlook no devolvio el id del borrador.") from None


def pedir_contenido_adjunto(id_adjunto: str) -> dict[str, Any]:
    """GetAttachment: contenido (base64) de un adjunto recibido (sin AttachmentShape)."""
    return sobre(
        "GetAttachment",
        {"AttachmentIds": [_t("RequestAttachmentId", Id=id_adjunto)]},
    )


def interpretar_adjuntos(datos: Any) -> list[InfoAdjunto]:  # noqa: ANN401
    """Adjuntos de un GetItem: archivos reales, omitiendo imagenes incrustadas si hay otros."""
    items = _mensaje_respuesta(datos).get("Items") or []
    if not items:
        raise OutlookError("Outlook no devolvio el mensaje.")
    todos = [
        a for a in items[0].get("Attachments") or [] if (a.get("AttachmentId") or {}).get("Id")
    ]
    visibles = [a for a in todos if not a.get("IsInline")] or todos
    return [
        InfoAdjunto(
            id=str(a["AttachmentId"]["Id"]),
            nombre=str(a.get("Name") or "adjunto"),
            mime=str(a.get("ContentType") or "application/octet-stream"),
            tamano=int(a.get("Size") or 0),
        )
        for a in visibles
    ]


def interpretar_contenido_adjunto(datos: Any) -> bytes:  # noqa: ANN401
    import base64

    adjuntos = _mensaje_respuesta(datos).get("Attachments") or []
    contenido = (adjuntos[0] if adjuntos else {}).get("Content")
    if not contenido:
        raise OutlookError("Outlook no devolvio el contenido del adjunto.")
    try:
        return base64.b64decode(str(contenido))
    except ValueError:
        raise OutlookError("El contenido del adjunto no es base64 valido.") from None


def interpretar_adjunto(datos: Any) -> None:  # noqa: ANN401
    _mensaje_respuesta(datos)


def interpretar_envio(datos: Any) -> None:  # noqa: ANN401
    _mensaje_respuesta(datos)


# --- Personas y contactos -----------------------------------------------------------------
def _extraer_correos(crudo: Any) -> list[str]:  # noqa: ANN401
    if isinstance(crudo, str):
        return [crudo.strip()] if crudo.strip() else []
    if isinstance(crudo, dict):
        mb = crudo.get("Mailbox")
        if isinstance(mb, dict):
            return _extraer_correos(mb)
        for clave in ("EmailAddress", "Address"):
            val = crudo.get(clave)
            if isinstance(val, str) and val.strip():
                return [val.strip()]
        return []
    if isinstance(crudo, list):
        salida: list[str] = []
        for elem in crudo:
            salida.extend(_extraer_correos(elem))
        return salida
    return []


def pedir_filtros_personas() -> dict[str, Any]:
    """GetPeopleFilters: listas de direcciones disponibles (incluida la GAL del directorio)."""
    return {}


def _id_filtro_personas(filtro: dict[str, Any]) -> str:
    for clave in ("FolderId", "ParentFolderId"):
        cont = filtro.get(clave)
        if not isinstance(cont, dict):
            continue
        base = cont.get("BaseFolderId")
        if isinstance(base, dict) and base.get("Id"):
            return str(base["Id"]).strip()
        if cont.get("Id"):
            return str(cont["Id"]).strip()
    addr = filtro.get("AddressListId")
    if isinstance(addr, dict) and addr.get("Id"):
        return str(addr["Id"]).strip()
    if isinstance(addr, str) and addr.strip():
        return addr.strip()
    return ""


def interpretar_filtros_personas(datos: Any) -> str | None:  # noqa: ANN401
    """Devuelve el AddressListId de la Lista Global de Direcciones (GAL), o None si no hay."""
    if not isinstance(datos, dict):
        raise OutlookError("Outlook devolvio una respuesta con un formato inesperado.")
    cuerpo_raw = datos.get("Body")
    cuerpo: dict[str, Any] = cuerpo_raw if isinstance(cuerpo_raw, dict) else datos
    filtros = cuerpo.get("PeopleFilters")
    if filtros is None and isinstance(cuerpo.get("ResponseMessages"), dict):
        filtros = _mensaje_respuesta(datos).get("PeopleFilters")
    if not isinstance(filtros, list):
        return None
    alternativo: str | None = None
    for f in filtros:
        if not isinstance(f, dict):
            continue
        ident = _id_filtro_personas(f)
        if not ident:
            continue
        nombre = normalizar(str(f.get("DisplayName") or ""))
        if "global" in nombre or "directorio" in nombre or "directory" in nombre:
            return ident
        tipo = str(f.get("__type") or "")
        if alternativo is None and ("AddressList" in tipo or f.get("AddressListId")):
            alternativo = ident
    return alternativo


def pedir_resolver_nombres(consulta: str) -> dict[str, Any]:
    """ResolveNames sobre contactos personales y directorio (Active Directory)."""
    return sobre(
        "ResolveNames",
        {
            "UnresolvedEntry": consulta.strip()[:200],
            "ReturnFullContactData": True,
            "SearchScope": "ContactsActiveDirectory",
        },
    )


def interpretar_resolver_nombres(datos: Any) -> list[dict[str, Any]]:  # noqa: ANN401
    """Interpreta ResolveNames (incluyendo Warning con ErrorNameResolutionMultipleResults)."""
    try:
        m = datos["Body"]["ResponseMessages"]["Items"][0]
    except (KeyError, IndexError, TypeError):
        raise OutlookError("Outlook devolvio una respuesta con un formato inesperado.") from None
    codigo = str(m.get("ResponseCode") or "")
    clase = str(m.get("ResponseClass") or "")
    if codigo == "ErrorNameResolutionNoResults":
        return []
    if clase != "Success" and not (
        clase == "Warning"
        and (codigo == "ErrorNameResolutionMultipleResults" or m.get("ResolutionSet"))
    ):
        raise OutlookError(f"Outlook rechazo la operacion ({codigo or 'desconocido'}).")

    resoluciones = (m.get("ResolutionSet") or {}).get("Resolutions") or []
    salida: list[dict[str, Any]] = []
    vistos: set[tuple[str, str]] = set()
    for res in resoluciones:
        if not isinstance(res, dict):
            continue
        mb_raw = res.get("Mailbox")
        contacto_raw = res.get("Contact")
        mb: dict[str, Any] = mb_raw if isinstance(mb_raw, dict) else {}
        contacto: dict[str, Any] = contacto_raw if isinstance(contacto_raw, dict) else {}
        mb_tipo = str(mb.get("MailboxType") or "")
        origen = (
            "contactos"
            if mb_tipo in ("Contact", "PrivateDL") or bool(contacto.get("ItemId"))
            else "directorio"
        )
        nombre = str(mb.get("Name") or contacto.get("DisplayName") or "").strip()
        cand_correos = _extraer_correos(mb) + _extraer_correos(contacto.get("EmailAddresses"))
        for addr in cand_correos:
            correo = addr.lower()
            if _EMAIL.match(correo) and (correo, origen) not in vistos:
                vistos.add((correo, origen))
                salida.append({"nombre": nombre, "correo": correo, "origen": origen, "fecha": ""})
    return salida


def pedir_personas(consulta: str, maximo: int = MAX_PERSONAS) -> dict[str, Any]:
    """FindPeople sobre personas y contactos sugeridos en OWA."""
    maximo = max(1, min(int(maximo), MAX_PERSONAS))
    return sobre(
        "FindPeople",
        {
            "IndexedPageItemView": _t(
                "IndexedPageView", BasePoint="Beginning", Offset=0, MaxEntriesReturned=maximo
            ),
            "QueryString": consulta.strip()[:200],
            "PersonaShape": _t("PersonaResponseShape", BaseShape="Default"),
        },
    )


def pedir_personas_directorio(
    consulta: str, id_lista: str = "Directory", maximo: int = MAX_PERSONAS
) -> dict[str, Any]:
    """FindPeople dirigido a la Lista Global de Direcciones (GAL) en OWA."""
    maximo = max(1, min(int(maximo), MAX_PERSONAS))
    return sobre(
        "FindPeople",
        {
            "IndexedPageItemView": _t(
                "IndexedPageView", BasePoint="Beginning", Offset=0, MaxEntriesReturned=maximo
            ),
            "QueryString": consulta.strip()[:200],
            "ParentFolderId": _t(
                "TargetFolderId", BaseFolderId=_t("AddressListId", Id=id_lista or "Directory")
            ),
            "PersonaShape": _t("PersonaResponseShape", BaseShape="Default"),
        },
    )


def interpretar_personas(datos: Any, origen: str = "contactos") -> list[dict[str, Any]]:  # noqa: ANN401
    """Interpreta FindPeople (tanto envuelto en ResponseMessages como directo en Body)."""
    if not isinstance(datos, dict) or not isinstance(datos.get("Body"), dict):
        raise OutlookError("Outlook devolvio una respuesta con un formato inesperado.")
    cuerpo = datos["Body"]
    if "ResponseMessages" in cuerpo:
        m = _mensaje_respuesta(datos)
    elif "ResultSet" in cuerpo or "Personas" in cuerpo:
        if cuerpo.get("ResponseClass") == "Error":
            codigo = str(cuerpo.get("ResponseCode", "desconocido"))
            raise OutlookError(f"Outlook rechazo la operacion ({codigo}).")
        m = dict(cuerpo)
    else:
        raise OutlookError("Outlook devolvio una respuesta con un formato inesperado.")

    personas = m.get("ResultSet") or m.get("Personas") or []
    salida: list[dict[str, Any]] = []
    for p in personas:
        if not isinstance(p, dict):
            continue
        nombre = str(p.get("DisplayName") or "").strip()
        cand = _extraer_correos(p.get("EmailAddress")) + _extraer_correos(p.get("EmailAddresses"))
        im = str(p.get("ImAddress") or "").strip()
        if im:
            cand.append(im.removeprefix("sip:"))
        vistos_p: set[str] = set()
        for addr in cand:
            correo = addr.lower()
            if _EMAIL.match(correo) and correo not in vistos_p:
                vistos_p.add(correo)
                salida.append({"nombre": nombre, "correo": correo, "origen": origen, "fecha": ""})
    return salida


def pedir_correspondencia(
    consulta: str, carpeta: str, maximo: int = VENTANA_LOCAL
) -> dict[str, Any]:
    """FindItem ligero sobre remitentes y destinatarios de una carpeta."""
    maximo = max(1, min(int(maximo), VENTANA_LOCAL))
    cuerpo: dict[str, Any] = {
        "ItemShape": _t(
            "ItemResponseShape",
            BaseShape="IdOnly",
            AdditionalProperties=[
                _campo(u)
                for u in (
                    "From",
                    "DisplayTo",
                    "DisplayCc",
                    "ToRecipients",
                    "CcRecipients",
                    "DateTimeReceived",
                    "DateTimeSent",
                )
            ],
        ),
        "ParentFolderIds": [_padre(carpeta)],
        "Traversal": "Shallow",
        "Paging": _t("IndexedPageView", BasePoint="Beginning", Offset=0, MaxEntriesReturned=maximo),
        "SortOrder": [_t("SortResults", Order="Descending", Path=_campo("DateTimeReceived"))],
    }
    if consulta.strip():
        cuerpo["QueryString"] = _t("QueryStringType", Value=consulta.strip()[:300])
    return sobre("FindItem", cuerpo)


def pedir_destinatarios_mensajes(ids: list[str]) -> dict[str, Any]:
    """GetItem por lotes solo de cabeceras (sin Body ni Attachments) para obtener To/Cc reales."""
    limpios = [i.strip() for i in ids if i.strip()][:MAX_DETALLE_MENSAJES]
    return sobre(
        "GetItem",
        {
            "ItemShape": _t(
                "ItemResponseShape",
                BaseShape="IdOnly",
                AdditionalProperties=[
                    _campo(u)
                    for u in (
                        "From",
                        "ToRecipients",
                        "CcRecipients",
                        "DateTimeReceived",
                        "DateTimeSent",
                    )
                ],
            ),
            "ItemIds": [_t("ItemId", Id=i) for i in limpios],
        },
    )


def _participantes_de_items(items: list[Any], consulta: str) -> list[dict[str, Any]]:
    palabras = normalizar(consulta).split()
    if not palabras:
        return []
    salida: list[dict[str, Any]] = []
    for item in items:
        if not isinstance(item, dict):
            continue
        item_id_raw = item.get("ItemId")
        msg_id = str(item_id_raw.get("Id") or "") if isinstance(item_id_raw, dict) else ""
        fecha = str(item.get("DateTimeSent") or item.get("DateTimeReceived") or "")
        brutos: list[Any] = []
        if item.get("From") is not None:
            brutos.append(item["From"])
        brutos.extend(item.get("ToRecipients") or [])
        brutos.extend(item.get("CcRecipients") or [])
        vistos_en_correo: set[str] = set()
        for crudo in brutos:
            if not isinstance(crudo, dict):
                continue
            mb = crudo.get("Mailbox", crudo)
            if not isinstance(mb, dict):
                continue
            correo = str(mb.get("EmailAddress") or "").strip().lower()
            if not _EMAIL.match(correo) or correo in vistos_en_correo:
                continue
            vistos_en_correo.add(correo)
            nombre = str(mb.get("Name") or "").strip()
            pajar = normalizar(f"{nombre} {correo}")
            if all(p in pajar for p in palabras):
                salida.append(
                    {
                        "nombre": nombre,
                        "correo": correo,
                        "origen": "correspondencia",
                        "fecha": fecha,
                        "msg_id": msg_id,
                    }
                )
    return salida


def extraer_participantes(datos: Any, consulta: str) -> list[dict[str, Any]]:  # noqa: ANN401
    """Extrae remitentes y destinatarios de FindItem que coinciden con `consulta`."""
    raiz = _mensaje_respuesta(datos).get("RootFolder") or {}
    return _participantes_de_items(list(raiz.get("Items") or []), consulta)


def extraer_ids_para_detalle(
    datos: Any,  # noqa: ANN401
    consulta: str,
    *,
    incluir_todos: bool = False,
    incluir_recientes: int = 0,
) -> list[str]:
    """IDs de mensajes de FindItem sin ToRecipients/CcRecipients que conviene leer con GetItem."""
    raiz = _mensaje_respuesta(datos).get("RootFolder") or {}
    palabras = normalizar(consulta).split()
    prioritarios: list[str] = []
    recientes: list[str] = []
    vistos: set[str] = set()
    for item in raiz.get("Items") or []:
        if not isinstance(item, dict):
            continue
        if item.get("ToRecipients") or item.get("CcRecipients"):
            continue
        item_id_raw = item.get("ItemId")
        ident = str(item_id_raw.get("Id") or "").strip() if isinstance(item_id_raw, dict) else ""
        if not ident or ident in vistos:
            continue
        vistos.add(ident)
        disp = normalizar(f"{item.get('DisplayTo') or ''} {item.get('DisplayCc') or ''}")
        coincide_disp = bool(palabras) and any(p in disp for p in palabras)
        if incluir_todos or coincide_disp:
            prioritarios.append(ident)
        elif incluir_recientes > 0 and len(recientes) < incluir_recientes:
            recientes.append(ident)
    return (prioritarios + recientes)[:MAX_DETALLE_MENSAJES]


def extraer_participantes_detalle(datos: Any, consulta: str) -> list[dict[str, Any]]:  # noqa: ANN401
    """Extrae participantes de un GetItem por lotes (varias respuestas en ResponseMessages)."""
    try:
        respuestas = datos["Body"]["ResponseMessages"]["Items"]
    except (KeyError, IndexError, TypeError):
        raise OutlookError("Outlook devolvio una respuesta con un formato inesperado.") from None
    if not isinstance(respuestas, list):
        raise OutlookError("Outlook devolvio una respuesta con un formato inesperado.")
    items: list[Any] = []
    for resp in respuestas:
        if isinstance(resp, dict) and resp.get("ResponseClass") == "Success":
            items.extend(resp.get("Items") or [])
    return _participantes_de_items(items, consulta)


def _elegir_mejor_nombre(actual: str, nuevo: str, correo: str) -> str:
    actual_limpio = actual.strip()
    nuevo_limpio = nuevo.strip()
    if not nuevo_limpio:
        return actual_limpio
    if not actual_limpio:
        return nuevo_limpio
    actual_es_correo = actual_limpio.lower() == correo
    nuevo_es_correo = nuevo_limpio.lower() == correo
    if actual_es_correo and not nuevo_es_correo:
        return nuevo_limpio
    if nuevo_es_correo and not actual_es_correo:
        return actual_limpio
    return nuevo_limpio if len(nuevo_limpio) > len(actual_limpio) else actual_limpio


def combinar_personas(
    candidatos: list[dict[str, Any]], consulta: str, maximo: int
) -> dict[str, Any]:
    """Deduplica por correo, filtra sin tildes/mayusculas y ordena por frecuencia y fecha."""
    limpia = consulta.strip()
    if len(limpia) < 2:
        raise ValueError("Indica un nombre o parte del correo (minimo 2 caracteres).")
    maximo = max(1, min(int(maximo), MAX_PERSONAS))
    palabras = normalizar(limpia).split()

    grupos: dict[str, dict[str, Any]] = {}
    for c in candidatos:
        correo = str(c.get("correo") or "").strip().lower()
        if not _EMAIL.match(correo):
            continue
        nombre = str(c.get("nombre") or "").strip()
        pajar = normalizar(f"{nombre} {correo}")
        if not all(p in pajar for p in palabras):
            continue
        origen = str(c.get("origen") or "contactos")
        fecha = str(c.get("fecha") or "")
        msg_id = str(c.get("msg_id") or "").strip()
        grupo = grupos.get(correo)
        if grupo is None:
            grupo = {
                "nombre": nombre,
                "correo": correo,
                "mensajes": 0,
                "ultimo_correo": "",
                "origenes": set(),
                "msg_ids": set(),
            }
            grupos[correo] = grupo
        else:
            grupo["nombre"] = _elegir_mejor_nombre(str(grupo["nombre"]), nombre, correo)
        grupo["origenes"].add(origen)
        if origen == "correspondencia":
            ya_contado = bool(msg_id) and msg_id in grupo["msg_ids"]
            if not ya_contado:
                if msg_id:
                    grupo["msg_ids"].add(msg_id)
                grupo["mensajes"] = int(grupo["mensajes"]) + 1
            if fecha > str(grupo["ultimo_correo"]):
                grupo["ultimo_correo"] = fecha

    lista = [
        {
            "nombre": g["nombre"],
            "correo": g["correo"],
            "mensajes": g["mensajes"],
            "ultimo_correo": g["ultimo_correo"],
            "origenes": sorted(g["origenes"]),
        }
        for g in grupos.values()
    ]
    primera = palabras[0]
    lista.sort(key=lambda p: str(p["correo"]))
    lista.sort(
        key=lambda p: (
            int(p["mensajes"]) > 0,
            int(p["mensajes"]),
            str(p["ultimo_correo"]),
            "contactos" in p["origenes"],
            normalizar(str(p["nombre"])).startswith(primera),
        ),
        reverse=True,
    )
    return {
        "personas": lista[:maximo],
        "total": len(lista),
        "truncated": len(lista) > maximo,
    }
