"""Validacion de URLs publicas para evitar accesos a redes internas (SSRF)."""

from __future__ import annotations

import ipaddress
import re
from urllib.parse import urlparse

_PRIVADO = re.compile(
    r"^(localhost|.*\.local|.*\.internal|.*\.localdomain|metadata\.google\.internal)$",
    re.I,
)


def url_publica(url: str) -> bool:
    """True si la URL apunta a un host publico HTTP(S) no privado ni de metadatos."""
    p = urlparse(url)
    if p.scheme not in ("http", "https") or not p.hostname:
        return False
    host = p.hostname
    if _PRIVADO.match(host):
        return False
    try:
        ip = ipaddress.ip_address(host)
    except ValueError:
        return True
    return not (
        ip.is_private or ip.is_loopback or ip.is_link_local or ip.is_reserved or ip.is_multicast
    )
