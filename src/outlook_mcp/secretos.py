"""Lectura y escritura de secretos en Google Secret Manager desde Cloud Run.

Usa el token de la cuenta de servicio del contenedor (servidor de metadatos de GCP) y la API
REST. Los secretos que cambian en caliente (sesion de Outlook y cerrojo de bloqueo) se leen
y escriben por la API para obtener siempre la ultima version.

La cuenta de servicio necesita `secretmanager.secretAccessor` (leer) y
`secretmanager.secretVersionAdder` + `secretmanager.secretVersionManager` (escribir y limpiar
versiones anteriores para mantenerse dentro del tramo gratuito). Los valores nunca se registran.
"""

from __future__ import annotations

import base64
import contextlib
import json
import os
from typing import Any, Final

import httpx2

from outlook_mcp.errors import SourceError

API: Final = "https://secretmanager.googleapis.com/v1"
METADATOS_TOKEN: Final = (
    "http://metadata.google.internal/computeMetadata/v1/instance/service-accounts/default/token"
)


def cargar_json_entorno(variable: str) -> dict[str, Any]:
    """Desempaqueta un secreto JSON montado en variable de entorno; dict vacio si falta."""
    crudo = os.environ.get(variable, "").strip()
    if not crudo:
        return {}
    datos = json.loads(crudo)
    if not isinstance(datos, dict):
        raise SecretoError(f"El secreto '{variable}' debe ser un objeto JSON.")
    return datos


class SecretoError(SourceError):
    """No se pudo leer o escribir un secreto."""


class Secretos:
    def __init__(self, http: httpx2.AsyncClient, proyecto: str) -> None:
        self._http = http
        self._proyecto = proyecto

    async def _token(self) -> str:
        r = await self._http.get(METADATOS_TOKEN, headers={"Metadata-Flavor": "Google"})
        if r.status_code != 200:
            raise SecretoError("Sin credenciales de la cuenta de servicio para Secret Manager.")
        return str(r.json()["access_token"])

    def _ruta(self, secreto: str) -> str:
        return f"{API}/projects/{self._proyecto}/secrets/{secreto}"

    async def leer(self, secreto: str) -> str | None:
        """Ultima version del secreto, o None si el secreto o su version no existen."""
        token = await self._token()
        r = await self._http.get(
            f"{self._ruta(secreto)}/versions/latest:access",
            headers={"Authorization": f"Bearer {token}"},
        )
        if r.status_code == 404:
            return None
        if r.status_code >= 400:
            raise SecretoError(
                f"No se pudo leer el secreto '{secreto}' ({r.status_code}): revisa que exista y "
                "que la cuenta de servicio tenga secretmanager.secretAccessor."
            )
        return base64.b64decode(r.json()["payload"]["data"]).decode("utf-8")

    async def escribir(self, secreto: str, valor: str) -> None:
        """Guarda `valor` como version nueva y destruye versiones anteriores (Free Tier)."""
        token = await self._token()
        r = await self._http.post(
            f"{self._ruta(secreto)}:addVersion",
            headers={"Authorization": f"Bearer {token}"},
            json={"payload": {"data": base64.b64encode(valor.encode("utf-8")).decode()}},
        )
        if r.status_code >= 400:
            raise SecretoError(
                f"No se pudo guardar el secreto '{secreto}' ({r.status_code}): crealo en "
                "Secret Manager y da a la cuenta de servicio secretmanager.secretVersionAdder."
            )
        nueva = ""
        with contextlib.suppress(Exception):
            nueva = str(r.json().get("name", ""))
        if nueva:
            await self._destruir_anteriores(token, secreto, nueva)

    async def _destruir_anteriores(self, token: str, secreto: str, conservar: str) -> None:
        """Destruye versiones previas ENABLED/DISABLED para no superar el cupo gratuito."""
        with contextlib.suppress(Exception):
            r = await self._http.get(
                f"{self._ruta(secreto)}/versions",
                headers={"Authorization": f"Bearer {token}"},
            )
            if r.status_code != 200:
                return
            for ver in r.json().get("versions", []):
                nombre = str(ver.get("name", ""))
                estado = str(ver.get("state", ""))
                if nombre and nombre != conservar and estado in ("ENABLED", "DISABLED"):
                    await self._http.post(
                        f"{API}/{nombre}:destroy",
                        headers={"Authorization": f"Bearer {token}"},
                        json={},
                    )
