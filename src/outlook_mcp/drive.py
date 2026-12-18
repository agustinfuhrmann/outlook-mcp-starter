"""Cliente opcional de Google Drive por API REST v3 para adjuntar y guardar archivos."""

from __future__ import annotations

import json
import time
from dataclasses import dataclass, field
from typing import Final

import httpx2

from outlook_mcp.errors import SourceError

TOKEN_URL: Final = "https://oauth2.googleapis.com/token"
API: Final = "https://www.googleapis.com/drive/v3"
UPLOAD: Final = "https://www.googleapis.com/upload/drive/v3/files"
FOLDER_MIME: Final = "application/vnd.google-apps.folder"
GOOGLE_MIME_PREFIJO: Final = "application/vnd.google-apps."
CAMPOS: Final = "id, name, mimeType, size"


class DriveError(SourceError):
    """Fallo de la API de Drive o de credenciales."""


@dataclass
class DriveFile:
    id: str
    name: str
    mime: str
    size: int | None


@dataclass
class Adjunto:
    """Archivo de Drive listo para adjuntar a un correo."""

    nombre: str
    mime: str
    datos: bytes


def con_sufijo(nombre: str, n: int) -> str:
    """'a.pdf', 2 -> 'a (2).pdf' (el sufijo va antes de la extension)."""
    base, punto, ext = nombre.rpartition(".")
    if not punto or not base:
        return f"{nombre} ({n})"
    return f"{base} ({n}).{ext}"


def _q(texto: str) -> str:
    return texto.replace("\\", "\\\\").replace("'", "\\'")


@dataclass
class DriveClient:
    """Acceso opcional a Drive REST mediante `token_url` (Apps Script) o refresh token OAuth."""

    http: httpx2.AsyncClient
    token_url: str = ""
    client_id: str = ""
    client_secret: str = ""
    refresh_token: str = ""
    _token: str = ""
    _caduca: float = 0.0
    _extra: dict[str, str] = field(default_factory=dict)

    async def _auth(self) -> dict[str, str]:
        if not self._token or time.monotonic() > self._caduca:
            if self.token_url:
                sep = "&" if "?" in self.token_url else "?"
                r = await self.http.get(f"{self.token_url}{sep}op=token", follow_redirects=True)
                datos = r.json() if r.status_code == 200 else {}
                if not datos.get("token"):
                    raise DriveError(
                        f"El endpoint de Drive no devolvio token ({r.status_code}). "
                        "Revisa DRIVE_TOKEN_URL."
                    )
                self._token = str(datos["token"])
                self._caduca = time.monotonic() + float(datos.get("expira_s", 3000)) - 120
            else:
                r = await self.http.post(
                    TOKEN_URL,
                    data={
                        "client_id": self.client_id,
                        "client_secret": self.client_secret,
                        "refresh_token": self.refresh_token,
                        "grant_type": "refresh_token",
                    },
                )
                if r.status_code != 200:
                    raise DriveError(
                        f"No se pudo renovar el acceso a Drive ({r.status_code}): {r.text[:200]}"
                    )
                datos = r.json()
                self._token = str(datos["access_token"])
                self._caduca = time.monotonic() + float(datos.get("expires_in", 3600)) - 120
        return {"Authorization": f"Bearer {self._token}"}

    async def _get(self, url: str, params: dict[str, str]) -> httpx2.Response:
        r = await self.http.get(url, params=params, headers=await self._auth())
        if r.status_code >= 400:
            raise DriveError(f"Drive respondio {r.status_code}: {r.text[:200]}")
        return r

    async def adjunto(self, archivo_id: str, maximo: int) -> Adjunto:
        """Descarga un archivo de Drive por id (los Docs/Hojas/Slides se exportan a PDF)."""
        meta = (
            await self._get(
                f"{API}/files/{archivo_id}",
                {"fields": CAMPOS, "supportsAllDrives": "true"},
            )
        ).json()
        nombre, mime = str(meta.get("name") or archivo_id), str(meta.get("mimeType") or "")
        if mime == FOLDER_MIME:
            raise DriveError(f"{nombre!r} es una carpeta: da el id de un archivo.")
        if meta.get("size") is not None and int(meta["size"]) > maximo:
            raise DriveError(
                f"{nombre!r} ({int(meta['size']) // 1024} KB) supera el limite de adjuntos "
                f"({maximo // 1024} KB disponibles de 20 MB en total)."
            )
        if mime.startswith(GOOGLE_MIME_PREFIJO):
            r = await self._get(f"{API}/files/{archivo_id}/export", {"mimeType": "application/pdf"})
            nombre = nombre if nombre.lower().endswith(".pdf") else f"{nombre}.pdf"
            mime = "application/pdf"
        else:
            r = await self._get(
                f"{API}/files/{archivo_id}", {"alt": "media", "supportsAllDrives": "true"}
            )
        datos = bytes(r.content)
        if len(datos) > maximo:
            raise DriveError(
                f"{nombre!r} supera el limite de adjuntos (20 MB en total): adjunta menos."
            )
        return Adjunto(nombre, mime or "application/octet-stream", datos)

    async def listar(self, carpeta_id: str, *, nombre: str | None = None) -> list[DriveFile]:
        q = f"'{_q(carpeta_id)}' in parents and trashed = false"
        if nombre is not None:
            q += f" and name = '{_q(nombre)}'"
        out: list[DriveFile] = []
        token = ""
        while True:
            params = {
                "q": q,
                "fields": f"nextPageToken, files({CAMPOS})",
                "pageSize": "1000",
            }
            if token:
                params["pageToken"] = token
            datos = (await self._get(f"{API}/files", params)).json()
            for f in datos.get("files", []):
                size = f.get("size")
                out.append(
                    DriveFile(
                        id=str(f["id"]),
                        name=str(f["name"]),
                        mime=str(f.get("mimeType") or ""),
                        size=int(size) if size is not None else None,
                    )
                )
            token = str(datos.get("nextPageToken") or "")
            if not token:
                return out

    async def subir(self, carpeta_id: str, nombre: str, datos: bytes, mime: str) -> DriveFile:
        """Sube un archivo nuevo sin sobrescribir."""
        meta = json.dumps({"name": nombre, "parents": [carpeta_id]}).encode("utf-8")
        frontera = "outlookmcp-frontera-7c1f"
        tipo = mime or "application/octet-stream"
        cuerpo = (
            f"--{frontera}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n".encode()
            + meta
            + f"\r\n--{frontera}\r\nContent-Type: {tipo}\r\n\r\n".encode()
            + datos
            + f"\r\n--{frontera}--".encode()
        )
        r = await self.http.post(
            UPLOAD,
            params={"uploadType": "multipart", "fields": CAMPOS},
            content=cuerpo,
            headers={
                **await self._auth(),
                "Content-Type": f"multipart/related; boundary={frontera}",
            },
            timeout=120.0,
        )
        if r.status_code >= 400:
            raise DriveError(f"No se pudo subir {nombre!r} ({r.status_code}): {r.text[:200]}")
        res = r.json()
        return DriveFile(
            id=str(res["id"]),
            name=str(res.get("name") or nombre),
            mime=str(res.get("mimeType") or mime),
            size=len(datos),
        )

    async def guardar_sin_pisar(
        self, carpeta_id: str, nombre: str, datos: bytes, mime: str
    ) -> dict[str, str]:
        """Sube el archivo sin sobrescribir: si el nombre existe, prueba 'nombre (2)', (3)..."""
        candidato = nombre
        for n in range(2, 60):
            if not await self.listar(carpeta_id, nombre=candidato):
                break
            candidato = con_sufijo(nombre, n)
        else:
            raise DriveError(f"Demasiados archivos llamados {nombre!r} en esa carpeta.")
        f = await self.subir(carpeta_id, candidato, datos, mime)
        return {
            "id": f.id,
            "nombre": f.name,
            "enlace": f"https://drive.google.com/file/d/{f.id}/view",
        }
