"""Errores base del conector."""

from __future__ import annotations


class SourceError(RuntimeError):
    """Fallo no recuperable al obtener o enviar datos."""
