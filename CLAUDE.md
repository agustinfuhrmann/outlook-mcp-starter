# CLAUDE.md

Lee y sigue [AGENTS.md](AGENTS.md) como fuente principal de arquitectura, invariantes de seguridad, secretos, variables de entorno y comandos de verificación (`ruff`, `mypy --strict`, `pytest`).

Notas rápidas para Claude / Claude Code:
- Si el usuario está configurando este proyecto por primera vez sin instalar herramientas locales, guíalo usando **Google Cloud Shell** y `scripts/setup-gcp.sh` siguiendo `docs/GUIA-INSTALACION.md`.
- No guardes credenciales, correos reales ni identificadores de proyecto propios dentro del repositorio; usa variables de entorno, Secret Manager o GitHub Actions Variables (`vars.*`).
- No modifiques la máquina de estados de `outlook_sesion.py` para reintentar contraseñas rechazadas: el cerrojo `outlook-bloqueo` protege la cuenta contra bloqueos en Entra ID / CAS.
