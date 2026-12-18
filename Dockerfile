# Servidor MCP remoto de Outlook en Google Cloud Run (Streamable HTTP + Chromium sin pantalla).
# La imagen de Playwright incluye Python 3.12, Chromium y sus dependencias del sistema;
# la version de la imagen y la del paquete playwright deben coincidir.
FROM mcr.microsoft.com/playwright/python:v1.55.0-noble

ENV PYTHONUNBUFFERED=1 \
    UV_LINK_MODE=copy \
    UV_PYTHON_DOWNLOADS=never \
    PATH="/app/.venv/bin:$PATH"

WORKDIR /app
# Ubuntu 24.04 bloquea pip del sistema (PEP 668): copiamos uv de su imagen oficial.
COPY --from=ghcr.io/astral-sh/uv:0.13.7 /uv /usr/local/bin/uv
COPY pyproject.toml README.md LICENSE ./
COPY src ./src
RUN uv sync --no-dev --python /usr/bin/python3 \
 && uv pip install --python /app/.venv/bin/python playwright==1.55.0

# Usuario sin privilegios incluido en la imagen de Playwright.
USER pwuser
EXPOSE 8080
CMD ["python", "-m", "outlook_mcp.server"]
