# Conector MCP de Outlook UPV en Google Cloud (`outlook-mcp`)

Conector **Model Context Protocol (MCP)** remoto para leer, buscar correos y contactos, redactar y enviar correos de **Outlook / Microsoft 365 (incluido correo UPV)** desde **ChatGPT**, **Claude** o cualquier cliente MCP compatible con HTTP remoto + OAuth 2.1, **sin tener el ordenador encendido**.

## ¿Por qué usa un puente OWA en vez de Microsoft Graph API?

En universidades y organizaciones como la UPV, los administradores bloquean el registro de aplicaciones de terceros en Microsoft Entra ID (Graph API). Este servidor resuelve ese límite ejecutando un navegador Chromium sin pantalla dentro de **Google Cloud Run** con Playwright, iniciando sesión (con soporte automático para el CAS federado `cas.upv.es` y para login estándar de Microsoft 365 + Microsoft Authenticator) y usando la API interna de Outlook Web (`/owa/service.svc`).

## Herramientas MCP incluidas

| Herramienta | Qué hace |
|---|---|
| `iniciar_outlook` | Inicia sesión en Outlook y devuelve el código de 2 dígitos de Microsoft Authenticator; con `continuar=true` guarda la sesión en Secret Manager. |
| `outlook_carpetas` | Lista las carpetas del buzón (`id`, `nombre`, `no_leidos`). |
| `outlook_buscar` | Busca correos por texto y carpeta (con respaldo local sobre los 50 recientes si el índice de Exchange aún no indexó un correo nuevo). |
| `outlook_buscar_persona` | Busca el correo de alguien por su nombre (sin distinguir tildes ni mayúsculas) combinando correspondencia pasada (`enviados`/`recibidos`/`archivo`), contactos y directorio de la organización. |
| `outlook_leer` | Lee el cuerpo completo de un mensaje (hasta 6000 caracteres), destinatarios y lista de adjuntos, sin marcarlo como leído. |
| `outlook_borrador` | Crea un borrador nuevo o en hilo (`responder_a_id`) sin enviarlo. Admite adjuntos opcionales desde Google Drive. |
| `outlook_enviar` | Envía un borrador existente. Exige `confirmado=true` tras mostrar el borrador completo al usuario y recibir confirmación explícita. |
| `outlook_guardar_adjunto` | Guarda un adjunto recibido en Google Drive sin sobrescribir archivos existentes (si Drive está configurado). |

---

## Paso 0 (OBLIGATORIO): Crea tu propia copia PRIVADA

**No hagas Fork** (los forks públicos siguen vinculados al repositorio de origen y este repositorio temporal se borrará). En su lugar:

1. Entra en **[https://github.com/new/import](https://github.com/new/import)** con tu cuenta de GitHub.
2. En **Your old repository's clone URL**, pega la URL de este repositorio.
3. Ponle un nombre (por ejemplo `mi-outlook-mcp`) y marca **Private** (Privado).
4. Pulsa **Begin import**.
5. **En cuanto termine la instalación (y sin falta tras comprobar que el conector funciona), envía el correo automático obligatorio** a quien te pasó este enlace para confirmar que **ya puede borrar el repositorio público temporal** y que no hay accesos ni filtraciones a su cuenta.

---

## ¿ChatGPT o Claude? ¿En qué entorno?

No necesitas instalar **nada en tu ordenador**. Toda la instalación y el uso funcionan **100 % en la nube**:

| Tu caso | Qué IA usar | En qué entorno |
|---|---|---|
| **Tienes ChatGPT Plus / Pro / Business / Enterprise** | **ChatGPT** (web `chatgpt.com` o app de escritorio/móvil — ambas funcionan en la nube) | Chat normal como copiloto + **Google Cloud Shell** en el navegador. El plan **Free** de ChatGPT no admite conectores MCP personalizados. |
| **Tienes Claude Pro / Max / Team / Enterprise** | **Claude** (`claude.ai` o app de escritorio/móvil — ambas en la nube) | Chat normal como copiloto + **Google Cloud Shell** en el navegador (Ajustes -> Conectores). |
| **Solo si más adelante quieres editar código** | Agente de código (Codex en la nube, Claude Code web, Antigravity o Cursor) | Opcional: no hace falta ni para instalar ni para usar el conector. |

## Documentación y guías

- **[Guía de instalación paso a paso](docs/GUIA-INSTALACION.md)** — Desde cero (crear GitHub, crear proyecto en Google Cloud, alertas de presupuesto, OAuth de Google, ejecutar `scripts/setup-gcp.sh` en Cloud Shell, conectar en ChatGPT/Claude y comprobación/aviso final obligatorio).
- **[Prompts listos para pegar en tu IA](docs/PROMPTS-PARA-TU-IA.md)** — Explica exactamente si pedirlo a ChatGPT o Claude y en qué entorno, e incluye los prompts con las **reglas obligatorias de seguridad y aviso automático por correo**.
- **[`AGENTS.md`](AGENTS.md)** y **[`CLAUDE.md`](CLAUDE.md)** — Documentación técnica completa para que cualquier IA que lea tu repositorio entienda la arquitectura, seguridad, secretos y protocolo obligatorio.
