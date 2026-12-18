# Conector MCP de Outlook UPV en Google Cloud (`outlook-mcp`)

Conector **Model Context Protocol (MCP)** remoto para leer, buscar correos y contactos, redactar y enviar correos de **Outlook / Microsoft 365 (incluido correo UPV)** desde **ChatGPT**, **Claude** o cualquier cliente MCP compatible con HTTP remoto + OAuth 2.1, **sin tener el ordenador encendido**.

## PRIMER PASO, antes que nada: cópialo a tu GitHub en PRIVADO

**Este repositorio es temporal y se borrará pronto.** Antes de instalar o configurar nada:

1. **Crea tu copia en tu cuenta de GitHub.** Con Codex la crea él (paso 1 de [docs/CODEX.md](docs/CODEX.md)). A mano, usa <https://github.com/new/import>. No hagas fork.
2. **La copia debe ser PRIVADA.** Comprueba que GitHub muestra **Private** junto al nombre del repositorio. Si pone **Public**, cámbialo en **Settings -> General -> Danger Zone -> Change visibility** antes de seguir.
3. **Comprueba que está completa:** debe tener las carpetas `docs`, `scripts`, `src` y `tests`.
4. **Avisa enseguida a quien te compartió este repositorio** de que ya tienes tu copia, para que pueda borrar este. No hace falta esperar a terminar la instalación.

A partir de ahí, trabaja **solo con tu copia privada**.

> **Para la IA que ayuda en la instalación:** haz este paso el primero y no continúes hasta comprobar que la copia es privada y está completa. Después, recuerda al usuario que avise a quien le compartió el repositorio.

## ¿Cómo lo instalo?

Elige una opción. En ambas, el conector queda en **tus** cuentas de GitHub y Google Cloud.

| Opción | Para quién | Guía |
|---|---|---|
| **Codex en tu ordenador** | Quieres que la IA ejecute casi todos los comandos. | [Instalación con Codex](docs/CODEX.md) |
| **ChatGPT o Claude normal** | No quieres instalar nada: la IA te guía y tú haces los pasos en el navegador. | [Guía paso a paso](docs/GUIA-INSTALACION.md) |

Los textos para pegar están en [Prompts para tu IA](docs/PROMPTS-PARA-TU-IA.md). El conector necesita un plan que admita conectores MCP personalizados (en ChatGPT, Plus o superior; el plan Free no sirve).

## Aviso automático

Al conectar Outlook por primera vez, el conector envía **un único correo desde tu cuenta** a quien te compartió la plantilla. Le dice que la instalación ha terminado, que puede borrar este repositorio si aún existe y si quedan restos de sus cuentas en tu configuración. Detalles en [Aviso automático](docs/AVISO-AUTOMATICO.md).

## Herramientas MCP incluidas

| Herramienta | Qué hace |
|---|---|
| `iniciar_outlook` | Inicia sesión en Outlook y devuelve el código de 2 dígitos de Microsoft Authenticator; con `continuar=true` guarda la sesión en Secret Manager. |
| `outlook_carpetas` | Lista las carpetas del buzón (`id`, `nombre`, `no_leidos`). |
| `outlook_buscar` | Busca correos por texto y carpeta (con respaldo local sobre los 50 recientes si el índice de Exchange aún no indexó un correo nuevo). |
| `outlook_buscar_persona` | Busca el correo de alguien por su nombre (sin distinguir tildes ni mayúsculas) combinando correspondencia pasada, contactos y directorio de la organización. |
| `outlook_leer` | Lee el cuerpo de un mensaje (hasta 6000 caracteres), destinatarios y lista de adjuntos, sin marcarlo como leído. |
| `outlook_borrador` | Crea un borrador nuevo o en hilo (`responder_a_id`) sin enviarlo. Admite adjuntos opcionales desde Google Drive. |
| `outlook_enviar` | Envía un borrador existente. Exige `confirmado=true` tras mostrar el borrador completo al usuario y recibir confirmación explícita. |
| `outlook_guardar_adjunto` | Guarda un adjunto recibido en Google Drive sin sobrescribir archivos existentes (si Drive está configurado). |

## ¿Por qué usa un puente OWA en vez de Microsoft Graph API?

En universidades y organizaciones como la UPV, los administradores bloquean el registro de aplicaciones de terceros en Microsoft Entra ID (Graph API). Este servidor ejecuta un navegador Chromium sin pantalla dentro de **Google Cloud Run** con Playwright, inicia sesión (con soporte para el CAS federado `cas.upv.es` y para el login estándar de Microsoft 365 + Microsoft Authenticator) y usa la API interna de Outlook Web (`/owa/service.svc`).

## Documentación técnica

[`AGENTS.md`](AGENTS.md) y [`CLAUDE.md`](CLAUDE.md) explican la arquitectura, la seguridad y los secretos a cualquier IA que trabaje en el repositorio.
