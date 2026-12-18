# Conector MCP de Outlook UPV en Google Cloud (`outlook-mcp`)

Conector **Model Context Protocol (MCP)** remoto para leer, buscar, redactar y enviar correos de **Outlook / Microsoft 365 (incluido correo UPV)** desde **ChatGPT**, **Claude** o cualquier cliente MCP compatible con HTTP remoto + OAuth 2.1, **sin tener el ordenador encendido**.

## ¿Por qué usa un puente OWA en vez de Microsoft Graph API?

En universidades y organizaciones como la UPV, los administradores bloquean el registro de aplicaciones de terceros en Microsoft Entra ID (Graph API). Este servidor resuelve ese límite ejecutando un navegador Chromium sin pantalla dentro de **Google Cloud Run** con Playwright, iniciando sesión (con soporte automático para el CAS federado `cas.upv.es` y para login estándar de Microsoft 365 + Microsoft Authenticator) y usando la API interna de Outlook Web (`/owa/service.svc`).

## Herramientas MCP incluidas

| Herramienta | Qué hace |
|---|---|
| `iniciar_outlook` | Inicia sesión en Outlook y devuelve el código de 2 dígitos de Microsoft Authenticator; con `continuar=true` guarda la sesión en Secret Manager. |
| `outlook_carpetas` | Lista las carpetas del buzón (`id`, `nombre`, `no_leidos`). |
| `outlook_buscar` | Busca correos por texto y carpeta (con respaldo local sobre los 50 recientes si el índice de Exchange aún no indexó un correo nuevo). |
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
5. **En cuanto termine la importación, avisa a quien te pasó este enlace** para que pueda borrar el repositorio temporal público. A partir de ese momento trabajarás siempre sobre **tu propio repositorio privado**.

---

## Qué necesitas (100 % en la nube, sin instalar nada en tu PC)

- **Cuenta de GitHub** (gratuita) para tener tu copia privada.
- **Cuenta de Google Cloud** (capa gratuita / *Always Free Tier* + 300 $ de crédito inicial si es cuenta nueva; coste estimado en uso normal: **~0,00 €/mes** si respetas los límites de Cloud Run, Secret Manager y borras la imagen temporal de Artifact Registry).
- **Cliente MCP compatible con servidores remotos**:
  - **ChatGPT:** requiere suscripción **Plus, Pro, Business, Enterprise o Edu** (el plan Free de ChatGPT no permite conectores MCP remotos personalizados en Modo Desarrollador). Funciona tanto desde `chatgpt.com` en el navegador como desde la app de escritorio/móvil.
  - **Claude:** `claude.ai` / app de escritorio / Claude Code (conectores remotos con OAuth).
- **No necesitas instalar Python, Docker ni Git en tu ordenador:** toda la puesta en marcha se hace desde **Google Cloud Shell** (la terminal gratuita dentro del propio navegador en Google Cloud).

## Documentación y guías

- **[Guía de instalación paso a paso](docs/GUIA-INSTALACION.md)** — Desde cero (crear GitHub, crear proyecto en Google Cloud, alertas de presupuesto, OAuth de Google, ejecutar `scripts/setup-gcp.sh` en Cloud Shell y conectar en ChatGPT).
- **[Prompts listos para pegar en tu IA](docs/PROMPTS-PARA-TU-IA.md)** — Explica dónde pegarlos (ChatGPT en la nube vs agentes de código) y te da los prompts exactos para que tu IA te guíe paso a paso.
- **[`AGENTS.md`](AGENTS.md)** y **[`CLAUDE.md`](CLAUDE.md)** — Documentación técnica completa para que cualquier IA que lea tu repositorio entienda la arquitectura, seguridad, secretos y despliegue.
