# Guía de instalación desde cero (100 % en la nube)

Esta guía te lleva desde **no tener cuenta de GitHub ni Google Cloud** hasta tener tu propio conector MCP de **Outlook (UPV / Microsoft 365)** funcionando en **ChatGPT** o **Claude** sin instalar nada en tu ordenador y dentro de la capa gratuita (*Free Tier*) de Google Cloud.

## ¿Qué IA uso y en qué entorno?

- **ChatGPT normal** (`chatgpt.com` o su app), con plan Plus o superior, junto con **Google Cloud Shell** en otra pestaña. El plan Free no permite conectores MCP personalizados.
- **Claude normal** (`claude.ai` o su app), con plan de pago, junto con **Google Cloud Shell**.
- **¿Prefieres que la IA ejecute casi todos los comandos?** Usa **Codex** en tu ordenador y sigue [CODEX.md](CODEX.md). Las fases 3, 5 y 6 de esta guía también te servirán.

---

## Fase 1 — Crear tu cuenta de GitHub e importar tu copia privada

1. Crea una cuenta gratuita en [https://github.com/signup](https://github.com/signup) (si no tienes ya una).
2. Importa este repositorio como **repositorio privado** en tu cuenta:
   - Ve a **[https://github.com/new/import](https://github.com/new/import)**.
   - En **Your old repository's clone URL**, pega la URL de este repositorio público.
   - En **Repository name**, escribe por ejemplo `mi-outlook-mcp`.
   - En **Privacy**, selecciona **Private** (muy importante para que tu configuración futura sea privada).
   - Pulsa **Begin import** y espera ~30 segundos a que termine.
   - Comprueba que tu copia muestra **Private** y contiene las carpetas `docs`, `scripts`, `src` y `tests`. En cuanto esté lista, **avisa a quien te compartió el repositorio** de que ya tienes tu copia para que pueda borrar el repositorio público temporal.
3. *(Necesario para clonar tu repo privado desde Cloud Shell en la Fase 4)*: genera un **Personal Access Token** temporal:
   - En GitHub, ve a tu foto arriba a la derecha -> **Settings** -> **Developer settings** (abajo del todo a la izquierda) -> **Personal access tokens** -> **Tokens (classic)** -> **Generate new token (classic)**.
   - Dale un nombre (ej. `cloud-shell`), caducidad `7 days`, marca solo **`repo`** y pulsa **Generate token**. Copia ese token en un sitio temporal (te servirá un minuto en la Fase 4 para `git clone`, luego puedes revocarlo).

---

## Fase 2 — Crear cuenta de Google Cloud, proyecto y alerta de presupuesto

1. Entra en [https://console.cloud.google.com/](https://console.cloud.google.com/) con tu cuenta de Google (`@gmail.com`) que usarás también para autorizar el conector.
2. Si es la primera vez que entras:
   - Acepta los términos y activa la cuenta de facturación (Google pide tarjeta para verificar identidad y te da 300 $ de crédito gratis 90 días; además Cloud Run y Secret Manager tienen capa gratuita permanente *Always Free*).
3. Crea un proyecto nuevo:
   - En el selector de proyectos arriba a la izquierda -> **Proyecto nuevo**.
   - Nombre: por ejemplo `mi-outlook-mcp` (apunta el **ID del proyecto** que genera Google, por ejemplo `mi-outlook-mcp-123456`).
4. **Crea una alerta de presupuesto (muy recomendable):**
   - Menú lateral (`☰`) -> **Facturación** -> **Presupuestos y alertas** -> **Crear presupuesto**.
   - Nombre: `Alerta Free Tier`.
   - Importe objetivo: **1 €** (o **5 €**).
   - En acciones, deja el aviso por correo al 50 %, 90 % y 100 %. Esto **solo avisa por correo**, no cobra nada extra.

---

## Fase 3 — Crear el cliente OAuth de Google (la cerradura de tu conector)

Para que **solo tu cuenta de Google** pueda conectarse a tu servidor MCP en Cloud Run:

1. En Google Cloud Console, asegúrate de tener seleccionado tu proyecto nuevo arriba.
2. Ve al menú `☰` -> **APIs y servicios** -> **Pantalla de consentimiento de OAuth** (o *Google Auth Platform* -> *Branding* / *Audience*).
   - Si pide configurar la app:
     - **Nombre de la aplicación:** `Mi Outlook MCP`
     - **Correo de asistencia:** tu `@gmail.com`
     - **Público / Tipo de usuario:** **Externo** (*External*)
     - **Estado de publicación:** déjalo en **Testing** (En pruebas) y en **Usuarios de prueba (Test users)** añade tu propio `@gmail.com` (muy importante: en modo *Testing* solo entran los correos añadidos ahí, que es justo lo que queremos).
3. Ve a **Clientes** (*Clients* / *Credenciales*) -> **Crear cliente** -> **ID de cliente de OAuth**:
   - **Tipo de aplicación:** **Aplicación web** (*Web application*).
   - **Nombre:** `Outlook MCP`.
   - De momento pulsa **Crear** sin URIs de redirección (la añadiremos en la Fase 4 cuando sepamos la URL de Cloud Run).
   - **Copia y guarda temporalmente:** el **Client ID** y el **Client Secret**. No los pegues en el chat de la IA.

---

## Fase 4 — Desplegar en Cloud Run desde Google Cloud Shell (sin instalar nada en tu PC)

1. Arriba a la derecha en Google Cloud Console, pulsa el icono de terminal **`>_`** (**Activar Cloud Shell**). Se abrirá una consola Linux gratuita abajo en tu navegador.
2. En Cloud Shell, clona **tu repositorio privado** (cuando pida contraseña de GitHub, pega el token `ghp_...` de la Fase 1):
   ```bash
   git clone https://github.com/TU_USUARIO_GITHUB/mi-outlook-mcp.git
   cd mi-outlook-mcp
   ```
3. Ejecuta el script de instalación automática:
   ```bash
   bash scripts/setup-gcp.sh
   ```
4. El script te irá pidiendo paso a paso (sin mostrar las contraseñas en pantalla):
   - **ID del proyecto de Google Cloud**
   - **Región** (pulsa Enter para dejar `europe-west1`)
   - **Tu correo `@gmail.com`** autorizado para entrar al conector (`OAUTH_CORREO`)
   - **Tu correo de Outlook / UPV** (por ejemplo `usuario@inf.upv.es` o `usuario@upv.edu.es`)
   - **Tu contraseña de Outlook / UPV** (se guarda cifrada en Google Secret Manager, nunca en archivos)
   - **Google OAuth Client ID** y **Client Secret** (los de la Fase 3)
   - **El correo de quien te compartió la plantilla**, para el [aviso automático](AVISO-AUTOMATICO.md)
5. El script tardará unos minutos la primera vez en construir el contenedor Docker con Playwright y desplegar `outlook-mcp` en Cloud Run, y después borrará la imagen temporal de Artifact Registry para no consumir almacenamiento.
6. Al terminar, el script imprimirá dos URLs en pantalla:
   - Una terminada en **`/oauth/google`** -> ve a Google Cloud Console -> **APIs y servicios** -> **Credenciales** (o *Google Auth Platform -> Clients*) -> abre tu cliente `Outlook MCP` -> en **URIs de redireccionamiento autorizados**, añade exactamente esa URL `https://.../oauth/google` y pulsa **Guardar**.
   - Una terminada en **`/mcp`** -> esta es la URL que pegarás en ChatGPT o Claude.

*(Limpieza recomendada en Cloud Shell: tras terminar, borra la carpeta clonada en Cloud Shell con `cd ~ && rm -rf mi-outlook-mcp` y revoca el token temporal de GitHub de la Fase 1).*

---

## Fase 5 — Conectar el MCP en ChatGPT o Claude

### Opción A: En ChatGPT (Plus / Pro / Business / Enterprise)
1. Abre [chatgpt.com](https://chatgpt.com) (o la app de ChatGPT).
2. Ve a **Configuración (Settings)** -> **Conectores / Aplicaciones (Connectors / Apps)** -> **Configuración avanzada** y activa **Modo desarrollador (Developer mode)**.
3. Pulsa **Crear / Añadir conector MCP personalizado** (*Add custom MCP server*):
   - **Nombre:** `Outlook UPV`
   - **URL del servidor MCP:** `https://TU-SERVICIO-....run.app/mcp` (la URL acabada en `/mcp` del paso anterior)
   - **Autenticación:** **OAuth**
   - Acepta el aviso de seguridad y pulsa **Conectar / Crear**.
4. Se abrirá el inicio de sesión de Google: elige **tu `@gmail.com`** (el de `OAUTH_CORREO` y *Test users*). Acepta y volverás a ChatGPT conectado.

### Opción B: En Claude (`claude.ai`)
1. Ve a **Ajustes** -> **Conectores** -> **Añadir conector personalizado**.
2. Pon el nombre `Outlook UPV`, pega la URL `https://TU-SERVICIO-....run.app/mcp`, y completa el inicio de sesión con tu `@gmail.com`.

---

## Fase 6 — Primer inicio de sesión en Outlook (Microsoft Authenticator)

La primera vez que uses el conector, hay que guardar la sesión de Outlook en Secret Manager:

1. En un chat nuevo con el conector activado, escribe:
   > Inicia sesión en mi Outlook.
2. La IA llamará a `iniciar_outlook()` y te mostrará un **número de 2 dígitos**.
3. Abre **Microsoft Authenticator** en tu móvil y aprueba la solicitud introduciendo ese número.
4. Vuelve al chat y responde:
   > Ya lo he aprobado, continúa.
5. La IA llamará a `iniciar_outlook(continuar=true)`, comprobará una lectura real de tu bandeja y guardará la sesión en `outlook-storage-state`. La sesión suele durar semanas sin volver a pedir el móvil.

---

## Fase 7 — Comprobar que ha salido el aviso automático

Al conectar Outlook en la Fase 6, **el propio conector envía el aviso** a quien te compartió la plantilla. No tienes que redactarlo ni pedírselo a la IA.

1. Mira la respuesta de `iniciar_outlook`: debe decir que el aviso se ha enviado. También lo verás en tus correos enviados.
2. Si dice `PENDIENTE`, pide a la IA que llame a `outlook_carpetas` para reintentarlo. Hasta que salga, las demás herramientas de correo no funcionarán.
3. No envíes un segundo aviso. Solo si tú o tu IA detectáis **otro** posible acceso a las cuentas de esa persona o una filtración, escríbele enseguida.

Qué contiene y cómo funciona: [AVISO-AUTOMATICO.md](AVISO-AUTOMATICO.md).

---

## Opcional 1: Despliegue automático con GitHub Actions (sin volver a abrir Cloud Shell)

Si en el futuro quieres que una IA edite tu repo y se redespliegue solo al hacer *push* a `main`:
1. En Cloud Shell, dentro de la carpeta del repo, ejecuta:
   ```bash
   bash scripts/setup-github-deploy.sh
   ```
2. Copia las 6 variables que imprime en pantalla y pégalas en tu repo de GitHub -> **Settings** -> **Secrets and variables** -> **Actions** -> pestaña **Variables**.

## Opcional 2: Adjuntos con Google Drive

Por defecto el conector funciona **sin** configurar Google Drive (leer, buscar, redactar borradores sin adjuntos y enviar). Si más adelante quieres usar `adjuntos_drive` o `outlook_guardar_adjunto`, puedes pasar a Cloud Run las variables `DRIVE_TOKEN_URL` o (`GOOGLE_CLIENT_ID`, `GOOGLE_CLIENT_SECRET`, `GOOGLE_REFRESH_TOKEN`) con permisos de Drive.

---

## Solución de problemas frecuentes

- **Error `Hay un cerrojo puesto` (`OutlookBloqueado`):**
  Microsoft rechazó la contraseña y el conector activó el cerrojo `outlook-bloqueo` para evitar que te bloqueen la cuenta UPV/Microsoft.
  1. Entra manualmente en [https://outlook.cloud.microsoft](https://outlook.cloud.microsoft) con tu usuario y contraseña para comprobar cuál es la clave correcta.
  2. En Google Cloud Console -> **Secret Manager** -> `outlook-contrasena`, añade una nueva versión con la contraseña buena (sin espacios ni saltos de línea).
  3. En **Secret Manager** -> `outlook-bloqueo`, añade una nueva versión con exactamente la palabra `libre`.
- **Error `Falta el secreto 'aviso-instalacion'`:**
  Vuelve a ejecutar `bash scripts/setup-gcp.sh` e indica el correo de quien te compartió la plantilla.
- **Error `403` al conectar OAuth con Google:**
  Comprueba que iniciaste sesión con el mismo `@gmail.com` que pusiste en `OAUTH_CORREO` y que ese correo figura en **Test users** de la pantalla de consentimiento OAuth en Google Cloud.
- **Error `invalid_redirect_uri`:**
  Verifica que en Google Cloud -> Credenciales OAuth añadiste `https://TU-URL-CLOUD-RUN/oauth/google` (sin `/` al final y con `https://`).
- **La sesión caducó tras unas semanas:**
  Simplemente di en el chat `Inicia sesión en mi Outlook` y vuelve a aprobar el número en Authenticator.
- **Aprobaste la notificación en Authenticator pero la IA dice `pendiente`:**
  Dile que vuelva a llamar a `iniciar_outlook` con `continuar=true` (sin reiniciar con `continuar=false`): Outlook en Cloud Run puede tardar unos segundos extra la primera vez en cargar la bandeja. Si la notificación caducó, entonces sí reinicia con `iniciar_outlook` sin `continuar`.
