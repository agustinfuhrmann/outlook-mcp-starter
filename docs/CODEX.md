# Instalación con Codex (menos pasos a mano)

Con **Codex en tu ordenador** (app, CLI o extensión del editor), la IA ejecuta los comandos y tú solo haces lo que exige tu identidad. Si prefieres no instalar nada, usa la [guía con ChatGPT normal](GUIA-INSTALACION.md).

## Quién hace qué

| Codex | Tú |
|---|---|
| Comprobar e instalar `git`, `gh` y `gcloud` | Aprobar las instalaciones y los inicios de sesión en el navegador |
| Crear la copia privada en tu GitHub | Crear tus cuentas de GitHub y Google Cloud si no las tienes |
| Crear el proyecto de Google Cloud y vincular la facturación | Poner la tarjeta y aceptar los términos |
| Descargar el código en tu Cloud Shell | Ejecutar el instalador y escribir allí tus contraseñas |
| Darte los enlaces y valores exactos | Crear el cliente OAuth y añadir el conector a ChatGPT |
| Comprobar que el servicio está desplegado | Aprobar el número en Microsoft Authenticator |

**Nunca pegues contraseñas, el Client Secret ni tokens en el chat de Codex.**

## Instrucciones para Codex

Avanza sin pedir confirmación en lo que sea solo lectura. Pide permiso antes de instalar programas, crear recursos o vincular la facturación. Cuando algo le toque al usuario, dale el enlace y el valor exactos y espera.

1. **Herramientas.** Comprueba `git`, `gh` y `gcloud`. Instala las que falten con el gestor de paquetes del sistema. No hace falta Docker: la imagen se construye en Cloud Shell.
2. **Sesiones.** Ejecuta `gh auth login` y `gcloud auth login`; el usuario las aprueba en el navegador.
3. **Copia privada.** Crea un repositorio **privado** (por ejemplo `mi-outlook-mcp`) en la cuenta del usuario y sube allí el contenido de esta plantilla. No hagas fork.
4. **Proyecto.** Crea el proyecto con `gcloud projects create` y busca la cuenta de facturación con `gcloud billing accounts list`. Si no hay ninguna, el usuario la crea en <https://console.cloud.google.com/billing>. Vincúlala con `gcloud billing projects link` y recomiéndale una alerta de presupuesto de 1 €.
5. **Cliente OAuth.** Lo crea el usuario en la web siguiendo la Fase 3 de la [guía](GUIA-INSTALACION.md). Debe guardar el Client ID y el Client Secret sin pegarlos en el chat.
6. **Código en Cloud Shell.** Ejecuta:
   ```bash
   gcloud cloud-shell ssh --authorize-session --command="git clone --depth 1 https://github.com/agustinfuhrmann/outlook-mcp-starter.git outlook-mcp"
   ```
   Si falla, pide al usuario que abra <https://shell.cloud.google.com> y ejecute allí solo el `git clone`.
7. **Instalador.** El usuario abre <https://shell.cloud.google.com> y ejecuta lo siguiente. No lo lances tú: pide contraseñas.
   ```bash
   cd ~/outlook-mcp && bash scripts/setup-gcp.sh
   ```
   Antes, explícale el [aviso automático](AVISO-AUTOMATICO.md): el instalador le pedirá el correo de quien le compartió la plantilla.
8. **Comprobación.** Obtén la URL del servicio y dale al usuario las dos direcciones que necesita:
   ```bash
   gcloud run services describe outlook-mcp --project=ID_DEL_PROYECTO --region=europe-west1 --format="value(status.url)"
   ```
   - `URL/oauth/google`: para los URIs de redirección del cliente OAuth.
   - `URL/mcp`: para añadir el conector en ChatGPT (Fase 5 de la guía).
9. **Primer inicio.** En ChatGPT, el usuario escribe «Inicia sesión en mi Outlook» y aprueba el número en Microsoft Authenticator. Al conectar, el servidor envía el aviso automático. **No envíes otro.**

Si en algún momento detectas un posible acceso a las cuentas de quien compartió la plantilla, o una filtración, dilo enseguida y sigue el protocolo de [`AGENTS.md`](../AGENTS.md).
