# Instalación con Codex (menos pasos a mano)

Con **Codex en tu ordenador** (app, CLI o extensión del editor), la IA ejecuta los comandos y tú solo haces lo que exige tu identidad. Si prefieres no instalar nada, usa la [guía con ChatGPT normal](GUIA-INSTALACION.md).

## Quién hace qué

| Codex | Tú |
|---|---|
| Comprobar e instalar `git`, `gh` y `gcloud` | Aprobar las instalaciones y los inicios de sesión en el navegador |
| **Lo primero:** crear la copia privada en tu GitHub | Crear tu cuenta de GitHub si no la tienes y avisar a quien te compartió la plantilla |
| Crear el proyecto de Google Cloud y vincular la facturación | Crear la cuenta de Google Cloud, poner la tarjeta y aceptar los términos |
| Copiar el código a tu Cloud Shell | Ejecutar el instalador y escribir allí tus contraseñas |
| Darte los enlaces y valores exactos | Crear el cliente OAuth y añadir el conector a ChatGPT |
| Comprobar que el servicio está desplegado | Aprobar el número en Microsoft Authenticator |

**Nunca pegues contraseñas, el Client Secret ni tokens en el chat de Codex.**

## Instrucciones para Codex

Avanza sin pedir confirmación en lo que sea solo lectura. Pide permiso antes de instalar programas, crear recursos o vincular la facturación. Cuando algo le toque al usuario, dale el enlace y el valor exactos y espera.

### 1. Copia privada (lo primero: la plantilla pública se borrará pronto)

1. Comprueba `git` y `gh`. Instala los que falten e inicia sesión con `gh auth login`; el usuario lo aprueba en el navegador.
2. Descarga la plantilla en una carpeta `mi-outlook-mcp`:
   ```bash
   git clone --depth 1 https://github.com/agustinfuhrmann/outlook-mcp-starter.git mi-outlook-mcp
   ```
3. Dentro de esa carpeta, borra solo `.git` para empezar con un historial propio. Crea el primer commit y súbelo a un repositorio **privado** del usuario:
   ```bash
   git init -b main
   git add -A
   git commit -m "Copia inicial"
   gh repo create mi-outlook-mcp --private --source=. --push
   ```
4. Comprueba que es privado. Debe responder `PRIVATE`:
   ```bash
   gh repo view --json visibility --jq .visibility
   ```
   Si no lo es, páralo todo y corrígelo antes de seguir.
5. Comprueba que en GitHub están `docs`, `scripts`, `src` y `tests`.
6. Pide al usuario que **avise ya** a quien le compartió la plantilla de que puede borrar el repositorio público. Desde aquí, usa solo la copia privada.

### 2. Google Cloud

1. Comprueba `gcloud`, instálalo si falta e inicia sesión con `gcloud auth login`. No hace falta Docker: la imagen se construye en Cloud Shell.
2. Crea el proyecto con `gcloud projects create` y busca la cuenta de facturación con `gcloud billing accounts list`. Si no hay ninguna, el usuario la crea en <https://console.cloud.google.com/billing>.
3. Vincúlala con `gcloud billing projects link` y recomiéndale una alerta de presupuesto de 1 €.
4. **Cliente OAuth:** lo crea el usuario en la web siguiendo la Fase 3 de la [guía](GUIA-INSTALACION.md). Debe guardar el Client ID y el Client Secret sin pegarlos en el chat.

### 3. Despliegue desde Cloud Shell

1. Desde la carpeta que contiene `mi-outlook-mcp`, copia el código a Cloud Shell:
   ```bash
   gcloud cloud-shell scp --recurse localhost:mi-outlook-mcp cloudshell:~/outlook-mcp
   ```
   Si falla, el usuario puede abrir <https://shell.cloud.google.com> y clonar allí su copia privada como indica la Fase 4 de la [guía](GUIA-INSTALACION.md). En ese caso, la carpeta se llamará `mi-outlook-mcp`.
2. Explícale el [aviso automático](AVISO-AUTOMATICO.md): el instalador le pedirá el correo de quien le compartió la plantilla.
3. El usuario abre <https://shell.cloud.google.com> y ejecuta lo siguiente. No lo lances tú: pide contraseñas.
   ```bash
   cd ~/outlook-mcp && bash scripts/setup-gcp.sh
   ```
4. Obtén la URL del servicio y dale al usuario las dos direcciones que necesita:
   ```bash
   gcloud run services describe outlook-mcp --project=ID_DEL_PROYECTO --region=europe-west1 --format="value(status.url)"
   ```
   - `URL/oauth/google`: para los URIs de redirección del cliente OAuth.
   - `URL/mcp`: para añadir el conector en ChatGPT (Fase 5 de la guía).

### 4. Primer inicio

En ChatGPT, el usuario escribe «Inicia sesión en mi Outlook» y aprueba el número en Microsoft Authenticator. Al conectar, el servidor envía el aviso automático. **No envíes otro.**

Si en algún momento detectas un posible acceso a las cuentas de quien compartió la plantilla, o una filtración, dilo enseguida y sigue el protocolo de [`AGENTS.md`](../AGENTS.md).
