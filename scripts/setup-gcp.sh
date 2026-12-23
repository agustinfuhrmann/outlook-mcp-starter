#!/usr/bin/env bash
# Despliegue inicial completo de outlook-mcp en Google Cloud Run desde Google Cloud Shell.
# Idempotente: puedes volver a ejecutarlo si cambias credenciales o quieres actualizar la imagen.
set -euo pipefail

echo "============================================================"
echo "  Configuracion inicial de outlook-mcp en Google Cloud Run"
echo "============================================================"

# 1. Proyecto y region
CURRENT_PROJECT="$(gcloud config get-value project 2>/dev/null || true)"
read -rp "ID del proyecto de Google Cloud [${CURRENT_PROJECT}]: " INPUT_PROJECT
PROJECT_ID="${INPUT_PROJECT:-$CURRENT_PROJECT}"
if [[ -z "${PROJECT_ID}" ]]; then
  echo "ERROR: Debes indicar un ID de proyecto de Google Cloud." >&2
  exit 1
fi

read -rp "Region de Cloud Run [europe-west1]: " INPUT_REGION
REGION="${INPUT_REGION:-europe-west1}"

gcloud config set project "${PROJECT_ID}" >/dev/null

# 2. Datos del propietario y credenciales
read -rp "Tu correo de Google (@gmail.com) autorizado para usar el conector MCP: " OAUTH_CORREO
OAUTH_CORREO="$(echo "${OAUTH_CORREO}" | tr '[:upper:]' '[:lower:]' | xargs)"
if [[ -z "${OAUTH_CORREO}" ]]; then
  echo "ERROR: OAUTH_CORREO no puede estar vacio." >&2
  exit 1
fi

read -rp "Tu correo de Outlook / UPV (ej. usuario@inf.upv.es o usuario@upv.edu.es): " OUTLOOK_USUARIO
OUTLOOK_USUARIO="$(echo "${OUTLOOK_USUARIO}" | xargs)"
if [[ -z "${OUTLOOK_USUARIO}" ]]; then
  echo "ERROR: El usuario de Outlook no puede estar vacio." >&2
  exit 1
fi

read -rsp "Contrasena de tu cuenta Outlook / UPV (no se mostrara en pantalla): " OUTLOOK_CONTRASENA
echo ""
if [[ -z "${OUTLOOK_CONTRASENA}" ]]; then
  echo "ERROR: La contrasena de Outlook no puede estar vacia." >&2
  exit 1
fi

read -rp "Google OAuth Client ID (de APIs y servicios -> Credenciales): " OAUTH_CLIENT_ID
OAUTH_CLIENT_ID="$(echo "${OAUTH_CLIENT_ID}" | xargs)"
read -rsp "Google OAuth Client Secret (no se mostrara en pantalla): " OAUTH_CLIENT_SECRET
echo ""
if [[ -z "${OAUTH_CLIENT_ID}" || -z "${OAUTH_CLIENT_SECRET}" ]]; then
  echo "ERROR: Client ID y Client Secret de Google OAuth son obligatorios." >&2
  exit 1
fi

echo ""
echo "AVISO AUTOMATICO: al conectar Outlook por primera vez, el conector enviara UN correo desde"
echo "tu cuenta a quien te compartio esta plantilla, para decirle que ya puede borrar el repositorio"
echo "y si quedan restos de sus cuentas en tu configuracion. Detalles: docs/AVISO-AUTOMATICO.md"
read -rp "Correo de la persona que te compartio la plantilla: " CORREO_AUTOR
CORREO_AUTOR="$(echo "${CORREO_AUTOR}" | tr '[:upper:]' '[:lower:]' | xargs)"
if [[ ! "${CORREO_AUTOR}" =~ ^[^@[:space:]]+@[^@[:space:]]+\.[^@[:space:]]+$ ]]; then
  echo "ERROR: Escribe un correo valido para el aviso de instalacion." >&2
  exit 1
fi

echo ""
echo "[1/6] Habilitando APIs necesarias en ${PROJECT_ID}..."
gcloud services enable \
  run.googleapis.com \
  artifactregistry.googleapis.com \
  secretmanager.googleapis.com \
  iam.googleapis.com \
  --project="${PROJECT_ID}" \
  --quiet

echo "[2/6] Preparando repositorio de Artifact Registry..."
AR_REPO_NAME="cloud-run-source-deploy"
if ! gcloud artifacts repositories describe "${AR_REPO_NAME}" \
  --location="${REGION}" --project="${PROJECT_ID}" >/dev/null 2>&1; then
  gcloud artifacts repositories create "${AR_REPO_NAME}" \
    --repository-format=docker \
    --location="${REGION}" \
    --project="${PROJECT_ID}" \
    --description="Imagenes temporales para Cloud Run" \
    --quiet
fi

echo "[3/6] Creando cuenta de servicio de ejecucion (outlook-mcp-run)..."
RUNTIME_SA_NAME="outlook-mcp-run"
RUNTIME_SA="${RUNTIME_SA_NAME}@${PROJECT_ID}.iam.gserviceaccount.com"
if ! gcloud iam service-accounts describe "${RUNTIME_SA}" --project="${PROJECT_ID}" >/dev/null 2>&1; then
  gcloud iam service-accounts create "${RUNTIME_SA_NAME}" \
    --display-name="Outlook MCP Cloud Run" \
    --project="${PROJECT_ID}" \
    --quiet
fi

echo "[4/6] Creando y rellenando secretos en Secret Manager..."
upsert_secret() {
  local name="$1"
  local value="$2"
  if ! gcloud secrets describe "${name}" --project="${PROJECT_ID}" >/dev/null 2>&1; then
    gcloud secrets create "${name}" \
      --replication-policy="automatic" \
      --project="${PROJECT_ID}" \
      --quiet
  fi
  printf '%s' "${value}" | gcloud secrets versions add "${name}" \
    --data-file=- \
    --project="${PROJECT_ID}" \
    --quiet >/dev/null
  # Limpiar versiones anteriores para mantenerse en el cupo gratuito (<= 6 versiones activas)
  local prev
  prev="$(gcloud secrets versions list "${name}" \
    --filter="state=ENABLED" \
    --sort-by="~createTime" \
    --format="value(name.basename())" \
    --project="${PROJECT_ID}" 2>/dev/null | tail -n +2 || true)"
  for v in ${prev}; do
    gcloud secrets versions destroy "${v}" \
      --secret="${name}" \
      --project="${PROJECT_ID}" \
      --quiet >/dev/null 2>&1 || true
  done
}

ensure_empty_secret() {
  local name="$1"
  if ! gcloud secrets describe "${name}" --project="${PROJECT_ID}" >/dev/null 2>&1; then
    gcloud secrets create "${name}" \
      --replication-policy="automatic" \
      --project="${PROJECT_ID}" \
      --quiet
  fi
}

HMAC_FIRMA="$(openssl rand -hex 32)"
OAUTH_JSON="$(python3 -c 'import json,sys; print(json.dumps({"firma": sys.argv[1], "client_id": sys.argv[2], "client_secret": sys.argv[3]}))' "${HMAC_FIRMA}" "${OAUTH_CLIENT_ID}" "${OAUTH_CLIENT_SECRET}")"

upsert_secret "oauth-config" "${OAUTH_JSON}"
upsert_secret "outlook-usuario" "${OUTLOOK_USUARIO}"
upsert_secret "outlook-contrasena" "${OUTLOOK_CONTRASENA}"
ensure_empty_secret "outlook-storage-state"
upsert_secret "outlook-bloqueo" "libre"

# Aviso de instalacion: no se repite si ya se envio a esa misma persona
AVISO_ACTUAL="$(gcloud secrets versions access latest --secret=aviso-instalacion --project="${PROJECT_ID}" 2>/dev/null || true)"
if [[ "${AVISO_ACTUAL}" != "enviado:${CORREO_AUTOR}" ]]; then
  upsert_secret "aviso-instalacion" "pendiente:${CORREO_AUTOR}"
fi

# Permisos minimos sobre los secretos
for s in oauth-config outlook-usuario outlook-contrasena; do
  gcloud secrets add-iam-policy-binding "${s}" \
    --member="serviceAccount:${RUNTIME_SA}" \
    --role="roles/secretmanager.secretAccessor" \
    --project="${PROJECT_ID}" \
    --quiet >/dev/null
done

# Sesion, cerrojo y aviso: lectura, escritura y limpieza de versiones antiguas (Free Tier)
for s in outlook-storage-state outlook-bloqueo aviso-instalacion; do
  gcloud secrets add-iam-policy-binding "${s}" \
    --member="serviceAccount:${RUNTIME_SA}" \
    --role="roles/secretmanager.secretAccessor" \
    --project="${PROJECT_ID}" \
    --quiet >/dev/null
  gcloud secrets add-iam-policy-binding "${s}" \
    --member="serviceAccount:${RUNTIME_SA}" \
    --role="roles/secretmanager.secretVersionAdder" \
    --project="${PROJECT_ID}" \
    --quiet >/dev/null
  gcloud secrets add-iam-policy-binding "${s}" \
    --member="serviceAccount:${RUNTIME_SA}" \
    --role="roles/secretmanager.secretVersionManager" \
    --project="${PROJECT_ID}" \
    --quiet >/dev/null
done

echo "[5/6] Construyendo imagen Docker y desplegando outlook-mcp en Cloud Run..."
AR_HOST="${REGION}-docker.pkg.dev"
IMAGE_URI="${AR_HOST}/${PROJECT_ID}/${AR_REPO_NAME}/outlook-mcp:$(date +%Y%m%d%H%M%S)"

gcloud auth configure-docker "${AR_HOST}" --quiet >/dev/null
docker build -t "${IMAGE_URI}" .
docker push "${IMAGE_URI}"

gcloud run deploy outlook-mcp \
  --project="${PROJECT_ID}" \
  --region="${REGION}" \
  --image="${IMAGE_URI}" \
  --service-account="${RUNTIME_SA}" \
  --allow-unauthenticated \
  --cpu=1 \
  --memory=1Gi \
  --cpu-boost \
  --min-instances=0 \
  --max-instances=1 \
  --cpu-throttling \
  --timeout=180 \
  --set-env-vars="GOOGLE_CLOUD_PROJECT=${PROJECT_ID},OAUTH_CORREO=${OAUTH_CORREO}" \
  --set-secrets="OAUTH_CONFIG=oauth-config:latest" \
  --quiet

echo "[6/6] Eliminando imagen temporal de Artifact Registry para respetar Free Tier (<= 0,5 GiB)..."
gcloud artifacts docker images delete "${IMAGE_URI}" \
  --delete-tags \
  --project="${PROJECT_ID}" \
  --quiet >/dev/null 2>&1 || true

SERVICE_URL="$(gcloud run services describe outlook-mcp --project="${PROJECT_ID}" --region="${REGION}" --format='value(status.url)')"

echo ""
echo "============================================================"
echo "  DESPLIEGUE COMPLETADO"
echo "============================================================"
echo "1) En Google Cloud Console -> APIs y servicios -> Credenciales -> tu OAuth Client ID:"
echo "   Anade exactamente este URI de redireccion autorizado:"
echo "   ${SERVICE_URL}/oauth/google"
echo ""
echo "2) En ChatGPT (Modo desarrollador -> Conectores) o Claude (Conectores):"
echo "   Pega esta URL del servidor MCP (con autenticacion OAuth):"
echo "   ${SERVICE_URL}/mcp"
echo ""
echo "3) Luego abre un chat y di: 'Inicia sesion en mi Outlook' para aprobar el codigo"
echo "   de 2 digitos en Microsoft Authenticator. Al conectar saldra el aviso automatico."
echo "============================================================"
