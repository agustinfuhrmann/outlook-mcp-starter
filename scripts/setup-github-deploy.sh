#!/usr/bin/env bash
# Configuracion opcional de despliegue automatico desde GitHub Actions usando Workload Identity
# Federation (WIF, sin claves JSON). Ejecutar en Google Cloud Shell tras setup-gcp.sh.
set -euo pipefail

CURRENT_PROJECT="$(gcloud config get-value project 2>/dev/null || true)"
read -rp "ID del proyecto de Google Cloud [${CURRENT_PROJECT}]: " INPUT_PROJECT
PROJECT_ID="${INPUT_PROJECT:-$CURRENT_PROJECT}"
read -rp "Region de Cloud Run [europe-west1]: " INPUT_REGION
REGION="${INPUT_REGION:-europe-west1}"
read -rp "Tu usuario de GitHub (owner, en minusculas o exacto): " GH_OWNER
read -rp "Nombre de tu repositorio privado en GitHub (ej. mi-outlook-mcp): " GH_REPO
read -rp "Tu correo de Google (@gmail.com) autorizado en OAUTH_CORREO: " OAUTH_CORREO

if [[ -z "${PROJECT_ID}" || -z "${GH_OWNER}" || -z "${GH_REPO}" || -z "${OAUTH_CORREO}" ]]; then
  echo "ERROR: Todos los campos son obligatorios." >&2
  exit 1
fi

PROJECT_NUMBER="$(gcloud projects describe "${PROJECT_ID}" --format='value(projectNumber)')"
DEPLOY_SA_NAME="github-deploy"
DEPLOY_SA="${DEPLOY_SA_NAME}@${PROJECT_ID}.iam.gserviceaccount.com"
RUNTIME_SA="outlook-mcp-run@${PROJECT_ID}.iam.gserviceaccount.com"

echo "[1/4] Creando Service Account de despliegue (${DEPLOY_SA})..."
if ! gcloud iam service-accounts describe "${DEPLOY_SA}" --project="${PROJECT_ID}" >/dev/null 2>&1; then
  gcloud iam service-accounts create "${DEPLOY_SA_NAME}" \
    --display-name="GitHub Actions Cloud Run Deploy" \
    --project="${PROJECT_ID}" \
    --quiet
fi

echo "[2/4] Asignando roles minimos..."
for role in roles/run.admin roles/artifactregistry.writer; do
  gcloud projects add-iam-policy-binding "${PROJECT_ID}" \
    --member="serviceAccount:${DEPLOY_SA}" \
    --role="${role}" \
    --quiet >/dev/null
done

gcloud iam service-accounts add-iam-policy-binding "${RUNTIME_SA}" \
  --member="serviceAccount:${DEPLOY_SA}" \
  --role="roles/iam.serviceAccountUser" \
  --project="${PROJECT_ID}" \
  --quiet >/dev/null

echo "[3/4] Configurando Workload Identity Pool y Provider para ${GH_OWNER}/${GH_REPO}..."
gcloud services enable iamcredentials.googleapis.com --project="${PROJECT_ID}" --quiet

if ! gcloud iam workload-identity-pools describe "github-pool" \
  --location="global" --project="${PROJECT_ID}" >/dev/null 2>&1; then
  gcloud iam workload-identity-pools create "github-pool" \
    --location="global" \
    --display-name="GitHub Actions Pool" \
    --project="${PROJECT_ID}" \
    --quiet
fi

if ! gcloud iam workload-identity-pools providers describe "github-provider" \
  --workload-identity-pool="github-pool" --location="global" --project="${PROJECT_ID}" >/dev/null 2>&1; then
  gcloud iam workload-identity-pools providers create-oidc "github-provider" \
    --workload-identity-pool="github-pool" \
    --location="global" \
    --display-name="GitHub OIDC Provider" \
    --issuer-uri="https://token.actions.githubusercontent.com" \
    --attribute-mapping="google.subject=assertion.sub,attribute.actor=assertion.actor,attribute.repository=assertion.repository,attribute.repository_owner=assertion.repository_owner" \
    --attribute-condition="assertion.repository == '${GH_OWNER}/${GH_REPO}'" \
    --project="${PROJECT_ID}" \
    --quiet
fi

WIF_MEMBER="principalSet://iam.googleapis.com/projects/${PROJECT_NUMBER}/locations/global/workloadIdentityPools/github-pool/attribute.repository/${GH_OWNER}/${GH_REPO}"
gcloud iam service-accounts add-iam-policy-binding "${DEPLOY_SA}" \
  --project="${PROJECT_ID}" \
  --role="roles/iam.workloadIdentityUser" \
  --member="${WIF_MEMBER}" \
  --quiet >/dev/null

WIF_PROVIDER="projects/${PROJECT_NUMBER}/locations/global/workloadIdentityPools/github-pool/providers/github-provider"

echo ""
echo "============================================================"
echo "  VARIABLES PARA GITHUB ACTIONS"
echo "============================================================"
echo "Ve a tu repo en GitHub -> Settings -> Secrets and variables -> Actions -> pestana Variables"
echo "y crea estas Repository Variables:"
echo ""
echo "  GCP_PROJECT_ID   = ${PROJECT_ID}"
echo "  GCP_REGION       = ${REGION}"
echo "  GCP_WIF_PROVIDER = ${WIF_PROVIDER}"
echo "  GCP_DEPLOY_SA    = ${DEPLOY_SA}"
echo "  GCP_RUNTIME_SA   = ${RUNTIME_SA}"
echo "  OAUTH_CORREO     = ${OAUTH_CORREO}"
echo ""
echo "A partir de ese momento, cada push a 'main' ejecutara los tests y redesplegara Cloud Run."
echo "============================================================"
