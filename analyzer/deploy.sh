#!/bin/bash
# ============================================================================
# Excel-to-Sheets Analyzer — Cloud Function Deployment Script
# ============================================================================
#
# Prerequisites:
#   1. Google Cloud SDK installed: https://cloud.google.com/sdk/docs/install
#   2. Authenticated: gcloud auth login
#   3. Project set: gcloud config set project YOUR_PROJECT_ID
#   4. Cloud Functions API enabled: gcloud services enable cloudfunctions.googleapis.com
#   5. Cloud Build API enabled: gcloud services enable cloudbuild.googleapis.com
#
# Usage:
#   chmod +x deploy.sh
#   ./deploy.sh                    # Deploy with public access (simpler)
#   ./deploy.sh --authenticated    # Deploy with IAM authentication (more secure)
#
# ============================================================================

set -e

# Configuration — CHANGE THESE
PROJECT_ID=$(gcloud config get-value project 2>/dev/null)
REGION="europe-west1"  # Change to your preferred region
FUNCTION_NAME="excel-analyzer"
RUNTIME="nodejs20"
MEMORY="512MB"
TIMEOUT="120s"

# Colors
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
RED='\033[0;31m'
NC='\033[0m' # No Color

echo -e "${GREEN}═══════════════════════════════════════════════════${NC}"
echo -e "${GREEN}  Excel-to-Sheets Analyzer — Cloud Function Deploy${NC}"
echo -e "${GREEN}═══════════════════════════════════════════════════${NC}"
echo ""

# Check prerequisites
echo -e "${YELLOW}[1/5] Checking prerequisites...${NC}"

if ! command -v gcloud &> /dev/null; then
    echo -e "${RED}Error: gcloud CLI not found. Install from https://cloud.google.com/sdk/docs/install${NC}"
    exit 1
fi

if [ -z "$PROJECT_ID" ]; then
    echo -e "${RED}Error: No GCP project set. Run: gcloud config set project YOUR_PROJECT_ID${NC}"
    exit 1
fi

echo "  Project: $PROJECT_ID"
echo "  Region:  $REGION"
echo ""

# Enable required APIs
echo -e "${YELLOW}[2/5] Enabling required APIs...${NC}"
gcloud services enable cloudfunctions.googleapis.com --quiet 2>/dev/null || true
gcloud services enable cloudbuild.googleapis.com --quiet 2>/dev/null || true
gcloud services enable artifactregistry.googleapis.com --quiet 2>/dev/null || true
echo "  APIs enabled."
echo ""

# Install dependencies
echo -e "${YELLOW}[3/5] Installing dependencies...${NC}"
npm install --production
echo ""

# Deploy
echo -e "${YELLOW}[4/5] Deploying Cloud Function...${NC}"

if [ "$1" == "--authenticated" ]; then
    echo "  Mode: Authenticated (IAM required)"
    gcloud functions deploy $FUNCTION_NAME \
        --runtime=$RUNTIME \
        --trigger-http \
        --no-allow-unauthenticated \
        --entry-point=analyzeExcel \
        --memory=$MEMORY \
        --timeout=$TIMEOUT \
        --region=$REGION \
        --set-env-vars="NODE_ENV=production" \
        --gen2
else
    echo "  Mode: Public (unauthenticated)"
    gcloud functions deploy $FUNCTION_NAME \
        --runtime=$RUNTIME \
        --trigger-http \
        --allow-unauthenticated \
        --entry-point=analyzeExcel \
        --memory=$MEMORY \
        --timeout=$TIMEOUT \
        --region=$REGION \
        --set-env-vars="NODE_ENV=production" \
        --gen2
fi

echo ""

# Get the function URL
echo -e "${YELLOW}[5/5] Getting function URL...${NC}"
FUNCTION_URL=$(gcloud functions describe $FUNCTION_NAME --region=$REGION --gen2 --format='get(serviceConfig.uri)' 2>/dev/null || \
               gcloud functions describe $FUNCTION_NAME --region=$REGION --format='get(httpsTrigger.url)' 2>/dev/null)

echo ""
echo -e "${GREEN}═══════════════════════════════════════════════════${NC}"
echo -e "${GREEN}  Deployment Complete!${NC}"
echo -e "${GREEN}═══════════════════════════════════════════════════${NC}"
echo ""
echo -e "  Function URL: ${GREEN}${FUNCTION_URL}${NC}"
echo ""
echo -e "${YELLOW}  Next steps:${NC}"
echo "  1. Copy the Function URL above"
echo "  2. In your Apps Script project, open WebAppServer.gs"
echo "  3. Find the CLOUD_FUNCTION_URL_ constant near the top"
echo "  4. Set it to: '${FUNCTION_URL}'"
echo "  5. Redeploy your Apps Script web app"
echo ""
echo -e "  Test with curl:"
echo -e "  ${GREEN}curl -X POST ${FUNCTION_URL} \\${NC}"
echo -e "  ${GREEN}  -H 'Content-Type: application/json' \\${NC}"
echo -e "  ${GREEN}  -d '{\"filePath\": \"/path/to/test.xlsm\"}'${NC}"
echo ""
