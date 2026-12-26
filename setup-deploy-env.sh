#!/bin/bash

# 1. Define Paths and Constants
export SCRIPT_DIR="$( cd -- "$( dirname -- "${BASH_SOURCE[0]}" )" &> /dev/null && pwd )"
export PROJECT_ID="ct-kpi-automation"
export REGION="us-central1"
export SA_KEY_PATH="$SCRIPT_DIR/ct-kpi-automation-d56fab25ab61.json"
export SKIP_SCHEDULER="${SKIP_SCHEDULER:-true}"

# 2. Parse Arguments
# Usage:
#   source setup-deploy-env.sh [dev|deploy]
#   source setup-deploy-env.sh [ACCOUNT_EMAIL] [dev|deploy]
if [ "$1" = "dev" ] || [ "$1" = "deploy" ]; then
    export ACCOUNT_EMAIL="gdejager@cityteam.org"
    export ENV_MODE="$1"
else
    export ACCOUNT_EMAIL="${1:-gdejager@cityteam.org}"
    export ENV_MODE="${2:-dev}"
fi

# 3. Configure Authentication based on Mode
if [ "$ENV_MODE" = "dev" ]; then
    echo "🛠️ Initializing DEVELOPMENT mode for account: $ACCOUNT_EMAIL"

    unset GOOGLE_APPLICATION_CREDENTIALS
    gcloud config set account "$ACCOUNT_EMAIL" --quiet || { echo "❌ Failed to set account"; return 1 2>/dev/null || exit 1; }
    gcloud config set project "$PROJECT_ID" --quiet || { echo "❌ Failed to set project"; return 1 2>/dev/null || exit 1; }

elif [ "$ENV_MODE" = "deploy" ]; then
    echo "🚀 Initializing DEPLOYMENT mode..."

    if [ ! -f "$SA_KEY_PATH" ]; then
        echo "❌ Service account key not found at: $SA_KEY_PATH"
        return 1 2>/dev/null || exit 1
    fi

    # Activate SA key for gcloud CLI and ADC (local session only; *.json is excluded from upload)
    gcloud auth activate-service-account --key-file="$SA_KEY_PATH" --project="$PROJECT_ID" --quiet || { echo "❌ SA Auth failed"; return 1 2>/dev/null || exit 1; }
    export GOOGLE_APPLICATION_CREDENTIALS="$SA_KEY_PATH"
else
    echo "❌ Unknown mode: $ENV_MODE. Usage: source setup-deploy-env.sh [ACCOUNT_EMAIL] [dev|deploy]"
    return 1 2>/dev/null || exit 1
fi

gcloud config set functions/region "$REGION" --quiet

# 4. Dynamically retrieve the Project Number (|| true prevents set -e from hiding our message)
PROJECT_NUMBER=$(gcloud projects describe "$PROJECT_ID" --format='value(projectNumber)' 2>/dev/null || true)
if [ -z "$PROJECT_NUMBER" ]; then
    if [ "$ENV_MODE" = "deploy" ]; then
        echo "❌ Error: Could not retrieve Project Number using service account key [$SA_KEY_PATH]."
    else
        echo "❌ Error: Could not retrieve Project Number. Please ensure [$ACCOUNT_EMAIL] is authenticated via 'gcloud auth login'."
    fi
    return 1 2>/dev/null || exit 1
fi

export COMPUTE_SVC_ACCOUNT="${PROJECT_NUMBER}-compute@developer.gserviceaccount.com"
echo "✅ Environment initialized in [$ENV_MODE] mode for $PROJECT_ID."