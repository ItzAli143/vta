#!/usr/bin/env bash
set -Eeuo pipefail

# Install Python dependencies
pip install --upgrade pip
pip install -r requirements.txt

# Precompress static assets for efficient serving
python -m whitenoise.compress public/

echo "[BUILD] Completed"