#!/usr/bin/env bash

# Fail fast and loud, capturing the failing command
set -Eeuo pipefail
trap 'echo "[ERROR] Command failed: ${BASH_COMMAND}"; exit 1' ERR

# Load environment variables from .env if present (Render injects env automatically)
# This exports variables for child processes
set -a
if [ -f .env ]; then
  echo "[INFO] Loading environment from .env"
  . ./.env
fi
set +a

echo "[INFO] Python: $(python --version 2>/dev/null || echo 'python not found')"
echo "[INFO] FLASK_ENV: ${FLASK_ENV:-<unset>}"
echo "[INFO] DATABASE_URL: ${DATABASE_URL:-<unset>}"

echo "[STEP 1] Running tests"
# Discover and run any test_*.py files. Skips if none exist.
tests=$(ls -1 test_*.py 2>/dev/null || true)
if [ -z "${tests}" ]; then
  echo "[INFO] No test_*.py files found. Skipping tests."
else
  for f in ${tests}; do
    echo "[TEST] python ${f}"
    python "${f}"
  done
fi

echo "[STEP 2] Building project (installing dependencies)"
pip install --upgrade pip
pip install -r requirements.txt

echo "[STEP 3] Applying database migrations"
# The app currently manages schema via SQLAlchemy's create_all.
# This step ensures the database is reachable and all tables exist.
python - <<'PY'
import sys
from app import app, db
print('[INFO] Using DB URL:', app.config.get('SQLALCHEMY_DATABASE_URI'))
try:
    with app.app_context():
        # Verify DB connectivity
        conn = db.engine.connect()
        conn.close()
        print('[INFO] Database connection OK')
        # Ensure tables exist (simple migration strategy)
        db.create_all()
        print('[INFO] Database tables ensured')
except Exception as e:
    print('[ERROR] Database migration failed:', e)
    sys.exit(1)
PY

echo "[STEP 4] Verifying deployment startup"
# Verify app import and Gunicorn availability without starting a server
python - <<'PY'
import sys
try:
    import app
    assert hasattr(app, 'app'), 'Flask app not found as app.app'
    print('[INFO] Flask app import OK')
except Exception as e:
    print('[ERROR] Flask app import failed:', e)
    sys.exit(1)
PY

if command -v gunicorn >/dev/null 2>&1; then
  echo "[INFO] Gunicorn available: $(gunicorn --version)"
else
  echo "[WARN] Gunicorn not found in PATH"
fi

echo "[STEP 5] Deployment status"
echo "[OK] Tests completed"
echo "[OK] Build completed"
echo "[OK] Database ready"
echo "[OK] Application import verified"
echo "[DONE] Deployment script finished successfully"

# Notes:
# - To run locally: ./deploy.sh
# - Ensure executable bit: chmod +x deploy.sh
# - In Render, build/start are handled by render.yaml; this script is for CI/local validation.