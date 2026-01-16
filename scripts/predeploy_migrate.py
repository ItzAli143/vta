import os
import sys
import subprocess
from pathlib import Path

def run(cmd):
    print(f"[RUN] {cmd}")
    p = subprocess.Popen(cmd, shell=True)
    p.communicate()
    if p.returncode != 0:
        raise SystemExit(p.returncode)

def has_versions():
    return any(Path("migrations/versions").glob("*.py"))

def main():
    strategy = os.getenv("MIGRATION_STRATEGY", "upgrade").lower()
    if strategy == "skip":
        print("[INFO] Skipping migrations due to MIGRATION_STRATEGY=skip")
        return

    from app import app, db
    with app.app_context():
        if strategy == "reset":
            print("[INFO] Resetting database schema")
            try:
                db.drop_all()
            except Exception:
                pass
            db.create_all()
        else:
            if has_versions():
                print("[INFO] Alembic versions detected. Upgrading to head.")
                run("alembic upgrade head")
            else:
                print("[INFO] No Alembic versions found. Ensuring tables via SQLAlchemy create_all().")
                db.create_all()
        print("[INFO] Tables ensured.")

    seed = os.getenv("SEED_DEMO", "false").lower()
    if seed in ("true", "force"):
        print("[INFO] Seeding demo data")
        os.environ["SAFE_SEED"] = "false" if seed == "force" or strategy == "reset" else "true"
        import init_database
        init_database.init_database()

if __name__ == "__main__":
    try:
        main()
        print("[DONE] Pre-deploy migration completed")
    except Exception as e:
        print("[ERROR] Pre-deploy migration failed:", e)
        sys.exit(1)