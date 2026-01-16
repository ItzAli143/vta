import os
import sys
import subprocess
from pathlib import Path
import shutil
from urllib.request import urlopen
from urllib.error import URLError, HTTPError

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

    attach_sqlite = os.getenv("USE_EXISTING_SQLITE", "false").lower() == "true"
    db_path = "/var/data/virtual_teaching_assistant.db"
    repo_sqlite = os.getenv("LOCAL_SQLITE_PATH", "db/virtual_teaching_assistant.db")
    sqlite_url = os.getenv("SQLITE_FILE_URL", "").strip()

    if attach_sqlite:
        try:
            os.makedirs("/var/data", exist_ok=True)
            if sqlite_url:
                print(f"[INFO] Downloading SQLite DB from {sqlite_url}")
                try:
                    with urlopen(sqlite_url) as resp, open(db_path, "wb") as out:
                        shutil.copyfileobj(resp, out)
                    print(f"[INFO] Downloaded DB to {db_path}")
                except (URLError, HTTPError) as e:
                    print(f"[WARN] Failed to download DB: {e}")
            elif Path(repo_sqlite).exists():
                print(f"[INFO] Copying SQLite DB from repo path {repo_sqlite}")
                shutil.copyfile(repo_sqlite, db_path)
                print(f"[INFO] Copied DB to {db_path}")
            else:
                print("[WARN] No SQLite source found (set LOCAL_SQLITE_PATH or SQLITE_FILE_URL)")
        except Exception as e:
            print(f"[WARN] Error while attaching SQLite DB: {e}")

    from app import app, db
    with app.app_context():
        # If attaching existing SQLite DB, skip schema changes
        if attach_sqlite and Path(db_path).exists():
            print("[INFO] Using existing SQLite DB; skipping migrations")
        else:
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