import os
import sys
import subprocess

def run(cmd):
    print(f"[RUN] {cmd}")
    p = subprocess.Popen(cmd, shell=True)
    p.communicate()
    if p.returncode != 0:
        raise SystemExit(p.returncode)

def main():
    target = os.getenv("ROLLBACK_TARGET", "-1")
    if target == "-1":
        print("[INFO] Downgrading one revision")
        run("alembic downgrade -1")
    elif target == "base":
        print("[INFO] Downgrading to base")
        run("alembic downgrade base")
    else:
        print(f"[INFO] Downgrading to revision {target}")
        run(f"alembic downgrade {target}")

if __name__ == "__main__":
    try:
        main()
        print("[DONE] Rollback completed")
    except Exception as e:
        print("[ERROR] Rollback failed:", e)
        sys.exit(1)