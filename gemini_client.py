import os
import time
import json
from dotenv import load_dotenv
from vertexai import init as vertex_init
from vertexai.generative_models import GenerativeModel
from google.oauth2.service_account import Credentials
import google.generativeai as genai

load_dotenv()
project_id = os.getenv("VERTEX_PROJECT_ID")
location = os.getenv("VERTEX_LOCATION", "us-central1")
cred_path = os.getenv("GOOGLE_APPLICATION_CREDENTIALS")
vertex_enabled = False
creds = None
if cred_path and os.path.isfile(cred_path):
    try:
        creds = Credentials.from_service_account_file(cred_path)
    except Exception:
        creds = None
if not project_id:
    try:
        for fname in os.listdir(os.getcwd()):
            if fname.endswith(".json"):
                fpath = os.path.join(os.getcwd(), fname)
                with open(fpath, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict) and data.get("type") == "service_account":
                    cred_path = fpath
                    os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = cred_path
                    pid = data.get("project_id")
                    if pid:
                        project_id = pid
                    break
    except Exception:
        pass
try:
    if project_id:
        vertex_init(project=project_id, location=location, credentials=creds if creds else None)
        vertex_enabled = True
except Exception:
    vertex_enabled = False

def ask_gemini(prompt: str, model: str | None = None, max_output_tokens: int | None = None) -> str:
    preferred = os.getenv("GEMINI_MODEL") or model or "gemini-2.5-pro"
    last_error = None
    if vertex_enabled:
        candidates = [preferred, "gemini-2.0-flash", "gemini-1.5-flash", "gemini-1.5-pro", "gemini-2.5-pro"]
        for mname in candidates:
            backoff = 1.0
            for attempt in range(3):
                try:
                    m = GenerativeModel(mname)
                    if max_output_tokens is None:
                        r = m.generate_content(prompt)
                    else:
                        r = m.generate_content(prompt, generation_config={"max_output_tokens": max_output_tokens})
                    text = getattr(r, "text", "")
                    if text:
                        return text
                    last_error = RuntimeError("Empty response")
                    break
                except Exception as e:
                    last_error = e
                    msg = str(e).lower()
                    is_quota = ("quota" in msg) or ("exceed" in msg) or ("rate" in msg) or ("429" in msg) or ("resource has been exhausted" in msg)
                    if is_quota and attempt < 2:
                        time.sleep(backoff + 0.1 * attempt)
                        backoff *= 2
                        continue
                    break
    api_key = os.getenv("GEMINI_API_KEY")
    if api_key:
        try:
            genai.configure(api_key=api_key)
            gm = genai.GenerativeModel(preferred)
            r = gm.generate_content(prompt)
            text = getattr(r, "text", "")
            if text:
                return text
        except Exception as e:
            last_error = e
    return "External answer service not configured"
