from pathlib import Path
import os

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("DATA_DIR", str(BASE_DIR))).resolve()
UPLOAD_DIR = DATA_DIR / "uploads"
OUTPUT_DIR = DATA_DIR / "outputs"
DATABASE = DATA_DIR / "database" / "history.sqlite3"
MAX_CONTENT_LENGTH = 100 * 1024 * 1024
SECRET_KEY = os.environ.get("SECRET_KEY", "local-development-key-only")
ACCESS_PASSWORD = os.environ.get("ACCESS_PASSWORD", "")
