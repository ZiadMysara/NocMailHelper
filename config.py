import os


def _load_dotenv(dotenv_path: str) -> None:
    """Load key=value pairs from a .env file into os.environ if not already set."""
    if not os.path.exists(dotenv_path):
        return
    with open(dotenv_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            key = key.strip()
            value = value.strip().strip('"').strip("'")
            os.environ.setdefault(key, value)


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
_load_dotenv(os.path.join(BASE_DIR, ".env"))


class Config:
    BASE_DIR = BASE_DIR

    # Execution mode: "production", "draft", or "dry"
    APP_MODE = os.getenv("APP_MODE", "draft").lower()
    DEBUG_MODE = os.getenv("DEBUG_MODE", "true").lower() in ("1", "true", "yes")

    # Email provider: "mock" (self-contained local demo) or "outlook" (Windows Outlook COM)
    EMAIL_PROVIDER = os.getenv("EMAIL_PROVIDER", "mock").lower()

    # Shared mailbox / sender address used for outbound replies and CC rules
    SENDER_EMAIL = os.getenv("SENDER_EMAIL", "support-ops@example.com")

    # Data & template paths
    TICKETS_FILE = os.getenv("TICKETS_FILE", os.path.join(BASE_DIR, "data", "tickets.xlsx"))
    RULES_FILE = os.getenv("RULES_FILE", os.path.join(BASE_DIR, "data", "rules.xlsx"))
    MOCK_INBOX_FILE = os.getenv("MOCK_INBOX_FILE", os.path.join(BASE_DIR, "data", "mock_inbox.json"))
    SIGNATURES_DIR = os.getenv("SIGNATURES_DIR", os.path.join(BASE_DIR, "templates", "signatures"))

    # Runtime output & logging paths
    OUTPUT_DIR = os.getenv("OUTPUT_DIR", os.path.join(BASE_DIR, "output"))
    BACKUP_DIR = os.getenv("BACKUP_DIR", os.path.join(BASE_DIR, "backups"))
    LOG_FILE = os.getenv("LOG_FILE", os.path.join(BASE_DIR, "ticket_mail_helper.log"))

    @classmethod
    def ensure_directories(cls) -> None:
        os.makedirs(cls.BACKUP_DIR, exist_ok=True)
        os.makedirs(cls.OUTPUT_DIR, exist_ok=True)
