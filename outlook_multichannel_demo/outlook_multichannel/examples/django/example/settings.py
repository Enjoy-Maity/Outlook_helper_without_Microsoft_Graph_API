"""Settings for the Django example project."""
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent

SECRET_KEY = "example-only-not-for-production"
DEBUG = True
ALLOWED_HOSTS = ["127.0.0.1", "localhost"]

INSTALLED_APPS = [
    "django.contrib.contenttypes",
    "outlook_multichannel.integrations.django",
]

MIDDLEWARE = [
    "django.middleware.common.CommonMiddleware",
]

ROOT_URLCONF = "example.urls"
TEMPLATES = []
WSGI_APPLICATION = "example.wsgi.application"

DATABASES = {
    "default": {
        "ENGINE": "django.db.backends.sqlite3",
        "NAME": BASE_DIR / "db.sqlite3",
    }
}

DEFAULT_AUTO_FIELD = "django.db.models.BigAutoField"
USE_TZ = True
MEDIA_ROOT = BASE_DIR / "media"
MEDIA_URL = "/media/"

# Optional knobs (defaults shown). The server channel reads its own
# SMTP_/EWS_/MAIL_TRANSPORT environment variables; see docs/INTEGRATION.md.
OUTLOOK_MULTICHANNEL = {
    "outbox_dir": BASE_DIR / "outbox",
}
