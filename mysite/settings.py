import os
import dj_database_url
from django.core.exceptions import ImproperlyConfigured
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent


def _env_flag(name, default=False):
    value = os.environ.get(name)
    if value is None:
        return default
    return value.strip().casefold() in {"1", "true", "yes", "on"}


RENDER = _env_flag("RENDER")


def _debug_enabled():
    return _env_flag("DEBUG", default=not RENDER)


# SECURITY WARNING: Don't run with debug turned on in production!
DEBUG = _debug_enabled()

# Secure Secret Key handling (falls back to an unsafe default only if local)
SECRET_KEY = os.environ.get("SECRET_KEY", "")
if not SECRET_KEY:
    if DEBUG:
        SECRET_KEY = "django-insecure-fallback-key-for-local-dev-only"
    else:
        raise ImproperlyConfigured(
            "SECRET_KEY must be set when DEBUG is disabled."
        )

# Local development hosts plus the Render hostname when deployed. Additional
# hosts can be supplied as a comma-separated ALLOWED_HOSTS environment value.
ALLOWED_HOSTS = ["localhost", "127.0.0.1", "[::1]"]
ALLOWED_HOSTS.extend(
    host.strip()
    for host in os.environ.get("ALLOWED_HOSTS", "").split(",")
    if host.strip()
)

INSTALLED_APPS = [
    'django.contrib.admin',
    'django.contrib.auth',
    'django.contrib.contenttypes',
    'django.contrib.sessions',
    'django.contrib.messages',
    'excel_thing',
    'django.contrib.staticfiles',
]

RENDER_EXTERNAL_HOSTNAME = os.environ.get("RENDER_EXTERNAL_HOSTNAME")
if RENDER_EXTERNAL_HOSTNAME:
    ALLOWED_HOSTS.append(RENDER_EXTERNAL_HOSTNAME)

CSRF_TRUSTED_ORIGINS = [
    origin.strip()
    for origin in os.environ.get("CSRF_TRUSTED_ORIGINS", "").split(",")
    if origin.strip()
]
if DEBUG:
    CSRF_TRUSTED_ORIGINS.extend(
        [
            "http://localhost:8000",
            "https://localhost:8000",
            "http://127.0.0.1:8000",
            "https://127.0.0.1:8000",
        ]
    )
elif RENDER_EXTERNAL_HOSTNAME:
    render_external_url = os.environ.get("RENDER_EXTERNAL_URL", "").rstrip("/")
    CSRF_TRUSTED_ORIGINS.append(
        render_external_url or f"https://{RENDER_EXTERNAL_HOSTNAME}"
    )

# Render terminates TLS before the request reaches Gunicorn, so Django needs
# to read the forwarded protocol to avoid redirecting HTTPS requests forever.
SECURE_PROXY_SSL_HEADER = ("HTTP_X_FORWARDED_PROTO", "https")

# Security headers for production (Render uses HTTPS by default)
if not DEBUG:
    SECURE_SSL_REDIRECT = True
    SESSION_COOKIE_SECURE = True
    CSRF_COOKIE_SECURE = True
    SECURE_HSTS_SECONDS = 31536000  # 1 year
    SECURE_HSTS_INCLUDE_SUBDOMAINS = True
    SECURE_HSTS_PRELOAD = True

# Uploads replace all rows of their model. Require a login by default in
# production; set REQUIRE_UPLOAD_LOGIN=false only on trusted/private networks.
REQUIRE_UPLOAD_LOGIN = _env_flag("REQUIRE_UPLOAD_LOGIN", default=not DEBUG)

# Imported data is normally kept until an explicit upload replaces it. Opt in
# to clearing DemandRecord, Inventory, and LegacyInventory on process startup.
CLEAR_IMPORTED_DATA_ON_START = _env_flag("CLEAR_IMPORTED_DATA_ON_START")

ROOT_URLCONF = 'mysite.urls'

DATABASES = {
    "default": dj_database_url.config(
        default=f"sqlite:///{BASE_DIR / 'db.sqlite3'}",
        conn_max_age=600,
    )
}

TEMPLATES = [
    {
        'BACKEND': 'django.template.backends.django.DjangoTemplates',
        'DIRS': [BASE_DIR / 'templates'],
        'APP_DIRS': True,
        'OPTIONS': {
            'context_processors': [
                'django.template.context_processors.debug',
                'django.template.context_processors.request',
                'django.contrib.auth.context_processors.auth',
                'django.contrib.messages.context_processors.messages',
            ],
        },
    },
]

MIDDLEWARE = [
    'django.middleware.security.SecurityMiddleware',
    'whitenoise.middleware.WhiteNoiseMiddleware',  # <-- Must be right here!
    'django.contrib.sessions.middleware.SessionMiddleware',
    'django.middleware.common.CommonMiddleware',
    'django.middleware.csrf.CsrfViewMiddleware',
    'django.contrib.auth.middleware.AuthenticationMiddleware',
    'django.contrib.messages.middleware.MessageMiddleware',
    'django.middleware.clickjacking.XFrameOptionsMiddleware',
]

STATIC_URL = '/static/'
STATIC_ROOT = BASE_DIR / 'staticfiles'

staticfiles_backend = (
    "django.contrib.staticfiles.storage.StaticFilesStorage"
    if DEBUG
    else "whitenoise.storage.CompressedManifestStaticFilesStorage"
)

STORAGES = {
    "default": {
        "BACKEND": "django.core.files.storage.FileSystemStorage",
    },
    "staticfiles": {
        "BACKEND": staticfiles_backend,
    },
}