"""
Configuración de Django para el proyecto Pollos Villa Doris.

Proyecto generado con Django.
"""

from pathlib import Path


# ============================================================
# RUTAS DEL PROYECTO
# ============================================================

BASE_DIR = Path(__file__).resolve().parent.parent


# ============================================================
# SEGURIDAD
# ============================================================

# Por ahora la dejamos directamente en el archivo.
# Más adelante podemos moverla a un archivo .env.
SECRET_KEY = "django-insecure-cambia-esta-clave-mas-adelante-pollos-villa-doris"

# True solamente durante el desarrollo.
DEBUG = True

ALLOWED_HOSTS = [
    "127.0.0.1",
    "localhost",
    "pollosvilladoris-rho.vercel.app",
    ".vercel.app",
]

CSRF_TRUSTED_ORIGINS = [
    "https://pollosvilladoris-rho.vercel.app",
    "https://*.vercel.app",
]


# ============================================================
# APLICACIONES INSTALADAS
# ============================================================

INSTALLED_APPS = [
    # Aplicaciones internas de Django
    "django.contrib.admin",
    "django.contrib.auth",
    "django.contrib.contenttypes",
    "django.contrib.sessions",
    "django.contrib.messages",
    "django.contrib.staticfiles",
    "django.contrib.humanize",

    # Aplicación principal del proyecto
    "gestion.apps.GestionConfig",
]


# ============================================================
# MIDDLEWARE
# ============================================================

MIDDLEWARE = [
    "django.middleware.security.SecurityMiddleware",
    "django.contrib.sessions.middleware.SessionMiddleware",
    "django.middleware.locale.LocaleMiddleware",
    "django.middleware.common.CommonMiddleware",
    "django.middleware.csrf.CsrfViewMiddleware",
    "django.contrib.auth.middleware.AuthenticationMiddleware",

    "gestion.middleware.AuditoriaMiddleware",

    "django.contrib.messages.middleware.MessageMiddleware",
    "django.middleware.clickjacking.XFrameOptionsMiddleware",
]


# ============================================================
# CONFIGURACIÓN DE URLS
# ============================================================

ROOT_URLCONF = "config.urls"


# ============================================================
# PLANTILLAS HTML
# ============================================================

TEMPLATES = [
    {
        "BACKEND": "django.template.backends.django.DjangoTemplates",

        # Carpeta general donde guardaremos las plantillas HTML
        "DIRS": [
            BASE_DIR / "templates",
        ],

        "APP_DIRS": True,

        "OPTIONS": {
            "context_processors": [
                "django.template.context_processors.request",
                "django.contrib.auth.context_processors.auth",
                "django.contrib.messages.context_processors.messages",
            ],
        },
    },
]


# ============================================================
# WSGI
# ============================================================

WSGI_APPLICATION = "config.wsgi.application"


# ============================================================
# BASE DE DATOS
# ============================================================

# Por ahora usamos SQLite para comprobar que el proyecto funciona.
# Más adelante la cambiaremos por MySQL.
DATABASES = {
    "default": {
        "ENGINE": "django.db.backends.sqlite3",
        "NAME": BASE_DIR / "db.sqlite3",
    }
}


# ============================================================
# VALIDACIÓN DE CONTRASEÑAS
# ============================================================

AUTH_PASSWORD_VALIDATORS = [
    {
        "NAME": (
            "django.contrib.auth.password_validation."
            "UserAttributeSimilarityValidator"
        ),
    },
    {
        "NAME": (
            "django.contrib.auth.password_validation."
            "MinimumLengthValidator"
        ),
    },
    {
        "NAME": (
            "django.contrib.auth.password_validation."
            "CommonPasswordValidator"
        ),
    },
    {
        "NAME": (
            "django.contrib.auth.password_validation."
            "NumericPasswordValidator"
        ),
    },
]


# ============================================================
# IDIOMA Y ZONA HORARIA
# ============================================================

LANGUAGE_CODE = "es-co"

TIME_ZONE = "America/Bogota"

USE_I18N = True

USE_TZ = True


# ============================================================
# ARCHIVOS ESTÁTICOS
# ============================================================

STATIC_URL = "static/"

STATICFILES_DIRS = [
    BASE_DIR / "static",
]

# Esta carpeta se utilizará más adelante al publicar el sistema.
STATIC_ROOT = BASE_DIR / "staticfiles"


# ============================================================
# ARCHIVOS SUBIDOS POR EL USUARIO
# ============================================================

MEDIA_URL = "media/"

MEDIA_ROOT = BASE_DIR / "media"


# ============================================================
# CONFIGURACIÓN DE INICIO Y CIERRE DE SESIÓN
# ============================================================

LOGIN_URL = "/login/"
LOGIN_REDIRECT_URL = "/"
LOGOUT_REDIRECT_URL = "/login/"


# ============================================================
# FORMATO DE FECHAS
# ============================================================

DATE_FORMAT = "d/m/Y"

DATETIME_FORMAT = "d/m/Y H:i"

USE_L10N = True


# ============================================================
# CLAVE PRIMARIA PREDETERMINADA
# ============================================================

DEFAULT_AUTO_FIELD = "django.db.models.BigAutoField"