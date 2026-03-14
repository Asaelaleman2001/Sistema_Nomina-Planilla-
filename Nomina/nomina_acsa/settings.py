import os
from pathlib import Path

# 1. Rutas Base
BASE_DIR = Path(__file__).resolve().parent.parent

# 2. Seguridad (DEBUG activado para desarrollo en ACSA)
SECRET_KEY = 'django-insecure-rkz^$qgaa8r*j4r_uw%*(9u)i9_38a+u5xz#uw_ia5wf(iz8k2'
DEBUG = True
ALLOWED_HOSTS = ['192.168.1.16', '127.0.0.1', 'localhost']

# 3. Aplicaciones (Jazzmin DEBE ir de primero)
INSTALLED_APPS = [
    'jazzmin',
    'django.contrib.admin',
    'django.contrib.auth',
    'django.contrib.contenttypes',
    'django.contrib.sessions',
    'django.contrib.messages',
    'django.contrib.staticfiles',
    'rrhh',
]

MIDDLEWARE = [
    'django.middleware.security.SecurityMiddleware',
    'django.contrib.sessions.middleware.SessionMiddleware',
    'django.middleware.common.CommonMiddleware',
    'django.middleware.csrf.CsrfViewMiddleware',
    'django.contrib.auth.middleware.AuthenticationMiddleware',
    'django.contrib.messages.middleware.MessageMiddleware',
    'django.middleware.clickjacking.XFrameOptionsMiddleware',
]

ROOT_URLCONF = 'nomina_acsa.urls'

TEMPLATES = [
    {
        'BACKEND': 'django.template.backends.django.DjangoTemplates',
        'DIRS': [],
        'APP_DIRS': True,
        'OPTIONS': {
            'context_processors': [
                'django.template.context_processors.request',
                'django.contrib.auth.context_processors.auth',
                'django.contrib.messages.context_processors.messages',
            ],
        },
    },
]

WSGI_APPLICATION = 'nomina_acsa.wsgi.application'

# 4. Base de Datos (PostgreSQL)
DATABASES = {
    'default': {
        'ENGINE': 'django.db.backends.postgresql',
        'NAME': 'db_nomina',
        'USER': 'postgres',
        'PASSWORD': 'Acsa2026**',
        'HOST': '127.0.0.1',
        'PORT': '5432',
    }
}

# 5. Internacionalización (Nicaragua)
LANGUAGE_CODE = 'es-ni'
TIME_ZONE = 'America/Managua'
USE_I18N = True
USE_TZ = True

# 6. Archivos Estáticos (Configuración para el Logo)
STATIC_URL = 'static/'
STATIC_ROOT = BASE_DIR / 'staticfiles'
STATICFILES_DIRS = [
    BASE_DIR / 'rrhh' / 'static',
]

DEFAULT_AUTO_FIELD = 'django.db.models.BigAutoField'

# --- 7. CONFIGURACIÓN JAZZMIN PERSONALIZADA PARA ACSA ---

JAZZMIN_SETTINGS = {
    "site_title": "ACSA Nómina",
    "site_header": "ACSA",
    # Usamos "ACSA" aquí para que no se corte en el panel lateral
    "site_brand": "Ambiente Climatizado", 
    
    # Logo de la empresa
    "site_logo": "rrhh/img/LOGO.jpeg",
    "login_logo": "rrhh/img/LOGO.jpeg",
    "site_logo_classes": "img-circle",
    
    "welcome_sign": "Bienvenido al Sistema de Nómina ACSA",
    "copyright": "Ambiente Climatizado, S.A. (ACSA)",
    "show_sidebar": True,
    "navigation_expanded": True,
    
    "icons": {
        "auth": "fas fa-users-cog",
        "auth.user": "fas fa-user",
        "rrhh.Empleado": "fas fa-id-card",
        "rrhh.Departamento": "fas fa-building",
        "rrhh.PeriodoNomina": "fas fa-calendar-check",
        "rrhh.ConfiguracionNomina": "fas fa-tools",
    },
    
    # Colores personalizados (Azul Cian de ACSA)
    "custom_css_vars": {
        "--primary": "#00AEEF",
        "--primary-dark": "#008CBA",
        "--brand-color": "#00AEEF",
    },
    
}

JAZZMIN_UI_TWEAKS = {
    "navbar_theme": "navbar-dark",
    "navbar": "navbar-primary",
    "accent": "accent-primary",
    "sidebar": "sidebar-dark-primary",
    "brand_colour": "navbar-primary",
    "sidebar_nav_child_indent": True,
}