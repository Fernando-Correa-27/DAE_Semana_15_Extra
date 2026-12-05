"""Team production hardening (task 5b): HTTPS, secure cookies, HSTS, hosts and secret key."""
from django.core.exceptions import ImproperlyConfigured


def production_settings(env):
    """Build production settings from the environment, refusing weak or missing values."""
    key = env.get("DJANGO_SECRET_KEY", "")
    if len(key) < 32 or key.startswith("dev-"):
        raise ImproperlyConfigured(
            "DJANGO_SECRET_KEY debe venir del entorno y tener al menos 32 caracteres "
            "(no puede empezar por 'dev-')."
        )

    hosts = [host.strip() for host in env.get("DJANGO_ALLOWED_HOSTS", "").split(",") if host.strip()]
    if not hosts or "*" in hosts:
        raise ImproperlyConfigured(
            "DJANGO_ALLOWED_HOSTS debe listar los dominios reales de la tienda, sin comodín '*'."
        )

    return {
        "DEBUG": False,
        "SECRET_KEY": key,
        "ALLOWED_HOSTS": hosts,
        "SECURE_SSL_REDIRECT": True,
        "SECURE_PROXY_SSL_HEADER": ("HTTP_X_FORWARDED_PROTO", "https"),
        "SESSION_COOKIE_SECURE": True,
        "CSRF_COOKIE_SECURE": True,
        "SECURE_HSTS_SECONDS": 31536000,
        "SECURE_CONTENT_TYPE_NOSNIFF": True,
    }
