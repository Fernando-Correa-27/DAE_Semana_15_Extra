"""Payment provider key: it must come from the environment, never from the repository."""
import os

from django.core.exceptions import ImproperlyConfigured


def payment_key():
    key = os.environ.get("PAYMENT_API_KEY", "").strip()
    if not key or key == "CHANGE-ME":
        raise ImproperlyConfigured(
            "Falta PAYMENT_API_KEY: define la clave del proveedor de pagos en el entorno. "
            "Si la clave estuvo alguna vez en el repositorio, hay que rotarla."
        )
    return key
