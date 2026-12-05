"""Team secrets (task 5a): a payment key is read from the environment, never hard-coded."""
import os

from django.core.exceptions import ImproperlyConfigured


def payment_key():
    """Return PAYMENT_API_KEY or fail with an actionable message when it is missing."""
    key = os.environ.get("PAYMENT_API_KEY", "").strip()
    if not key or key == "CHANGE-ME":
        raise ImproperlyConfigured(
            "Falta PAYMENT_API_KEY: define la clave del proveedor de pagos en el entorno "
            "(por ejemplo en tu .env local, que no se sube al repositorio)."
        )
    return key
