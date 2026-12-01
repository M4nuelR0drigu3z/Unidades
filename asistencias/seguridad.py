from __future__ import annotations

import base64
import binascii
import hashlib
import hmac
import time


def verificar_firma(
    secreto_b64: str,
    timestamp: str,
    firma: str,
    cuerpo: bytes,
    tolerancia_segundos: int,
    ahora: float | None = None,
) -> bool:
    """Valida X-Samsara-Signature: 'v1=' + HMAC-SHA256(secreto_decodificado, 'v1:<timestamp>:<cuerpo>').

    El timestamp fuera de la tolerancia se rechaza para que no se pueda reenviar un evento viejo.
    """
    if not secreto_b64 or not timestamp or not firma.startswith("v1="):
        return False
    try:
        ts = int(timestamp)
        secreto = base64.b64decode(secreto_b64, validate=True)
    except (ValueError, TypeError, binascii.Error):
        return False
    if abs((ahora if ahora is not None else time.time()) - ts) > tolerancia_segundos:
        return False
    mensaje = b"v1:" + timestamp.encode() + b":" + cuerpo
    esperada = "v1=" + hmac.new(secreto, mensaje, hashlib.sha256).hexdigest()
    return hmac.compare_digest(esperada, firma)
