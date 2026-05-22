"""
pfx_to_pem.py
─────────────
Converts the PFX certificate to PEM format on-the-fly (no disk files required).
The temporary PEM files are yielded through a context manager so they are cleaned
up automatically after use.
"""

import os
import tempfile
from pathlib import Path

from cryptography.hazmat.primitives.serialization import (
    Encoding,
    NoEncryption,
    PrivateFormat,
)
from cryptography.hazmat.primitives.serialization.pkcs12 import (
    load_key_and_certificates,
)

import config


def pfx_to_pem_context(pfx_path: str, password: str):
    """
    Context manager – yields (cert_pem_path, key_pem_path).

    The temp files are deleted when the context exits.
    """
    cert_fd  = tempfile.NamedTemporaryFile(suffix=".pem", delete=False, mode="w")
    key_fd   = tempfile.NamedTemporaryFile(suffix=".pem", delete=False, mode="w")
    cert_fd.close()
    key_fd.close()

    try:
        with open(pfx_path, "rb") as f:
            pfx_data = f.read()

        private_key, main_cert, additional_certs = load_key_and_certificates(
            pfx_data, password.encode("utf-8"), None
        )

        cert_path  = cert_fd.name
        key_path   = key_fd.name

        with open(cert_path, "wb") as f:
            f.write(main_cert.public_bytes(Encoding.PEM))
            for ca in additional_certs or []:
                f.write(ca.public_bytes(Encoding.PEM))

        with open(key_path, "wb") as f:
            f.write(
                private_key.private_bytes(
                    Encoding.PEM, PrivateFormat.PKCS8, NoEncryption()
                )
            )

        yield cert_path, key_path

    finally:
        _safe_delete(cert_path)
        _safe_delete(key_path)


def get_pem_paths():
    """
    Returns (cert_pem, key_pem) by checking for pre-exported files first,
    then falling back to on-the-fly conversion.
    """
    script_dir = Path(__file__).parent.resolve()
    cert_pre   = script_dir / "pem" / "cert.pem"
    key_pre    = script_dir / "pem" / "key.pem"

    if cert_pre.exists() and key_pre.exists():
        return str(cert_pre), str(key_pre)

    # No pre-exported PEM – create temp pair (will be cleaned up by caller)
    cert_fd = tempfile.NamedTemporaryFile(suffix=".pem", delete=False)
    key_fd  = tempfile.NamedTemporaryFile(suffix=".pem", delete=False)
    cert_fd.close()
    key_fd.close()

    with open(config.PFX_PATH, "rb") as f:
        pfx_data = f.read()

    private_key, main_cert, additional_certs = load_key_and_certificates(
        pfx_data, config.PFX_PASSWORD.encode("utf-8"), None
    )

    cert_path = cert_fd.name
    key_path  = key_fd.name

    with open(cert_path, "wb") as f:
        f.write(main_cert.public_bytes(Encoding.PEM))
        for ca in additional_certs or []:
            f.write(ca.public_bytes(Encoding.PEM))

    with open(key_path, "wb") as f:
        f.write(
            private_key.private_bytes(
                Encoding.PEM, PrivateFormat.PKCS8, NoEncryption()
            )
        )

    return cert_path, key_path


def _safe_delete(path: str):
    try:
        os.unlink(path)
    except OSError:
        pass
