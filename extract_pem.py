"""
extract_pem.py
──────────────
Extracts cert + key from the PFX using the `cryptography` library.
Handles proprietary key algorithms that OpenSSL cannot decode.

Outputs:
    pem/cert.pem   – certificate chain (PEM)
    pem/key.pem    – private key (PEM, unencrypted)

Run:
    ./venv/bin/python extract_pem.py
"""
import os
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
import config

from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.serialization import pkcs12


def main():
    pfx_path = Path(config.PFX_PATH)
    if not pfx_path.exists():
        print(f"ERROR: PFX not found at {pfx_path}")
        sys.exit(1)

    print(f"Reading PFX: {pfx_path}")

    try:
        private_key, certificate, additional_certs = pkcs12.load_key_and_certificates(
            pfx_path.read_bytes(),
            config.PFX_PASSWORD.encode(),
        )
    except Exception as exc:
        print(f"cryptography.load_key_and_certificates failed: {exc}")
        sys.exit(1)

    if certificate is None:
        print("ERROR: No certificate found in PFX.")
        sys.exit(1)

    print(f"  Subject: {certificate.subject}")
    print(f"  Issuer : {certificate.issuer}")

    pem_dir = Path(__file__).parent / "pem"
    pem_dir.mkdir(parents=True, exist_ok=True)
    cert_path = pem_dir / "cert.pem"
    key_path  = pem_dir / "key.pem"

    # ── Export certificate ──────────────────────────────────────────────────────
    cert_pem = certificate.public_bytes(serialization.Encoding.pem)
    cert_path.write_bytes(cert_pem)
    print(f"  Certificate → {cert_path}  ({len(cert_pem)} bytes)")

    # ── Export private key ──────────────────────────────────────────────────────
    if private_key is not None:
        key_pem = private_key.private_bytes(
            encoding=serialization.Encoding.pem,
            format=serialization.PrivateFormat.TraditionalOpenSSL,
            encryption_algorithm=serialization.NoEncryption(),
        )
        key_path.write_bytes(key_pem)
        print(f"  Private key → {key_path}  ({len(key_pem)} bytes)")

        # ── Verify key matches cert ────────────────────────────────────────────
        print("\nVerifying key matches certificate...")
        result = subprocess.run(
            ["/opt/homebrew/bin/openssl", "x509", "-noout", "-modulus", "-in", str(cert_path)],
            capture_output=True, text=True,
            env={**os.environ, "OPENSSL_CONF": "/dev/null"},
        )
        cert_mod = result.stdout.strip()

        result = subprocess.run(
            ["/opt/homebrew/bin/openssl", "rsa", "-noout", "-modulus", "-in", str(key_path)],
            capture_output=True, text=True,
            env={**os.environ, "OPENSSL_CONF": "/dev/null"},
        )
        key_mod = result.stdout.strip()

        if cert_mod == key_mod:
            print("  ✓ Key and certificate match!")
        else:
            print("  ✗ WARNING: Key and certificate do NOT match.")
            print(f"    cert_mod: {cert_mod[:40]}...")
            print(f"    key_mod : {key_mod[:40]}...")
    else:
        print("\n  WARNING: No private key found in PFX.")
        print("  Certificate-only auth may not work for this server.")
        key_path.write_text("# Private key not found in PFX\n")

    # ── List additional certs in chain ──────────────────────────────────────────
    if additional_certs:
        print(f"\n  Additional certificates in chain: {len(additional_certs)}")
        for i, cert in enumerate(additional_certs):
            print(f"    [{i+1}] {cert.subject}")

    print("\nDone. Now run: python main.py")
