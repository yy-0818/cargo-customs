#!/usr/bin/env bash
# ─────────────────────────────────────────────────────────────────────────────
# setup_keychain.sh
#
# IMPORTANT: This PFX file uses a proprietary private-key algorithm that
# macOS 'security import' cannot handle directly.
#
# Instead, import the certificate MANUALLY using the Keychain Access app:
#
#   1. Open  Keychain Access  (press Cmd+Space, type "Keychain Access")
#   2. File → Import Items...  (or drag the PFX file onto the app)
#   3. Navigate to /Volumes/DSKEYS/DS3103714750011.pfx
#   4. Enter password: 123123123
#   5. Set "Password" field: 123123123
#   6. Click OK – the certificate should appear under "login" keychain
#
# Once imported, Safari (and the crawler) will use it automatically for
# client-certificate auth on cargo.customs.uz.
#
# ─────────────────────────────────────────────────────────────────────────────

PFX_PATH="/Volumes/DSKEYS/DS3103714750011.pfx"
PFX_PASSWORD="123123123"
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PEM_DIR="${SCRIPT_DIR}/pem"
CERT_PEM="${PEM_DIR}/cert.pem"

echo "=== Cargo Customs – Certificate Setup ==="
echo ""
echo "IMPORTANT: This PFX uses a non-standard key algorithm that"
echo "           cannot be imported via command-line."
echo ""
echo "MANUAL STEP REQUIRED:"
echo "  1. Open  Keychain Access  (Cmd+Space → 'Keychain Access')"
echo "  2. File → Import Items..."
echo "  3. Select: /Volumes/DSKEYS/DS3103714750011.pfx"
echo "  4. Password: 123123123"
echo ""
echo "After importing, run:"
echo "  python main.py"
echo ""

# Try to extract just the certificate (no private key needed for this step)
mkdir -p "$PEM_DIR"
OPENSSL_BIN=""
for bin in /opt/homebrew/bin/openssl /usr/bin/openssl; do
    if [[ -x "$bin" ]]; then
        OPENSSL_BIN="$bin"
        break
    fi
done

if [[ -n "$OPENSSL_BIN" ]]; then
    echo "[OPTIONAL] Extracting certificate PEM (for reference only)..."
    if "$OPENSSL_BIN" pkcs12 -legacy -in "$PFX_PATH" \
        -passin "pass:${PFX_PASSWORD}" \
        -nokeys 2>/dev/null \
        -out "$CERT_PEM"; then
        echo "  → $CERT_PEM ($(wc -c < "$CERT_PEM") bytes)"
    else
        echo "  Certificate extraction failed – manual import still required."
    fi
fi
