"""
extract_keychain.py
───────────────────
Extracts the PFX certificate+key from macOS Keychain (where you imported it)
and converts it to PEM files usable by Chromium/Chrome.

Run AFTER importing the PFX via Keychain Access app:
    ./venv/bin/python extract_keychain.py
"""
import ctypes
import ctypes.util
import os
import subprocess
import tempfile
from pathlib import Path

SCRIPT_DIR = Path(__file__).parent.resolve()
PEM_DIR    = SCRIPT_DIR / "pem"
CERT_PATH  = PEM_DIR / "cert.pem"
KEY_PATH   = PEM_DIR / "key.pem"


def main():
    # ── Load Security framework ────────────────────────────────────────────────
    security_lib = ctypes.util.find_library("Security")
    if not security_lib:
        print("ERROR: Security framework not found (not macOS?).")
        return

    security = ctypes.CDLL(security_lib)

    CFTypeRef        = ctypes.c_void_p
    CFStringRef       = CFTypeRef
    CFDataRef        = ctypes.c_void_p
    CFDictionaryRef  = ctypes.c_void_p
    SecIdentityRef   = ctypes.c_void_p
    SecKeyRef        = ctypes.c_void_p
    SecCertificateRef = ctypes.c_void_p

    kCFAllocatorDefault = None
    kSecClassIdentity   = ctypes.c_void_p.in_dll(security, "kSecClassIdentity").value
    kSecClass          = ctypes.c_void_p.in_dll(security, "kSecClass").value
    kSecReturnRef      = ctypes.c_void_p.in_dll(security, "kSecReturnRef").value
    kSecMatchLimit     = ctypes.c_void_p.in_dll(security, "kSecMatchLimit").value
    kSecMatchLimitAll  = ctypes.c_void_p.in_dll(security, "kSecMatchLimitAll").value
    kSecAttrLabel      = ctypes.c_void_p.in_dll(security, "kSecAttrLabel").value
    kSecAttrKeyType    = ctypes.c_void_p.in_dll(security, "kSecAttrKeyType").value
    kSecAttrKeyClass   = ctypes.c_void_p.in_dll(security, "kSecAttrKeyClass").value
    kSecAttrKeyClassPrivate = ctypes.c_void_p.in_dll(security, "kSecAttrKeyClassPrivate").value
    kSecValueRef       = ctypes.c_void_p.in_dll(security, "kSecValueRef").value

    def cfstring(s: str) -> CFStringRef:
        kCFStringEncodingUTF8 = 0x08000100
        return security.CFStringCreateWithCString(
            kCFAllocatorDefault, s.encode("utf-8"), kCFStringEncodingUTF8
        )

    def cfdata(buf: bytes) -> CFDataRef:
        return security.CFDataCreate(kCFAllocatorDefault, buf, len(buf))

    # ── SecKeychainOpen ────────────────────────────────────────────────────────
    login_keychain = ctypes.c_void_p()
    err = security.SecKeychainOpen(
        b"/Users/kaiyuan/Library/Keychains/login.keychain-db",
        ctypes.byref(login_keychain),
    )
    if err != 0:
        print(f"WARNING: Could not open login keychain (err={err}).")
        login_keychain.value = None

    # ── Search for identity by friendly name ────────────────────────────────────
    print("Searching for certificate in login keychain...")

    search_ref = ctypes.c_void_p()
    query = {
        kSecClass:        ctypes.c_void_p.in_dll(security, "kSecClassIdentity").value,
        kSecMatchLimit:   kSecMatchLimitAll,
    }

    # Use SecItemCopyMatching to find identities
    items_out = ctypes.c_void_p()
    err = security.SecItemCopyMatching(query, ctypes.byref(items_out))
    if err != 0:
        print(f"SecItemCopyMatching failed: {err}")
        print("Trying SecKeychainSearch...")

        # Alternative: use SecKeychainSearch
        search = ctypes.c_void_p()
        err = security.SecKeychainSearchCreateFromAttributes(
            login_keychain,
            ctypes.c_void_p.in_dll(security, "kSecClassIdentity").value,
            None,
            ctypes.byref(search),
        )
        if err != 0:
            print(f"SecKeychainSearchCreateFromAttributes failed: {err}")
        else:
            print(f"  Search created: {search.value}")
            # Iterate through results
            for i in range(20):
                item = ctypes.c_void_p()
                err = security.SecKeychainSearchCopyNext(search, ctypes.byref(item))
                if err != 0:
                    break
                print(f"  Found item: {item.value}")
    else:
        print(f"  Found {items_out.value} identities (or reference).")

    # ── Try finding by label ────────────────────────────────────────────────────
    print("\nSearching by label 'DS3103714750011'...")
    identity_out = ctypes.c_void_p()
    query2 = {
        kSecClass:      ctypes.c_void_p.in_dll(security, "kSecClassIdentity").value,
        kSecAttrLabel:  cfstring("DS3103714750011"),
        kSecReturnRef:  True,
        kSecMatchLimit: ctypes.c_void_p.in_dll(security, "kSecMatchLimitOne").value,
    }

    # Build dict properly using CFDictionaryCreate
    keys = (ctypes.c_void_p * 4)(
        kSecClass, kSecAttrLabel, kSecReturnRef, kSecMatchLimit
    )
    vals = (ctypes.c_void_p * 4)(
        query2[kSecClass],
        query2[kSecAttrLabel],
        kSecReturnRef,
        kSecMatchLimit,
    )
    # kSecMatchLimitOne
    kSecMatchLimitOne = ctypes.c_void_p.in_dll(security, "kSecMatchLimitOne").value
    vals = (ctypes.c_void_p * 4)(
        kSecClass,
        kSecAttrLabel,
        kSecReturnRef,
        kSecMatchLimitOne,
    )

    ident_dict = security.CFDictionaryCreate(
        kCFAllocatorDefault,
        keys,
        vals,
        4,
        ctypes.c_void_p.in_dll(security, "kCFTypeDictionaryKeyCallBacks").value,
        ctypes.c_void_p.in_dll(security, "kCFTypeDictionaryValueCallBacks").value,
    )

    identity_out = ctypes.c_void_p()
    err = security.SecItemCopyMatching(ident_dict, ctypes.byref(identity_out))
    if err == 0:
        identity = ctypes.c_void_p.from_param(identity_out.value)
        security.CFRetain(identity)
        print(f"  Identity found: {identity.value}")
        _export_identity(security, identity, CERT_PATH, KEY_PATH)
        return

    # ── Try generic identity search ─────────────────────────────────────────────
    print("\nListing all identities...")
    search_dict = {
        kSecClass:      ctypes.c_void_p.in_dll(security, "kSecClassIdentity").value,
        kSecMatchLimit: kSecMatchLimitAll,
        kSecReturnRef:  True,
    }

    keys2 = (ctypes.c_void_p * 3)(kSecClass, kSecMatchLimit, kSecReturnRef)
    vals2_vals = [search_dict[kSecClass], kSecMatchLimitAll, kSecReturnRef]
    vals2 = (ctypes.c_void_p * 3)(*vals2_vals)

    all_idents = security.CFDictionaryCreate(
        kCFAllocatorDefault, keys2, vals2, 3,
        ctypes.c_void_p.in_dll(security, "kCFTypeDictionaryKeyCallBacks").value,
        ctypes.c_void_p.in_dll(security, "kCFTypeDictionaryValueCallBacks").value,
    )

    all_out = ctypes.c_void_p()
    err = security.SecItemCopyMatching(all_idents, ctypes.byref(all_out))
    if err == 0 and all_out.value:
        # It's a CFArray
        count = security.CFArrayGetCount(ctypes.c_void_p.from_param(all_out.value))
        print(f"  Found {count} identities in Keychain:")
        for i in range(min(count, 10)):
            item_ref = ctypes.c_void_p()
            security.CFArrayGetValueAtIndex(
                ctypes.c_void_p.from_param(all_out.value), i, ctypes.byref(item_ref)
            )
            item = ctypes.c_void_p.from_param(item_ref.value)
            security.CFRetain(item)

            # Get cert from identity
            cert_out = ctypes.c_void_p()
            err2 = security.SecIdentityCopyCertificate(item, ctypes.byref(cert_out))
            if err2 == 0 and cert_out.value:
                cert_cfdata = ctypes.c_void_p()
                err3 = security.SecCertificateCopyData(
                    ctypes.c_void_p.from_param(cert_out.value),
                    ctypes.byref(cert_cfdata)
                )
                if err3 == 0:
                    cert_obj = ctypes.c_void_p.from_param(cert_cfdata.value)
                    cert_len = security.CFDataGetLength(cert_obj)
                    cert_buf = security.CFDataGetBytePtr(cert_obj)
                    cert_bytes = bytes(ctypes.string_at(cert_buf, cert_len))

                    # Get friendly name
                    label_out = ctypes.c_void_p()
                    security.SecItemCopyAttribute(
                        ctypes.c_void_p.from_param(cert_out.value),
                        ctypes.c_void_p.in_dll(security, "kSecCertInternetName").value,
                        ctypes.byref(label_out),
                    )

                    print(f"    [{i}] DER len={cert_len}")

                    # Convert DER → PEM
                    with tempfile.NamedTemporaryFile(suffix=".der", delete=False) as tmp:
                        tmp.write(cert_bytes)
                        tmp.flush()
                        der_path = tmp.name

                    result = subprocess.run(
                        ["/opt/homebrew/bin/openssl", "x509", "-inform", "DER",
                         "-outform", "PEM", "-in", der_path],
                        capture_output=True, text=True,
                        env={**os.environ, "OPENSSL_CONF": "/dev/null"},
                    )
                    os.unlink(der_path)

                    if result.returncode == 0:
                        print(f"    [{i}] Subject preview: {result.stdout[:100]}")
                        PEM_DIR.mkdir(parents=True, exist_ok=True)
                        CERT_PATH.write_bytes(result.stdout.encode())
                        print(f"    → Extracted cert to {CERT_PATH}")

                    # Try to get key
                    key_out = ctypes.c_void_p()
                    err4 = security.SecIdentityCopyKey(item, ctypes.byref(key_out))
                    if err4 == 0:
                        print(f"    [{i}] Got private key: {key_out.value}")
                        # Export as PKCS8
                        export_out = ctypes.c_void_p()
                        err5 = security.SecKeychainItemExport(
                            ctypes.c_void_p.from_param(key_out.value),
                            0, 0, None, ctypes.byref(export_out)
                        )
                        if err5 == 0:
                            exp_obj = ctypes.c_void_p.from_param(export_out.value)
                            exp_len = security.CFDataGetLength(exp_obj)
                            exp_buf = security.CFDataGetBytePtr(exp_obj)
                            exp_bytes = bytes(ctypes.string_at(exp_buf, exp_len))
                            KEY_PATH.write_bytes(exp_bytes)
                            print(f"    [{i}] → Key extracted to {KEY_PATH} ({exp_len} bytes)")
                        else:
                            print(f"    [{i}] Key export failed: {err5}")
                            KEY_PATH.write_text(f"# Key export failed err={err5}\n")
                    else:
                        print(f"    [{i}] SecIdentityCopyKey failed: {err4} (0x{err4:08X})")
                        KEY_PATH.write_text(f"# Key copy failed err={err4}\n")

                    if "ZHONG PENG" in result.stdout or "JILI" in result.stdout:
                        print(f"\n  TARGET CERTIFICATE FOUND!")
                        break
    else:
        print(f"  No identities found: err={err}")


def _export_identity(security, identity, cert_path, key_path):
    """Export cert + key from a SecIdentityRef."""
    # Certificate
    cert_out = ctypes.c_void_p()
    err = security.SecIdentityCopyCertificate(identity, ctypes.byref(cert_out))
    if err != 0:
        print(f"SecIdentityCopyCertificate failed: {err}")
        return

    cert_der = ctypes.c_void_p()
    err = security.SecCertificateCopyData(
        ctypes.c_void_p.from_param(cert_out.value),
        ctypes.byref(cert_der)
    )
    if err != 0:
        print(f"SecCertificateCopyData failed: {err}")
        return

    cert_obj = ctypes.c_void_p.from_param(cert_der.value)
    cert_len = security.CFDataGetLength(cert_obj)
    cert_buf = security.CFDataGetBytePtr(cert_obj)
    cert_bytes = bytes(ctypes.string_at(cert_buf, cert_len))

    # DER → PEM
    with tempfile.NamedTemporaryFile(suffix=".der", delete=False) as tmp:
        tmp.write(cert_bytes)
        tmp.flush()
        der_path = tmp.name

    result = subprocess.run(
        ["/opt/homebrew/bin/openssl", "x509", "-inform", "DER", "-outform", "PEM",
         "-in", der_path],
        capture_output=True, text=True,
        env={**os.environ, "OPENSSL_CONF": "/dev/null"},
    )
    os.unlink(der_path)

    if result.returncode == 0:
        PEM_DIR.mkdir(parents=True, exist_ok=True)
        cert_path.write_bytes(result.stdout.encode())
        print(f"  Certificate → {cert_path}")

    # Private key
    key_out = ctypes.c_void_p()
    err = security.SecIdentityCopyKey(identity, ctypes.byref(key_out))
    if err != 0:
        print(f"SecIdentityCopyKey failed: {err} (0x{err:08X})")
        key_path.write_text(f"# Key extraction failed err={err}\n")
        return

    export_out = ctypes.c_void_p()
    err = security.SecKeychainItemExport(
        ctypes.c_void_p.from_param(key_out.value),
        0, 0, None, ctypes.byref(export_out)
    )
    if err != 0:
        print(f"SecKeychainItemExport failed: {err}")
        key_path.write_text(f"# Key export failed err={err}\n")
        return

    exp_obj = ctypes.c_void_p.from_param(export_out.value)
    exp_len = security.CFDataGetLength(exp_obj)
    exp_buf = security.CFDataGetBytePtr(exp_obj)
    key_path.write_bytes(bytes(ctypes.string_at(exp_buf, exp_len)))
    print(f"  Private key → {key_path} ({exp_len} bytes)")


if __name__ == "__main__":
    main()
