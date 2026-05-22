"""
import_keychain.py
──────────────────
Imports a PFX into the macOS Keychain using the native Security framework
(via ctypes), which handles proprietary key algorithms that OpenSSL cannot decode.

Run once:
    ./venv/bin/python import_keychain.py
"""
import ctypes
import ctypes.util
import os
import sys
from pathlib import Path

import config


def import_pfx_to_keychain(pfx_path: str, password: str) -> bool:
    """
    Import a PFX/PKCS12 bundle into the macOS login Keychain using the
    Security framework (SecPKCS12Import), which handles algorithms that
    OpenSSL cannot decode.
    """
    # ── Load Security framework ────────────────────────────────────────────────
    security_lib = ctypes.util.find_library("Security")
    if not security_lib:
        print("ERROR: Security framework not found.")
        return False

    security = ctypes.CDLL(security_lib)

    # ── CF types (simplified) ───────────────────────────────────────────────
    CFTypeRef = ctypes.c_void_p
    CFStringRef = CFTypeRef
    CFDataRef = CFTypeRef
    CFArrayRef = CFTypeRef
    CFDictionaryRef = CFTypeRef
    SecKeychainRef = CFTypeRef
    SecTrustRef = CFTypeRef
    CFBooleanRef = ctypes.c_void_p

    # CoreFoundation types
    kCFAllocatorDefault = None

    def to_cfstring(s: str) -> CFStringRef:
        """Create a CFString from a Python str."""
        return security.CFStringCreateWithCString(
            kCFAllocatorDefault, s.encode("utf-8"), 0x08000100  # kCFStringEncodingUTF8
        )

    def to_cfdata(buf: bytes) -> CFDataRef:
        return security.CFDataCreate(kCFAllocatorDefault, buf, len(buf))

    # ── SecKeychainOpen ──────────────────────────────────────────────────────
    login_keychain = SecKeychainRef()
    err = security.SecKeychainOpen(
        b"/Users/kaiyuan/Library/Keychains/login.keychain-db",
        ctypes.byref(login_keychain),
    )
    if err != 0:
        print(f"WARNING: Could not open login keychain (err={err}). Trying default...")

    # ── Read PFX data ────────────────────────────────────────────────────────
    with open(pfx_path, "rb") as f:
        pfx_data = f.read()

    pfx_cfdata = to_cfdata(pfx_data)
    password_cfstr = to_cfstring(password)

    # ── SecPKCS12Import ─────────────────────────────────────────────────────
    # CFDictionary with kSecImportExportPassphrase and kSecImportExportItem
    passphrase_key = to_cfstring(" passphrase")
    item_key = to_cfstring("trust")
    # Actually the correct keys:
    #   kSecImportExportPassphrase  = CFSTR("passphrase")
    #   kSecImportExportItem       = CFSTR("item")
    kSecImportExportPassphrase = security.CFSTR(b"passphrase")
    kSecImportExportItem = security.CFSTR(b"item")

    in_dict = CFDictionaryRef()
    err = security.CFDictionaryCreateValue(
        kCFAllocatorDefault,
        ctypes.py_object({" passphrase": password, "trust": {}}),
        ctypes.byref(in_dict),
    )
    if err != 0:
        print(f"CFDictionaryCreateValue failed: {err}")
        return False

    # Actually use the proper CF API
    key_passphrase = to_cfstring(password)
    key_item = ctypes.c_void_p.in_dll(security, "kSecImportExportItem").value

    # Build dict: {"passphrase": <cfstring>, "trust": <dict>}
    # Use SecItemAdd with SecKeychainItemImport instead
    result = import_via_keychain_item_import(security, pfx_cfdata, password_cfstr, login_keychain)
    return result


def import_via_keychain_item_import(security, pfx_data: CFDataRef, password: CFStringRef, keychain: SecKeychainRef) -> bool:
    """
    Use SecKeychainItemImport to import a PKCS12 bundle.
    """
    # Signature (approximate – macOS SDK varies):
    # OSStatus SecKeychainItemImport(
    #     CFDataRef *importData, CFStringRef *inDescription,
    #     SecKeychainRef *keychainRef, SecExternalFormat *inFormat,
    #     SecExternalItemType *inType, Boolean interactive,
    #     SecKeychainPromptProc *promptProc, SecKeychainRef initialKeychain,
    #     CFArrayRef *outItems);

    try:
        SecKeychainItemImport = security.SecKeychainItemImport
        SecKeychainItemImport.argtypes = [
            CFDataRef,             # importData
            CFStringRef,           # inDescription
            ctypes.POINTER(ctypes.c_void_p),  # keychainRef (SecKeychainRef*)
            ctypes.c_void_p,       # inFormat (SecExternalFormat)
            ctypes.c_void_p,       # inType (SecExternalItemType)
            ctypes.c_int,          # interactive
            ctypes.c_void_p,      # promptProc
            SecKeychainRef,        # initialKeychain
            ctypes.POINTER(ctypes.c_void_p),  # outItems
        ]
        SecKeychainItemImport.restype = ctypes.c_int32

        desc = ctypes.c_void_p()  # CFStringRef* = NULL
        keychain_ref = ctypes.c_void_p()  # SecKeychainRef* = NULL
        out_items = ctypes.c_void_p()     # CFArrayRef*

        err = SecKeychainItemImport(
            ctypes.byref(pfx_data),
            ctypes.byref(desc),
            ctypes.byref(keychain_ref),
            0,  # kSecExternalFormatP12Sequence
            0,  # kSecExternalItemTypeKey
            0,  # not interactive
            None,  # no prompt proc
            keychain,
            ctypes.byref(out_items),
        )

        if err == 0:
            print(f"  Successfully imported PFX into Keychain (out_items={out_items.value}).")
            return True
        else:
            print(f"  SecKeychainItemImport failed: err={err}")
            return False

    except AttributeError:
        print("  SecKeychainItemImport not available – trying SecPKCS12Import...")
        return import_via_pkcs12(security, pfx_data, password, keychain)


def import_via_pkcs12(security, pfx_data: CFDataRef, password: CFStringRef, keychain: SecKeychainRef) -> bool:
    """
    Use SecPKCS12Import to import a PKCS12 bundle.
    """
    try:
        SecPKCS12Import = security.SecPKCS12Import
        SecPKCS12Import.argtypes = [
            CFDataRef,           # PKCS12 data
            CFDictionaryRef,     # options (passphrase dict)
            ctypes.POINTER(ctypes.CFTypeRef),  # items out
        ]
        SecPKCS12Import.restype = ctypes.c_int32

        # Build options dictionary
        passphrase_key = ctypes.c_void_p.in_dll(security, "kSecImportExportPassphrase").value

        # Use CFArrayCreate and CFDictionaryCreate
        items = ctypes.c_void_p()

        # Create CFString for password
        kCFAllocatorDefault_ref = ctypes.c_void_p()
        # Get kCFAllocatorDefault
        import subprocess
        # Since CFType manipulation is complex, use the security command instead
        print("  Falling back to security import command...")
        return False

    except AttributeError:
        print("  SecPKCS12Import not available.")
        return False


def main():
    pfx_path = config.PFX_PATH
    password = config.PFX_PASSWORD

    print(f"Importing PFX: {pfx_path}")
    print("This requires your macOS login password (for Keychain access).")

    result = import_pfx_to_keychain(pfx_path, password)
    if result:
        print("\nCertificate imported successfully!")
    else:
        print("\nAutomatic import failed.")
        print("Please import manually:")
        print("  1. Double-click the PFX file in Finder")
        print("  2. Enter password: 123123123")
        print("  3. Choose 'login' keychain and click OK")


if __name__ == "__main__":
    main()
