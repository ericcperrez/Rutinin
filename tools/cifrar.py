#!/usr/bin/env python3
"""Cifra o descifra el Excel de tareas con el mismo formato que usa la web.

Uso:
  python3 tools/cifrar.py cifrar   tareas.xlsx       data/tareas.xlsx.enc
  python3 tools/cifrar.py descifrar data/tareas.xlsx.enc tareas.xlsx

Pide la contraseña por teclado. Necesita: pip install cryptography
Formato: "LMN1" + sal (16 bytes) + iv (12 bytes) + AES-256-GCM (PBKDF2-SHA256, 250.000 iteraciones)
"""
import getpass, os, sys
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

MAGIC, ITER = b"LMN1", 250_000

def key(password: str, salt: bytes) -> bytes:
    return PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(password.encode())

def cifrar(src, dst, password):
    salt, iv = os.urandom(16), os.urandom(12)
    data = open(src, "rb").read()
    open(dst, "wb").write(MAGIC + salt + iv + AESGCM(key(password, salt)).encrypt(iv, data, None))

def descifrar(src, dst, password):
    raw = open(src, "rb").read()
    if raw[:4] != MAGIC:
        sys.exit("El archivo no tiene el formato de la app.")
    salt, iv, ct = raw[4:20], raw[20:32], raw[32:]
    try:
        open(dst, "wb").write(AESGCM(key(password, salt)).decrypt(iv, ct, None))
    except Exception:
        sys.exit("Contraseña incorrecta.")

if __name__ == "__main__":
    if len(sys.argv) != 4 or sys.argv[1] not in ("cifrar", "descifrar"):
        sys.exit(__doc__)
    pw = os.environ.get("LIMONERO_PASS") or getpass.getpass("Contraseña: ")
    if sys.argv[1] == "cifrar":
        if not os.environ.get("LIMONERO_PASS") and getpass.getpass("Repite la contraseña: ") != pw:
            sys.exit("Las contraseñas no coinciden.")
        cifrar(sys.argv[2], sys.argv[3], pw)
    else:
        descifrar(sys.argv[2], sys.argv[3], pw)
    print("Hecho:", sys.argv[3])
