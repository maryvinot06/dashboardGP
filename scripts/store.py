"""Зашифрованное хранилище помесячных данных: data/months.enc (AES-256-GCM, ключ из GP_PASSWORD).
Репозиторий публичный, поэтому открытые данные в нём не хранятся.

  GP_PASSWORD=... python3 scripts/store.py add month.json      # добавить/заменить месяц
  GP_PASSWORD=... python3 scripts/store.py export > all.json   # все месяцы одним JSON
  GP_PASSWORD=... python3 scripts/store.py list
"""
import os, sys, json, base64, pathlib
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes

STORE = pathlib.Path(__file__).resolve().parent.parent / "data" / "months.enc"
ITER = 600_000

def key(pw, salt):
    return PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(pw.encode())

def load(pw):
    if not STORE.exists(): return {}
    p = json.loads(STORE.read_text())
    b = base64.b64decode
    return json.loads(AESGCM(key(pw, b(p["s"]))).decrypt(b(p["i"]), b(p["c"]), None))

def save(pw, data):
    salt, iv = os.urandom(16), os.urandom(12)
    ct = AESGCM(key(pw, salt)).encrypt(iv, json.dumps(data, ensure_ascii=False).encode(), None)
    e = lambda x: base64.b64encode(x).decode()
    STORE.parent.mkdir(exist_ok=True)
    STORE.write_text(json.dumps({"s": e(salt), "i": e(iv), "c": e(ct)}))

if __name__ == "__main__":
    pw = os.environ.get("GP_PASSWORD") or sys.exit("Задайте пароль в переменной GP_PASSWORD")
    cmd = sys.argv[1]
    data = load(pw)
    if cmd == "add":
        m = json.load(open(sys.argv[2], encoding="utf-8"))
        data[m["month"]] = m
        save(pw, dict(sorted(data.items())))
        print("месяцы:", ", ".join(sorted(data)))
    elif cmd == "export":
        json.dump({"months": [data[k] for k in sorted(data)]}, sys.stdout, ensure_ascii=False)
    elif cmd == "list":
        print(", ".join(sorted(data)) or "пусто")
