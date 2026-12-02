#!/usr/bin/env python3
"""
Tambah akun admin + daftar nama (dropdown) ke data.js.

Cara pakai (dijalankan oleh pengurus, di komputer, bukan di server):
  pip install cryptography
  python3 tambah_admin.py pin.csv

pin.csv = satu baris per anggota: no_anggota,...,PIN (kolom pertama = nomor, kolom terakhir = PIN)
  1,"Drs. H. Solihin, M.Ap.",AB12CD
  2,Budi,XY98ZZ

Skrip akan:
  1. Membuka data tiap anggota memakai PIN-nya (PIN salah -> dilewati dan dilaporkan).
  2. Menyimpan salinan data yang bisa dibuka dengan kata sandi admin.
  3. Menyimpan daftar "no - nama" untuk dropdown login.
  4. Menulis ulang data.js (cadangan: data.js.bak). index.html tidak disentuh.

Skrip aman dijalankan ulang (mis. setelah data bulan baru dibuat).
JANGAN upload pin.csv ke GitHub.
"""
import argparse, base64, csv, getpass, hashlib, json, os, re, shutil, sys
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ITER = 200000
b64e = lambda b: base64.b64encode(b).decode()
b64d = lambda s: base64.b64decode(s)


def key(secret: str, salt: bytes) -> bytes:
    return hashlib.pbkdf2_hmac("sha256", secret.encode(), salt, ITER, 32)


def enc(k: bytes, plain: bytes):
    iv = os.urandom(12)
    return b64e(iv), b64e(AESGCM(k).encrypt(iv, plain, None))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pins", help="file CSV: no_anggota,PIN")
    ap.add_argument("--html", default="data.js")
    ap.add_argument("--admin-pass", help="kata sandi admin (kalau kosong, akan ditanya)")
    a = ap.parse_args()

    pw = a.admin_pass
    if not pw:
        pw = getpass.getpass("Kata sandi admin baru: ")
        if pw != getpass.getpass("Ulangi kata sandi admin: "):
            sys.exit("Kata sandi tidak sama.")
    if len(pw) < 10:
        sys.exit("Kata sandi admin minimal 10 karakter (file ini publik, jadi harus kuat).")

    html = open(a.html, encoding="utf-8").read()
    m = re.search(r"^const DB=(\{.*\});$", html, re.M)
    if not m:
        sys.exit("const DB tidak ditemukan di " + a.html)
    db = json.loads(m.group(1))
    old_roster = {}
    mr = re.search(r"^const ROSTER=(\{.*\});$", html, re.M)
    if mr:
        old_roster = json.loads(mr.group(1))

    pins = {}
    with open(a.pins, encoding="utf-8-sig", newline="") as f:
        sample = f.readline()
        f.seek(0)
        delim = ";" if sample.count(";") > sample.count(",") else ("\t" if "\t" in sample else ",")
        for row in csv.reader(f, delimiter=delim):
            row = [x.strip() for x in row if x.strip()]
            # kolom pertama = no anggota, kolom terakhir = PIN (nama di tengah boleh berkoma)
            if len(row) >= 2 and row[0].isdigit():
                pins[row[0]] = row[-1].upper()

    # kunci admin: satu salt untuk semua, satu blok pemeriksa kata sandi
    salt = os.urandom(16)
    ak = key(pw + ":ADMIN", salt)
    ci, cc = enc(ak, b"ok")
    adm = {"s": b64e(salt), "i": ci, "c": cc}

    roster, ok, gagal = dict(old_roster), [], []
    for no, r in db.items():
        pin = pins.get(no)
        if pin is None:
            continue
        try:
            plain = AESGCM(key(pin + ":" + no, b64d(r["s"]))).decrypt(b64d(r["i"]), b64d(r["c"]), None)
        except Exception:
            gagal.append(no)
            continue
        d = json.loads(plain.decode())
        r["ai"], r["ac"] = enc(ak, plain)
        roster[no] = d.get("nm", "")
        ok.append(no)

    # slot admin lama (kata sandi lama) tidak lagi berlaku -> hapus bila anggota tidak ikut diproses
    for no, r in db.items():
        if no not in pins or no in gagal:
            r.pop("ai", None)
            r.pop("ac", None)

    dump = lambda o: json.dumps(o, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    # tulis ulang DB; ADM dan ROSTER dibuang lalu ditulis baru (aman bila belum ada)
    html = re.sub(r"^const (ADM|ROSTER)=.*;\n?", "", html, flags=re.M)
    html = re.sub(r"^const DB=.*;$", lambda _: "const DB=" + dump(db) + ";", html, flags=re.M)
    html = html.rstrip("\n") + "\nconst ADM=" + dump(adm) + ";\nconst ROSTER=" + dump(roster) + ";\n"

    shutil.copyfile(a.html, a.html + ".bak")
    open(a.html, "w", encoding="utf-8").write(html)

    print(f"Selesai. Admin bisa membuka {len([n for n in db if 'ac' in db[n]])} dari {len(db)} anggota.")
    if gagal:
        print("PIN SALAH untuk no:", ", ".join(sorted(gagal, key=int)))
    miss = [n for n in db if n not in pins]
    if miss:
        print("Tidak ada di pin.csv, dilewati:", ", ".join(sorted(miss, key=int)))
    print("Cadangan lama:", a.html + ".bak")


if __name__ == "__main__":
    main()
