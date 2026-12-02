#!/usr/bin/env python3
"""
Ganti PIN anggota (mis. jadi 4 karakter) dengan mengenkripsi ulang data.js.

Cara pakai (dijalankan oleh pengurus, di komputer, bukan di server):
  pip install cryptography
  python3 ganti_pin.py pin_baru.csv

pin_baru.csv = satu baris per anggota: no_anggota,...,PIN_BARU (kolom pertama = nomor, kolom terakhir = PIN)
  1,"Drs. H. Solihin, M.Ap.",AB12
  2,Budi,7K3Z

Syarat: PIN baru tepat 4 karakter (huruf/angka; huruf otomatis dibaca huruf besar).

Skrip akan:
  1. Membuka data tiap anggota lewat salinan admin (butuh kata sandi admin yang sama
     dengan yang dipakai di "Tambah akun admin"). Untuk anggota yang belum punya salinan
     admin, bisa dibantu --pin-lama pin_lama.csv.
  2. Mengenkripsi ulang data anggota dengan PIN baru (PIN lama tidak berlaku lagi).
  3. Menulis ulang data.js (cadangan: data.js.bak). Salinan admin dan daftar nama tidak berubah.

Anggota yang tidak ada di pin_baru.csv tidak diubah (PIN lamanya tetap berlaku).
JANGAN upload pin_baru.csv ke GitHub.
"""
import argparse, base64, csv, getpass, hashlib, json, os, re, shutil, sys
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

ITER = 200000
PANJANG = 4
b64e = lambda b: base64.b64encode(b).decode()
b64d = lambda s: base64.b64decode(s)


def key(secret: str, salt: bytes) -> bytes:
    return hashlib.pbkdf2_hmac("sha256", secret.encode(), salt, ITER, 32)


def enc(k: bytes, plain: bytes):
    iv = os.urandom(12)
    return iv, AESGCM(k).encrypt(iv, plain, None)


def baca_csv(path):
    pins = {}
    with open(path, encoding="utf-8-sig", newline="") as f:
        sample = f.readline()
        f.seek(0)
        delim = ";" if sample.count(";") > sample.count(",") else ("\t" if "\t" in sample else ",")
        for row in csv.reader(f, delimiter=delim):
            row = [x.strip() for x in row if x.strip()]
            if len(row) >= 2 and row[0].isdigit():
                pins[row[0]] = row[-1].upper()
    return pins


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pins", help="file CSV PIN baru: no_anggota,...,PIN")
    ap.add_argument("--pin-lama", help="file CSV PIN lama (opsional, untuk anggota tanpa salinan admin)")
    ap.add_argument("--html", default="data.js")
    ap.add_argument("--admin-pass", help="kata sandi admin (kalau kosong, akan ditanya)")
    a = ap.parse_args()

    pw = a.admin_pass or getpass.getpass("Kata sandi admin: ")

    src = open(a.html, encoding="utf-8").read()
    m = re.search(r"^const DB=(\{.*\});$", src, re.M)
    if not m:
        sys.exit("const DB tidak ditemukan di " + a.html)
    db = json.loads(m.group(1))

    ak = None
    ma = re.search(r"^const ADM=(\{.*\});$", src, re.M)
    if ma:
        adm = json.loads(ma.group(1))
        try:
            k = key(pw + ":ADMIN", b64d(adm["s"]))
            AESGCM(k).decrypt(b64d(adm["i"]), b64d(adm["c"]), None)
            ak = k
        except Exception:
            sys.exit("Kata sandi admin tidak cocok.")
    elif not a.pin_lama:
        sys.exit("Belum ada akun admin di data.js. Jalankan 'Tambah akun admin' dulu, atau beri --pin-lama.")

    baru = baca_csv(a.pins)
    lama = baca_csv(a.pin_lama) if a.pin_lama else {}

    ok, salah_fmt, gagal, dilewati = [], [], [], []
    for no, r in db.items():
        pin = baru.get(no)
        if pin is None:
            dilewati.append(no)
            continue
        if len(pin) != PANJANG:
            salah_fmt.append(no)
            continue
        plain = None
        if ak and r.get("ac"):
            try:
                plain = AESGCM(ak).decrypt(b64d(r["ai"]), b64d(r["ac"]), None)
            except Exception:
                plain = None
        if plain is None and no in lama:
            try:
                plain = AESGCM(key(lama[no] + ":" + no, b64d(r["s"]))).decrypt(b64d(r["i"]), b64d(r["c"]), None)
            except Exception:
                plain = None
        if plain is None:
            gagal.append(no)
            continue
        salt = os.urandom(16)
        iv, ct = enc(key(pin + ":" + no, salt), plain)
        r["s"], r["i"], r["c"] = b64e(salt), b64e(iv), b64e(ct)
        ok.append(no)

    dump = lambda o: json.dumps(o, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    out = re.sub(r"^const DB=.*;$", lambda _: "const DB=" + dump(db) + ";", src, flags=re.M)
    shutil.copyfile(a.html, a.html + ".bak")
    open(a.html, "w", encoding="utf-8").write(out)

    urut = lambda xs: ", ".join(sorted(xs, key=int))
    print(f"Selesai. PIN diganti untuk {len(ok)} dari {len(db)} anggota.")
    if salah_fmt:
        print(f"PIN BUKAN {PANJANG} karakter, dilewati (no):", urut(salah_fmt))
    if gagal:
        print("Data tidak bisa dibuka (tidak ada salinan admin / PIN lama salah), dilewati (no):", urut(gagal))
    if dilewati:
        print("Tidak ada di pin_baru.csv, PIN lama tetap berlaku (no):", urut(dilewati))
    print("Cadangan lama:", a.html + ".bak")
    print("PENTING: perbarui juga secret PIN_CSV ke PIN baru, supaya 'Tambah akun admin' tetap bisa dipakai.")


if __name__ == "__main__":
    main()
